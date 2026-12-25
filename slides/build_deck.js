// 生成讲解论文的 PPT（8 页，约 5 分钟）：
//   PPTX_SKILL=<pptx skill 目录> node build_deck.js
// 需要 pptxgenjs、react、react-dom、react-icons、sharp；数据来自 ../results，封面插画由 make_cover_art.js 生成
const fs = require("fs");
const path = require("path");
const pptxgen = require("pptxgenjs");
const React = require("react");
const ReactDOMServer = require("react-dom/server");
const sharp = require("sharp");
const Fa = require("react-icons/fa");
const { applyTheme } = require(process.env.PPTX_SKILL + "/scripts/apply_theme.js");

const R = path.join(__dirname, "..", "results");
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
  background: { path: path.join(__dirname, "assets", "cover_art.png") },
  objects: [
    { placeholder: { options: { name: "title", type: "title", x: 0.9, y: 0.95, w: 11.53, h: 0.95, margin: 0, fontSize: 44, bold: true, color: C.accent1, valign: "middle", align: "left" }, text: "" } },
    { placeholder: { options: { name: "body", type: "body", x: 0.9, y: 1.95, w: 11.53, h: 0.5, margin: 0, fontSize: 20, color: C.text1, valign: "top", align: "left" }, text: "" } },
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
  const list = { pin: Fa.FaMapMarkerAlt, calendar: Fa.FaCalendarAlt, balance: Fa.FaBalanceScale };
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
// 讲稿：自动累计时长，便于控制在 5 分钟左右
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
// 公式片段
const it = (t) => ({ text: t, options: { italic: true, fontFace: SERIF } });
const rm = (t) => ({ text: t, options: { fontFace: SERIF } });
const sb = (t) => ({ text: t, options: { italic: true, subscript: true, fontFace: SERIF } });
const sp = (t) => ({ text: t, options: { italic: true, superscript: true, fontFace: SERIF } });
const bd = (t) => ({ text: t, options: { bold: true, color: C.accent1 } });
const rd = (t) => ({ text: t, options: { bold: true, color: C.accent2 } });
// 多段文字：paras 为段落数组，每段是 run 数组或字符串；用独立文本框高度排版
function paras(s, list, o) {
  const runs = [];
  list.forEach((p, i) => {
    const rs = (Array.isArray(p) ? p : [p]).map((r) => (typeof r === "string" ? { text: r, options: { fontFace: "+mn-lt" } } : { text: r.text, options: Object.assign({ fontFace: "+mn-lt" }, r.options) }));
    if (i < list.length - 1) rs[rs.length - 1].options.breakLine = true;
    runs.push(...rs);
  });
  txt(s, runs, Object.assign({ fontSize: 14, paraSpaceAfter: 5 }, o));
}
function numHead(s, x, y, w, n, zh, en, name) {
  s.addShape(pres.shapes.OVAL, { x, y, w: 0.4, h: 0.4, fill: { color: HEX.navy }, line: { color: HEX.navy }, objectName: name + " circle" });
  txt(s, n, { x, y, w: 0.4, h: 0.4, fontSize: 14, bold: true, color: "FFFFFF", align: "center", valign: "middle", objectName: name + " number" });
  txt(s, [{ text: zh, options: { bold: true, color: C.accent1 } }, { text: en ? "　" + en : "", options: { fontFace: SERIF, bold: true, color: C.text2, fontSize: 12 } }],
    { x: x + 0.5, y, w: w - 0.5, h: 0.4, fontSize: 16, valign: "middle", objectName: name });
}

async function build() {
  await loadIcons();

  // ================= 封面：论文主题 + 插画背景 =================
  pres.addSection({ title: "封面" });
  {
    const s = pres.addSlide({ masterName: "COVER", sectionTitle: "封面" });
    s.addText("地铁、城区与房龄如何被定价？", { placeholder: "title" });
    s.addText("——基于链家北京二手房成交数据的特征价格模型与机器学习比较", { placeholder: "body" });
    notes(s, "0:10", "各位老师、同学好。本次汇报的论文题目是《地铁、城区与房龄如何被定价？》，基于链家北京二手房成交数据。");
  }

  // ================= 1 研究问题 =================
  pres.addSection({ title: "01 研究问题" });
  {
    const s = content("1", "研究问题", "Research Questions", "01 研究问题");
    txt(s, [{ text: "住房成交价格同时反映建筑特征、区位与成交时点的市场状况。本文以 2011–2017 年链家网北京二手房成交记录为样本，在特征价格模型（Rosen, 1974）框架下研究以下三个问题：" }],
      { x: 0.6, y: 1.42, w: 12.13, h: 0.62, fontSize: 15, valign: "middle", objectName: "problem intro" });
    const qs = [
      ["pin", "特征的隐含价格", "Implicit Prices", "在控制住房结构特征后，城区、地铁可达性与房龄的隐含价格分别为多少？区位控制由“区”细化至“小区”后，估计结果是否稳健？",
        "区位与特征相关：老房集中于二、三环内，地铁沿线多为成熟地段，遗漏精细区位将导致估计偏误。"],
      ["calendar", "政策与价格动态", "Policy and Price Dynamics", "剔除成交结构变化后，2011–2017 年房价如何演变？2016 年“930”与 2017 年“317”两次收紧政策前后，价格与成交量如何变化？",
        "各期成交房源的构成不同，原始中位数混入结构变化，须构造质量调整后的价格指数。"],
      ["balance", "模型结论的一致性", "Consistency across Models", "OLS、LightGBM 与 MLP 给出的边际效应是否一致？若不一致，差异源于模型形式，还是源于模型所使用的区位信息？",
        "机器学习模型不直接提供系数，且各模型的信息集不同，须统一信息集与效应度量。"]];
    qs.forEach(([ic, zh, en, q, d], i) => {
      const y = 2.14 + i * 1.34;
      card(s, 0.6, y, 12.13, 1.24, `question card ${i + 1}`, HEX.ntint);
      iconCircle(s, 0.78, y + 0.34, 0.56, ic, HEX.navy, `question ${i + 1}`);
      txt(s, [{ text: `问题${"一二三"[i]}`, options: { fontSize: 13, bold: true, color: C.accent2, breakLine: true } }, { text: zh, options: { bold: true, color: C.accent1, breakLine: true } }, { text: en, options: { fontFace: SERIF, bold: true, fontSize: 12, color: C.text2 } }],
        { x: 1.5, y, w: 2.35, h: 1.24, fontSize: 17, valign: "middle", objectName: `question head ${i + 1}` });
      txt(s, q, { x: 3.95, y, w: 4.75, h: 1.24, fontSize: 14, valign: "middle", objectName: `question text ${i + 1}` });
      card(s, 8.9, y + 0.1, 3.7, 1.04, `question difficulty card ${i + 1}`, "FFFFFF");
      txt(s, [rd("难点　"), { text: d }], { x: 9.02, y: y + 0.1, w: 3.48, h: 1.04, fontSize: 13, valign: "middle", objectName: `question difficulty ${i + 1}` });
    });
    takeaway(s, [{ text: "核心命题：" }, red("特征隐含价格的估计对区位控制的精细程度是否敏感，对模型形式是否敏感")]);
    notes(s, "0:45", "本文在特征价格模型框架下研究三个问题。第一，控制住房结构特征后，城区、地铁可达性与房龄的隐含价格分别为多少，区位控制由区细化至小区后，估计是否稳健。难点在于区位与特征相关，遗漏精细区位将导致偏误。第二，剔除成交结构变化后，房价如何演变，两次收紧政策前后价格与成交量如何变化。第三，三类模型的边际效应是否一致；若不一致，差异源于模型形式，还是源于区位信息。");
  }

  // ================= 2 研究方法 =================
  pres.addSection({ title: "02 研究方法" });
  {
    const s = content("2", "研究方法", "Methodology", "02 研究方法");
    const X = [0.6, 6.79], Y = [1.42, 3.86], W = 5.94, H = [2.34, 2.26];
    [0, 1].forEach((r) => X.forEach((x, c) => card(s, x, Y[r], W, H[r], `method panel ${r * 2 + c + 1}`)));
    // 1 特征价格回归
    numHead(s, 0.75, 1.5, 5.6, "1", "特征价格回归（OLS）", "Hedonic Regression", "method 1 head");
    txt(s, [rm("ln "), it("P"), sb("ijt"), rm(" = "), it("X"), rm("′"), sb("ijt"), rm(" "), it("β"), rm(" + "), it("μ"), rm(" + "), it("τ"), sb("t"), rm(" + "), it("ε"), sb("ijt")],
      { x: 0.8, y: 1.94, w: 5.55, h: 0.42, fontSize: 19, align: "center", valign: "middle", objectName: "hedonic equation" });
    paras(s, [
      [it("X"), " 为住房特征，", it("μ"), " 为区位固定效应，", it("τ"), sb("t"), " 为时间固定效应，标准误按小区聚类"],
      ["固定效应：", bd("M1"), " 区 + 年份；", bd("M2"), " 区 + 年月；", bd("M3"), " 小区 + 年月"],
      [rd("M3 "), "仅利用同一小区内部的差异识别 ", it("β")]],
    { x: 0.8, y: 2.42, w: 5.6, h: 1.26, fontSize: 13.5, paraSpaceAfter: 3, objectName: "method 1 text" });
    // 2 机器学习
    numHead(s, 6.94, 1.5, 5.6, "2", "机器学习模型", "LightGBM and MLP", "method 2 head");
    paras(s, [
      [bd("LightGBM"), "：基于直方图的梯度提升决策树，自动刻画非线性与特征交互；区等类别变量直接输入。"],
      [bd("MLP"), "：区（4 维）、月份（8 维）、小区（16 维）等类别变量经嵌入层映射为向量，与标准化数值特征拼接后输入三层 ReLU 网络。"],
      [rd("小区嵌入"), "可视为在相似小区间共享信息的非线性固定效应。"]],
    { x: 6.99, y: 1.98, w: 5.6, h: 1.72, objectName: "method 2 text" });
    // 3 AME
    numHead(s, 0.75, 3.94, 5.6, "3", "平均边际效应（AME）", "Average Marginal Effect", "method 3 head");
    txt(s, [rm("AME"), sb("D"), rm(" = exp{ "), it("N"), { text: "−1", options: { fontFace: SERIF, superscript: true } }, rm(" Σ"), sb("i"), rm(" [ "), it("f"), rm("("), it("x"), sb("i"), rm("; "), it("D"), rm("=1) − "), it("f"), rm("("), it("x"), sb("i"), rm("; "), it("D"), rm("=0) ] } − 1")],
      { x: 0.8, y: 4.38, w: 5.6, h: 0.42, fontSize: 18, align: "center", valign: "middle", objectName: "ame equation" });
    paras(s, [
      [it("f"), " 为模型预测的对数单价；将二元特征 ", it("D"), " 分别设为 1 与 0，计算平均差异。"],
      ["对 OLS，AME 恰等于 ", it("e"), sp("β"), rm(" − 1"), "，三类模型因而同尺度可比。"],
      ["面积以增加 10% 计算弹性，房龄采用部分依赖曲线（PDP）。"]],
    { x: 0.8, y: 4.84, w: 5.62, h: 1.24, fontSize: 13.5, paraSpaceAfter: 3, objectName: "method 3 text" });
    // 4 时间维度
    numHead(s, 6.94, 3.94, 5.6, "4", "价格指数与事件研究", "Price Index and Event Study", "method 4 head");
    txt(s, [it("I"), sb("t"), rm(" = 100 · exp("), it("τ"), sb("t"), rm(")　（2012 年平均值 = 100）")],
      { x: 6.99, y: 4.38, w: 5.6, h: 0.42, fontSize: 18, align: "center", valign: "middle", objectName: "index equation" });
    paras(s, [
      [bd("价格指数"), "：由 M2 的年月固定效应 ", it("τ"), sb("t"), " 构造，剔除成交结构变化。"],
      [bd("事件研究"), "：以政策日为中心，取前 16 周至后 20 周样本，控制住房特征与区固定效应，估计相对政策前一周的周固定效应。"]],
    { x: 6.99, y: 4.84, w: 5.6, h: 1.24, fontSize: 13.5, paraSpaceAfter: 3, objectName: "method 4 text" });
    takeaway(s, [{ text: "识别思路：" }, red("比较 M2 与 M3，若系数明显变化，则提示区级估计混入了小区之间的区位差异")]);
    notes(s, "1:00", "研究方法包括四个部分。第一，特征价格回归，逐步加强控制：M1 控制区与年份固定效应，M2 改为年月固定效应，M3 以小区固定效应替代区固定效应，仅利用小区内部的差异识别 β。第二，LightGBM 与带嵌入层的 MLP，其中小区嵌入可视为非线性的小区固定效应。第三，以反事实平均边际效应统一度量：将二元特征分别设为 1 与 0，计算预测值的平均差异；对 OLS，它恰等于 e 的 β 次方减 1。第四，以年月固定效应构造价格指数，并对两次收紧政策进行周度事件研究。");
  }

  // ================= 3 实验过程 =================
  pres.addSection({ title: "03 实验过程" });
  {
    const s = content("3", "实验过程", "Experimental Procedure", "03 实验过程");
    head(s, 0.6, 1.4, 5.6, "实验步骤", "Procedure", "procedure head");
    const steps = [
      ["数据清洗", "原始记录 318,851 条；剔除建成年代缺失、价格与面积异常等记录后，保留 295,430 条（92.7%），覆盖 3,736 个小区。"],
      ["变量构造", "因变量为对数成交单价；自变量包括面积、户型、楼层、房龄、装修、建筑结构、电梯、近地铁与满五年等。"],
      ["样本划分", "按 80% / 20% 随机划分训练集与测试集，测试集 59,133 条，六个模型共用同一划分。"],
      ["模型估计", "三类模型分别在信息集 A 与 B 下估计，共六个模型，构成 3 × 2 对照设计。"],
      ["评估与解释", "以测试集 R² 与 MAPE 评价预测精度，以 AME 与 PDP 比较经济含义。"]];
    steps.forEach(([h, d], i) => {
      const y = 1.84 + i * 0.86;
      card(s, 0.6, y, 6.35, 0.79, `step card ${i + 1}`, i === 3 ? HEX.rtint : HEX.ntint);
      s.addShape(pres.shapes.OVAL, { x: 0.72, y: y + 0.2, w: 0.39, h: 0.39, fill: { color: i === 3 ? HEX.red : HEX.navy }, line: { color: i === 3 ? HEX.red : HEX.navy }, objectName: `step circle ${i + 1}` });
      txt(s, String(i + 1), { x: 0.72, y: y + 0.2, w: 0.39, h: 0.39, fontSize: 14, bold: true, color: "FFFFFF", align: "center", valign: "middle", objectName: `step number ${i + 1}` });
      txt(s, h, { x: 1.2, y, w: 1.2, h: 0.79, fontSize: 15, bold: true, color: C.accent1, valign: "middle", objectName: `step head ${i + 1}` });
      txt(s, d, { x: 2.42, y, w: 4.45, h: 0.79, fontSize: 13, valign: "middle", objectName: `step text ${i + 1}` });
    });
    head(s, 7.2, 1.4, 5.5, "按信息集对齐的模型设置", "Information Sets", "info head");
    const f1 = HEX.card, f2 = HEX.rtint, c = (t, f, o2) => td(t, f, Object.assign({ align: "center" }, o2 || {}));
    s.addTable([[th("信息集"), th("OLS"), th("LightGBM"), th("MLP")],
      [c("A：住房特征\n+ 区 + 月份", f1, { bold: true }), c("M2\n区固定效应", f1), c("LightGBM-A\n区类别变量", f1), c("MLP-A\n区嵌入", f1)],
      [c("B：再加入\n小区级位置", f2, { bold: true, color: HEX.red }), c("M3\n小区固定效应", f2), c("LightGBM-B\n+ 经纬度", f2), c("MLP-B\n+ 小区嵌入", f2)]],
    { x: 7.2, y: 1.84, w: 5.53, colW: [1.45, 1.34, 1.4, 1.34], rowH: [0.38, 0.62, 0.62], fontSize: 13, color: C.text1, valign: "middle", margin: [2, 3, 2, 3], border: { type: "solid", pt: 1, color: "FFFFFF" }, objectName: "information set table" });
    head(s, 7.2, 3.58, 5.5, "训练设置", "Hyperparameters", "setup head");
    paras(s, [[bd("LightGBM"), "：学习率 0.08，叶子数 127，训练集内留出 10% 早停。"],
      [bd("MLP"), "：隐藏层 512–256–64，Dropout 0.1，AdamW 训练 30 轮。"]],
    { x: 7.2, y: 3.99, w: 5.53, h: 0.68, fontSize: 13, paraSpaceAfter: 4, objectName: "setup text" });
    card(s, 7.2, 4.76, 5.53, 1.31, "label check card", HEX.ntint);
    paras(s, [[{ text: "识别有效性检查：“近地铁”标签", options: { bold: true, color: C.accent2, fontSize: 15 } }],
      "原始数据 4,035 个小区中，仅 570 个内部存在标签差异；其中同月成交两套以上时，约半数同时出现两种标签，表明小区内差异主要为记录噪声。"],
    { x: 7.36, y: 4.76, w: 5.22, h: 1.31, fontSize: 13, paraSpaceAfter: 3, valign: "middle", objectName: "label check text" });
    takeaway(s, [{ text: "设计要点：" }, red("固定模型、改变信息集，识别信息的作用；固定信息集、改变模型，识别模型形式的作用")]);
    notes(s, "0:45", "实验过程分为五步。第一，清洗后保留 29.5 万条成交记录，覆盖 3,736 个小区。第二，以对数成交单价为因变量构造特征。第三，按八比二随机划分训练集与测试集，六个模型共用同一划分。第四，三类模型分别在信息集 A 和 B 下训练，形成三乘二对照设计：A 仅含区级区位，B 加入小区级位置。第五，以 MAPE 评价预测精度，以 AME 比较经济含义。此外，本文检查了近地铁标签，发现小区内部的标签差异主要为记录噪声。");
  }

  // ================= 4.1 核心发现 =================
  pres.addSection({ title: "04 实证结果" });
  {
    const s = content("4.1", "核心发现：地铁溢价与房龄折旧对区位控制高度敏感", "Subway Premium and Depreciation under Alternative Location Controls", "04 实证结果");
    const models = ["OLS", "LightGBM", "MLP"];
    const subA = ["OLS-M2", "LightGBM-A", "MLP-A"].map((m) => meRow(m)["近地铁 %"]);
    const subB = ["OLS-M3", "LightGBM-B", "MLP-B"].map((m) => meRow(m)["近地铁 %"]);
    const opt = (x, title, min, max, unit, name) => Object.assign(AX(), { x, y: 1.38, w: 5.95, h: 2.65, barDir: "col", barGrouping: "clustered", barGapWidthPct: 60,
      chartColors: [HEX.slate, HEX.red], showValue: true, dataLabelPosition: "outEnd", dataLabelFormatCode: "0.0", showLegend: true, legendPos: "t",
      title, showTitle: true, valAxisMinVal: min, valAxisMaxVal: max, valAxisMajorUnit: unit, catAxisLabelPos: "low", objectName: name });
    const ser = (a, b) => [{ name: "信息集 A（区级）", labels: models, values: a }, { name: "信息集 B（小区级）", labels: models, values: b }];
    s.addChart(pres.charts.BAR, ser(subA, subB), opt(0.6, "近地铁的平均边际效应（%）", -4, 12, 4, "subway premium chart"));
    s.addChart(pres.charts.BAR, ser(oldAge("A"), oldAge("B")), opt(6.78, "房龄 40 年以上相对 0–5 年的价差（%）", -20, 10, 10, "old building chart"));
    txt(s, "注：OLS 为 40 年以上分段系数；LightGBM、MLP 为 42–50 年部分依赖曲线的均值。", { x: 6.78, y: 4.02, w: 5.95, h: 0.22, fontSize: 10, color: C.text2, align: "center", objectName: "old building chart note" });
    const why = [["地铁溢价：区级 9.9%，小区级 −0.6%", [
      "区级估计衡量沿线小区与同区非沿线小区的价差，混入了配套、开发时序等区位因素，应视为地铁溢价的上限。",
      "“近地铁”基本为小区层面的属性，被小区固定效应吸收；剩余差异以标签噪声为主，系数向零衰减。",
      "因此 −0.6% 不表示负溢价，而表明 M3 几乎无法识别该效应。"]],
      ["房龄折旧：区级 +5.0%，小区级 −8.1%", [
        "老房集中于二、三环内，区级估计中的区位优势掩盖了建筑折旧。",
        "控制至小区后，三类模型均得到随房龄递减的价格曲线，平均每 10 年折价约 2%。",
        "折旧速度远低于建筑物的物理折旧，表明住房价值主要由土地（区位）决定。"]]];
    why.forEach(([h, d], i) => {
      const x = 0.6 + i * 6.18;
      card(s, x, 4.28, 5.95, 1.86, `interpretation card ${i + 1}`, HEX.ntint);
      txt(s, h, { x: x + 0.18, y: 4.33, w: 5.6, h: 0.36, fontSize: 15, bold: true, color: C.accent2, valign: "middle", objectName: `interpretation head ${i + 1}` });
      txt(s, d.map((t, j) => ({ text: t, options: { bullet: { indent: 12 }, breakLine: j < d.length - 1 } })), { x: x + 0.18, y: 4.7, w: 5.65, h: 1.4, fontSize: 13, paraSpaceAfter: 2, objectName: `interpretation text ${i + 1}` });
    });
    takeaway(s, [{ text: "对问题一的回答：" }, red("隐含价格的估计取决于区位控制的精细程度，区级估计存在明显的区位混杂")]);
    notes(s, "0:50", "核心发现是，地铁溢价与房龄折旧对区位控制高度敏感。地铁方面，区级 OLS 估计为 9.9%，混入了沿线小区的区位因素，应视为溢价的上限；控制至小区后为负 0.6%，但小区内的剩余差异以标签噪声为主，因此这不表示负溢价，而表明 M3 几乎无法识别该效应。房龄方面，40 年以上住房的价差由区级的正 5% 转为小区级的负 8.1%，原因在于老房集中于二、三环内，区位优势掩盖了折旧。");
  }

  // ================= 4.2 城区溢价与政策 =================
  {
    const s = content("4.2", "城区溢价与政策前后的价格动态", "District Premium and Price Dynamics around Policy Changes", "04 实证结果");
    const pick = ["西城", "东城", "海淀", "通州", "房山"].map((n) => dist.find((r) => r._ === n));
    s.addChart(pres.charts.BAR, [{ name: "相对朝阳区的溢价（%）", labels: pick.map((r) => r._), values: pick.map((r) => r["OLS-M2"]) }],
      Object.assign(AX(), { x: 0.6, y: 1.38, w: 4.4, h: 2.85, barDir: "col", barGapWidthPct: 55, chartColors: [HEX.navy], showValue: true, dataLabelPosition: "outEnd", dataLabelFormatCode: "0.0",
        showLegend: false, catAxisLabelPos: "low", valAxisMinVal: -60, valAxisMaxVal: 80, valAxisMajorUnit: 20, valAxisHidden: true, valGridLine: { style: "none" }, title: "各区相对朝阳区的溢价（%，M2）", showTitle: true, objectName: "district premium chart" }));
    const labels = idx.map((r) => (r._.slice(5, 7) === "01" ? r._.slice(0, 4) : ""));
    s.addChart(pres.charts.LINE, [{ name: "质量调整后的价格指数（M2）", labels, values: idx.map((r) => r.hedonic_M2) }, { name: "原始单价中位数指数", labels, values: idx.map((r) => r.raw_median) }],
      Object.assign(AX(), { x: 5.3, y: 1.38, w: 7.43, h: 2.85, chartColors: [HEX.red, HEX.slate], lineSize: 2.5, lineDataSymbol: "none", showLegend: true, legendPos: "t", catAxisLabelFrequency: 1, catAxisLabelRotate: 0,
        valAxisMinVal: 50, valAxisMaxVal: 300, valAxisMajorUnit: 50, title: "月度价格指数（2012 年平均值 = 100）", showTitle: true, objectName: "price index chart" }));
    const cs = [[0.6, 4.4, "城区溢价", ["西城、东城、海淀相对朝阳分别溢价 54.7%、36.9% 与 30.4%，房山折价 46.1%。", "三区优质中小学集中，溢价部分反映学区价值的资本化；因缺少学校数据，无法与其他区位优势分离。"], HEX.ntint],
      [5.3, 3.63, "2016 年“930”新政", ["周均涨幅由 2.3% 降至 0.1%，周成交量下降 51%。", "约两个月后涨势恢复，第 12–20 周价格较政策前高约 10%。"], HEX.card],
      [9.1, 3.63, "2017 年“317”新政", ["周均涨幅由 1.5% 转为 −0.6%，周成交量下降 80%。", "第 12–20 周价格较政策前平均低 9.3%，价格由升转降。"], HEX.rtint]];
    cs.forEach(([x, w, h, d, f], i) => {
      card(s, x, 4.32, w, 1.8, `result card ${i + 1}`, f);
      txt(s, h, { x: x + 0.16, y: 4.37, w: w - 0.3, h: 0.36, fontSize: 15, bold: true, color: i === 2 ? C.accent2 : C.accent1, valign: "middle", objectName: `result head ${i + 1}` });
      txt(s, d.map((t, j) => ({ text: t, options: { bullet: { indent: 12 }, breakLine: j < d.length - 1 } })), { x: x + 0.16, y: 4.75, w: w - 0.28, h: 1.33, fontSize: 13, paraSpaceAfter: 3, objectName: `result text ${i + 1}` });
    });
    takeaway(s, [{ text: "对问题二的回答：" }, red("两次收紧均呈“量先于价”；“930”后涨势仅短暂停滞，“317”后价格转为下跌")]);
    txt(s, "注：周均涨幅为政策前后各 8 周；事件研究未设对照组，不能完全排除同期其他冲击的影响。", { x: 0.6, y: 6.83, w: 12.13, h: 0.2, fontSize: 10, color: C.text2, objectName: "event study note" });
    notes(s, "0:35", "城区溢价方面，西城、东城、海淀相对朝阳分别溢价约 55%、37% 与 30%，房山折价约 46%。政策方面，2016 年“930”后，周均涨幅由 2.3% 降至 0.1%，但约两个月后涨势恢复；2017 年“317”后，周均涨幅转为负 0.6%，周成交量下降 80%。需要说明的是，事件研究未设对照组，不能完全排除同期其他冲击。");
  }

  // ================= 4.3 模型比较 =================
  {
    const s = content("4.3", "模型比较：预测精度与边际效应", "Predictive Accuracy and Marginal Effects across Models", "04 实证结果");
    const models = ["OLS", "LightGBM", "MLP"];
    const A = ["OLS-M2", "LightGBM-A", "MLP-A"], B = ["OLS-M3", "LightGBM-B", "MLP-B"];
    s.addChart(pres.charts.BAR, [{ name: "信息集 A（区级）", labels: models, values: A.map((m) => perfRow(m).MAPE_pct) }, { name: "信息集 B（小区级）", labels: models, values: B.map((m) => perfRow(m).MAPE_pct) }],
      Object.assign(AX(), { x: 0.6, y: 1.4, w: 5.0, h: 4.68, barDir: "col", barGrouping: "clustered", barGapWidthPct: 60, chartColors: [HEX.slate, HEX.red],
        showValue: true, dataLabelPosition: "outEnd", dataLabelFormatCode: "0.0", showLegend: true, legendPos: "t", valAxisMinVal: 0, valAxisMaxVal: 20, valAxisMajorUnit: 5,
        title: "测试集平均绝对百分比误差 MAPE（%）", showTitle: true, catAxisLabelPos: "low", objectName: "mape chart" }));
    const cols = ["近地铁 %", "有电梯 %", "满五年 %"], fmt = (v, n) => v.toFixed(n).replace("-", "−");
    const mk = (m, f, g) => [td(m, f, { bold: true, color: g ? HEX.red : HEX.ink }), td(fmt(perfRow(m).R2, 3), f, { align: "center" })].concat(cols.map((k) => td(fmt(meRow(m)[k], 1), f, { align: "center" })), [td(fmt(meRow(m)["面积弹性"], 2), f, { align: "center" })]);
    s.addTable([[th("模型"), th("测试集 R²"), th("近地铁 %"), th("有电梯 %"), th("满五年 %"), th("面积弹性")]].concat(A.map((m) => mk(m, HEX.card)), B.map((m) => mk(m, HEX.rtint, 1))),
      { x: 5.85, y: 1.45, w: 6.88, colW: [1.58, 1.14, 1.04, 1.04, 1.04, 1.04], rowH: 0.35, fontSize: 13, color: C.text1, valign: "middle", margin: [2, 5, 2, 5], border: { type: "solid", pt: 1, color: "FFFFFF" }, objectName: "marginal effect table" });
    card(s, 5.85, 4.08, 6.88, 2.0, "model result card", HEX.ntint);
    paras(s, [
      [bd("预测精度"), "：LightGBM-B 最优（MAPE 6.4%，R² 0.955）；加入小区级位置后，OLS 的 MAPE 由 16.9% 降至 8.9%，低于仅含区级信息的 LightGBM（10.3%）。"],
      [bd("边际效应"), "：同一信息集内三类模型的估计接近；信息集由 A 变为 B，地铁溢价由 8%–10% 降至 −0.6%–3.2%，电梯溢价由 6%–7% 降至约 3%。"],
      [bd("组内差异"), "：经纬度与小区嵌入不能完全吸收小区均值，故 B 组机器学习模型的地铁效应略高于 M3。"]],
    { x: 6.03, y: 4.08, w: 6.55, h: 2.0, fontSize: 13, paraSpaceAfter: 4, valign: "middle", objectName: "model result text" });
    takeaway(s, [{ text: "对问题三的回答：" }, red("信息集相同时三类模型的边际效应基本一致，结论差异主要源于信息集而非模型形式")]);
    notes(s, "0:35", "模型比较方面，LightGBM-B 的预测精度最高，MAPE 为 6.4%。加入小区级位置后，OLS 的 MAPE 由 16.9% 降至 8.9%，低于仅含区级信息的 LightGBM。边际效应方面，同一信息集内三类模型的估计接近；而信息集由 A 变为 B 时，地铁与电梯溢价均明显下降。因此，结论差异主要源于信息集，而非模型形式。");
  }

  // ================= 5 结论 =================
  pres.addSection({ title: "05 结论" });
  {
    const s = content("5", "研究结论与贡献", "Conclusions and Contributions", "05 结论");
    const cols3 = [
      ["研究结论", "Conclusions", HEX.navy, [
        "区位是首要定价因素；老房平均每 10 年折价约 2%；区级地铁溢价约 10%，应视为上限。",
        "质量调整后房价五年上涨约 1.8 倍；“930”后涨势短暂停滞，“317”后价格转跌。",
        "机器学习预测精度更高，但信息集相同时，其边际效应与 OLS 基本一致。"]],
      ["研究贡献", "Contributions", HEX.red, [
        "在同一大样本上系统比较区级与小区级估计，揭示特征价格对区位控制的敏感性。",
        "提出按信息集对齐的比较框架，区分信息与模型形式的作用。",
        "核查“近地铁”标签的小区内变异，说明小区固定效应下地铁溢价难以识别的原因。"]],
      ["局限与展望", "Limitations", HEX.blue, [
        "估计结果为条件相关，不能解释为严格的因果效应。",
        "数据仅来自链家一家中介，且缺少学校信息，无法单独识别学区溢价。",
        "后续可利用地铁新线开通构造双重差分，识别地铁可达性的因果效应。"]]];
    cols3.forEach(([zh, en, col, items], i) => {
      const x = 0.6 + i * 4.125;
      card(s, x, 1.45, 3.88, 4.0, `conclusion column ${i + 1}`);
      s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y: 1.45, w: 3.88, h: 0.52, rectRadius: 0.08, fill: { color: col }, line: { color: col }, objectName: `conclusion head box ${i + 1}` });
      txt(s, [{ text: zh + "　" }, { text: en, options: { fontFace: SERIF, fontSize: 14 } }], { x, y: 1.45, w: 3.88, h: 0.52, fontSize: 17, bold: true, color: "FFFFFF", align: "center", valign: "middle", objectName: `conclusion head ${i + 1}` });
      txt(s, items.map((t, j) => ({ text: t, options: { bullet: { type: "number" }, breakLine: j < items.length - 1 } })), { x: x + 0.18, y: 2.12, w: 3.52, h: 3.25, fontSize: 16, paraSpaceAfter: 10, objectName: `conclusion items ${i + 1}` });
    });
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 0.6, y: 5.65, w: 12.13, h: 1.12, rectRadius: 0.08, fill: { color: HEX.navy }, line: { color: HEX.navy }, objectName: "closing banner" });
    txt(s, [{ text: "对特征价格的估计而言，区位信息的精细程度比模型形式更为重要", options: { fontSize: 21, breakLine: true } }, { text: "感谢聆听，敬请各位老师和同学批评指正", options: { fontSize: 15, bold: false } }],
      { x: 0.6, y: 5.65, w: 12.13, h: 1.12, bold: true, color: "FFFFFF", align: "center", valign: "middle", objectName: "closing text" });
    notes(s, "0:20", "综上，对特征价格的估计而言，区位信息的精细程度比模型形式更为重要。本文结果为条件相关，后续可利用地铁新线开通识别因果效应。感谢聆听，敬请批评指正。");
  }

  await pres.writeFile({ fileName: OUT });
  await applyTheme(OUT, THEME);
  console.log("wrote", OUT, "total", mmss(elapsed));
}

build().catch((e) => { console.error(e); process.exit(1); });
