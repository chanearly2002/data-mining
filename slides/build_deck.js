// 生成讲解论文的 PPT（8 页，约 5 分钟）：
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
  background: { color: THEME.colors.lt1 },
  objects: [
    { placeholder: { options: { name: "title", type: "title", x: 0.9, y: 0.95, w: 11.53, h: 0.95, margin: 0, fontSize: 44, bold: true, color: C.accent1, valign: "middle", align: "left" }, text: "" } },
    { placeholder: { options: { name: "body", type: "body", x: 0.9, y: 1.95, w: 11.53, h: 0.5, margin: 0, fontSize: 20, color: C.text2, valign: "top", align: "left" }, text: "" } },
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
  const list = { pin: Fa.FaMapMarkerAlt, subway: Fa.FaSubway, calendar: Fa.FaCalendarAlt,
    table: Fa.FaTable, tree: Fa.FaSitemap, brain: Fa.FaProjectDiagram, balance: Fa.FaBalanceScale };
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
// 从 (x1,y1) 指向 (x2,y2) 的箭头
function arrow(s, x1, y1, x2, y2, name, o) {
  s.addShape(pres.shapes.LINE, Object.assign({ x: Math.min(x1, x2), y: Math.min(y1, y2), w: Math.abs(x2 - x1), h: Math.abs(y2 - y1),
    flipH: x2 < x1, flipV: y2 < y1, line: Object.assign({ color: HEX.muted, width: 1.75, endArrowType: "triangle" }, o || {}), objectName: name }));
}

async function build() {
  await loadIcons();

  // ================= 封面：只交代研究问题 =================
  pres.addSection({ title: "封面" });
  {
    const s = pres.addSlide({ masterName: "COVER", sectionTitle: "封面" });
    s.addText("地铁、城区与房龄如何被定价？", { placeholder: "title" });
    s.addText("——基于链家北京二手房成交数据的特征价格模型与机器学习比较", { placeholder: "body" });
    head(s, 0.9, 3.0, 8, "研究问题", "Research Questions", "cover question head");
    const qs = [["pin", "特征定价", "地铁、城区、房龄，\n各自值多少钱？"], ["calendar", "政策影响", "限购的收紧与放松，\n如何改变房价走势？"], ["balance", "方法比较", "机器学习与传统回归，\n结论是否一致？"]];
    qs.forEach(([ic, h, q], i) => {
      const x = 0.9 + i * 3.945;
      card(s, x, 3.55, 3.64, 1.95, `cover question card ${i + 1}`, HEX.ntint);
      iconCircle(s, x + 0.25, 3.77, 0.56, ic, i === 0 ? HEX.red : HEX.navy, `cover question ${i + 1}`);
      txt(s, h, { x: x + 0.98, y: 3.77, w: 2.5, h: 0.56, fontSize: 20, bold: true, color: C.accent1, valign: "middle", objectName: `cover question title ${i + 1}` });
      txt(s, q, { x: x + 0.25, y: 4.5, w: 3.2, h: 0.8, fontSize: 17, objectName: `cover question text ${i + 1}` });
    });
    txt(s, [{ text: "汇报人：", options: { bold: true } }, { text: "［姓名］　　　" }, { text: "日期：", options: { bold: true } }, { text: "［日期］" }],
      { x: 0.9, y: 6.1, w: 8, h: 0.4, fontSize: 16, valign: "middle", objectName: "cover presenter" });
    notes(s, "0:25", "各位老师、同学好。我的题目是《地铁、城区与房龄如何被定价？》，研究三个问题：第一，地铁、城区、房龄各自值多少钱？第二，限购政策怎样改变房价走势？第三，机器学习和传统回归的结论是否一致？");
  }

  // ================= 1 研究难点 =================
  pres.addSection({ title: "01 研究问题" });
  {
    const s = content("1", "研究问题：难在哪里？", "Research Problem: Two Core Challenges", "01 研究问题");
    [0.6, 6.79].forEach((x0, i) => {
      card(s, x0, 1.55, 5.94, 4.4, `challenge card ${i + 1}`);
      s.addShape(pres.shapes.OVAL, { x: x0 + 0.25, y: 1.75, w: 0.5, h: 0.5, fill: { color: HEX.navy }, line: { color: HEX.navy }, objectName: `challenge number circle ${i + 1}` });
      txt(s, String(i + 1), { x: x0 + 0.25, y: 1.75, w: 0.5, h: 0.5, fontSize: 18, bold: true, color: "FFFFFF", align: "center", valign: "middle", objectName: `challenge number ${i + 1}` });
      const [zh, en] = [["区位混杂", "Location Confounding"], ["模型不可比", "Model Comparability"]][i];
      txt(s, [{ text: zh, options: { bold: true, color: C.accent1 } }, { text: "　" + en, options: { fontFace: SERIF, bold: true, color: C.text2, fontSize: 14 } }],
        { x: x0 + 0.9, y: 1.75, w: 4.9, h: 0.5, fontSize: 20, valign: "middle", objectName: `challenge head ${i + 1}` });
      txt(s, ["老房多在二、三环内，地铁沿线也多是成熟地段", "三类模型的输出和看到的位置信息都不相同"][i],
        { x: x0 + 0.25, y: 2.42, w: 5.45, h: 0.36, fontSize: 16, objectName: `challenge body ${i + 1}` });
      card(s, x0 + 0.25, 5.2, 5.44, 0.55, `challenge pointer ${i + 1}`, HEX.ntint);
      txt(s, ["解法：区位控制从“区”细化到“小区”", "解法：信息对齐，再用同一把尺子量"][i],
        { x: x0 + 0.42, y: 5.2, w: 5.1, h: 0.55, fontSize: 16, bold: true, color: C.accent1, valign: "middle", objectName: `challenge pointer text ${i + 1}` });
    });
    const node = (x, y, w, t, fill, name) => {
      s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y, w, h: 0.48, rectRadius: 0.08, fill: { color: fill }, line: { color: fill }, objectName: name + " box" });
      txt(s, t, { x, y, w, h: 0.48, fontSize: 15, bold: true, color: "FFFFFF", align: "center", valign: "middle", objectName: name + " label" });
    };
    node(2.77, 3.0, 1.6, "地段", HEX.navy, "dag location");
    node(1.0, 3.95, 1.85, "近地铁 · 房龄", HEX.blue, "dag treatment");
    node(4.3, 3.95, 1.85, "房价", HEX.red, "dag price");
    arrow(s, 3.15, 3.48, 2.2, 3.95, "dag arrow location to treatment");
    arrow(s, 4.0, 3.48, 4.95, 3.95, "dag arrow location to price");
    arrow(s, 2.85, 4.19, 4.3, 4.19, "dag arrow treatment to price", { dashType: "dash" });
    txt(s, "?", { x: 3.35, y: 3.82, w: 0.45, h: 0.32, fontSize: 16, bold: true, color: C.accent2, align: "center", objectName: "dag question mark" });
    txt(s, "直接比较，量到的可能是地段的价格", { x: 0.85, y: 4.64, w: 5.45, h: 0.36, fontSize: 15, color: C.text2, align: "center", objectName: "challenge 1 note" });
    [["table", "OLS", "直接给出系数"], ["tree", "LightGBM", "只给出预测值"], ["brain", "MLP", "只给出预测值"]].forEach(([ic, n, a], i) => {
      const x = 7.04 + i * 1.86;
      card(s, x, 3.0, 1.72, 1.43, `model chip ${i + 1}`, "FFFFFF");
      iconCircle(s, x + 0.61, 3.1, 0.5, ic, i === 0 ? HEX.navy : HEX.red, `model chip ${i + 1}`);
      txt(s, n, { x, y: 3.64, w: 1.72, h: 0.34, fontSize: 15, bold: true, align: "center", valign: "middle", objectName: `model chip name ${i + 1}` });
      txt(s, a, { x, y: 3.98, w: 1.72, h: 0.32, fontSize: 14, color: C.text2, align: "center", objectName: `model chip text ${i + 1}` });
    });
    txt(s, "结论不同时，分不清是模型还是信息造成的", { x: 7.04, y: 4.64, w: 5.45, h: 0.36, fontSize: 15, color: C.text2, align: "center", objectName: "challenge 2 note" });
    takeaway(s, [{ text: "核心问题：" }, red("区位控制得更细、或换一个模型，特征的“价格”会不会变？")]);
    notes(s, "0:40", "难点有两个。第一是区位混杂：老房多在二、三环内，地铁沿线也多是成熟地段。直接比较近地铁和不近地铁的房子，量到的可能是地段的价格。第二是模型不可比：OLS 有系数，机器学习只有预测值，看到的位置信息也不一样。所以核心问题是：区位控制得更细，或者换一个模型，特征的“价格”会不会变？");
  }

  // ================= 2 方法 =================
  pres.addSection({ title: "02 研究方法" });
  {
    const s = content("2", "研究方法：三类模型，两组信息，一把尺子", "Methods: Three Models, Two Information Sets, One Metric", "02 研究方法");
    const it = (t) => ({ text: t, options: { italic: true } });
    const sub = (t) => ({ text: t, options: { italic: true, subscript: true } });
    const ms = [
      ["table", "OLS 特征价格回归", HEX.navy, ["系数 β 就是特征的隐含价格", "固定效应吸收区位与时间"]],
      ["tree", "LightGBM", HEX.red, ["梯度提升树", "自动捕捉非线性与交互"]],
      ["brain", "MLP + 嵌入层", HEX.red, ["为每个区、每个小区", "学习一个“位置向量”"]]];
    ms.forEach(([ic, n, col, d], i) => {
      const x = 0.6 + i * 4.125;
      card(s, x, 1.5, 3.88, 1.62, `method card ${i + 1}`);
      iconCircle(s, x + 0.22, 1.66, 0.56, ic, col, `method ${i + 1}`);
      txt(s, n, { x: x + 0.93, y: 1.66, w: 2.85, h: 0.56, fontSize: 18, bold: true, color: C.accent1, valign: "middle", objectName: `method head ${i + 1}` });
      txt(s, d.map((t, j) => ({ text: t, options: { breakLine: j === 0 } })), { x: x + 0.22, y: 2.36, w: 3.5, h: 0.68, fontSize: 15, objectName: `method text ${i + 1}` });
    });
    txt(s, [{ text: "基准模型　", options: { fontFace: "+mn-lt", bold: true, fontSize: 16, color: C.accent1 } }, { text: "ln " }, it("P"), { text: " = " }, it("X"), { text: "′" }, it("β"), { text: "（住房特征）+ " }, it("μ"), sub("区位"),
      { text: " + " }, it("τ"), sub("时间"), { text: " + " }, it("ε")],
    { x: 0.6, y: 3.2, w: 12.13, h: 0.5, fontSize: 21, fontFace: SERIF, align: "center", valign: "middle", objectName: "hedonic equation" });
    head(s, 0.6, 3.8, 7.4, "两组信息集：逐级加细区位", "Information Sets", "info set head");
    const f1 = HEX.card, f2 = HEX.rtint;
    const c = (t, f, o) => td(t, f, Object.assign({ align: "center" }, o || {}));
    s.addTable([
      [th("模型看到的位置"), th("OLS"), th("LightGBM"), th("MLP")],
      [c("A：只到“区”", f1, { bold: true }), c("区固定效应", f1), c("区类别", f1), c("区嵌入", f1)],
      [c("B：细到“小区”", f2, { bold: true, color: HEX.red }), c("小区固定效应", f2), c("+ 经纬度", f2), c("+ 小区嵌入", f2)],
    ], { x: 0.6, y: 4.27, w: 7.6, colW: [2.2, 1.8, 1.8, 1.8], rowH: [0.45, 0.62, 0.62], fontSize: 15, color: C.text1, valign: "middle", margin: [2, 6, 2, 6],
      border: { type: "solid", pt: 1, color: "FFFFFF" }, objectName: "information set table" });
    card(s, 8.45, 3.85, 4.28, 2.12, "ame card", HEX.ntint);
    txt(s, "同一把尺子：平均边际效应（AME）", { x: 8.65, y: 3.95, w: 3.95, h: 0.42, fontSize: 16, bold: true, color: C.accent2, valign: "middle", objectName: "ame head" });
    txt(s, [{ text: "把每套房的“近地铁”从 0 切到 1", options: { bullet: true, breakLine: true } },
      { text: "看模型预测的价格平均变多少", options: { bullet: true, breakLine: true } },
      { text: "对 OLS，正好等于系数换算的溢价", options: { bullet: true } }],
    { x: 8.65, y: 4.48, w: 3.95, h: 1.35, fontSize: 15, paraSpaceAfter: 6, objectName: "ame body" });
    takeaway(s, [{ text: "设计亮点：" }, red("上下两行比“信息”，左右三列比“模型”"), { text: "，两种影响可以分开看" }]);
    notes(s, "0:50", "方法可以概括为三类模型、两组信息、一把尺子。基准是对数单价的 OLS 特征价格回归，系数就是隐含价格；再加上 LightGBM 和带嵌入层的神经网络。关键设计是下面这张表：A 组只知道房子在哪个区，B 组细到小区。上下两行比信息，左右三列比模型，两种影响就能分开。尺子是平均边际效应：把每套房的“近地铁”从 0 切到 1，看预测价格平均变多少，这样机器学习也有了可比的“系数”。");
  }

  // ================= 3 实验过程 =================
  pres.addSection({ title: "03 实验过程" });
  {
    const s = content("3", "实验过程：从 31.9 万条记录到六个模型", "Experimental Procedure", "03 实验过程");
    const steps = [["清洗数据", "31.9 → 29.5 万条", "剔除年代缺失、\n价格面积异常"], ["构造特征", "因变量：对数单价", "面积、楼层、房龄、\n电梯、近地铁等"], ["划分样本", "训练 : 测试 = 8 : 2", "测试集 5.9 万条，\n六个模型共用"],
      ["训练模型", "3 类模型 × 2 组", "A 组只到区，\nB 组细到小区"], ["评估解释", "精度 + 边际效应", "MAPE 比预测，\nAME 比结论"]];
    steps.forEach(([h, k, d], i) => {
      const x = 0.6 + i * 2.482, w = 2.2, hot = i === 3;
      card(s, x, 1.5, w, 2.25, `step card ${i + 1}`, hot ? HEX.rtint : HEX.ntint);
      s.addShape(pres.shapes.OVAL, { x: x + 0.15, y: 1.66, w: 0.44, h: 0.44, fill: { color: hot ? HEX.red : HEX.navy }, line: { color: hot ? HEX.red : HEX.navy }, objectName: `step number circle ${i + 1}` });
      txt(s, String(i + 1), { x: x + 0.15, y: 1.66, w: 0.44, h: 0.44, fontSize: 16, bold: true, color: "FFFFFF", align: "center", valign: "middle", objectName: `step number ${i + 1}` });
      txt(s, h, { x: x + 0.7, y: 1.66, w: 1.45, h: 0.44, fontSize: 18, bold: true, color: C.accent1, valign: "middle", objectName: `step head ${i + 1}` });
      txt(s, k, { x: x + 0.15, y: 2.28, w: w - 0.2, h: 0.38, fontSize: 14, bold: true, color: C.accent2, valign: "middle", objectName: `step key ${i + 1}` });
      txt(s, d, { x: x + 0.15, y: 2.76, w: w - 0.2, h: 0.8, fontSize: 14, color: C.text2, objectName: `step text ${i + 1}` });
      if (i < 4) txt(s, "→", { x: x + w, y: 1.5, w: 0.282, h: 2.25, fontSize: 18, bold: true, color: C.accent2, align: "center", valign: "middle", objectName: `step arrow ${i + 1}` });
    });
    head(s, 0.6, 3.92, 7, "训练设置", "Training Setup", "setup head");
    const setup = [["OLS", "固定效应回归，标准误按小区聚类"], ["LightGBM", "训练集内再留 10% 做早停"], ["MLP", "三层网络，小区嵌入 16 维，训练 30 轮"]];
    s.addTable(setup.map((r, i) => { const f = i % 2 ? HEX.ntint : HEX.card; return [td(r[0], f, { bold: true, color: HEX.navy }), td(r[1], f)]; }),
      { x: 0.6, y: 4.38, w: 6.3, colW: [1.4, 4.9], rowH: 0.53, fontSize: 15, color: C.text1, valign: "middle", margin: [2, 6, 2, 8], border: { type: "solid", pt: 1, color: "FFFFFF" }, objectName: "training setup table" });
    head(s, 7.15, 3.92, 5.58, "两项补充实验", "Additional Experiments", "extra head");
    const ex = [["calendar", "政策事件研究", "逐周跟踪两次收紧前后的价格与成交量"], ["subway", "地铁标签核查", "检查同一小区内“近地铁”标签是否可靠"]];
    ex.forEach(([ic, h, d], i) => {
      const y = 4.38 + i * 0.83;
      card(s, 7.15, y, 5.58, 0.76, `extra card ${i + 1}`);
      iconCircle(s, 7.3, y + 0.13, 0.5, ic, HEX.navy, `extra ${i + 1}`);
      txt(s, [{ text: h, options: { bold: true, color: C.accent1, breakLine: true } }, { text: d, options: { fontSize: 14 } }], { x: 7.98, y, w: 4.65, h: 0.76, fontSize: 15, valign: "middle", objectName: `extra text ${i + 1}` });
    });
    takeaway(s, [{ text: "公平比较：" }, red("同一份数据、同一个测试集、同一套评价指标")]);
    notes(s, "0:45", "实验分五步。第一步清洗，31.9 万条记录保留 29.5 万条；第二步构造特征，因变量是对数单价；第三步按八比二划分训练集和测试集，六个模型共用；第四步训练，三类模型乘两组信息，一共六个；第五步用 MAPE 比预测，用边际效应比结论。另外做了两项补充实验：一是逐周的政策事件研究，二是核查同一小区内的地铁标签是否可靠。后者对解释结果很重要。");
  }

  // ================= 4.1 核心结果 =================
  pres.addSection({ title: "04 实验结果" });
  {
    const s = content("4.1", "核心发现：控制到小区后，结论变了", "Key Finding: Location Controls Change the Answer", "04 实验结果");
    const models = ["OLS", "LightGBM", "MLP"];
    const subA = ["OLS-M2", "LightGBM-A", "MLP-A"].map((m) => meRow(m)["近地铁 %"]);
    const subB = ["OLS-M3", "LightGBM-B", "MLP-B"].map((m) => meRow(m)["近地铁 %"]);
    const opt = (x, title, min, max, unit, name) => Object.assign(AX(), { x, y: 1.45, w: 5.95, h: 3.2, barDir: "col", barGrouping: "clustered", barGapWidthPct: 60,
      chartColors: [HEX.slate, HEX.red], showValue: true, dataLabelPosition: "outEnd", dataLabelFormatCode: "0.0", showLegend: true, legendPos: "t",
      title, showTitle: true, valAxisMinVal: min, valAxisMaxVal: max, valAxisMajorUnit: unit, catAxisLabelPos: "low", objectName: name });
    const ser = (a, b) => [{ name: "A：只控制到区", labels: models, values: a }, { name: "B：控制到小区", labels: models, values: b }];
    s.addChart(pres.charts.BAR, ser(subA, subB), opt(0.6, "近地铁溢价（%）", -4, 12, 4, "subway premium chart"));
    s.addChart(pres.charts.BAR, ser(oldAge("A"), oldAge("B")), opt(6.78, "40 年以上老房相对新房（%）", -20, 10, 5, "old building chart"));
    txt(s, "OLS 为 40 年以上分段系数；LightGBM、MLP 为 42–50 年部分依赖曲线的均值", { x: 6.78, y: 4.63, w: 5.95, h: 0.25, fontSize: 10, color: C.text2, align: "center", objectName: "old building chart note" });
    const why = [["地铁：约 10% 是上限，不是净溢价", ["它量的是沿线小区与非沿线小区之差，混入了地段", "小区内标签多为记录噪声，−0.6% 不代表负溢价"]],
      ["房龄：老房从“更贵”变成“更便宜”", ["老房多在好地段，区级比较掩盖了折旧", "OLS 由 +5% 变为 −8%，约每 10 年折价 2%"]]];
    why.forEach(([h, d], i) => {
      const x = 0.6 + i * 6.18;
      card(s, x, 4.95, 5.95, 1.15, `interpretation card ${i + 1}`, HEX.ntint);
      txt(s, [{ text: h, options: { bold: true, color: C.accent2, fontSize: 16, breakLine: true } }, { text: d[0], options: { breakLine: true } }, { text: d[1] }],
        { x: x + 0.2, y: 4.95, w: 5.6, h: 1.15, fontSize: 14, valign: "middle", paraSpaceAfter: 1, objectName: `interpretation text ${i + 1}` });
    });
    takeaway(s, [{ text: "回答问题一：" }, red("地铁与房龄的“价格”，取决于区位控制得多细")]);
    notes(s, "0:55", "这是全文最关键的一页。灰色只控制到区，红色控制到小区。先看左图：只控制到区，三类模型都说近地铁贵 8% 到 10%；控制到小区，溢价降到接近零。这不是说地铁不值钱，而是同一小区内的标签多半是记录噪声，识别不出地铁的价值，所以约 10% 应当看作上限。再看右图：只控制到区，老房反而更贵；控制到小区，三类模型都显示更便宜，OLS 由贵 5% 变成便宜 8%。因为老房多在好地段，掩盖了折旧。");
  }

  // ================= 4.2 城区与政策 =================
  {
    const s = content("4.2", "城区与政策：区位最值钱，“317”才让房价转跌", "District Premium and Purchase Restrictions", "04 实验结果");
    head(s, 0.6, 1.45, 4.4, "城区溢价", "vs. Chaoyang", "district head");
    const pick = ["西城", "东城", "海淀", "通州", "房山"].map((n) => dist.find((r) => r._ === n));
    s.addChart(pres.charts.BAR, [{ name: "相对朝阳区的溢价（%）", labels: pick.map((r) => r._), values: pick.map((r) => r["OLS-M2"]) }],
      Object.assign(AX(), { x: 0.6, y: 1.85, w: 4.4, h: 3.1, barDir: "col", barGapWidthPct: 55, chartColors: [HEX.navy], showValue: true, dataLabelPosition: "outEnd", dataLabelFormatCode: "0",
        showLegend: false, catAxisLabelPos: "low", valAxisMinVal: -60, valAxisMaxVal: 80, valAxisMajorUnit: 20, valAxisHidden: true, title: "相对朝阳区的溢价（%，OLS）", showTitle: true, objectName: "district premium chart" }));
    head(s, 5.3, 1.45, 7.4, "质量调整后的价格指数", "Hedonic Price Index", "index head");
    const labels = idx.map((r) => (r._.slice(5, 7) === "01" ? r._.slice(0, 4) : ""));
    s.addChart(pres.charts.LINE, [{ name: "价格指数", labels, values: idx.map((r) => r.hedonic_M2) }],
      Object.assign(AX(), { x: 5.3, y: 1.85, w: 7.43, h: 3.1, chartColors: [HEX.red], lineSize: 2.75, lineDataSymbol: "none", showLegend: false, catAxisLabelFrequency: 1, catAxisLabelRotate: 0,
        valAxisMinVal: 50, valAxisMaxVal: 300, valAxisMajorUnit: 50, title: "2012 年平均 = 100", showTitle: true, objectName: "price index chart" }));
    card(s, 0.6, 5.05, 4.4, 1.03, "district note card");
    txt(s, [{ text: "同一套标准住房", options: { breakLine: true } }, { text: "西城单价约为房山的 2.9 倍", options: { bold: true, color: C.accent2, fontSize: 17 } }],
      { x: 0.8, y: 5.05, w: 4.1, h: 1.03, fontSize: 14, valign: "middle", objectName: "district note" });
    [["2016 年“930”：涨势暂停", "周成交量 −51%，约两个月后恢复上涨", HEX.card, C.accent1], ["2017 年“317”：由涨转跌", "周成交量 −80%，后续价格低 9.3%", HEX.rtint, C.accent2]].forEach(([h, d, f, col], i) => {
      const x = 5.3 + i * 3.8;
      card(s, x, 5.05, 3.63, 1.03, `policy card ${i + 1}`, f);
      txt(s, [{ text: h, options: { bold: true, color: col, fontSize: 16, breakLine: true } }, { text: d }], { x: x + 0.15, y: 5.05, w: 3.4, h: 1.03, fontSize: 14, valign: "middle", paraSpaceAfter: 3, objectName: `policy text ${i + 1}` });
    });
    takeaway(s, [{ text: "回答问题二：" }, red("“930”只让涨势暂停，“317”认房又认贷后价格才转跌"), { text: "；两次都是量先于价" }]);
    notes(s, "0:35", "再看城区和政策。同样一套房，西城比朝阳贵 55%，房山便宜 46%，西城约是房山的 2.9 倍。右图是质量调整后的价格指数。2016 年“930”后涨势只停了约两个月；2017 年“317”认房又认贷之后，价格才由涨转跌，周成交量下降 80%。两次都是成交量先变，价格后变。");
  }

  // ================= 4.3 模型比较 =================
  {
    const s = content("4.3", "模型比较：信息比模型更重要", "Information Matters More Than Model Choice", "04 实验结果");
    const models = ["OLS", "LightGBM", "MLP"];
    const mA = ["OLS-M2", "LightGBM-A", "MLP-A"].map((m) => perfRow(m).MAPE_pct);
    const mB = ["OLS-M3", "LightGBM-B", "MLP-B"].map((m) => perfRow(m).MAPE_pct);
    s.addChart(pres.charts.BAR, [{ name: "A：只控制到区", labels: models, values: mA }, { name: "B：控制到小区", labels: models, values: mB }],
      Object.assign(AX(), { x: 0.6, y: 1.5, w: 5.7, h: 4.55, barDir: "col", barGrouping: "clustered", barGapWidthPct: 60, chartColors: [HEX.slate, HEX.red],
        showValue: true, dataLabelPosition: "outEnd", dataLabelFormatCode: "0.0", showLegend: true, legendPos: "t", valAxisMinVal: 0, valAxisMaxVal: 20,
        title: "测试集预测误差 MAPE（%，越低越好）", showTitle: true, catAxisLabelPos: "low", objectName: "mape chart" }));
    head(s, 6.55, 1.5, 6.18, "边际效应：同组相近，跨组不同", "AME", "me table head");
    const cols = ["近地铁 %", "有电梯 %", "满五年 %"];
    const fmt = (v) => v.toFixed(1).replace("-", "−");
    const mk = (m, n, g, f) => [td(g, f, { align: "center", bold: true, color: g === "B" ? HEX.red : HEX.muted }), td(n, f, { bold: true })].concat(cols.map((k) => td(fmt(meRow(m)[k]), f, { align: "center" })));
    s.addTable([[th("组"), th("模型"), th("近地铁 %"), th("有电梯 %"), th("满五年 %")]]
      .concat(["OLS-M2", "LightGBM-A", "MLP-A"].map((m, i) => mk(m, models[i], "A", HEX.card)), ["OLS-M3", "LightGBM-B", "MLP-B"].map((m, i) => mk(m, models[i], "B", HEX.rtint))),
    { x: 6.55, y: 1.98, w: 6.18, colW: [0.6, 1.68, 1.3, 1.3, 1.3], rowH: 0.38, fontSize: 15, color: C.text1, valign: "middle", margin: [2, 6, 2, 6],
      border: { type: "solid", pt: 1, color: "FFFFFF" }, objectName: "marginal effect table" });
    card(s, 6.55, 4.85, 6.18, 1.2, "model takeaway card", HEX.ntint);
    txt(s, [{ text: "预测最准：LightGBM-B，误差 6.4%", options: { bullet: true, breakLine: true } },
      { text: "知道小区的 OLS（8.9%），胜过只知道区的 LightGBM（10.3%）", options: { bullet: true, bold: true, color: C.accent2 } }],
    { x: 6.72, y: 4.85, w: 5.9, h: 1.2, fontSize: 15, valign: "middle", paraSpaceAfter: 6, objectName: "model takeaway text" });
    takeaway(s, [{ text: "回答问题三：" }, red("信息相同，三类模型的结论基本一致；差异主要来自信息")]);
    notes(s, "0:30", "最后是模型比较。左图是预测误差，LightGBM 最准，只有 6.4%。但更值得注意的是：知道小区的 OLS，误差 8.9%，胜过只知道区的 LightGBM。右表也一样，同组模型的边际效应相近，换一组信息才明显改变。所以差异主要来自信息，而不是模型。");
  }

  // ================= 5 结论 =================
  pres.addSection({ title: "05 结论" });
  {
    const s = content("5", "结论与亮点", "Conclusions and Highlights", "05 结论");
    head(s, 0.6, 1.45, 7, "三个问题的答案", "Answers", "answers head");
    const ans = [["pin", "特征定价", "区位最重要；老房折价约每 10 年 2%；\n地铁溢价上限约 10%"], ["calendar", "政策影响", "“930”只是暂停涨势，\n“317”之后价格才转跌"], ["balance", "方法比较", "机器学习预测更准，\n信息相同时结论与 OLS 基本一致"]];
    ans.forEach(([ic, h, d], i) => {
      const y = 1.92 + i * 1.02;
      card(s, 0.6, y, 6.6, 0.92, `answer card ${i + 1}`);
      iconCircle(s, 0.8, y + 0.18, 0.56, ic, HEX.navy, `answer ${i + 1}`);
      txt(s, h, { x: 1.55, y, w: 1.25, h: 0.92, fontSize: 17, bold: true, color: C.accent1, valign: "middle", objectName: `answer head ${i + 1}` });
      txt(s, d, { x: 2.85, y, w: 4.25, h: 0.92, fontSize: 15, valign: "middle", objectName: `answer text ${i + 1}` });
    });
    card(s, 7.45, 1.5, 5.28, 3.38, "highlights card", HEX.rtint);
    txt(s, [{ text: "★ 本文亮点", options: { bold: true, color: C.accent2 } }, { text: "　Highlights", options: { fontFace: SERIF, bold: true, color: C.text2, fontSize: 14 } }],
      { x: 7.7, y: 1.62, w: 4.8, h: 0.42, fontSize: 18, valign: "middle", objectName: "highlights head" });
    [["问题", "追问“溢价”里有多少其实是地段"], ["方法", "按信息集对齐，分开信息与模型的影响"], ["实验", "核查地铁标签，说明系数接近零的原因"]].forEach(([h, d], i) => {
      const y = 2.2 + i * 0.86;
      s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 7.7, y: y + 0.12, w: 0.8, h: 0.46, rectRadius: 0.08, fill: { color: HEX.red }, line: { color: HEX.red }, objectName: `highlight label box ${i + 1}` });
      txt(s, h, { x: 7.7, y: y + 0.12, w: 0.8, h: 0.46, fontSize: 15, bold: true, color: "FFFFFF", align: "center", valign: "middle", objectName: `highlight label ${i + 1}` });
      txt(s, d, { x: 8.65, y, w: 4.0, h: 0.7, fontSize: 15, valign: "middle", objectName: `highlight text ${i + 1}` });
    });
    txt(s, [{ text: "局限与展望　", options: { bold: true, color: C.accent1 } }, { text: "结果是条件相关，不是因果；下一步用地铁新线开通做双重差分，识别地铁的净溢价" }],
      { x: 0.6, y: 5.1, w: 12.13, h: 0.45, fontSize: 15, valign: "middle", objectName: "limitations" });
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 0.6, y: 5.72, w: 12.13, h: 1.08, rectRadius: 0.08, fill: { color: HEX.navy }, line: { color: HEX.navy }, objectName: "closing banner" });
    txt(s, [{ text: "控制了什么，比用什么模型更重要", options: { fontSize: 24, breakLine: true } }, { text: "谢谢聆听，欢迎提问", options: { fontSize: 15, bold: false } }],
      { x: 0.6, y: 5.72, w: 12.13, h: 1.08, bold: true, color: "FFFFFF", align: "center", valign: "middle", objectName: "closing text" });
    notes(s, "0:20", "总结成一句话：控制了什么，比用什么模型更重要。本文的结果是条件相关，不是因果，下一步可以用地铁新线开通来识别地铁的净溢价。我的汇报到此结束，谢谢大家，欢迎提问。");
  }

  await pres.writeFile({ fileName: OUT });
  await applyTheme(OUT, THEME);
  console.log("wrote", OUT, "total", mmss(elapsed));
}

build().catch((e) => { console.error(e); process.exit(1); });
