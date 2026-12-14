// 生成讲解论文的 PPT：node build_deck.js（需要 pptxgenjs；数据来自 ../results）
const fs = require("fs");
const path = require("path");
const pptxgen = require("pptxgenjs");
const { applyTheme } = require(process.env.PPTX_SKILL + "/scripts/apply_theme.js");

const R = path.join(__dirname, "..", "results");
const OUT = path.join(__dirname, "北京二手房特征价格研究_讲解.pptx");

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
const prem = csv("table5_premia_by_year.csv");
const perf = csv("table6_performance.csv");
const me = csv("table7_marginal_effects.csv");
const dist = csv("table8_district_me.csv");
const subDist = csv("table9_subway_by_district.csv");
const ev = JSON.parse(fs.readFileSync(path.join(R, "event_study.json"), "utf8"));
const pdp = JSON.parse(fs.readFileSync(path.join(R, "age_pdp.json"), "utf8"));
const meRow = (m) => me.find((r) => r._ === m);
const perfRow = (m) => perf.find((r) => r._.startsWith(m));

// ---------- 主题 ----------
const THEME = {
  name: "Beijing Hedonic",
  headFontFace: "Microsoft YaHei",
  bodyFontFace: "Microsoft YaHei",
  colors: {
    dk1: "1B2333", lt1: "FFFFFF", dk2: "4A5568", lt2: "F2F3F5",
    accent1: "B8352B", accent2: "257DE0", accent3: "F47230", accent4: "00B894",
    accent5: "C8963E", accent6: "6A4CE2", hlink: "257DE0", folHlink: "6A4CE2",
  },
};
const HEX = { ink: "1B2333", muted: "666666", grid: "E6E6E6", s1: "257DE0", s2: "F47230", s3: "00B894", gray: "9C9C9C", red: "B8352B" };

const pres = new pptxgen();
pres.layout = "LAYOUT_WIDE"; // 13.33 x 7.5 in
pres.theme = { headFontFace: THEME.headFontFace, bodyFontFace: THEME.bodyFontFace };
pres.title = "地铁、城区与房龄如何被定价？";
pres.author = "Data Mining Project";
const C = pres.SchemeColor;

// ---------- 版式 ----------
pres.defineSlideMaster({
  title: "TITLE_DARK",
  background: { color: THEME.colors.dk1 },
  objects: [
    { placeholder: { options: { name: "title", type: "title", x: 0.8, y: 2.0, w: 11.7, h: 1.6, fontSize: 44, bold: true, color: C.background1, valign: "bottom", align: "left" }, text: "" } },
    { placeholder: { options: { name: "body", type: "body", x: 0.8, y: 3.75, w: 11.7, h: 1.0, fontSize: 20, color: C.background2, valign: "top", align: "left" }, text: "" } },
  ],
});
pres.defineSlideMaster({
  title: "CONTENT",
  background: { color: THEME.colors.lt1 },
  margin: [0.5, 0.6, 0.6, 0.6],
  objects: [
    { placeholder: { options: { name: "title", type: "title", x: 0.6, y: 0.3, w: 12.1, h: 0.9, fontSize: 28, bold: true, color: C.text1, valign: "middle", align: "left" }, text: "" } },
    { text: { text: "北京二手房特征价格研究 · 链家 2011–2017", options: { x: 0.6, y: 7.0, w: 8, h: 0.3, fontSize: 10, color: C.text2 } } },
  ],
  slideNumber: { x: 12.2, y: 7.0, w: 0.5, h: 0.3, fontSize: 10, color: THEME.colors.dk2, align: "right" },
});
pres.defineSlideMaster({
  title: "CLOSING_DARK",
  background: { color: THEME.colors.dk1 },
  objects: [
    { placeholder: { options: { name: "title", type: "title", x: 0.6, y: 0.3, w: 12.1, h: 0.9, fontSize: 28, bold: true, color: C.background1, valign: "middle", align: "left" }, text: "" } },
  ],
  slideNumber: { x: 12.2, y: 7.0, w: 0.5, h: 0.3, fontSize: 10, color: "BBBBBB", align: "right" },
});

// ---------- 通用部件 ----------
const AX = () => ({
  catAxisLabelColor: HEX.muted, valAxisLabelColor: HEX.muted, catAxisLabelFontSize: 11, valAxisLabelFontSize: 11,
  catAxisLabelFontFace: "+mn-lt", valAxisLabelFontFace: "+mn-lt", valGridLine: { color: HEX.grid, size: 0.75 },
  catGridLine: { style: "none" }, legendFontFace: "+mn-lt", legendFontSize: 11, legendColor: "444444",
  dataLabelFontFace: "+mn-lt", dataLabelFontSize: 10, dataLabelColor: "444444", titleFontFace: "+mn-lt",
  titleFontSize: 13, titleColor: HEX.ink, catAxisLineShow: true, valAxisLineShow: false,
});
let slideNo = 0;
function content(title, section) {
  const s = pres.addSlide({ masterName: "CONTENT", sectionTitle: section });
  s.addText(title, { placeholder: "title" });
  slideNo++;
  return s;
}
function card(s, x, y, w, h, name) {
  s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y, w, h, rectRadius: 0.08, fill: { color: C.background2 }, line: { color: C.background2 }, objectName: name });
}
function stat(s, x, y, w, big, label, color, name) {
  s.addText(big, { x, y, w, h: 0.75, fontSize: 36, bold: true, color: color || C.accent1, margin: 0, isTextBox: true, objectName: name + " value" });
  s.addText(label, { x, y: y + 0.78, w, h: 0.55, fontSize: 13, color: C.text2, margin: 0, valign: "top", isTextBox: true, objectName: name + " label" });
}
function bullets(s, items, opt) {
  s.addText(items.map((t, i) => ({ text: t, options: { bullet: true, breakLine: i < items.length - 1 } })),
    Object.assign({ fontSize: 15, color: C.text1, paraSpaceAfter: 8, valign: "top", isTextBox: true }, opt));
}

// =============== 1. 封面 ===============
pres.addSection({ title: "引言" });
{
  const s = pres.addSlide({ masterName: "TITLE_DARK", sectionTitle: "引言" });
  s.addText("地铁、城区与房龄如何被定价？", { placeholder: "title" });
  s.addText("基于链家北京二手房成交数据（2011–2017）的特征价格模型与机器学习比较", { placeholder: "body" });
  s.addText("数据：Kaggle ruiqurm/lianjia · 318,851 条成交记录　|　方法：对数房价 OLS → LightGBM → 嵌入层 MLP",
    { x: 0.8, y: 5.9, w: 11.7, h: 0.5, fontSize: 14, color: "BBBBBB", isTextBox: true, objectName: "cover meta" });
  s.addNotes("开场：本研究用链家北京二手房 31.9 万条成交记录，回答三个问题——什么特征决定房价、房价如何随政策变化、机器学习和 OLS 的边际效应是否一致。");
}

// =============== 2. 研究问题 ===============
{
  const s = content("三个研究问题", "引言");
  const qs = [
    ["01", "横截面定价", "控制住房特征后，城区、地铁、电梯、装修、满五年各有多大溢价？房龄是否折旧？"],
    ["02", "时间与政策", "2011–2017 年质量调整后的房价如何演变？“930”“317”等限购政策前后，价格与成交量如何反应？"],
    ["03", "方法比较", "OLS、LightGBM、嵌入层 MLP 的预测力差多少？三类模型给出的边际效应是否一致？"],
  ];
  qs.forEach((q, i) => {
    const x = 0.6 + i * 4.1;
    card(s, x, 1.6, 3.85, 4.6, `question card ${i + 1}`);
    s.addText(q[0], { x: x + 0.35, y: 1.9, w: 1.5, h: 0.8, fontSize: 40, bold: true, color: C.accent1, margin: 0, isTextBox: true, objectName: `question num ${i + 1}` });
    s.addText(q[1], { x: x + 0.35, y: 2.85, w: 3.2, h: 0.5, fontSize: 20, bold: true, color: C.text1, margin: 0, isTextBox: true, objectName: `question head ${i + 1}` });
    s.addText(q[2], { x: x + 0.35, y: 3.45, w: 3.2, h: 2.5, fontSize: 15, color: C.text2, margin: 0, valign: "top", isTextBox: true, objectName: `question body ${i + 1}` });
  });
  s.addNotes("理论框架是 Rosen（1974）的特征价格模型：房价是各特征隐含价格的加总。半对数形式下，系数近似于百分比溢价。三个问题分别对应横截面、时间维度和方法比较。");
}

// =============== 3. 数据 ===============
pres.addSection({ title: "数据与方法" });
{
  const s = content("数据：链家北京二手房成交记录", "数据与方法");
  const st = [["318,851", "原始成交记录"], ["295,430", "清洗后样本（92.7%）"], ["3,736", "小区"], ["13", "个区（含亦庄开发区）"]];
  st.forEach((v, i) => stat(s, 0.6 + i * 3.1, 1.45, 2.9, v[0], v[1], i === 1 ? C.accent1 : C.text1, `data stat ${i + 1}`));
  s.addImage({ path: path.join(__dirname, "..", "figures", "fig2_district_map.png"), x: 0.6, y: 3.15, w: 8.6, h: 3.42, objectName: "district boxplot and map" });
  bullets(s, [
    "因变量：ln(成交单价)",
    "特征：面积、户型、楼层、房龄、建筑类型与结构、装修、梯户比、电梯、近地铁、满五年",
    "区编号按经纬度识别区名",
    "不用小区均价、关注数等结果变量",
  ], { x: 9.45, y: 3.15, w: 3.3, h: 3.6, fontSize: 14, paraSpaceAfter: 6 });
  s.addNotes("清洗：限定 2011-06 到 2017-12（2011 年 1–5 月仅 60 条）；剔除列错位、单价低于 5000 或高于 15 万、面积异常、建成年代未知（约 1.9 万条）等。左图是各区单价分布，右图是成交房源的空间分布，可以看到强烈的中心—外围梯度。");
}

// =============== 4. 方法路线 ===============
{
  const s = content("方法：从 OLS 到机器学习", "数据与方法");
  s.addText([{ text: "ln P", options: { bold: true } }, { text: "ᵢⱼₜ = X′ᵢⱼₜβ + μ（区 / 小区） + τ（年 / 年月） + εᵢⱼₜ" }],
    { x: 0.6, y: 1.35, w: 12.1, h: 0.6, fontSize: 20, color: C.text1, align: "center", fill: { color: C.background2 }, isTextBox: true, objectName: "hedonic equation" });
  const steps = [
    ["对数房价 OLS", ["M1：区 + 年份固定效应", "M2：区 + 年月固定效应", "M3：小区 + 年月固定效应", "小区聚类标准误"]],
    ["LightGBM", ["梯度提升树，自动捕捉非线性与交互", "区等类别变量直接输入", "B 组再加入经纬度", "早停防止过拟合"]],
    ["MLP + 嵌入层", ["区 4 维、月份 8 维、小区 16 维嵌入", "512–256–64 全连接 + Dropout", "小区嵌入 ≈ 可共享信息的固定效应", "3% 随机遮蔽学习“未知小区”"]],
  ];
  steps.forEach((st, i) => {
    const x = 0.6 + i * 4.15;
    card(s, x, 2.3, 3.75, 3.9, `method card ${i + 1}`);
    s.addText(st[0], { x: x + 0.3, y: 2.5, w: 3.2, h: 0.55, fontSize: 20, bold: true, color: i === 0 ? C.accent1 : C.text1, margin: 0, isTextBox: true, objectName: `method head ${i + 1}` });
    bullets(s, st[1], { x: x + 0.3, y: 3.15, w: 3.25, h: 2.9, fontSize: 14 });
    if (i < 2) s.addText("→", { x: x + 3.75, y: 3.85, w: 0.4, h: 0.6, fontSize: 26, bold: true, color: C.accent1, align: "center", margin: 0, isTextBox: true, objectName: `method arrow ${i + 1}` });
  });
  s.addText("时间维度：用年月固定效应构造特征价格指数；按政策阶段算涨幅；“930”“317”做周度事件研究；溢价 × 年份交互。",
    { x: 0.6, y: 6.35, w: 12.1, h: 0.5, fontSize: 14, color: C.text2, isTextBox: true, objectName: "time methods" });
  s.addNotes("三步方法。OLS 是基准，三个设定逐步加强区位控制。LightGBM 擅长非线性；MLP 用嵌入层处理几千个小区这种高基数类别变量。时间维度分析都建立在 OLS 的月度固定效应之上。");
}

// =============== 5. 信息集 + AME ===============
{
  const s = content("可比的关键：先对齐信息集，再比较边际效应", "数据与方法");
  const hdr = (t) => ({ text: t, options: { bold: true, color: C.background1, fill: { color: C.text1 }, align: "center" } });
  const rows = [
    [hdr("信息集"), hdr("OLS"), hdr("LightGBM"), hdr("MLP")],
    ["A：住房特征 + 区 + 月份", "M2（区 + 年月 FE）", "LightGBM-A", "MLP-A（区、月份嵌入）"],
    ["B：+ 小区级精细位置", "M3（小区 + 年月 FE）", "LightGBM-B（+ 经纬度）", "MLP-B（+ 小区嵌入）"],
  ];
  s.addTable(rows, { x: 0.6, y: 1.5, w: 12.1, colW: [3.4, 2.9, 2.9, 2.9], fontSize: 15, color: C.text1, border: { type: "solid", pt: 0.75, color: "D0D0D0" }, rowH: 0.55, valign: "middle", objectName: "information set table" });
  card(s, 0.6, 3.55, 12.1, 2.9, "ame card");
  s.addText("统一的边际效应度量：反事实平均边际效应（AME）", { x: 0.9, y: 3.7, w: 11.5, h: 0.5, fontSize: 18, bold: true, color: C.text1, margin: 0, isTextBox: true, objectName: "ame head" });
  s.addText("AME = exp{ 平均[ f̂(x; D=1) − f̂(x; D=0) ] } − 1", { x: 0.9, y: 4.3, w: 11.5, h: 0.55, fontSize: 20, color: C.accent1, margin: 0, isTextBox: true, objectName: "ame formula" });
  bullets(s, [
    "把测试集中每套房的“近地铁”分别设为 1 和 0，比较预测对数单价；对 OLS 而言 AME 正好是 e^β − 1",
    "面积：面积增加 10% 的反事实弹性；房龄：部分依赖曲线（PDP）",
    "统一 80/20 随机划分，测试集 59,133 条；边际效应在 3 万条测试样本上计算",
  ], { x: 0.9, y: 4.95, w: 11.5, h: 1.45, fontSize: 14, paraSpaceAfter: 4 });
  s.addNotes("这是本文方法上的核心设计。只有当三类模型看到同样的位置信息时，比较它们的边际效应才有意义。AME 让树模型和神经网络的结果可以和 OLS 系数放在同一尺度上。");
}

// =============== 6. OLS 结果 ===============
pres.addSection({ title: "研究结果" });
{
  const s = content("结果①：结构特征的隐含价格（OLS）", "研究结果");
  const cats = ["近地铁", "有电梯", "精装 vs 简装", "满五年", "顶层", "塔楼 vs 板楼", "房龄 40 年+"];
  const m2 = [9.9, 7.19, 5.79, 2.67, -5.76, -6.69, 5.04];
  const m3 = [-0.56, 2.78, 2.65, 1.98, -5.03, -2.01, -8.07];
  s.addChart(pres.charts.BAR, [{ name: "区级控制（M2）", labels: cats, values: m2 }, { name: "小区固定效应（M3）", labels: cats, values: m3 }],
    Object.assign(AX(), { x: 0.6, y: 1.35, w: 7.6, h: 5.5, barDir: "bar", barGrouping: "clustered", barGapWidthPct: 60, chartColors: [HEX.s1, HEX.s2],
      showValue: true, dataLabelPosition: "outEnd", dataLabelFormatCode: "0.0", showLegend: true, legendPos: "b", catAxisOrientation: "maxMin", catAxisLabelPos: "low",
      valAxisTitle: "溢价（%）", showValAxisTitle: true, valAxisTitleFontSize: 11, valAxisTitleColor: HEX.muted, objectName: "ols premium chart" }));
  card(s, 8.55, 1.45, 4.15, 5.3, "ols takeaways card");
  s.addText("读图要点", { x: 8.85, y: 1.6, w: 3.6, h: 0.45, fontSize: 18, bold: true, color: C.text1, margin: 0, isTextBox: true, objectName: "ols takeaways head" });
  bullets(s, [
    "面积弹性约 −0.2：面积大 10%，单价低约 2%",
    "顶层 −5%～−6%，塔楼比板楼便宜 7%（M2）",
    "电梯、精装溢价在小区内部比较时减半",
    "近地铁、房龄的符号在加入小区 FE 后反转",
    "R²：M1 0.759 → M2 0.795 → M3 0.931",
  ], { x: 8.85, y: 2.15, w: 3.65, h: 4.5, fontSize: 14 });
  s.addNotes("蓝色是只控制到区的 M2，橙色是小区固定效应 M3。结构特征的估计比较稳定；但电梯、精装的溢价减半，近地铁和房龄甚至反号——这说明这些特征与区位高度相关，是后面两页的重点。");
}

// =============== 7. 城区溢价 ===============
{
  const s = content("结果②：区位是第一定价因素", "研究结果");
  const labels = dist.map((r) => r._);
  s.addChart(pres.charts.BAR, [
    { name: "OLS-M2", labels, values: dist.map((r) => r["OLS-M2"]) },
    { name: "LightGBM-A", labels, values: dist.map((r) => r["LightGBM-A"]) },
    { name: "MLP-A", labels, values: dist.map((r) => r["MLP-A"]) },
  ], Object.assign(AX(), { x: 0.6, y: 1.35, w: 8.9, h: 5.5, barDir: "col", barGrouping: "clustered", barGapWidthPct: 45, chartColors: [HEX.s1, HEX.s2, HEX.s3],
    showLegend: true, legendPos: "t", valAxisTitle: "相对朝阳区溢价（%）", showValAxisTitle: true, valAxisTitleFontSize: 11, valAxisTitleColor: HEX.muted, objectName: "district premium chart" }));
  stat(s, 9.9, 1.5, 2.8, "+55%", "西城相对朝阳（OLS-M2）", C.accent1, "xicheng stat");
  stat(s, 9.9, 3.0, 2.8, "−46%", "房山相对朝阳", C.text1, "fangshan stat");
  s.addText("西城、东城、海淀是优质中小学最集中的三个区——城区溢价中有相当部分可理解为学区价值；三类模型的区溢价几乎重合。",
    { x: 9.9, y: 4.5, w: 2.85, h: 2.3, fontSize: 14, color: C.text2, valign: "top", margin: 0, isTextBox: true, objectName: "district note" });
  s.addNotes("同一套标准住房放在西城，单价约是房山的 2.9 倍。三种模型的区溢价最大差异在东城（37% 对 41–42%），其余都在 4 个百分点内。需要注意：数据里没有学校信息，城区溢价不能完全等同于学区溢价。");
}

// =============== 8. 地铁溢价 ===============
{
  const s = content("结果③：地铁溢价主要来自小区之间的区位差异", "研究结果");
  const models = ["OLS", "LightGBM", "MLP"];
  const A = ["OLS-M2", "LightGBM-A", "MLP-A"].map((m) => meRow(m)["近地铁 %"]);
  const B = ["OLS-M3", "LightGBM-B", "MLP-B"].map((m) => meRow(m)["近地铁 %"]);
  s.addChart(pres.charts.BAR, [{ name: "信息集 A：区级位置", labels: models, values: A }, { name: "信息集 B：小区级位置", labels: models, values: B }],
    Object.assign(AX(), { x: 0.6, y: 1.35, w: 6.2, h: 5.5, barDir: "col", barGrouping: "clustered", barGapWidthPct: 70, chartColors: [HEX.s1, HEX.s2],
      showValue: true, dataLabelPosition: "outEnd", dataLabelFormatCode: "0.0", showLegend: true, legendPos: "t",
      valAxisTitle: "近地铁溢价 AME（%）", showValAxisTitle: true, valAxisTitleFontSize: 11, valAxisTitleColor: HEX.muted, title: "三类模型的近地铁溢价", showTitle: true, objectName: "subway premium chart" }));
  const sd = subDist.slice().sort((a, b) => a["LightGBM-A"] - b["LightGBM-A"]);
  s.addChart(pres.charts.BAR, [{ name: "LightGBM-A", labels: sd.map((r) => r._), values: sd.map((r) => r["LightGBM-A"]) }],
    Object.assign(AX(), { x: 7.1, y: 1.35, w: 5.6, h: 3.7, barDir: "bar", chartColors: [HEX.s1], showValue: true, dataLabelPosition: "outEnd", dataLabelFormatCode: "0.0",
      showLegend: false, title: "分区近地铁溢价（LightGBM-A，%）", showTitle: true, catAxisLabelFontSize: 10, objectName: "subway by district chart" }));
  card(s, 7.1, 5.25, 5.6, 1.6, "subway note card");
  s.addText([{ text: "9.9% → −0.6%", options: { bold: true, color: C.accent1 } }, { text: "：4,035 个小区中仅 570 个内部同时有“近/不近地铁”记录。区级溢价衡量的是地铁沿线小区 vs 非沿线小区，混入了其他区位因素。" }],
    { x: 7.35, y: 5.35, w: 5.15, h: 1.4, fontSize: 13, color: C.text1, valign: "middle", margin: 0, isTextBox: true, objectName: "subway note" });
  s.addNotes("在区级设定中近地铁溢价约 10%，三类模型一致；控制到小区后降到接近零。M3 接近零说明在同一小区内部新增“近地铁”标签并不带来额外溢价——地铁规划可能在开通前已经被资本化。右上图：地铁溢价在朝阳、海淀、昌平这些通勤需求大的区最高，在地铁网络已经很密的东城最低。");
}

// =============== 9. 房龄折旧 ===============
{
  const s = content("结果④：房龄折旧被区位混杂掩盖", "研究结果");
  const ages = pdp.age;
  const bins = [5, 10, 15, 20, 25, 30, 40, 999];
  const step = (ys) => ages.map((a) => ys[bins.findIndex((b) => a <= b)]);
  const mk = (grp) => [
    { name: "OLS（分段）", labels: ages.map(String), values: step(pdp["OLS-" + grp].y) },
    { name: "LightGBM", labels: ages.map(String), values: pdp["LightGBM-" + grp] },
    { name: "MLP", labels: ages.map(String), values: pdp["MLP-" + grp] },
  ];
  const opt = (x, title, name) => Object.assign(AX(), { x, y: 1.35, w: 6.0, h: 4.3, chartColors: [HEX.gray, HEX.s1, HEX.s2], lineSize: 2, lineDataSymbol: "none",
    showLegend: true, legendPos: "b", title, showTitle: true, catAxisLabelFrequency: 5, valAxisMinVal: -16, valAxisMaxVal: 12, valAxisMajorUnit: 4,
    catAxisTitle: "房龄（年）", showCatAxisTitle: true, catAxisTitleFontSize: 11, catAxisTitleColor: HEX.muted, objectName: name });
  s.addChart(pres.charts.LINE, mk("A"), opt(0.6, "信息集 A：只控制到区（相对 0–5 年，%）", "age curve A"));
  s.addChart(pres.charts.LINE, mk("B"), opt(6.75, "信息集 B：控制到小区（相对 0–5 年，%）", "age curve B"));
  card(s, 0.6, 5.85, 12.1, 1.0, "age note card");
  s.addText([{ text: "只控制到区：老房反而更贵（老公房集中在二、三环内）。控制到小区：40 年以上折价约 8%，", options: {} }, { text: "每 10 年约 −2%", options: { bold: true, color: C.accent1 } }, { text: "——北京房价主要是土地（区位）价值。" }],
    { x: 0.85, y: 5.9, w: 11.6, h: 0.9, fontSize: 15, color: C.text1, valign: "middle", margin: 0, isTextBox: true, objectName: "age note" });
  s.addNotes("左图只控制到区，三条曲线都不下降甚至上翘；右图控制到小区后三个模型都给出单调折旧。OLS 和 MLP-B 几乎重合（约 −8%），LightGBM-B 用经纬度近似区位，折旧更陡（约 −15%）。");
}

// =============== 10. 价格指数 ===============
{
  const s = content("结果⑤：质量调整后房价 2012–2017 上涨约 1.8 倍", "研究结果");
  const labels = idx.map((r) => r._.slice(0, 7));
  s.addChart(pres.charts.LINE, [
    { name: "原始中位数", labels, values: idx.map((r) => r.raw_median) },
    { name: "特征价格指数（M2）", labels, values: idx.map((r) => r.hedonic_M2) },
    { name: "小区 FE 指数（M3）", labels, values: idx.map((r) => r.hedonic_M3) },
  ], Object.assign(AX(), { x: 0.6, y: 1.35, w: 7.9, h: 5.5, chartColors: [HEX.gray, HEX.s1, HEX.s2], lineSize: 2, lineDataSymbol: "none",
    showLegend: true, legendPos: "t", catAxisLabelFrequency: 12, catAxisLabelRotate: 0, valAxisMinVal: 50, valAxisTitle: "2012 年平均 = 100", showValAxisTitle: true,
    valAxisTitleFontSize: 11, valAxisTitleColor: HEX.muted, objectName: "price index chart" }));
  s.addText("政策阶段（M2 指数）", { x: 8.85, y: 1.4, w: 3.9, h: 0.45, fontSize: 17, bold: true, color: C.text1, margin: 0, isTextBox: true, objectName: "regime head" });
  regimes.forEach((r, i) => {
    const y = 1.95 + i * 0.97;
    card(s, 8.85, y, 3.85, 0.85, `regime card ${i + 1}`);
    s.addText([{ text: r["阶段"], options: { bold: true, breakLine: true } }, { text: r["区间"].replace(/ → /, "–"), options: { fontSize: 11, color: C.text2 } }],
      { x: 9.05, y: y + 0.05, w: 2.35, h: 0.75, fontSize: 13, color: C.text1, margin: 0, valign: "middle", isTextBox: true, objectName: `regime label ${i + 1}` });
    const v = r["累计涨幅%"];
    s.addText((v > 0 ? "+" : "") + v.toFixed(1) + "%", { x: 11.35, y: y + 0.05, w: 1.25, h: 0.75, fontSize: 20, bold: true, color: v > 5 ? C.accent1 : C.text1, align: "right", margin: 0, valign: "middle", isTextBox: true, objectName: `regime value ${i + 1}` });
  });
  s.addNotes("月度固定效应构造的特征价格指数以 2012 年为 100，2017 年 4 月峰值 283。2014 年 930 和 2015 年 330 开启宽松周期，两年上涨 70%；2016 年 930 后又涨了 25.6%；直到 2017 年 317 才转为下跌。原始中位数在峰值附近低于特征价格指数，说明高峰期成交结构偏向郊区、低单价房源。");
}

// =============== 11. 事件研究 ===============
{
  const s = content("结果⑥：“930”放缓了涨势，“317”才扭转方向", "研究结果");
  const evs = Object.entries(ev);
  const big = [["2.3% → 0.1%", "政策前后 8 周的周均涨幅", "−51%", "周成交量"], ["1.5% → −0.6%", "政策前后 8 周的周均涨幅", "−80%", "周成交量"]];
  evs.forEach(([nm, v], i) => {
    const keep = v.n.map((n, j) => n >= 150);
    const w = v.weeks.filter((_, j) => keep[j]);
    const e = v.est.filter((_, j) => keep[j]).map((x) => +(x * 100).toFixed(2));
    const x = 0.6 + i * 6.15;
    s.addChart(pres.charts.LINE, [{ name: nm, labels: w.map(String), values: e }], Object.assign(AX(), { x, y: 1.35, w: 5.95, h: 3.8,
      chartColors: [i === 0 ? HEX.s1 : HEX.red], lineSize: 2, lineDataSymbol: "circle", lineDataSymbolSize: 4, showLegend: false, title: nm + "：相对政策前一周（%）", showTitle: true,
      catAxisLabelFrequency: 4, catAxisLabelRotate: 0, valAxisMinVal: -25, valAxisMaxVal: 15, valAxisMajorUnit: 5, catAxisTitle: "相对政策周", showCatAxisTitle: true, catAxisTitleFontSize: 11, catAxisTitleColor: HEX.muted, objectName: `event chart ${i + 1}` }));
    card(s, x, 5.3, 5.95, 1.55, `event stat card ${i + 1}`);
    s.addText(big[i][0], { x: x + 0.25, y: 5.4, w: 3.4, h: 0.7, fontSize: 26, bold: true, color: C.text1, margin: 0, isTextBox: true, objectName: `event stat a ${i + 1}` });
    s.addText(big[i][1], { x: x + 0.25, y: 6.12, w: 3.4, h: 0.5, fontSize: 13, color: C.text2, margin: 0, isTextBox: true, objectName: `event label a ${i + 1}` });
    s.addText(big[i][2], { x: x + 3.9, y: 5.4, w: 1.8, h: 0.7, fontSize: 26, bold: true, color: C.accent1, margin: 0, isTextBox: true, objectName: `event stat b ${i + 1}` });
    s.addText(big[i][3], { x: x + 3.9, y: 6.12, w: 1.8, h: 0.5, fontSize: 13, color: C.text2, margin: 0, isTextBox: true, objectName: `event label b ${i + 1}` });
  });
  s.addNotes("周度事件研究控制了住房特征和区固定效应。930 后价格涨势暂停两个月，之后恢复；317 实行认房又认贷，价格由涨转跌，政策后 12–20 周比政策前低约 9%。两次都是量先于价：成交量在政策当周就大幅萎缩。注意：没有对照组，估计的是前后路径变化。");
}

// =============== 12. 溢价随时间 ===============
{
  const s = content("结果⑦：核心城区溢价在上涨期扩大，满五年溢价随税收政策变化", "研究结果");
  const yrs = prem.map((r) => String(r["年份"]));
  s.addChart(pres.charts.LINE, [
    { name: "东城+西城", labels: yrs, values: prem.map((r) => r["东城西城%"]) },
    { name: "海淀", labels: yrs, values: prem.map((r) => r["海淀%"]) },
  ], Object.assign(AX(), { x: 0.6, y: 1.35, w: 6.0, h: 4.2, chartColors: [HEX.s1, HEX.s3], lineSize: 2, lineDataSymbol: "circle", lineDataSymbolSize: 7,
    showLegend: true, legendPos: "b", title: "相对朝阳区溢价（%）", showTitle: true, showValue: true, dataLabelPosition: "t", dataLabelFormatCode: "0", objectName: "core premium chart" }));
  s.addChart(pres.charts.LINE, [
    { name: "近地铁", labels: yrs, values: prem.map((r) => r["近地铁%"]) },
    { name: "满五年", labels: yrs, values: prem.map((r) => r["满五年%"]) },
  ], Object.assign(AX(), { x: 6.75, y: 1.35, w: 6.0, h: 4.2, chartColors: [HEX.s1, HEX.s2], lineSize: 2, lineDataSymbol: "circle", lineDataSymbolSize: 7,
    showLegend: true, legendPos: "b", title: "近地铁与满五年溢价（%）", showTitle: true, showValue: true, dataLabelPosition: "t", dataLabelFormatCode: "0.0", objectName: "subway five-year chart" }));
  card(s, 0.6, 5.75, 6.0, 1.1, "core note card");
  s.addText("东城+西城溢价 30.5%（2011）→ 56.1%（2016）：与“学区房热”一致，稀缺区位在上涨期涨得更多。",
    { x: 0.8, y: 5.8, w: 5.6, h: 1.0, fontSize: 13, color: C.text1, margin: 0, valign: "middle", isTextBox: true, objectName: "core note" });
  card(s, 6.75, 5.75, 6.0, 1.1, "tax note card");
  s.addText("满五年：2013“京二十条”严征 20% 个税 → 升至 6.3%；2015“330”营业税免征由 5 年缩为 2 年 → 降至 2.3%。税收资本化。",
    { x: 6.95, y: 5.8, w: 5.6, h: 1.0, fontSize: 13, color: C.text1, margin: 0, valign: "middle", isTextBox: true, objectName: "tax note" });
  s.addNotes("在 M2 中加入溢价与年份的交互。核心区溢价在 2015–2016 年宽松期扩张最快，2017 年回落。满五年溢价的变化和两次税收政策的时间点吻合：2013 年个税严征后上升，2015 年营业税优势消失后下降。地铁溢价相对稳定。");
}

// =============== 13. 预测表现 ===============
pres.addSection({ title: "模型比较" });
{
  const s = content("模型比较①：加入精细位置 > 更换模型", "模型比较");
  const models = ["OLS", "LightGBM", "MLP"];
  const mA = ["OLS-M2", "LightGBM-A", "MLP-A"].map((m) => perfRow(m).MAPE_pct);
  const mB = ["OLS-M3", "LightGBM-B", "MLP-B"].map((m) => perfRow(m).MAPE_pct);
  s.addChart(pres.charts.BAR, [{ name: "信息集 A：区级位置", labels: models, values: mA }, { name: "信息集 B：小区级位置", labels: models, values: mB }],
    Object.assign(AX(), { x: 0.6, y: 1.35, w: 6.6, h: 5.5, barDir: "col", barGrouping: "clustered", barGapWidthPct: 70, chartColors: [HEX.s1, HEX.s2],
      showValue: true, dataLabelPosition: "outEnd", dataLabelFormatCode: "0.0", showLegend: true, legendPos: "t", title: "测试集单价 MAPE（%，越低越好）", showTitle: true, objectName: "mape chart" }));
  const hdr = (t) => ({ text: t, options: { bold: true, color: C.background1, fill: { color: C.text1 }, align: "center" } });
  const rows = [[hdr("模型"), hdr("R²"), hdr("RMSE")]].concat(
    ["OLS-M2", "LightGBM-A", "MLP-A", "OLS-M3", "LightGBM-B", "MLP-B"].map((m) => {
      const r = perfRow(m);
      const best = m === "LightGBM-B";
      const o = best ? { bold: true, color: C.accent1 } : {};
      return [{ text: m, options: o }, { text: r.R2.toFixed(3), options: Object.assign({ align: "center" }, o) }, { text: r.RMSE_log.toFixed(3), options: Object.assign({ align: "center" }, o) }];
    }));
  s.addTable(rows, { x: 7.6, y: 1.45, w: 5.1, colW: [2.3, 1.4, 1.4], fontSize: 14, color: C.text1, border: { type: "solid", pt: 0.75, color: "D0D0D0" }, rowH: 0.45, objectName: "performance table" });
  s.addText("LightGBM 在两组中都最好；但从 A 到 B 的提升（MAPE 16.9% → 8.9%）远大于同组内换模型的提升。特征重要性：成交月份 40%、区 33%、经纬度 17%。",
    { x: 7.6, y: 4.85, w: 5.1, h: 1.95, fontSize: 14, color: C.text2, valign: "top", margin: 0, isTextBox: true, objectName: "performance note" });
  s.addNotes("预测上，LightGBM 最优，测试集 R² 0.955、MAPE 6.4%；MLP 的小区嵌入接近 LightGBM。但最大的提升来自加入小区级位置信息，而不是换模型。");
}

// =============== 14. 边际效应对比 ===============
{
  const s = content("模型比较②：边际效应的差异来自信息集，而非模型", "模型比较");
  const cols = ["近地铁 %", "有电梯 %", "满五年 %", "精装 vs 简装 %", "面积弹性"];
  const hdr = (t) => ({ text: t, options: { bold: true, color: C.background1, fill: { color: C.text1 }, align: "center" } });
  const rows = [[hdr("模型"), hdr("近地铁"), hdr("有电梯"), hdr("满五年"), hdr("精装 vs 简装"), hdr("面积弹性")]];
  ["OLS-M2", "LightGBM-A", "MLP-A", "OLS-M3", "LightGBM-B", "MLP-B"].forEach((m, i) => {
    const r = meRow(m);
    const fill = i < 3 ? { color: "EAF2FC" } : { color: "FDEEE6" };
    rows.push([{ text: m, options: { bold: true, fill } }].concat(cols.map((c) => ({
      text: c === "面积弹性" ? r[c].toFixed(2) : r[c].toFixed(1) + "%", options: { align: "center", fill, bold: c === "近地铁 %", color: c === "近地铁 %" ? C.accent1 : C.text1 } }))));
  });
  s.addTable(rows, { x: 0.6, y: 1.45, w: 8.2, colW: [1.9, 1.2, 1.2, 1.2, 1.5, 1.2], fontSize: 15, color: C.text1, border: { type: "solid", pt: 0.75, color: "FFFFFF" }, rowH: 0.55, valign: "middle", objectName: "marginal effects table" });
  s.addText([{ text: "蓝底", options: { bold: true, color: C.accent2 } }, { text: "＝信息集 A（区级位置）　" }, { text: "橙底", options: { bold: true, color: C.accent3 } }, { text: "＝信息集 B（小区级位置）" }],
    { x: 0.6, y: 5.45, w: 8.2, h: 0.4, fontSize: 12, color: C.text2, margin: 0, isTextBox: true, objectName: "table legend" });
  card(s, 9.15, 1.45, 3.55, 5.4, "me takeaways card");
  bullets(s, [
    "同一信息集内三类模型高度一致：A 组近地铁 8–10%，B 组 −1%～3%",
    "B 组机器学习的地铁溢价略高：经纬度/正则化嵌入不能完全吸收小区均值",
    "机器学习的附加价值：非线性（房龄曲线）、异质性（分区地铁溢价）",
  ], { x: 9.4, y: 1.65, w: 3.1, h: 5.0, fontSize: 14 });
  s.addNotes("这是本文最想传达的结论：控制了什么，比用什么模型更重要。在同一信息集内，OLS、LightGBM、MLP 的边际效应高度一致；真正改变结论的是区位控制的精细程度。");
}

// =============== 15. 结论 ===============
pres.addSection({ title: "结论" });
{
  const s = pres.addSlide({ masterName: "CLOSING_DARK", sectionTitle: "结论" });
  s.addText("结论", { placeholder: "title" });
  const pts = [
    ["区位决定房价", "西城、东城、海淀相对朝阳溢价 30–55%，远郊折价 27–46%；三类模型一致。"],
    ["地铁与房龄依赖区位控制", "近地铁溢价约 10% 几乎全部来自小区间差异；控制到小区才看到每 10 年约 2% 的折旧。"],
    ["政策与周期", "2012–2017 质量调整后上涨约 1.8 倍；“930”只放缓涨势，“317”使价格转跌、成交量降 80%。"],
    ["方法启示", "LightGBM 预测最准；但边际效应的差异来自信息集而非模型——“控制了什么”比“用什么模型”更重要。"],
  ];
  pts.forEach((p, i) => {
    const x = 0.6 + (i % 2) * 6.15, y = 1.5 + Math.floor(i / 2) * 2.7;
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y, w: 5.95, h: 2.45, rectRadius: 0.08, fill: { color: "2A3448" }, line: { color: "2A3448" }, objectName: `conclusion card ${i + 1}` });
    s.addText(String(i + 1).padStart(2, "0"), { x: x + 0.3, y: y + 0.25, w: 1.0, h: 0.7, fontSize: 30, bold: true, color: "E0675C", margin: 0, isTextBox: true, objectName: `conclusion num ${i + 1}` });
    s.addText(p[0], { x: x + 1.3, y: y + 0.3, w: 4.4, h: 0.6, fontSize: 20, bold: true, color: C.background1, margin: 0, isTextBox: true, objectName: `conclusion head ${i + 1}` });
    s.addText(p[1], { x: x + 0.3, y: y + 1.05, w: 5.4, h: 1.25, fontSize: 15, color: "D9DDE5", margin: 0, valign: "top", isTextBox: true, objectName: `conclusion body ${i + 1}` });
  });
  s.addNotes("总结四点。政策含义：评估地铁、学区等公共品的资本化效应时，必须控制到小区甚至更细的区位；限购的“认房又认贷”比单纯提高首付对价格的冲击更强。");
}

// =============== 16. 局限 ===============
{
  const s = content("局限与后续方向", "结论");
  const items = [
    ["识别", "系数是条件相关而非严格因果；地铁、学区的因果效应需借助新线开通、学区划片调整等准自然实验。"],
    ["数据", "单一中介数据，2011–2012 年覆盖较少，偏向城区；没有学校、朝向等信息。"],
    ["学区", "用核心城区溢价近似学区价值；若匹配小区对口学校，可直接估计学区溢价。"],
    ["预测", "采用随机划分；树模型无法外推时间，真实预测需做按时间切分的验证。"],
  ];
  items.forEach((it, i) => {
    const y = 1.45 + i * 1.33;
    card(s, 0.6, y, 12.1, 1.15, `limit card ${i + 1}`);
    s.addText(it[0], { x: 0.9, y, w: 1.8, h: 1.15, fontSize: 20, bold: true, color: C.accent1, margin: 0, valign: "middle", isTextBox: true, objectName: `limit head ${i + 1}` });
    s.addText(it[1], { x: 2.8, y, w: 9.7, h: 1.15, fontSize: 16, color: C.text1, margin: 0, valign: "middle", isTextBox: true, objectName: `limit body ${i + 1}` });
  });
  s.addNotes("局限主要在识别和数据两方面。后续可以结合北京地铁开通时间做双重差分，或匹配学区划片信息直接估计学区溢价。代码和全部结果在 analysis.ipynb 中可复现。");
}

(async () => {
  await pres.writeFile({ fileName: OUT });
  await applyTheme(OUT, THEME);
  console.log("wrote", OUT, "slides:", slideNo + 2);
})();
