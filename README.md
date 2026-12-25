# 地铁、城区与房龄如何被定价？——链家北京二手房特征价格研究（2011–2017）

用链家北京二手房成交数据（Kaggle `ruiqurm/lianjia`，318,851 条）研究北京二手房的特征价格：
地铁溢价、城区（学区集中区）溢价、房龄折旧、2011–2017 年房价走势与限购政策，
并比较 **对数房价 OLS（区/年份固定效应）→ LightGBM → MLP（区、小区嵌入层）** 三类模型的边际效应。

## 交付物

| 文件 | 内容 |
|---|---|
| `paper/paper.pdf` | 论文（中文经济学期刊投稿版式，13 页，含中英文摘要） |
| `paper/paper.docx` | 论文的 Word 可编辑版（与 PDF 同一来源；标题、表格、公式、脚注均为 Word 原生对象） |
| `analysis.ipynb` | 全部计算的 Notebook（已执行，含输出） |
| `slides/北京二手房特征价格研究_讲解.pptx` | 讲解论文的 PPT（8 页，约 5 分钟，按“问题 → 方法 → 实验过程 → 结果 → 结论”组织；每页备注含讲稿、建议时长与累计时间，图表为可编辑的原生图表） |

## 目录

```
analysis.ipynb          # 由 code/analysis.py 生成并执行
code/analysis.py        # Notebook 源码（# %% 分隔）
code/make_notebook.py   # analysis.py → analysis.ipynb
data/new.csv.gz         # 原始数据（GBK 编码，gzip 压缩）
figures/                # 论文图片
results/                # 全部结果表（csv/json）
paper/                  # 论文 Markdown 源文件、样式与 PDF 构建脚本
slides/                 # PPT 及其生成脚本
```

## 复现

```bash
gunzip -k data/new.csv.gz
```

```bash
pip install pandas numpy statsmodels lightgbm torch matplotlib jupyter nbconvert
```

```bash
jupyter nbconvert --to notebook --execute --inplace --ExecutePreprocessor.timeout=3000 analysis.ipynb
```

4 核 CPU 约 20 分钟，不需要 GPU。随机种子固定，重复运行结果一致。

重新生成论文 PDF（需要 pandoc、Node.js 与 Playwright Chromium；字体：Times New Roman 或 Liberation Serif，宋体/黑体/楷体或 Noto CJK、AR PL UKai）：

```bash
cd paper && ./build.sh
```

`build.sh` 同时生成 PDF 和 Word 版。PDF：先用 pandoc 把 `paper.md` 转为 HTML，再由 `build_pdf.js` 在本地 HTTP 服务下用 Paged.js（`paper/vendor/`，MIT 许可）分页，最后用 Chromium 导出 PDF。版式（`style.css`）按国内经济学期刊的常见要求设置：A4 单栏、正文宋体五号、标题黑体、摘要楷体，三线表表题在上、图题在下，注释含“资料来源”，公式编号右对齐，首页脚注（收稿日期、基金项目、作者简介），页眉为题目，页码居中，参考文献采用 GB/T 7714—2015 著者-出版年制，文末附英文题名、摘要与 JEL 分类号。Word 版由 `make_docx.py` 生成：pandoc 转出 docx 后再改写其中的 XML，设置宋体/黑体/楷体与 Times New Roman、三线表、右对齐公式编号、首页“*”脚注、页眉页码，所有格式都挂在命名样式上（如“摘要”“表注”“图注”“公式”），在 Word 里改样式即可全文统一调整。作者、单位、基金等信息以［ ］占位，投稿前替换即可。

## 数据说明

Kaggle 页面在本项目的运行环境中无法直接访问，`data/new.csv.gz` 取自 GitHub 上公开转存的同一份 `new.csv`
（318,851 行、26 列，字段与 Kaggle 原始文件一致）。原数据的"区"只有 1–13 的编号，本项目按各编号房源的经纬度中心与单价中位数识别出区名（见 Notebook 第 1 节）。

PPT 由 `slides/build_deck.js`（pptxgenjs）生成；脚本读取 `results/` 中的结果，图标用 react-icons 经 sharp 栅格化，主题配色通过环境变量 `PPTX_SKILL` 指向的 `apply_theme.js` 写入；封面插画由 `slides/make_cover_art.js` 绘制（`slides/assets/cover_art.png`）。结构为：封面 → 1 研究问题 → 2 研究方法 → 3 实验过程 → 4 实证结果（4.1 地铁溢价与房龄折旧、4.2 城区溢价与政策、4.3 模型比较）→ 5 研究结论与贡献。中间各页底部的 ★ 条给出该页要点，备注中含讲稿、建议时长与累计时间，合计约 5 分钟。
