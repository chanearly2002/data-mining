# 地铁、城区与房龄如何被定价？——链家北京二手房特征价格研究（2011–2017）

用链家北京二手房成交数据（Kaggle `ruiqurm/lianjia`，318,851 条）研究北京二手房的特征价格：
地铁溢价、城区（学区集中区）溢价、房龄折旧、2011–2017 年房价走势与限购政策，
并比较 **对数房价 OLS（区/年份固定效应）→ LightGBM → MLP（区、小区嵌入层）** 三类模型的边际效应。

## 交付物

| 文件 | 内容 |
|---|---|
| `paper/paper.pdf` | 论文（约 6,300 汉字，12 页） |
| `analysis.ipynb` | 全部计算的 Notebook（已执行，含输出） |
| `slides/北京二手房特征价格研究_讲解.pptx` | 讲解论文的 PPT（16 页，含演讲者备注，图表为可编辑的原生图表） |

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

重新生成论文 PDF（需要 pandoc 和 Playwright）：

```bash
cd paper && pandoc paper.md -s --mathml --css style.css -o paper.html && node build_pdf.js paper.html paper.pdf
```

## 数据说明

Kaggle 页面在本项目的运行环境中无法直接访问，`data/new.csv.gz` 取自 GitHub 上公开转存的同一份 `new.csv`
（318,851 行、26 列，字段与 Kaggle 原始文件一致）。原数据的"区"只有 1–13 的编号，本项目按各编号房源的经纬度中心与单价中位数识别出区名（见 Notebook 第 1 节）。

PPT 由 `slides/build_deck.js`（pptxgenjs）生成；脚本读取 `results/` 中的结果，主题配色通过环境变量 `PPTX_SKILL` 指向的 `apply_theme.js` 写入。
