# %% [markdown]
# # 北京二手房特征价格研究：OLS → LightGBM → MLP（嵌入层）
#
# 数据：链家网北京二手房成交记录（Kaggle `ruiqurm/lianjia`，原文件 `new.csv`，318,851 条）。
#
# 本 Notebook 完成论文中的全部计算：
# 1. 数据清洗与变量构造
# 2. 描述统计与房价走势（含限购政策时间线）
# 3. 对数单价特征价格 OLS（区 + 年份固定效应 → 区 + 年月固定效应 → 小区 + 年月固定效应）
# 4. 时间维度：特征价格指数、政策阶段增长率、溢价随年份的变化、"317 新政"周度事件研究
# 5. LightGBM 与 MLP（区、小区、月份嵌入层）
# 6. 三类模型的预测表现与边际效应（平均边际效应 AME、部分依赖曲线）对比
#
# 运行前把 `new.csv` 放到 `data/` 目录（GBK 编码）。全部运行约 20 分钟（4 核 CPU、无需 GPU）。

# %%
import os, json, time, warnings
import numpy as np
import pandas as pd
import matplotlib
import matplotlib.pyplot as plt
import statsmodels.api as sm
import lightgbm as lgb
import torch
import torch.nn as nn

warnings.filterwarnings("ignore")
import logging
logging.getLogger("matplotlib.font_manager").setLevel(logging.ERROR)
SEED = 2024
np.random.seed(SEED)
torch.manual_seed(SEED)
torch.set_num_threads(os.cpu_count())

ROOT = os.path.abspath(os.path.join(os.getcwd(), "..")) if os.path.basename(os.getcwd()) == "code" else os.getcwd()
DATA = os.path.join(ROOT, "data", "new.csv")
FIG = os.path.join(ROOT, "figures")
OUT = os.path.join(ROOT, "results")
os.makedirs(FIG, exist_ok=True)
os.makedirs(OUT, exist_ok=True)

# 图表风格：中文字体、细线、弱化网格；分类色按固定顺序取用
matplotlib.rcParams.update({
    # 期刊风格：数字与英文用 Times（Liberation Serif 与 Times New Roman 等宽），中文用宋体（思源宋体）
    "font.family": ["Times New Roman", "Liberation Serif", "SimSun", "Noto Serif CJK SC", "DejaVu Serif"],
    "mathtext.fontset": "stix",
    "axes.unicode_minus": False, "figure.dpi": 110, "savefig.dpi": 200,
    "axes.spines.top": False, "axes.spines.right": False,
    "axes.grid": True, "grid.color": "#e6e6e6", "grid.linewidth": 0.6,
    "axes.edgecolor": "#9c9c9c", "axes.labelcolor": "#191919",
    "xtick.color": "#666666", "ytick.color": "#666666", "font.size": 10,
})
C1, C2, C3 = "#257de0", "#f47230", "#00b894"   # 分类色 1–3（蓝、橙、青）
GRAY = "#9c9c9c"

def savefig(name):
    plt.tight_layout()
    plt.savefig(os.path.join(FIG, name), bbox_inches="tight")
    plt.show()

# %% [markdown]
# ## 1. 数据清洗与变量构造

# %%
raw = pd.read_csv(DATA, encoding="gbk", low_memory=False)
print("原始样本：", raw.shape)

df = raw.copy()
df["tradeTime"] = pd.to_datetime(df["tradeTime"], errors="coerce")
df["year"] = df["tradeTime"].dt.year

# (1) 少量记录存在列错位（如 livingRoom="#NAME?"、drawingRoom 中出现楼层字符串），转数值失败即剔除
for c in ["livingRoom", "drawingRoom", "bathRoom", "kitchen"]:
    df[c] = pd.to_numeric(df[c], errors="coerce")
df["constructionTime"] = pd.to_numeric(df["constructionTime"], errors="coerce")  # "未知" -> NaN

# (2) 楼层："高 26" -> 楼层位置 = 高，总层数 = 26
fl = df["floor"].astype(str).str.extract(r"^\s*(\S+)\s+(\d+)")
df["floor_pos"] = fl[0]
df["total_floors"] = pd.to_numeric(fl[1], errors="coerce")

# (3) 区编号 → 区名（原数据只给编号；按各区小区经纬度中心与单价中位数识别，见论文附录）
DISTRICT = {1: "东城", 2: "丰台", 3: "亦庄", 4: "大兴", 5: "房山", 6: "昌平", 7: "朝阳",
            8: "海淀", 9: "石景山", 10: "西城", 11: "通州", 12: "门头沟", 13: "顺义"}
print(df.groupby("district")[["Lng", "Lat", "price"]].median().round(3).assign(name=lambda x: x.index.map(DISTRICT)))
df["district_name"] = df["district"].map(DISTRICT)

n0 = len(df)
steps = []
def keep(mask, why):
    global df
    before = len(df)
    df = df[mask].copy()
    steps.append((why, before - len(df), len(df)))

keep(df["year"].between(2011, 2017), "成交年份限定 2011–2017")
# 2011 年 1–5 月链家仅有约 60 条成交记录，月度固定效应无法可靠估计，从 2011 年 6 月起算
keep(df["tradeTime"] >= "2011-06-01", "2011 年 1–5 月样本过少")
keep(df[["livingRoom", "drawingRoom", "bathRoom", "kitchen", "elevator", "subway", "fiveYearsProperty"]].notna().all(axis=1)
     & df["bathRoom"].le(6) & df["livingRoom"].le(9), "列错位/户型缺失")
keep(df["price"].between(5000, 150000), "单价异常（<5000 或 >150000 元/㎡）")
keep(df["square"].between(15, 400), "面积异常（<15 或 >400 ㎡）")
keep(df["constructionTime"].between(1950, 2017), "建成年代未知或异常")
keep(df["floor_pos"].isin(["底", "低", "中", "高", "顶"]) & df["total_floors"].between(1, 60), "楼层信息缺失")
keep(df["buildingType"].isin([1, 2, 3, 4]), "建筑类型缺失/异常")
df["age"] = df["year"] - df["constructionTime"]
keep(df["age"].between(0, 67), "房龄为负（期房/数据错误）")
print(pd.DataFrame(steps, columns=["清洗步骤", "剔除", "剩余"]))
print(f"最终样本 {len(df):,} 条，占原始 {len(df)/n0:.1%}；小区 {df['Cid'].nunique():,} 个")

# %%
# 变量构造
df["lnp"] = np.log(df["price"])                       # 因变量：对数成交单价（元/㎡）
df["ln_area"] = np.log(df["square"])
df["ym"] = df["tradeTime"].dt.to_period("M")
df["t"] = (df["year"] - 2011) * 12 + df["tradeTime"].dt.month - 6   # 月份序号（2011-06 = 0）
df["ladder"] = df["ladderRatio"].clip(upper=df["ladderRatio"].quantile(0.99))  # 梯户比（截尾）
df["age_bin"] = pd.cut(df["age"], [-1, 5, 10, 15, 20, 25, 30, 40, 70],
                       labels=["0-5", "6-10", "11-15", "16-20", "21-25", "26-30", "31-40", "40+"])

BT = {1: "塔楼", 2: "平房", 3: "板塔结合", 4: "板楼"}
RC = {1: "其他", 2: "毛坯", 3: "简装", 4: "精装"}
BS = {0: "未知", 1: "未知", 2: "混合", 3: "砖木", 4: "砖混", 5: "钢结构", 6: "钢混"}
df["btype"] = df["buildingType"].map(BT)
df["renov"] = df["renovationCondition"].map(RC)
df["struct"] = df["buildingStructure"].map(BS)
for c in ["elevator", "subway", "fiveYearsProperty"]:
    df[c] = df[c].astype(int)
df = df.reset_index(drop=True)

desc_vars = {"price": "成交单价（元/㎡）", "totalPrice": "成交总价（万元）", "square": "建筑面积（㎡）",
             "livingRoom": "卧室数", "drawingRoom": "客厅数", "bathRoom": "卫生间数", "age": "房龄（年）",
             "total_floors": "总楼层", "ladder": "梯户比", "elevator": "有电梯", "subway": "近地铁",
             "fiveYearsProperty": "满五年"}
desc = df[list(desc_vars)].describe().T[["mean", "std", "min", "50%", "max"]]
desc.index = [desc_vars[i] for i in desc.index]
desc.round(2).to_csv(os.path.join(OUT, "table1_desc.csv"))
desc.round(2)

# %% [markdown]
# ## 2. 描述性分析：价格走势与空间分布

# %%
POLICY = [("2011-02-16", "京十五条\n(限购)"), ("2013-03-30", "京二十条\n(20%个税)"),
          ("2014-09-30", "930\n(认贷不认房)"), ("2015-03-30", "330\n(降首付)"),
          ("2016-09-30", "930\n(收紧)"), ("2017-03-17", "317\n(认房又认贷)")]

monthly = df.groupby("ym").agg(median_price=("price", "median"), n=("price", "size"))
monthly.index = monthly.index.to_timestamp()

fig, axes = plt.subplots(2, 1, figsize=(9, 5.6), sharex=True, gridspec_kw={"height_ratios": [3, 1.2]})
ax = axes[0]
ax.plot(monthly.index, monthly["median_price"] / 1e4, color=C1, lw=2)
for d, lab in POLICY[1:]:
    ax.axvline(pd.Timestamp(d), color=GRAY, lw=0.8, ls="--")
    ax.text(pd.Timestamp(d), 7.55, lab, fontsize=7.5, color="#666666", ha="center", va="top")
ax.set_ylabel("成交单价中位数（万元/㎡）")
ax.set_ylim(1.5, 7.6)
axes[1].bar(monthly.index, monthly["n"] / 1000, width=25, color=C1, alpha=0.55)
axes[1].set_ylabel("成交量（千套）")
savefig("fig1_trend.png")

# %%
order = df.groupby("district_name")["price"].median().sort_values(ascending=False).index
fig, ax = plt.subplots(1, 2, figsize=(11, 4.4), gridspec_kw={"width_ratios": [1.15, 1]})
data = [df.loc[df.district_name == d, "price"] / 1e4 for d in order]
bp = ax[0].boxplot(data, tick_labels=order, showfliers=False, patch_artist=True, widths=0.6,
                   medianprops=dict(color="#191919", lw=1.2))
for b in bp["boxes"]:
    b.set(facecolor="#b6d5f8", edgecolor=C1, lw=0.8)
ax[0].set_ylabel("成交单价（万元/㎡）")
ax[0].tick_params(axis="x", rotation=45)
s = df.sample(60000, random_state=SEED)
sc = ax[1].scatter(s["Lng"], s["Lat"], c=np.log(s["price"]), s=0.6, cmap="Blues", vmin=9.6, vmax=11.6)
cb = plt.colorbar(sc, ax=ax[1], shrink=0.85)
cb.set_label("对数单价")
ax[1].set_xlabel("经度\n（b）成交房源的空间分布"); ax[1].set_ylabel("纬度")
ax[0].set_xlabel("（a）各区成交单价分布")
ax[1].set_xlim(115.95, 116.85); ax[1].set_ylim(39.6, 40.3)
ax[1].grid(False)
savefig("fig2_district_map.png")

# %% [markdown]
# ## 3. 特征价格 OLS
#
# $$\ln P_{ijt} = X_{ijt}'\beta + \mu_{d(j)} + \tau_t + \varepsilon_{ijt}$$
#
# - M1：区固定效应 + 年份固定效应（基准设定）
# - M2：区固定效应 + 年月固定效应（控制月度市场波动）
# - M3：小区固定效应 + 年月固定效应（只利用同一小区内部的差异）
#
# 标准误在小区层面聚类。

# %%
def dummies(s, base, prefix):
    d = pd.get_dummies(s, prefix=prefix, dtype=float)
    return d.drop(columns=f"{prefix}_{base}", errors="ignore")

def hedonic_X(d):
    X = pd.DataFrame({
        "ln_area": d["ln_area"], "bedrooms": d["livingRoom"], "halls": d["drawingRoom"],
        "bathrooms": d["bathRoom"], "total_floors": d["total_floors"], "ladder": d["ladder"],
        "elevator": d["elevator"], "subway": d["subway"], "five_years": d["fiveYearsProperty"],
    }, index=d.index).astype(float)
    X = pd.concat([X,
                   dummies(d["age_bin"].astype(str), "0-5", "age"),
                   dummies(d["floor_pos"], "中", "floor"),
                   dummies(d["btype"], "板楼", "btype"),
                   dummies(d["renov"], "简装", "renov"),
                   dummies(d["struct"], "钢混", "struct")], axis=1)
    return X

XH = hedonic_X(df)
y = df["lnp"].values
cl = df["Cid"].values

def ols_cluster(X, y, groups):
    m = sm.OLS(y, X).fit(cov_type="cluster", cov_kwds={"groups": groups})
    return m

# M1: 区 FE + 年 FE
X1 = pd.concat([sm.add_constant(XH), dummies(df["district_name"], "朝阳", "dist"),
                dummies(df["year"].astype(str), "2011", "yr")], axis=1)
m1 = ols_cluster(X1, y, cl)
# M2: 区 FE + 年月 FE
YM_BASE = str(df["ym"].min())
YM = dummies(df["ym"].astype(str), YM_BASE, "ym")
X2 = pd.concat([sm.add_constant(XH), dummies(df["district_name"], "朝阳", "dist"), YM], axis=1)
m2 = ols_cluster(X2, y, cl)

# M3: 小区 FE（组内去均值吸收）+ 年月 FE
def demean(A, g):
    A = pd.DataFrame(A)
    return A - A.groupby(g).transform("mean")
X3 = pd.concat([XH, YM], axis=1)
X3 = X3.loc[:, X3.std() > 0]
X3d = demean(X3, df["Cid"].values)
yd = demean(pd.Series(y), df["Cid"].values).values.ravel()
keepcols = X3d.columns[X3d.abs().sum() > 1e-8]
m3 = sm.OLS(yd, X3d[keepcols]).fit(cov_type="cluster", cov_kwds={"groups": cl})
# 自由度修正：吸收了 G 个小区均值
G = df["Cid"].nunique()
r2_within = m3.rsquared
print(f"M1 R2={m1.rsquared:.3f}  M2 R2={m2.rsquared:.3f}  M3 within-R2={r2_within:.3f}")
# M3 总体 R2
fe3 = pd.Series(y - X3[keepcols].values @ m3.params.values).groupby(df["Cid"].values).transform("mean").values
yhat3 = X3[keepcols].values @ m3.params.values + fe3
r2_m3 = 1 - ((y - yhat3) ** 2).sum() / ((y - y.mean()) ** 2).sum()
print(f"M3 overall R2={r2_m3:.3f}")

# %%
LABEL = {"ln_area": "ln(面积)", "bedrooms": "卧室数", "halls": "客厅数", "bathrooms": "卫生间数",
         "total_floors": "总楼层", "ladder": "梯户比", "elevator": "有电梯", "subway": "近地铁",
         "five_years": "满五年",
         "age_6-10": "房龄 6-10", "age_11-15": "房龄 11-15", "age_16-20": "房龄 16-20", "age_21-25": "房龄 21-25",
         "age_26-30": "房龄 26-30", "age_31-40": "房龄 31-40", "age_40+": "房龄 40+",
         "floor_底": "底层", "floor_低": "低楼层", "floor_高": "高楼层", "floor_顶": "顶层",
         "btype_塔楼": "塔楼", "btype_板塔结合": "板塔结合", "btype_平房": "平房",
         "renov_精装": "精装", "renov_毛坯": "毛坯", "renov_其他": "其他装修",
         "struct_混合": "混合结构", "struct_砖混": "砖混结构", "struct_砖木": "砖木结构",
         "struct_钢结构": "钢结构", "struct_未知": "结构未知"}

def stars(p):
    return "***" if p < 0.01 else "**" if p < 0.05 else "*" if p < 0.1 else ""

def coef_table(models, names, rows):
    out = {}
    for m, nm in zip(models, names):
        col = {}
        for r in rows:
            if r in m.params.index:
                col[LABEL.get(r, r)] = f"{m.params[r]:.4f}{stars(m.pvalues[r])}"
                col[LABEL.get(r, r) + " (se)"] = f"({m.bse[r]:.4f})"
            else:
                col[LABEL.get(r, r)] = "—"; col[LABEL.get(r, r) + " (se)"] = ""
        out[nm] = col
    t = pd.DataFrame(out)
    return t

rows = list(LABEL)
tab2 = coef_table([m1, m2, m3], ["M1 区+年FE", "M2 区+年月FE", "M3 小区+年月FE"], rows)
extra = pd.DataFrame({"M1 区+年FE": [f"{m1.rsquared:.3f}", f"{int(m1.nobs):,}"],
                      "M2 区+年月FE": [f"{m2.rsquared:.3f}", f"{int(m2.nobs):,}"],
                      "M3 小区+年月FE": [f"{r2_m3:.3f}（组内 {r2_within:.3f}）", f"{int(m3.nobs):,}"]},
                     index=["R²", "N"])
tab2 = pd.concat([tab2, extra])
tab2.to_csv(os.path.join(OUT, "table2_ols.csv"))
tab2

# %%
# 区溢价（相对朝阳）：M1 与 M2
dist_cols = [c for c in m2.params.index if c.startswith("dist_")]
dist_prem = pd.DataFrame({
    "M1 系数": m1.params[dist_cols], "M2 系数": m2.params[dist_cols], "M2 se": m2.bse[dist_cols]})
dist_prem.index = [c.replace("dist_", "") for c in dist_cols]
dist_prem["M2 溢价%"] = (np.exp(dist_prem["M2 系数"]) - 1) * 100
dist_prem = dist_prem.sort_values("M2 系数", ascending=False)
dist_prem.round(4).to_csv(os.path.join(OUT, "table3_district.csv"))
dist_prem.round(3)

# %% [markdown]
# ### 3.1 “近地铁”在小区内部的变化从何而来？
#
# M3 只能用同一小区内部的差异识别“近地铁”系数。下面检查这部分差异是否像真实的区位变化（例如新线开通后标签一次性由 0 变 1），
# 还是更像记录噪声。为与论文“原始数据 4,035 个小区”的口径一致，这里使用 2011—2017 年、“近地铁”字段非缺失的原始记录；
# 清洗后样本的结果一并给出。

# %%
def subway_label_check(d):
    d = d[["Cid", "tradeTime", "subway", "price"]].dropna().copy()
    d["subway"] = d["subway"].astype(int)
    share = d.groupby("Cid")["subway"].mean()
    mixed = share[(share > 0) & (share < 1)].index
    m = d[d["Cid"].isin(mixed)].copy()
    # (1) 同一小区、同一月份成交 ≥2 套时，两种标签同时出现的比例
    m["ym_"] = m["tradeTime"].dt.to_period("M")
    cm = m.groupby(["Cid", "ym_"])["subway"].agg(["min", "max", "size"])
    cm = cm[cm["size"] >= 2]
    # (2) 按成交时间排序后，每个小区标签来回切换的次数
    switches = m.sort_values("tradeTime").groupby("Cid")["subway"].apply(lambda s: int((np.diff(s.values) != 0).sum()))
    # (3) “近地铁”记录是否比“不近地铁”记录成交更晚
    med_t = m.groupby(["Cid", "subway"])["tradeTime"].median().unstack()
    # (4) 小区内部的原始对数价差（近地铁 − 不近地铁）
    m["lp_dm"] = np.log(m["price"]) - np.log(m["price"]).groupby(m["Cid"]).transform("mean")
    gap_within = m.groupby("subway")["lp_dm"].mean()
    pure = d[~d["Cid"].isin(mixed)]
    lp = np.log(pure["price"])
    return {
        "小区数": int(share.size), "内部有两种标签的小区数": int(len(mixed)),
        "这些小区的成交占比": round(float(d["Cid"].isin(mixed).mean()), 3),
        "同小区同月(≥2套)两种标签并存的比例": round(float((cm["min"] != cm["max"]).mean()), 3),
        "标签切换次数中位数": float(switches.median()),
        "近地铁记录成交更晚的小区比例": round(float((med_t[1] > med_t[0]).mean()), 3),
        "平均成交年份_近地铁": round(float(m.loc[m.subway == 1, "tradeTime"].dt.year.mean()), 2),
        "平均成交年份_不近地铁": round(float(m.loc[m.subway == 0, "tradeTime"].dt.year.mean()), 2),
        "小区内部原始对数价差": round(float(gap_within[1] - gap_within[0]), 4),
        "标签一致小区之间的原始对数价差": round(float(lp[pure.subway == 1].mean() - lp[pure.subway == 0].mean()), 3),
    }

raw_chk = raw.assign(tradeTime=pd.to_datetime(raw["tradeTime"], errors="coerce"))
raw_chk = raw_chk[raw_chk["tradeTime"].dt.year.between(2011, 2017)]
subway_chk = pd.DataFrame({"原始数据（2011–2017）": subway_label_check(raw_chk), "清洗后样本": subway_label_check(df)})
json.dump(subway_chk.to_dict(), open(os.path.join(OUT, "subway_label_check.json"), "w"), ensure_ascii=False, indent=1)
subway_chk

# %% [markdown]
# ## 4. 时间维度：特征价格指数与限购政策

# %%
ym_cols = [c for c in m2.params.index if c.startswith("ym_")]
def to_index(params, cols):
    """月度固定效应 -> 价格指数，以 2012 年全年平均 = 100 归一（2011 年月度样本偏少，不宜作基期）"""
    s = pd.Series(np.r_[0.0, params[cols].values],
                  index=pd.PeriodIndex([YM_BASE] + [c[3:] for c in cols], freq="M").to_timestamp())
    lv = np.exp(s)
    return 100 * lv / lv[lv.index.year == 2012].mean()
hedonic_index = to_index(m2.params, ym_cols)
raw_index = 100 * monthly["median_price"] / monthly.loc[monthly.index.year == 2012, "median_price"].mean()
ym3 = [c for c in m3.params.index if c.startswith("ym_")]
hedonic_index3 = to_index(m3.params, ym3)

fig, ax = plt.subplots(figsize=(9, 4.4))
ax.plot(raw_index.index, raw_index, color=GRAY, lw=1.5, ls=":", label="原始中位数指数")
ax.plot(hedonic_index.index, hedonic_index, color=C1, lw=2, label="特征价格指数（M2）")
ax.plot(hedonic_index3.index, hedonic_index3, color=C2, lw=2, ls="--", label="小区固定效应指数（M3）")
for d, lab in POLICY[1:]:
    ax.axvline(pd.Timestamp(d), color=GRAY, lw=0.8, ls="--")
    ax.text(pd.Timestamp(d), ax.get_ylim()[1], lab, fontsize=7.5, color="#666666", ha="center", va="bottom")
ax.set_ylabel("价格指数（2012 年平均 = 100）")
ax.legend(frameon=False, loc="upper left")
savefig("fig3_index.png")
pd.DataFrame({"raw_median": raw_index, "hedonic_M2": hedonic_index, "hedonic_M3": hedonic_index3}).round(2).to_csv(os.path.join(OUT, "monthly_index.csv"))

# 政策阶段的年化涨幅（M2 指数）
regimes = [("2012-01", "2013-03", "限购后平稳期"), ("2013-03", "2014-09", "国五条/京二十条"),
           ("2014-09", "2016-09", "宽松期（930/330）"), ("2016-09", "2017-03", "930 收紧"),
           ("2017-03", "2017-12", "317 新政后")]
reg_rows = []
for a, b, nm in regimes:
    ia, ib = hedonic_index[pd.Timestamp(a)], hedonic_index[pd.Timestamp(b)]
    months = (pd.Period(b, "M") - pd.Period(a, "M")).n
    reg_rows.append([nm, f"{a} → {b}", months, round(ia, 1), round(ib, 1),
                     round((ib / ia - 1) * 100, 1), round(((ib / ia) ** (12 / months) - 1) * 100, 1)])
regime_tab = pd.DataFrame(reg_rows, columns=["阶段", "区间", "月数", "起点指数", "终点指数", "累计涨幅%", "年化涨幅%"])
regime_tab.to_csv(os.path.join(OUT, "table4_regimes.csv"), index=False)
print(f"2012=100 → 2017-12 特征价格指数：{hedonic_index.iloc[0]:.0f} → {hedonic_index.iloc[-1]:.1f}；峰值 {hedonic_index.max():.1f}（{hedonic_index.idxmax():%Y-%m}）")
regime_tab

# %%
# 溢价随年份变化：在 M2 中加入 (近地铁, 满五年, 核心区[东城+西城], 海淀) × 年份 交互
core = df["district_name"].isin(["东城", "西城"]).astype(float)
hd = (df["district_name"] == "海淀").astype(float)
inter = {}
for yr in range(2012, 2018):
    yy = (df["year"] == yr).astype(float)
    inter[f"subway_x{yr}"] = df["subway"] * yy
    inter[f"five_x{yr}"] = df["fiveYearsProperty"] * yy
    inter[f"core_x{yr}"] = core * yy
    inter[f"hd_x{yr}"] = hd * yy
X2i = pd.concat([X2, pd.DataFrame(inter)], axis=1)
m2i = ols_cluster(X2i, y, cl)

def path(base, pref):
    b0 = m2i.params[base]
    est = [b0] + [b0 + m2i.params[f"{pref}{yr}"] for yr in range(2012, 2018)]
    se = [m2i.bse[base]] + [np.sqrt(m2i.cov_params().loc[[base, f"{pref}{yr}"], [base, f"{pref}{yr}"]].values.sum())
                            for yr in range(2012, 2018)]
    return np.array(est), np.array(se)

years = np.arange(2011, 2018)
paths = {"近地铁溢价": path("subway", "subway_x"), "满五年溢价": path("five_years", "five_x"),
         "东城+西城溢价（相对朝阳）": None, "海淀溢价（相对朝阳）": None}
# 核心区：东城、西城的区 FE 平均 + 交互
def core_path():
    b = (m2i.params["dist_东城"] + m2i.params["dist_西城"]) / 2
    return np.array([b] + [b + m2i.params[f"core_x{yr}"] for yr in range(2012, 2018)])
def hd_path():
    b = m2i.params["dist_海淀"]
    return np.array([b] + [b + m2i.params[f"hd_x{yr}"] for yr in range(2012, 2018)])

fig, ax = plt.subplots(1, 2, figsize=(10, 3.9))
for (nm, (e, s)), col, mk in zip([("近地铁", paths["近地铁溢价"]), ("满五年", paths["满五年溢价"])], [C1, C2], ["o", "s"]):
    pe = (np.exp(e) - 1) * 100
    ax[0].plot(years, pe, color=col, lw=2, marker=mk, ms=5)
    ax[0].fill_between(years, (np.exp(e - 1.96 * s) - 1) * 100, (np.exp(e + 1.96 * s) - 1) * 100, color=col, alpha=0.15, lw=0)
    ax[0].text(years[-1] + 0.12, pe[-1], nm, color="#191919", va="center", fontsize=9)
ax[0].set_ylabel("溢价（%）"); ax[0].set_xlabel("年份\n（a）近地铁与满五年溢价")
ax[0].axhline(0, color=GRAY, lw=0.8); ax[0].set_xlim(2010.6, 2017.9)
cp, hp = (np.exp(core_path()) - 1) * 100, (np.exp(hd_path()) - 1) * 100
ax[1].plot(years, cp, color=C1, lw=2, marker="o", ms=5); ax[1].text(2017.12, cp[-1], "东城+西城", va="center", fontsize=9)
ax[1].plot(years, hp, color=C3, lw=2, marker="s", ms=5, ls="--"); ax[1].text(2017.12, hp[-1], "海淀", va="center", fontsize=9)
ax[1].set_ylabel("相对朝阳区溢价（%）"); ax[1].set_xlabel("年份\n（b）核心城区溢价")
ax[1].set_xlim(2010.6, 2018.2)
savefig("fig4_premia_by_year.png")
prem_year = pd.DataFrame({"年份": years,
                          "近地铁%": (np.exp(paths["近地铁溢价"][0]) - 1) * 100,
                          "满五年%": (np.exp(paths["满五年溢价"][0]) - 1) * 100,
                          "东城西城%": cp, "海淀%": hp}).round(2)
prem_year.to_csv(os.path.join(OUT, "table5_premia_by_year.csv"), index=False)
prem_year

# %%
# "930"与"317"周度事件研究：2016-06 至 2017-12，区 FE + 周 FE，周系数相对政策前一周
def weekly_event(event, start, end):
    sub = df[(df.tradeTime >= start) & (df.tradeTime < end)].copy()
    ev = pd.Timestamp(event)
    sub["rel_w"] = ((sub["tradeTime"] - ev).dt.days // 7).astype(int)
    sub = sub[sub.rel_w.between(-16, 20)]
    Xs = pd.concat([sm.add_constant(hedonic_X(sub)), dummies(sub["district_name"], "朝阳", "dist"),
                    dummies(sub["rel_w"].astype(str), "-1", "w")], axis=1)
    Xs = Xs.loc[:, Xs.std() > 0].assign(const=1.0)
    mm = sm.OLS(sub["lnp"].values, Xs).fit(cov_type="cluster", cov_kwds={"groups": sub["Cid"].values})
    wk = sorted(sub.rel_w.unique())
    est = np.array([0.0 if w == -1 else mm.params[f"w_{w}"] for w in wk])
    se = np.array([0.0 if w == -1 else mm.bse[f"w_{w}"] for w in wk])
    cnt = sub.groupby("rel_w").size().reindex(wk).values
    return np.array(wk), est, se, cnt

fig, ax = plt.subplots(1, 2, figsize=(10, 3.8), sharey=True)
ev_out = {}
for a, (ev, st, en, nm) in zip(ax, [("2016-09-30", "2016-05-01", "2017-03-01", "930 新政（2016-09-30）"),
                                    ("2017-03-17", "2016-11-01", "2017-09-01", "317 新政（2017-03-17）")]):
    wk, est, se, cnt = weekly_event(ev, st, en)
    ev_out[nm] = dict(weeks=wk.tolist(), est=est.tolist(), n=cnt.tolist())
    ok = cnt >= 150   # 春节所在周成交极少、估计不稳，作图时略去
    wk, est, se = wk[ok], est[ok], se[ok]
    a.plot(wk, est * 100, color=C1, lw=2, marker="o", ms=3.5)
    a.fill_between(wk, (est - 1.96 * se) * 100, (est + 1.96 * se) * 100, color=C1, alpha=0.15, lw=0)
    a.axvline(-0.5, color=GRAY, ls="--", lw=0.9); a.axhline(0, color=GRAY, lw=0.8)
    a.set_xlabel("相对政策周（第 -1 周 = 0）\n" + ("（a）" if "930" in nm else "（b）") + nm)
ax[0].set_ylabel("质量调整后价格变化（%）")
savefig("fig5_event_study.png")
json.dump(ev_out, open(os.path.join(OUT, "event_study.json"), "w"), ensure_ascii=False)
for k, v in ev_out.items():
    w = np.array(v["weeks"]); e = np.array(v["est"]); n = np.array(v["n"])
    w, e, n = w[n >= 150], e[n >= 150], n[n >= 150]
    pre = (w >= -8) & (w < 0); post = (w >= 0) & (w <= 8)
    print(k, "政策前 8 周周均涨幅 %.2f%%，政策后 8 周周均涨幅 %.2f%%" % (100 * np.polyfit(w[pre], e[pre], 1)[0], 100 * np.polyfit(w[post], e[post], 1)[0]))
    print(k, "政策后 4-8 周平均变化 %.1f%%" % (100 * e[(w >= 4) & (w <= 8)].mean()),
          "；政策后 12-20 周 %.1f%%" % (100 * e[(w >= 12)].mean()),
          "；政策前 8 周周均成交 %d，政策后 8-16 周周均成交 %d" % (n[(w < 0) & (w >= -8)].mean(), n[(w >= 8) & (w <= 16)].mean()))

# %% [markdown]
# ## 5. 机器学习模型：LightGBM 与 MLP（嵌入层）
#
# 为了让三类模型的比较有意义，按**信息集**分两组：
#
# | 信息集 | OLS | LightGBM | MLP |
# |---|---|---|---|
# | A：住房特征 + 区 + 成交月份 | M2 | LGB-A（区为类别变量） | MLP-A（区嵌入 + 月份嵌入） |
# | B：再加入小区级精细位置 | M3（小区 FE） | LGB-B（+ 经纬度） | MLP-B（+ 小区嵌入） |
#
# 统一按 80/20 随机划分训练集与测试集。

# %%
rng = np.random.RandomState(SEED)
is_test = rng.rand(len(df)) < 0.2
tr, te = np.where(~is_test)[0], np.where(is_test)[0]
print(f"训练 {len(tr):,}，测试 {len(te):,}")

def metrics(y_true, y_pred):
    rmse = np.sqrt(np.mean((y_true - y_pred) ** 2))
    r2 = 1 - np.sum((y_true - y_pred) ** 2) / np.sum((y_true - y_true.mean()) ** 2)
    mape = np.mean(np.abs(np.exp(y_pred) / np.exp(y_true) - 1)) * 100
    return dict(R2=round(r2, 4), RMSE_log=round(rmse, 4), MAPE_pct=round(mape, 2))

perf = {}

# ---- OLS 预测（仅用训练集估计）
m2_tr = sm.OLS(y[tr], X2.iloc[tr]).fit()
perf["OLS-M2（A）"] = metrics(y[te], m2_tr.predict(X2.iloc[te]).values)

X3tr = X3[keepcols].iloc[tr]
X3dtr = demean(X3tr, df["Cid"].values[tr]); ydtr = demean(pd.Series(y[tr]), df["Cid"].values[tr]).values.ravel()
b3 = np.linalg.lstsq(X3dtr.values, ydtr, rcond=None)[0]
res_tr = pd.Series(y[tr] - X3tr.values @ b3)
fe_c = res_tr.groupby(df["Cid"].values[tr]).mean()
fe_d = res_tr.groupby(df["district_name"].values[tr]).mean()
fe_te = pd.Series(df["Cid"].values[te]).map(fe_c)
fe_te = fe_te.fillna(pd.Series(df["district_name"].values[te]).map(fe_d)).values
perf["OLS-M3（B）"] = metrics(y[te], X3[keepcols].iloc[te].values @ b3 + fe_te)

# %%
# ---- LightGBM
num_feats = ["ln_area", "livingRoom", "drawingRoom", "bathRoom", "kitchen", "total_floors", "ladder",
             "age", "elevator", "subway", "fiveYearsProperty", "t"]
cat_feats = ["district", "floor_pos", "buildingType", "renovationCondition", "buildingStructure"]

def lgb_frame(d, with_xy):
    F = d[num_feats].astype(float).copy()
    for c in cat_feats:
        F[c] = pd.Categorical(d[c].astype(str), categories=sorted(df[c].astype(str).unique()))
    if with_xy:
        F["Lng"], F["Lat"] = d["Lng"].values, d["Lat"].values
    return F

lgb_params = dict(objective="regression", learning_rate=0.08, num_leaves=127, min_data_in_leaf=40,
                  feature_fraction=0.8, bagging_fraction=0.8, bagging_freq=1, lambda_l2=1.0,
                  verbose=-1, seed=SEED, num_threads=os.cpu_count())
lgb_models = {}
for tag, with_xy in [("A", False), ("B", True)]:
    F = lgb_frame(df, with_xy)
    # 训练集内再留 10% 做早停
    inner = rng.rand(len(tr)) < 0.1
    dtr = lgb.Dataset(F.iloc[tr[~inner]], y[tr[~inner]])
    dva = lgb.Dataset(F.iloc[tr[inner]], y[tr[inner]], reference=dtr)
    t0 = time.time()
    bst = lgb.train(lgb_params, dtr, num_boost_round=6000, valid_sets=[dva],
                    callbacks=[lgb.early_stopping(100, verbose=False)])
    lgb_models[tag] = (bst, with_xy)
    perf[f"LightGBM-{tag}"] = metrics(y[te], bst.predict(F.iloc[te], num_iteration=bst.best_iteration))
    print(tag, "best_iter", bst.best_iteration, f"{time.time()-t0:.0f}s", perf[f"LightGBM-{tag}"])

# %%
# ---- MLP：数值特征 + 类别嵌入（区、月份、[小区]、楼层位置、建筑类型、装修、结构）
mlp_num = ["ln_area", "livingRoom", "drawingRoom", "bathRoom", "kitchen", "total_floors", "ladder",
           "age", "elevator", "subway", "fiveYearsProperty"]
mu, sd = df.loc[tr, mlp_num].mean(), df.loc[tr, mlp_num].std()

CAT_SPEC = {"district": 4, "t": 8, "Cid": 16, "floor_pos": 3, "buildingType": 2,
            "renovationCondition": 2, "buildingStructure": 3}
CAT_INDEX = {c: pd.Index(sorted(df.loc[tr, c].unique())) for c in CAT_SPEC}

def mlp_tensors(d):
    xn = torch.tensor(((d[mlp_num] - mu) / sd).values, dtype=torch.float32)
    xc = {}
    for c in CAT_SPEC:
        code = CAT_INDEX[c].get_indexer(d[c]) + 1   # 0 = 未见过的类别
        xc[c] = torch.tensor(np.maximum(code, 0), dtype=torch.long)
    return xn, xc

class HedonicMLP(nn.Module):
    def __init__(self, cats):
        super().__init__()
        self.cats = cats
        self.emb = nn.ModuleDict({c: nn.Embedding(len(CAT_INDEX[c]) + 1, CAT_SPEC[c]) for c in cats})
        d_in = len(mlp_num) + sum(CAT_SPEC[c] for c in cats)
        self.net = nn.Sequential(nn.Linear(d_in, 512), nn.ReLU(), nn.Dropout(0.1),
                                 nn.Linear(512, 256), nn.ReLU(), nn.Dropout(0.1),
                                 nn.Linear(256, 64), nn.ReLU(), nn.Linear(64, 1))
    def forward(self, xn, xc):
        z = [xn] + [self.emb[c](xc[c]) for c in self.cats]
        return self.net(torch.cat(z, 1)).squeeze(1)

def train_mlp(cats, epochs=30, bs=1024, lr=2e-3):
    torch.manual_seed(SEED)
    model = HedonicMLP(cats)
    xn, xc = mlp_tensors(df.iloc[tr])
    yt = torch.tensor(y[tr], dtype=torch.float32)
    ymean = float(yt.mean())
    model.net[-1].bias.data.fill_(ymean)
    opt = torch.optim.AdamW(model.parameters(), lr=lr, weight_decay=1e-5)
    sched = torch.optim.lr_scheduler.OneCycleLR(opt, max_lr=lr, total_steps=epochs * (len(tr) // bs + 1))
    n = len(tr)
    for ep in range(epochs):
        model.train(); perm = torch.randperm(n); tot = 0
        for i in range(0, n, bs):
            b = perm[i:i + bs]
            bc = {c: xc[c][b] for c in cats}
            if "Cid" in cats:   # 随机遮蔽 3% 小区为"未知"，训练出未见小区的回退嵌入
                mask = torch.rand(len(b)) < 0.03
                bc["Cid"] = bc["Cid"].masked_fill(mask, 0)
            loss = nn.functional.mse_loss(model(xn[b], bc), yt[b])
            opt.zero_grad(); loss.backward(); opt.step(); sched.step()
            tot += loss.item() * len(b)
        if ep % 5 == 4 or ep == epochs - 1:
            print(f"  epoch {ep+1:2d}  train MSE {tot/n:.4f}")
    model.eval()
    return model

@torch.no_grad()
def mlp_predict(model, d, bs=65536):
    xn, xc = mlp_tensors(d)
    out = [model(xn[i:i + bs], {c: xc[c][i:i + bs] for c in model.cats}).numpy() for i in range(0, len(d), bs)]
    return np.concatenate(out)

mlp_models = {}
for tag, cats in [("A", ["district", "t", "floor_pos", "buildingType", "renovationCondition", "buildingStructure"]),
                  ("B", ["district", "Cid", "t", "floor_pos", "buildingType", "renovationCondition", "buildingStructure"])]:
    t0 = time.time()
    print("MLP-" + tag)
    mlp_models[tag] = train_mlp(cats)
    perf[f"MLP-{tag}"] = metrics(y[te], mlp_predict(mlp_models[tag], df.iloc[te]))
    print(tag, f"{time.time()-t0:.0f}s", perf[f"MLP-{tag}"])

perf_tab = pd.DataFrame(perf).T
perf_tab.insert(0, "信息集", ["A", "B", "A", "B", "A", "B"])
perf_tab = perf_tab.loc[["OLS-M2（A）", "LightGBM-A", "MLP-A", "OLS-M3（B）", "LightGBM-B", "MLP-B"]]
perf_tab.to_csv(os.path.join(OUT, "table6_performance.csv"))
perf_tab

# %% [markdown]
# ## 6. 边际效应对比
#
# 对非线性模型，用**反事实平均边际效应（AME）**：在测试集上把某一特征改成 1 与 0（或改变类别），
# 预测对数单价之差的平均值，换算为百分比 $100(e^{\Delta}-1)$。这与 OLS 的系数含义一致（OLS 中 AME 就是系数）。
# 连续变量（房龄、面积）用部分依赖曲线（PDP）。

# %%
EV = df.iloc[te].sample(30000, random_state=SEED).copy()

def predictor(name):
    if name.startswith("LightGBM"):
        bst, with_xy = lgb_models[name[-1]]
        return lambda d: bst.predict(lgb_frame(d, with_xy), num_iteration=bst.best_iteration)
    if name.startswith("MLP"):
        mdl = mlp_models[name[-1]]
        return lambda d: mlp_predict(mdl, d)
    if name == "OLS-M2":
        return lambda d: (pd.concat([sm.add_constant(hedonic_X(d), has_constant="add"),
                                     dummies(d["district_name"], "朝阳", "dist"),
                                     dummies(d["ym"].astype(str), YM_BASE, "ym")], axis=1)
                          .reindex(columns=X2.columns, fill_value=0.0).values @ m2.params.values)
    if name == "OLS-M3":
        return lambda d: (pd.concat([hedonic_X(d), dummies(d["ym"].astype(str), YM_BASE, "ym")], axis=1)
                          .reindex(columns=keepcols, fill_value=0.0).values @ m3.params.values
                          + fe3[d.index.values])

def set_cf(d, var, val):
    d = d.copy()
    if var == "renovationCondition":
        d["renovationCondition"] = val; d["renov"] = RC[val]
    elif var == "district":
        d["district"] = val; d["district_name"] = DISTRICT[val]
    else:
        d[var] = val
    return d

def ame(name, var, v1, v0, d=EV):
    f = predictor(name)
    return (np.exp(np.mean(f(set_cf(d, var, v1)) - f(set_cf(d, var, v0)))) - 1) * 100

def area_elast(name, d=EV):
    f = predictor(name)
    up = d.copy(); up["ln_area"] = up["ln_area"] + np.log(1.1); up["square"] = up["square"] * 1.1
    return np.mean(f(up) - f(d)) / np.log(1.1)

MODELS = ["OLS-M2", "LightGBM-A", "MLP-A", "OLS-M3", "LightGBM-B", "MLP-B"]
me_rows = {}
for nm in MODELS:
    me_rows[nm] = {
        "近地铁 %": ame(nm, "subway", 1, 0),
        "有电梯 %": ame(nm, "elevator", 1, 0),
        "满五年 %": ame(nm, "fiveYearsProperty", 1, 0),
        "精装 vs 简装 %": ame(nm, "renovationCondition", 4, 3),
        "面积弹性": area_elast(nm),
    }
me_tab = pd.DataFrame(me_rows).T.round(2)
me_tab.to_csv(os.path.join(OUT, "table7_marginal_effects.csv"))
me_tab

# %%
# 区溢价（信息集 A 的三个模型，相对朝阳）
d_rows = {}
for nm in ["OLS-M2", "LightGBM-A", "MLP-A"]:
    d_rows[nm] = {DISTRICT[k]: ame(nm, "district", k, 7) for k in DISTRICT if k != 7}
dist_me = pd.DataFrame(d_rows).sort_values("OLS-M2", ascending=False).round(1)
dist_me.to_csv(os.path.join(OUT, "table8_district_me.csv"))

fig, ax = plt.subplots(figsize=(9, 3.8))
xx = np.arange(len(dist_me)); w = 0.27
for i, (nm, col) in enumerate(zip(dist_me.columns, [C1, C2, C3])):
    ax.bar(xx + (i - 1) * w, dist_me[nm], width=w - 0.02, color=col, label=nm,
           hatch=["", "////", "...."][i], edgecolor="white", linewidth=0.4)
ax.set_xticks(xx); ax.set_xticklabels(dist_me.index)
ax.axhline(0, color=GRAY, lw=0.8); ax.set_ylabel("相对朝阳区的溢价（%）")
ax.legend(frameon=False, ncol=3)
savefig("fig6_district_me.png")
dist_me

# %%
# 房龄折旧：OLS 房龄分段系数 vs 机器学习部分依赖曲线（均相对 0–5 年）
ages = np.arange(0, 51, 2)
age_mid = {"0-5": 2.5, "6-10": 8, "11-15": 13, "16-20": 18, "21-25": 23, "26-30": 28, "31-40": 35.5, "40+": 45}

def pdp_age(name, d=EV.sample(8000, random_state=1)):
    f = predictor(name); vals = []
    for a in ages:
        dd = d.copy(); dd["age"] = a
        dd["age_bin"] = pd.cut(pd.Series([a] * len(dd), index=dd.index), [-1, 5, 10, 15, 20, 25, 30, 40, 70],
                               labels=list(age_mid))
        vals.append(np.mean(f(dd)))
    v = np.array(vals)
    return (np.exp(v - v[ages <= 5].mean()) - 1) * 100

fig, ax = plt.subplots(1, 2, figsize=(10, 3.9), sharey=True)
pdp_store = {"age": ages.tolist()}
for a, grp, olsm, mdl in [(ax[0], "A", m2, ["LightGBM-A", "MLP-A"]), (ax[1], "B", m3, ["LightGBM-B", "MLP-B"])]:
    co = [0.0] + [olsm.params[f"age_{k}"] for k in list(age_mid)[1:]]
    pdp_store["OLS-" + grp] = dict(x=list(age_mid.values()), y=((np.exp(co) - 1) * 100).round(2).tolist())
    a.plot(list(age_mid.values()), (np.exp(co) - 1) * 100, color=GRAY, lw=2, marker="s", ms=5)
    a.text(45, (np.exp(co[-1]) - 1) * 100 - 1.0, "OLS", fontsize=9, va="top", ha="center", color="#555555")
    for nm, col, lsty in zip(mdl, [C1, C2], ["-", "--"]):
        p = pdp_age(nm)
        pdp_store[nm] = p.round(2).tolist()
        a.plot(ages, p, color=col, lw=2, ls=lsty)
        a.text(50.8, p[-1], nm.split("-")[0], fontsize=9, va="center")
    a.axhline(0, color=GRAY, lw=0.8)
    a.set_xlabel("房龄（年）\n" + ("（a）信息集 A：区 + 月份" if grp == "A" else "（b）信息集 B：小区级位置")); a.set_xlim(-1, 56)
ax[0].set_ylabel("相对新房（0–5 年）的价格差（%）")
savefig("fig7_age_pdp.png")
json.dump(pdp_store, open(os.path.join(OUT, "age_pdp.json"), "w"), ensure_ascii=False)

# %%
# 近地铁溢价的分区异质性（信息集 A，按区计算 AME）
het = {}
for nm in ["OLS-M2", "LightGBM-A", "MLP-A"]:
    het[nm] = {}
    for k, dn in DISTRICT.items():
        sub = EV[EV["district"] == k]
        if len(sub) > 300:
            het[nm][dn] = ame(nm, "subway", 1, 0, d=sub)
het = pd.DataFrame(het).round(2).sort_values("LightGBM-A", ascending=False)
het.to_csv(os.path.join(OUT, "table9_subway_by_district.csv"))
het

# %%
# 特征重要性（LightGBM-B，按增益）
bst = lgb_models["B"][0]
imp = pd.Series(bst.feature_importance("gain"), index=bst.feature_name()).sort_values(ascending=True)
imp = imp / imp.sum() * 100
NAMES = {"Lng": "经度", "Lat": "纬度", "t": "成交月份", "district": "区", "ln_area": "ln面积", "age": "房龄",
         "total_floors": "总楼层", "ladder": "梯户比", "renovationCondition": "装修", "buildingType": "建筑类型",
         "fiveYearsProperty": "满五年", "subway": "近地铁", "elevator": "电梯", "floor_pos": "楼层位置",
         "buildingStructure": "建筑结构", "bathRoom": "卫生间", "livingRoom": "卧室", "drawingRoom": "客厅", "kitchen": "厨房"}
fig, ax = plt.subplots(figsize=(6, 4.6))
ax.barh([NAMES.get(i, i) for i in imp.index], imp.values, color=C1, height=0.65)
for i, v in enumerate(imp.values):
    ax.text(v + 0.3, i, f"{v:.1f}", va="center", fontsize=8, color="#666666")
ax.set_xlabel("增益占比（%）")
ax.grid(axis="y", visible=False)
savefig("fig8_importance.png")
imp.round(2).rename(index=NAMES).to_csv(os.path.join(OUT, "importance.csv"))

# %%
# 汇总关键数字，供论文写作引用
summary = dict(
    n_raw=int(n0), n_final=int(len(df)), n_comm=int(df["Cid"].nunique()),
    r2=dict(M1=m1.rsquared, M2=m2.rsquared, M3=r2_m3, M3_within=r2_within),
    key_coef={k: {m: float(mod.params.get(k, np.nan)) for m, mod in [("M1", m1), ("M2", m2), ("M3", m3)]}
              for k in ["ln_area", "subway", "elevator", "five_years", "renov_精装", "age_40+", "age_21-25"]},
    key_se={k: {m: float(mod.bse.get(k, np.nan)) for m, mod in [("M1", m1), ("M2", m2), ("M3", m3)]}
            for k in ["ln_area", "subway", "elevator", "five_years", "renov_精装"]},
    hedonic_index_end=float(hedonic_index.iloc[-1]), hedonic_index_peak=float(hedonic_index.max()),
    hedonic_index_peak_month=str(hedonic_index.idxmax().date()),
    raw_index_end=float(raw_index.iloc[-1]), m3_index_end=float(hedonic_index3.iloc[-1]),
    year_index={str(k): float(v) for k, v in m1.params[[c for c in m1.params.index if c.startswith("yr_")]].items()},
    steps=steps,
)
json.dump(summary, open(os.path.join(OUT, "summary.json"), "w"), ensure_ascii=False, indent=1, default=str)
print(json.dumps(summary, ensure_ascii=False, indent=1, default=str)[:3000])
