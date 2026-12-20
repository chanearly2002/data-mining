"""生成封面用的北京成交房源散点图（透明背景、无坐标轴）。

    python3 make_cover_map.py   # 输出 assets/cover_map.png
"""
from pathlib import Path

import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt
import numpy as np
import pandas as pd
from matplotlib.colors import LinearSegmentedColormap

ROOT = Path(__file__).resolve().parent
DATA = ROOT.parent / "data" / "new.csv.gz"
OUT = ROOT / "assets" / "cover_map.png"

df = pd.read_csv(DATA, encoding="gbk", low_memory=False, usecols=["Lng", "Lat", "price"])
df = df[(df["price"] >= 5000) & (df["price"] <= 150000)].dropna()
df = df[df["Lng"].between(116.0, 116.9) & df["Lat"].between(39.6, 40.35)]
s = df.sort_values("price")  # 高价点画在最上层

cmap = LinearSegmentedColormap.from_list("bj", [(0, "#C9D3E3"), (0.4, "#5D7AA8"), (0.72, "#1F3864"), (1, "#B8322A")])
fig, ax = plt.subplots(figsize=(6, 6.4), dpi=300)
ax.scatter(s["Lng"], s["Lat"], c=np.log(s["price"]), s=3.0, cmap=cmap, vmin=10.0, vmax=11.7, linewidths=0, alpha=0.5)
ax.set_aspect(1 / np.cos(np.deg2rad(39.9)))
ax.set_xlim(116.02, 116.82)
ax.set_ylim(39.62, 40.32)
ax.axis("off")
OUT.parent.mkdir(exist_ok=True)
fig.savefig(OUT, transparent=True, bbox_inches="tight", pad_inches=0)
print("wrote", OUT)
