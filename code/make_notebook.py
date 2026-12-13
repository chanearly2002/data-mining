"""把 analysis.py（# %% 分隔的 percent 格式）转换为 analysis.ipynb。
用法：python make_notebook.py  →  生成 ../analysis.ipynb（未执行）；再用 nbconvert 执行。"""
import os, re
import nbformat as nbf

here = os.path.dirname(os.path.abspath(__file__))
src = open(os.path.join(here, "analysis.py"), encoding="utf-8").read()
chunks = re.split(r"^# %%", src, flags=re.M)
nb = nbf.v4.new_notebook()
for ch in chunks:
    if not ch.strip():
        continue
    if ch.startswith(" [markdown]"):
        body = ch[len(" [markdown]"):].strip("\n")
        md = "\n".join(re.sub(r"^# ?", "", line) for line in body.splitlines())
        nb.cells.append(nbf.v4.new_markdown_cell(md.strip()))
    else:
        nb.cells.append(nbf.v4.new_code_cell(ch.strip("\n")))
nb.metadata["kernelspec"] = {"name": "python3", "display_name": "Python 3", "language": "python"}
out = os.path.join(here, "..", "analysis.ipynb")
nbf.write(nb, out)
print("wrote", os.path.abspath(out), len(nb.cells), "cells")
