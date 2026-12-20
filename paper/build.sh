#!/usr/bin/env bash
# 生成期刊版式论文 PDF：pandoc（Markdown → HTML）+ Paged.js 分页 + Chromium 打印
set -euo pipefail
cd "$(dirname "$0")"
pandoc paper.md -f markdown -t html5 -s --mathml --css style.css -H paged_header.html \
  --metadata pagetitle="地铁、城区与房龄如何被定价？" --metadata lang=zh-CN -o paper.html
node build_pdf.js paper.html paper.pdf
python3 make_docx.py
