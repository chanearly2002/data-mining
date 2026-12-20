"""把 paper.md 转成可编辑的 Word 稿（paper.docx）。

流程：预处理 Markdown（把首页、摘要、表注、公式等 HTML 片段改写成 pandoc 的 custom-style）
→ pandoc 生成 docx → 直接改写 docx 内的 XML：样式（宋体/黑体/楷体 + Times New Roman）、
三线表、公式右侧编号、首页“*”脚注、页眉页脚与 A4 页面设置。

用法：cd paper && python3 make_docx.py   （需要 pandoc 与 lxml）
"""
import os
import re
import subprocess
import sys
import tempfile
import zipfile

from lxml import etree

HERE = os.path.dirname(os.path.abspath(__file__))
SRC = os.path.join(HERE, "paper.md")
OUT = os.path.join(HERE, "paper.docx")

RUNNING_HEAD = "地铁、城区与房龄如何被定价？——基于链家北京二手房成交数据的特征价格模型与机器学习比较"
TAB = "\u27e6TAB\u27e7"  # 占位符，后处理时换成 Word 制表符

# ---------------------------------------------------------------- 1. 预处理 Markdown
P_CLASS_STYLE = {
    "title": "PaperTitle", "subtitle": "PaperSubtitle", "author": "AuthorLine", "affil": "Affil",
    "cls": "AbstractText", "tnote": "TableNote", "fignote": "FigureNote",
    "etitle": "EnTitle", "eauthor": "EnCenter", "eaffil": "EnCenter",
}
DIV_DEFAULT_P = {"abstract": "AbstractText", "refs": "RefEntry", "english": "EnBody"}


def inline_html(s):
    s = re.sub(r'<span class="label">(.*?)</span>', r'[\1]{custom-style="AbsLabel"}', s)
    s = re.sub(r'<span class="fn">(.*?)</span>', r'^[\1]', s)
    s = re.sub(r"<b>(.*?)</b>", r"**\1**", s)
    s = re.sub(r"<strong>(.*?)</strong>", r"**\1**", s)
    return s


def preprocess(md):
    out, stack = [], []
    lines = md.split("\n")
    i = 0
    while i < len(lines):
        ln = lines[i]
        m = re.match(r'<div class="(\w+)">\s*$', ln)
        if m:
            stack.append(m.group(1)); i += 1; continue
        if ln.strip() == "</div>":
            stack.pop(); i += 1; continue
        if ln.strip() == "::: regtab":            # 回归表的包裹 div：在 docx 中按表序号处理
            stack.append("regtab"); i += 1; continue
        if ln.strip() == ":::" and stack and stack[-1] == "regtab":
            stack.pop(); i += 1; continue
        if ln.strip() == "::: equation":          # 公式：居中制表位 + 右对齐编号
            body = []
            i += 1
            while lines[i].strip() != ":::":
                body.append(lines[i]); i += 1
            i += 1
            tex = re.search(r"\$\$(.*?)\$\$", "\n".join(body), re.S).group(1).strip()
            no = re.search(r"\[(（\d+）)\]\{\.eqno\}", "\n".join(body)).group(1)
            out += ['::: {custom-style="Equation"}', f"{TAB}${tex}${TAB}{no}", ":::", ""]
            continue
        m = re.match(r'<p(?: class="(\w+)")?>(.*)</p>\s*$', ln)
        if m:
            cls, body = m.group(1), inline_html(m.group(2))
            style = P_CLASS_STYLE.get(cls) if cls else DIV_DEFAULT_P.get(stack[-1] if stack else "")
            if style is None:
                raise ValueError(f"未映射的段落：{ln[:60]}")
            out += [f'::: {{custom-style="{style}"}}', body, ":::", ""]
            i += 1; continue
        if "<" in ln and re.search(r"</?(p|div|span|b)\b", ln):
            raise ValueError(f"未处理的 HTML：{ln[:60]}")
        out.append(ln); i += 1
    return "\n".join(out)


# ---------------------------------------------------------------- 2. 样式定义
W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
NS = {"w": W}
SONG, HEI, KAI = "宋体", "黑体", "楷体"


def fonts(ea, latin="Times New Roman"):
    return f'<w:rFonts w:ascii="{latin}" w:hAnsi="{latin}" w:eastAsia="{ea}" w:cs="{latin}"/>'


def pstyle(sid, name, *, ea=SONG, latin="Times New Roman", sz=21, bold=False, jc="both", ind="",
           spacing='w:before="0" w:after="0" w:line="300" w:lineRule="auto"', keep_next=False,
           extra_ppr="", based="Normal", next_style=None, outline=None):
    ppr = ("<w:keepNext/>" if keep_next else "") + extra_ppr + f"<w:spacing {spacing}/>" + \
        (f"<w:ind {ind}/>" if ind else "") + f'<w:jc w:val="{jc}"/>' + \
        (f'<w:outlineLvl w:val="{outline}"/>' if outline is not None else "")
    rpr = fonts(ea, latin) + ("<w:b/><w:bCs/>" if bold else "") + f'<w:sz w:val="{sz}"/><w:szCs w:val="{sz}"/>'
    nxt = f'<w:next w:val="{next_style}"/>' if next_style else ""
    return (f'<w:style w:type="paragraph" w:customStyle="1" w:styleId="{sid}"><w:name w:val="{name}"/>'
            f'<w:basedOn w:val="{based}"/>{nxt}<w:qFormat/><w:pPr>{ppr}</w:pPr><w:rPr>{rpr}</w:rPr></w:style>')


BODY_IND = 'w:firstLineChars="200" w:firstLine="420"'
NO_IND = 'w:firstLineChars="0" w:firstLine="0"'
TEXT_W = 11906 - 2 * 1418            # A4 宽减左右页边距（twip）
STYLES = [
    pstyle("Normal", "Normal", based="", ind=BODY_IND),
    pstyle("BodyText", "Body Text", ind=BODY_IND),
    pstyle("FirstParagraph", "First Paragraph", ind=BODY_IND, based="BodyText", next_style="BodyText"),
    pstyle("Compact", "Compact", sz=18, jc="center", ind=NO_IND, keep_next=True,
           spacing='w:before="10" w:after="10" w:line="250" w:lineRule="exact"'),
    pstyle("Heading1", "heading 1", ea=HEI, sz=24, bold=True, jc="left", ind=NO_IND, keep_next=True,
           spacing='w:before="280" w:after="120" w:line="300" w:lineRule="auto"', outline=0, next_style="BodyText"),
    pstyle("Heading2", "heading 2", ea=HEI, sz=21, jc="left", ind=BODY_IND, keep_next=True,
           spacing='w:before="160" w:after="60" w:line="300" w:lineRule="auto"', outline=1, next_style="BodyText"),
    pstyle("Heading3", "heading 3", ea=KAI, sz=21, bold=True, jc="left", ind=BODY_IND, keep_next=True,
           spacing='w:before="80" w:after="40" w:line="300" w:lineRule="auto"', outline=2, next_style="BodyText"),
    pstyle("TableCaption", "Table Caption", ea=HEI, sz=18, bold=True, jc="center", ind=NO_IND, keep_next=True,
           spacing='w:before="120" w:after="60" w:line="240" w:lineRule="auto"'),
    pstyle("ImageCaption", "Image Caption", ea=HEI, sz=18, bold=True, jc="center", ind=NO_IND, keep_next=True,
           spacing='w:before="40" w:after="40" w:line="240" w:lineRule="auto"'),
    pstyle("CaptionedFigure", "Captioned Figure", jc="center", ind=NO_IND, keep_next=True,
           spacing='w:before="120" w:after="0" w:line="240" w:lineRule="auto"'),
    pstyle("Figure", "Figure", jc="center", ind=NO_IND, keep_next=True,
           spacing='w:before="120" w:after="0" w:line="240" w:lineRule="auto"'),
    pstyle("TableNote", "表注", sz=18, jc="both", ind='w:left="425" w:right="425" w:firstLineChars="0" w:firstLine="0"',
           spacing='w:before="40" w:after="160" w:line="260" w:lineRule="auto"'),
    pstyle("FigureNote", "图注", sz=18, jc="both", ind='w:left="425" w:right="425" w:firstLineChars="0" w:firstLine="0"',
           spacing='w:before="0" w:after="160" w:line="260" w:lineRule="auto"'),
    pstyle("Equation", "公式", jc="left", ind=NO_IND, spacing='w:before="80" w:after="80" w:line="300" w:lineRule="auto"',
           extra_ppr=f'<w:tabs><w:tab w:val="center" w:pos="{TEXT_W // 2}"/><w:tab w:val="right" w:pos="{TEXT_W}"/></w:tabs>'),
    pstyle("PaperTitle", "论文题目", ea=HEI, sz=36, bold=True, jc="center", ind=NO_IND,
           spacing='w:before="120" w:after="60" w:line="360" w:lineRule="auto"', outline=0),
    pstyle("PaperSubtitle", "副标题", ea=HEI, sz=26, jc="center", ind=NO_IND,
           spacing='w:before="0" w:after="240" w:line="300" w:lineRule="auto"'),
    pstyle("AuthorLine", "作者", ea=KAI, sz=24, jc="center", ind=NO_IND,
           spacing='w:before="0" w:after="60" w:line="300" w:lineRule="auto"'),
    pstyle("Affil", "作者单位", sz=18, jc="center", ind=NO_IND,
           spacing='w:before="0" w:after="200" w:line="260" w:lineRule="auto"'),
    pstyle("AbstractText", "摘要", ea=KAI, sz=18, jc="both", ind='w:left="420" w:right="420" w:firstLineChars="0" w:firstLine="0"',
           spacing='w:before="0" w:after="60" w:line="276" w:lineRule="auto"'),
    pstyle("RefEntry", "参考文献条目", sz=18, jc="left", ind='w:left="420" w:hanging="420" w:firstLineChars="0"',
           spacing='w:before="0" w:after="40" w:line="260" w:lineRule="auto"'),
    pstyle("EnTitle", "英文题目", latin="Times New Roman", sz=26, bold=True, jc="center", ind=NO_IND,
           spacing='w:before="480" w:after="120" w:line="276" w:lineRule="auto"'),
    pstyle("EnCenter", "英文作者与单位", sz=20, jc="center", ind=NO_IND,
           spacing='w:before="0" w:after="60" w:line="276" w:lineRule="auto"'),
    pstyle("EnBody", "英文摘要", sz=20, jc="both", ind=NO_IND,
           spacing='w:before="60" w:after="60" w:line="276" w:lineRule="auto"'),
    pstyle("FootnoteText", "footnote text", sz=18, jc="left", ind='w:left="0" w:firstLineChars="0" w:firstLine="0"',
           spacing='w:before="0" w:after="0" w:line="240" w:lineRule="auto"'),
    f'<w:style w:type="character" w:customStyle="1" w:styleId="AbsLabel"><w:name w:val="摘要标签"/><w:qFormat/>'
    f'<w:rPr>{fonts(HEI)}<w:b/><w:bCs/></w:rPr></w:style>',
    '<w:style w:type="character" w:styleId="FootnoteReference"><w:name w:val="footnote reference"/>'
    '<w:rPr><w:vertAlign w:val="superscript"/></w:rPr></w:style>',
]
DOC_DEFAULTS = (
    f'<w:docDefaults><w:rPrDefault><w:rPr>{fonts(SONG)}<w:sz w:val="21"/><w:szCs w:val="21"/>'
    '<w:lang w:val="en-US" w:eastAsia="zh-CN" w:bidi="ar-SA"/></w:rPr></w:rPrDefault>'
    '<w:pPrDefault><w:pPr><w:spacing w:after="0" w:line="300" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults>'
)


def fix_styles(xml):
    root = etree.fromstring(xml)
    dd = root.find("w:docDefaults", NS)
    new_dd = etree.fromstring(f'<root xmlns:w="{W}">{DOC_DEFAULTS}</root>')[0]
    if dd is not None:
        root.replace(dd, new_dd)
    else:
        root.insert(0, new_dd)
    for sid in ("AbstractTitle", "Abstract", "Table"):   # 未使用、且 pandoc 版本有 schema 问题的样式
        for old in root.xpath(f'w:style[@w:styleId="{sid}"]', namespaces=NS):
            root.remove(old)
    for s in STYLES:
        el = etree.fromstring(f'<root xmlns:w="{W}">{s}</root>')[0]
        sid = el.get(f"{{{W}}}styleId")
        if sid == "Normal":
            el.attrib.pop(f"{{{W}}}customStyle")
            el.remove(el.find("w:basedOn", NS))
            el.set(f"{{{W}}}default", "1")
        for old in root.xpath(f'w:style[@w:styleId="{sid}"]', namespaces=NS):
            root.remove(old)
        root.append(el)
    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)



# ---------------------------------------------------------------- pandoc 3.1 输出里不合 OOXML schema 的元素顺序
M = "http://schemas.openxmlformats.org/officeDocument/2006/math"
MATH_ORDER = {"dPr": ["begChr", "sepChr", "endChr", "grow", "shp", "ctrlPr"],
              "rPr": ["lit", "nor", "scr", "sty", "brk", "aln"]}
SETTINGS_ORDER = ("writeProtection view zoom removePersonalInformation removeDateAndTime doNotDisplayPageBoundaries "
                  "displayBackgroundShape printPostScriptOverText printFractionalCharacterWidth printFormsData "
                  "embedTrueTypeFonts embedSystemFonts saveSubsetFonts saveFormsData mirrorMargins alignBordersAndEdges "
                  "bordersDoNotSurroundHeader bordersDoNotSurroundFooter gutterAtTop hideSpellingErrors "
                  "hideGrammaticalErrors activeWritingStyle proofState formsDesign attachedTemplate linkStyles "
                  "stylePaneFormatFilter stylePaneSortMethod documentType mailMerge revisionView trackRevisions "
                  "doNotTrackMoves doNotTrackFormatting documentProtection autoFormatOverride styleLockTheme "
                  "styleLockQFSet defaultTabStop autoHyphenation consecutiveHyphenLimit hyphenationZone "
                  "doNotHyphenateCaps showEnvelope summaryLength clickAndTypeStyle defaultTableStyle evenAndOddHeaders "
                  "bookFoldRevPrinting bookFoldPrinting bookFoldPrintingSheets drawingGridHorizontalSpacing "
                  "drawingGridVerticalSpacing displayHorizontalDrawingGridEvery displayVerticalDrawingGridEvery "
                  "doNotUseMarginsForDrawingGridOrigin drawingGridHorizontalOrigin drawingGridVerticalOrigin "
                  "doNotShadeFormData noPunctuationKerning characterSpacingControl printTwoOnOne strictFirstAndLastChars "
                  "noLineBreaksAfter noLineBreaksBefore savePreviewPicture doNotValidateAgainstSchema saveInvalidXml "
                  "ignoreMixedContent alwaysShowPlaceholderText doNotDemarcateInvalidXml saveXmlDataOnly "
                  "useXSLTWhenSaving saveThroughXslt showXMLTags alwaysMergeEmptyNamespace updateFields hdrShapeDefaults "
                  "footnotePr endnotePr compat docVars rsids mathPr attachedSchema themeFontLang clrSchemeMapping "
                  "doNotIncludeSubdocsInStats doNotAutoCompressPictures forceUpgrade captions readModeInkLockDown "
                  "smartTagType schemaLibrary shapeDefaults doNotEmbedSmartTags decimalSymbol listSeparator").split()


def reorder(el, order):
    kids = list(el)
    rank = {n: i for i, n in enumerate(order)}
    kids.sort(key=lambda c: rank.get(etree.QName(c).localname, len(order)))
    for c in kids:
        el.remove(c)
    for c in kids:
        el.append(c)


def fix_math_order(root):
    for tag, order in MATH_ORDER.items():
        for el in root.iter(f"{{{M}}}{tag}"):
            for c in list(el):
                if etree.QName(c).localname == "sepChr" and c.get(f"{{{M}}}val") == "":
                    el.remove(c)
            reorder(el, order)
    for rpr in root.iter(f"{{{M}}}rPr"):       # m:nor 与 m:scr/m:sty 互斥
        if rpr.find(f"{{{M}}}nor") is not None:
            for c in list(rpr):
                if etree.QName(c).localname in ("scr", "sty"):
                    rpr.remove(c)


def fix_settings(xml):
    root = etree.fromstring(xml)
    reorder(root, SETTINGS_ORDER)
    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


def fix_numbering(xml):
    s = xml.decode("utf-8")
    s = re.sub(r'(<w:nsid w:val=")([0-9A-Fa-f]{1,7})(")', lambda m: m.group(1) + m.group(2).zfill(8) + m.group(3), s)
    return s.encode("utf-8")


# ---------------------------------------------------------------- 3. 正文 XML 后处理
def q(tag):
    p, t = tag.split(":")
    return f"{{{W}}}{t}"


def border(side, sz):
    return f'<w:{side} w:val="single" w:sz="{sz}" w:space="0" w:color="000000"/>'


def set_cell_border(tc, side, sz):
    tcpr = tc.find("w:tcPr", NS)
    if tcpr is None:
        tcpr = etree.SubElement(tc, q("w:tcPr")); tc.remove(tcpr); tc.insert(0, tcpr)
    b = tcpr.find("w:tcBorders", NS)
    if b is None:
        b = etree.Element(q("w:tcBorders"))
        # tcBorders 位于 tcW/gridSpan/vMerge 之后
        pos = 0
        for k, ch in enumerate(tcpr):
            if etree.QName(ch).localname in ("cnfStyle", "tcW", "gridSpan", "hMerge", "vMerge"):
                pos = k + 1
        tcpr.insert(pos, b)
    b.append(etree.fromstring(f'<root xmlns:w="{W}">{border(side, sz)}</root>')[0])


def text_em(txt, size_ratio=1.0):
    """估算一段文字在表格字号下的宽度（以 em 计）：全角字符 1 em，半角约 0.52 em。"""
    em = 0.0
    for ch in txt:
        o = ord(ch)
        em += 1.0 if (o >= 0x2E80 or 0xFF00 <= o <= 0xFFEF or ch in "“”‘’—") else 0.52
    return em * size_ratio


def set_column_widths(tbl, rows):
    """按内容估算列宽，再把剩余宽度平均分给各列，使表格与版心同宽。"""
    ncol = max(len(r.findall("w:tc", NS)) for r in rows)
    need = [0.0] * ncol
    for r in rows:
        for j, tc in enumerate(r.findall("w:tc", NS)):
            txt = "".join(t.text or "" for t in tc.iter(q("w:t")))
            need[j] = max(need[j], text_em(txt) * 180 + 2 * 113 + 80)   # 9pt = 180 twip/em
    total = sum(need)
    if total > TEXT_W:
        widths = [w * TEXT_W / total for w in need]
    else:
        widths = [w + (TEXT_W - total) / ncol for w in need]
    widths = [int(w) for w in widths]
    widths[-1] += TEXT_W - sum(widths)
    grid = tbl.find("w:tblGrid", NS)
    for c in list(grid):
        grid.remove(c)
    for w in widths:
        gc = etree.SubElement(grid, q("w:gridCol")); gc.set(q("w:w"), str(w))
    for r in rows:
        for j, tc in enumerate(r.findall("w:tc", NS)):
            tcpr = tc.find("w:tcPr", NS)
            if tcpr is None:
                tcpr = etree.Element(q("w:tcPr")); tc.insert(0, tcpr)
            tcw = tcpr.find("w:tcW", NS)
            if tcw is None:
                tcw = etree.Element(q("w:tcW")); tcpr.insert(0, tcw)
            tcw.set(q("w:w"), str(widths[j])); tcw.set(q("w:type"), "dxa")
            if tcpr.find("w:vAlign", NS) is None:
                va = etree.SubElement(tcpr, q("w:vAlign")); va.set(q("w:val"), "center")


def fix_document(xml):
    s = xml.decode("utf-8")
    # 公式占位符 → 制表符
    s = s.replace(TAB, '</w:t><w:tab/><w:t xml:space="preserve">')
    # 首页作者脚注：用“*”代替自动编号
    s = re.sub(r'(<w:footnoteReference w:id="(\d+)"\s*/>)',
               r'<w:footnoteReference w:customMarkFollows="1" w:id="\2"/><w:t>*</w:t>', s)
    root = etree.fromstring(s.encode("utf-8"))
    body = root.find("w:body", NS)
    fix_math_order(root)

    # 三线表
    for k, tbl in enumerate(body.iter(q("w:tbl"))):
        tblpr = tbl.find("w:tblPr", NS)
        look = tblpr.find("w:tblLook", NS)
        for ch in list(tblpr):
            tblpr.remove(ch)
        for frag in [f'<w:tblW w:w="{TEXT_W}" w:type="dxa"/>', '<w:jc w:val="center"/>',
                     f'<w:tblBorders>{border("top", 12)}{border("bottom", 12)}</w:tblBorders>',
                     '<w:tblLayout w:type="fixed"/>',
                     '<w:tblCellMar><w:left w:w="113" w:type="dxa"/><w:right w:w="113" w:type="dxa"/></w:tblCellMar>']:
            tblpr.append(etree.fromstring(f'<root xmlns:w="{W}">{frag}</root>')[0])
        if look is not None:
            tblpr.append(look)
        rows = tbl.findall("w:tr", NS)
        for tc in rows[0].findall("w:tc", NS):
            set_cell_border(tc, "bottom", 6)
        if k == 3:   # 表4：固定效应区块与样本量区块前加细线
            for r in (27, 32):
                for tc in rows[r].findall("w:tc", NS):
                    set_cell_border(tc, "top", 4)
        set_column_widths(tbl, rows)
        for tr in rows:
            trpr = tr.find("w:trPr", NS)
            if trpr is None:
                trpr = etree.Element(q("w:trPr")); tr.insert(0, trpr)
            if trpr.find("w:cantSplit", NS) is None:
                trpr.insert(0, etree.Element(q("w:cantSplit")))
        # 表内最后一行不再“与下段同页”，以免表注被推到下一页
        for p in rows[-1].iter(q("w:p")):
            ppr = p.find("w:pPr", NS)
            if ppr is not None:
                kn = etree.Element(q("w:keepNext")); kn.set(q("w:val"), "0")
                ps = ppr.find("w:pStyle", NS)
                ppr.insert(list(ppr).index(ps) + 1 if ps is not None else 0, kn)

    # “参考文献”标题居中
    for p in body.iter(q("w:p")):
        txt = "".join(p.itertext()).strip()
        ps = p.find("w:pPr/w:pStyle", NS)
        if ps is not None and ps.get(q("w:val")) == "Heading1" and txt == "参考文献":
            ppr = p.find("w:pPr", NS)
            jc = etree.Element(q("w:jc")); jc.set(q("w:val"), "center")
            ppr.append(jc)
            # 英文题目前分页更清晰：不分页，保持与 PDF 一致

    # 页面设置、页眉页脚
    old = body.find("w:sectPr", NS)
    if old is not None:
        body.remove(old)
    R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    sect = etree.fromstring(
        f'<w:sectPr xmlns:w="{W}" xmlns:r="{R}">'
        '<w:headerReference w:type="default" r:id="rIdHdrRun"/>'
        '<w:headerReference w:type="first" r:id="rIdHdrFirst"/>'
        '<w:footerReference w:type="default" r:id="rIdFtrPage"/>'
        '<w:footerReference w:type="first" r:id="rIdFtrPage"/>'
        '<w:pgSz w:w="11906" w:h="16838"/>'
        '<w:pgMar w:top="1418" w:right="1418" w:bottom="1247" w:left="1418" w:header="851" w:footer="709" w:gutter="0"/>'
        '<w:cols w:space="425"/><w:titlePg/><w:docGrid w:linePitch="312"/></w:sectPr>')
    body.append(sect)
    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


def fix_footnotes(xml):
    s = xml.decode("utf-8")
    s = re.sub(r"<w:footnoteRef\s*/>", "<w:t>*</w:t>", s)
    root = etree.fromstring(s.encode("utf-8"))
    fix_math_order(root)
    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


HDR_NS = ('xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
          'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"')
HEADER_RUN = (f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:hdr {HDR_NS}><w:p><w:pPr>'
              f'<w:pBdr>{border("bottom", 6)}</w:pBdr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/>'
              '<w:ind w:firstLineChars="0" w:firstLine="0"/><w:jc w:val="center"/></w:pPr>'
              f'<w:r><w:rPr>{fonts(SONG)}<w:sz w:val="16"/><w:szCs w:val="16"/></w:rPr><w:t>{RUNNING_HEAD}</w:t></w:r>'
              '</w:p></w:hdr>')
HEADER_FIRST = (f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:hdr {HDR_NS}><w:p><w:pPr>'
                '<w:ind w:firstLineChars="0" w:firstLine="0"/></w:pPr></w:p></w:hdr>')
FOOTER = (f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:ftr {HDR_NS}><w:p><w:pPr>'
          '<w:ind w:firstLineChars="0" w:firstLine="0"/><w:jc w:val="center"/></w:pPr>'
          f'<w:r><w:rPr>{fonts(SONG)}<w:sz w:val="18"/></w:rPr><w:fldChar w:fldCharType="begin"/></w:r>'
          f'<w:r><w:rPr>{fonts(SONG)}<w:sz w:val="18"/></w:rPr><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r>'
          f'<w:r><w:rPr>{fonts(SONG)}<w:sz w:val="18"/></w:rPr><w:fldChar w:fldCharType="separate"/></w:r>'
          f'<w:r><w:rPr>{fonts(SONG)}<w:sz w:val="18"/></w:rPr><w:t>1</w:t></w:r>'
          f'<w:r><w:rPr>{fonts(SONG)}<w:sz w:val="18"/></w:rPr><w:fldChar w:fldCharType="end"/></w:r>'
          '</w:p></w:ftr>')
HF_TYPE = {"header": "application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml",
           "footer": "application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"}
REL_T = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/"


def main():
    md = preprocess(open(SRC, encoding="utf-8").read())
    with tempfile.TemporaryDirectory() as td:
        tmp_md = os.path.join(td, "paper_docx.md")
        raw = os.path.join(td, "raw.docx")
        open(tmp_md, "w", encoding="utf-8").write(md)
        subprocess.run(["pandoc", tmp_md, "-f", "markdown", "-t", "docx", "-o", raw,
                        "--resource-path", HERE, "--metadata", "lang=zh-CN"], check=True, cwd=HERE)
        zin = zipfile.ZipFile(raw)
        names = zin.namelist()
        tmp_out = OUT + ".tmp"
        with zipfile.ZipFile(tmp_out, "w", zipfile.ZIP_DEFLATED) as zout:
            for n in names:
                if n.endswith("/"):
                    continue
                data = zin.read(n)
                if n == "word/styles.xml":
                    data = fix_styles(data)
                elif n == "word/document.xml":
                    data = fix_document(data)
                elif n == "word/footnotes.xml":
                    data = fix_footnotes(data)
                elif n == "word/settings.xml":
                    data = fix_settings(data)
                elif n == "word/numbering.xml":
                    data = fix_numbering(data)
                elif n == "word/_rels/document.xml.rels":
                    s = data.decode("utf-8")
                    s = re.sub(r'<Relationship [^>]*Type="[^"]*/(header|footer)"[^>]*/>', "", s)
                    add = (f'<Relationship Id="rIdHdrRun" Type="{REL_T}header" Target="header_run.xml"/>'
                           f'<Relationship Id="rIdHdrFirst" Type="{REL_T}header" Target="header_first.xml"/>'
                           f'<Relationship Id="rIdFtrPage" Type="{REL_T}footer" Target="footer_page.xml"/>')
                    data = s.replace("</Relationships>", add + "</Relationships>").encode("utf-8")
                elif n == "[Content_Types].xml":
                    s = data.decode("utf-8")
                    add = "".join(f'<Override PartName="/word/{f}" ContentType="{HF_TYPE[t]}"/>'
                                  for f, t in [("header_run.xml", "header"), ("header_first.xml", "header"),
                                               ("footer_page.xml", "footer")])
                    if 'Extension="png"' not in s:
                        add += '<Default Extension="png" ContentType="image/png"/>'
                    data = s.replace("</Types>", add + "</Types>").encode("utf-8")
                elif n == "docProps/core.xml":
                    s = data.decode("utf-8")
                    s = re.sub(r"<dc:title>.*?</dc:title>", "", s)
                    s = s.replace("</cp:coreProperties>",
                                  "<dc:title>地铁、城区与房龄如何被定价？</dc:title></cp:coreProperties>")
                    data = s.encode("utf-8")
                zout.writestr(n, data)
            zout.writestr("word/header_run.xml", HEADER_RUN)
            zout.writestr("word/header_first.xml", HEADER_FIRST)
            zout.writestr("word/footer_page.xml", FOOTER)
        os.replace(tmp_out, OUT)
    print("wrote", OUT)


if __name__ == "__main__":
    sys.exit(main())
