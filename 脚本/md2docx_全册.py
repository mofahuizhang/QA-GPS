# -*- coding: utf-8 -*-
"""QA-GPS 发布稿 md -> 江苏登记用 docx（作品样本）

封面（登记名 + 副题 + 作者）→ 目录（TOC 域）→ 正文（pandoc 转 + 后处理排版）
"""
import os
import re
import subprocess
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

ROOT = r"C:\Users\Lenovo\AppData\Roaming\Trae CN\ModularData\ai-agent\work-mode-projects\6a376a20f98dca15025dda04\QA-GPS 发布工程"
SRC = os.path.join(ROOT, "QA-GPS（发布稿）.md")
TMP = os.path.join(ROOT, "_tmp")
MID = os.path.join(TMP, "mid.md")
BASE = os.path.join(TMP, "base3.docx")
OUT = os.path.join(ROOT, "发布件", "问题的分析研判与谋断过程框架（QA-GPS 全一册）.docx")

REG_NAME = "问题的分析研判与谋断过程框架"
SUBTITLE = "QA-GPS 全一册（公理-注疏体）"
AUTHOR = "邵寿鹏（笔名：魔法徽章）"

os.makedirs(TMP, exist_ok=True)

# ============ 1. 预处理 md ============
raw = open(SRC, encoding="utf-8-sig").read()

# 1.1 图片换 png + 定宽
raw = re.sub(
    r"!\[([^\]]*)\]\(([^)]+\.svg)\)",
    lambda m: f"![{m.group(1)}](图解/png/{os.path.splitext(os.path.basename(m.group(2)))[0]}.png){{width=14.4cm}}",
    raw,
)

# 1.2 掐掉原页首标题行与前置说明块（改由 python-docx 生成封面）
lines = raw.split("\n")
i = 0
while i < len(lines) and not lines[i].strip():
    i += 1
if lines[i].startswith("# "):
    i += 1
# 跳过空行与引用块、分隔线
while i < len(lines) and (not lines[i].strip() or lines[i].startswith(">") or lines[i].strip() == "---"):
    i += 1
body_md = "\n".join(lines[i:])

# 1.3 正文中的日期与版号痕迹清除（登记件不写创作时间）
body_md = re.sub(r"｜\*\*日期\*\*：[^｜\n]*", "", body_md)
body_md = re.sub(r"｜\s*日期：[^｜\n]*", "", body_md)
body_md = re.sub(r"｜\s*\d{4}-\d{2}-\d{2}\s*$", "", body_md, flags=re.M)
body_md = re.sub(r"(\*\*（全一册终）\*\*.*?)｜\s*\d{4}-\d{2}-\d{2}", r"\1", body_md)

open(MID, "w", encoding="utf-8").write(body_md)

# ============ 2. pandoc ============
res = subprocess.run(
    ["pandoc", MID, "-f", "markdown+pipe_tables+backtick_code_blocks",
     "-t", "docx", "-o", BASE, "--resource-path", ROOT],
    capture_output=True, text=True, encoding="utf-8",
)
if res.stderr.strip():
    print("[pandoc]", res.stderr.strip()[:600])

doc = Document(BASE)

# ============ 3. 工具 ============
def set_run_font(run, name="宋体", size=None, bold=None, color=None):
    run.font.name = name
    if size is not None:
        run.font.size = Pt(size)
    if bold is not None:
        run.font.bold = bold
    if color is not None:
        run.font.color.rgb = color
    rPr = run._element.get_or_add_rPr()
    rF = rPr.find(qn("w:rFonts"))
    if rF is None:
        rF = OxmlElement("w:rFonts")
        rPr.insert(0, rF)
    for a in ("w:ascii", "w:hAnsi", "w:eastAsia", "w:cs"):
        rF.set(qn(a), name)


def np_(p, line=1.5, before=0, after=0, indent=None, align=None, keep=False):
    pf = p.paragraph_format
    if line == 1.5:
        pf.line_spacing_rule = WD_LINE_SPACING.ONE_POINT_FIVE
    else:
        pf.line_spacing = line
    pf.space_before = Pt(before)
    pf.space_after = Pt(after)
    if indent is not None:
        pf.first_line_indent = Pt(indent)
    if align is not None:
        p.alignment = align
    if keep:
        pf.keep_with_next = True


def para_shading(p, fill="F7F6F3", color="D5D1C8"):
    pPr = p._p.get_or_add_pPr()
    for tag in ("w:shd", "w:pBdr"):
        for old in pPr.findall(qn(tag)):
            pPr.remove(old)
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), fill)
    pPr.append(shd)
    bdr = OxmlElement("w:pBdr")
    for edge in ("top", "left", "bottom", "right"):
        el = OxmlElement(f"w:{edge}")
        el.set(qn("w:val"), "single")
        el.set(qn("w:sz"), "4")
        el.set(qn("w:space"), "5")
        el.set(qn("w:color"), color)
        bdr.append(el)
    pPr.append(bdr)


# ============ 4. 页面与样式 ============
sec = doc.sections[0]
sec.page_width = Cm(21.0)
sec.page_height = Cm(29.7)
sec.left_margin = Cm(3.0)
sec.right_margin = Cm(3.0)
sec.top_margin = Cm(2.54)
sec.bottom_margin = Cm(2.54)
sec.footer_distance = Cm(1.5)

# 关闭标点悬挂（悬挂标点会让行尾标点溢出版心）；写在 docDefaults 里全局生效
try:
    styles_el = doc.styles.element
    dd = styles_el.find(qn("w:docDefaults"))
    pprd = dd.find(qn("w:pPrDefault"))
    if pprd is None:
        pprd = OxmlElement("w:pPrDefault")
        dd.append(pprd)
    ppr = pprd.find(qn("w:pPr"))
    if ppr is None:
        ppr = OxmlElement("w:pPr")
        pprd.append(ppr)
    for tag in ("w:overflowPunct", "w:kinsoku"):
        for old in ppr.findall(qn(tag)):
            ppr.remove(old)
    op = OxmlElement("w:overflowPunct")
    op.set(qn("w:val"), "false")
    ppr.append(op)
    kk = OxmlElement("w:kinsoku")
    kk.set(qn("w:val"), "true")
    ppr.append(kk)
except Exception as e:
    print("docDefaults 设置跳过:", e)

nm = doc.styles["Normal"]
nm.font.name = "宋体"
nm.font.size = Pt(12)
rpr = nm.element.get_or_add_rPr()
rf = rpr.find(qn("w:rFonts"))
if rf is None:
    rf = OxmlElement("w:rFonts")
    rpr.insert(0, rf)
for a in ("w:ascii", "w:hAnsi", "w:eastAsia", "w:cs"):
    rf.set(qn(a), "宋体")

# 行内代码样式
try:
    vc = doc.styles["Verbatim Char"]
    vc.font.name = "Consolas"
    vc.font.size = Pt(10.5)
    vr = vc.element.get_or_add_rPr()
    vf = vr.find(qn("w:rFonts"))
    if vf is None:
        vf = OxmlElement("w:rFonts")
        vr.insert(0, vf)
    vf.set(qn("w:ascii"), "Consolas")
    vf.set(qn("w:hAnsi"), "Consolas")
    vf.set(qn("w:eastAsia"), "宋体")
except KeyError:
    pass

# ============ 5. 段落排版 ============
HEAD = {1: (18, 0, 14), 2: (14.5, 16, 8), 3: (12.5, 12, 6), 4: (12, 10, 5)}
first_h1 = True
to_delete = []

for p in doc.paragraphs:
    st = p.style.name
    txt = p.text.strip()

    if st == "Heading 1":
        size, bf, af = HEAD[1]
        if not first_h1 and p._p.getprevious() is not None:
            p.paragraph_format.page_break_before = True
        first_h1 = False
        np_(p, 1.5, bf, af, None, WD_ALIGN_PARAGRAPH.CENTER, keep=True)
        for r in p.runs:
            set_run_font(r, "黑体", size, True)
        pPr = p._p.get_or_add_pPr()
        bdr = OxmlElement("w:pBdr")
        bot = OxmlElement("w:bottom")
        bot.set(qn("w:val"), "single")
        bot.set(qn("w:sz"), "8")
        bot.set(qn("w:space"), "6")
        bot.set(qn("w:color"), "999999")
        bdr.append(bot)
        pPr.append(bdr)

    elif st == "Heading 2":
        s, bf, af = HEAD[2]
        np_(p, 1.5, bf, af, None, WD_ALIGN_PARAGRAPH.LEFT, keep=True)
        for r in p.runs:
            set_run_font(r, "黑体", s, True)

    elif st in ("Heading 3", "Heading 4", "Heading 5", "Heading 6"):
        s, bf, af = HEAD[3]
        np_(p, 1.5, bf, af, None, WD_ALIGN_PARAGRAPH.LEFT, keep=True)
        for r in p.runs:
            set_run_font(r, "黑体", s, True)

    elif st == "Block Text":
        pf = p.paragraph_format
        pf.left_indent = Cm(0.55)
        pf.right_indent = Cm(0.2)
        np_(p, 1.35, 4, 4, None, WD_ALIGN_PARAGRAPH.JUSTIFY)
        for r in p.runs:
            iscode = r.style is not None and r.style.name == "Verbatim Char"
            set_run_font(r, "Consolas" if iscode else "楷体", 10 if iscode else 11, r.bold)

    elif st == "Source Code":
        pf = p.paragraph_format
        pf.left_indent = Cm(0.25)
        pf.right_indent = Cm(0.25)
        np_(p, 1.05, 5, 5, None, WD_ALIGN_PARAGRAPH.LEFT)
        for r in p.runs:
            set_run_font(r, "Consolas", 9.5)
        para_shading(p)

    elif st == "Image Caption":
        to_delete.append(p)

    elif st == "Captioned Figure":
        np_(p, 1.0, 10, 2, None, WD_ALIGN_PARAGRAPH.CENTER, keep=True)
        for r in p.runs:
            set_run_font(r, "宋体", 10.5)

    elif st == "Compact":
        np_(p, 1.4, 1, 1, None, WD_ALIGN_PARAGRAPH.JUSTIFY)
        for r in p.runs:
            iscode = r.style is not None and r.style.name == "Verbatim Char"
            set_run_font(r, "Consolas" if iscode else "宋体", 10.5 if iscode else 11.5, r.bold)

    else:
        if not txt:
            to_delete.append(p)
            continue
        np_(p, 1.5, 0, 0, 24, WD_ALIGN_PARAGRAPH.JUSTIFY)
        for r in p.runs:
            iscode = r.style is not None and r.style.name == "Verbatim Char"
            set_run_font(r, "Consolas" if iscode else "宋体", 10.5 if iscode else 12, r.bold)

for p in to_delete:
    el = p._p
    if el.getparent() is not None:
        el.getparent().remove(el)

# ============ 6. 表格 ============
def cell_border(cell, sz=4, color="A6A6A6"):
    tcPr = cell._tc.get_or_add_tcPr()
    for old in tcPr.findall(qn("w:tcBorders")):
        tcPr.remove(old)
    b = OxmlElement("w:tcBorders")
    for edge in ("top", "left", "bottom", "right"):
        e = OxmlElement(f"w:{edge}")
        e.set(qn("w:val"), "single")
        e.set(qn("w:sz"), str(sz))
        e.set(qn("w:space"), "0")
        e.set(qn("w:color"), color)
        b.append(e)
    tcPr.append(b)


def cell_shade(cell, color="F2F1EE"):
    tcPr = cell._tc.get_or_add_tcPr()
    for old in tcPr.findall(qn("w:shd")):
        tcPr.remove(old)
    s = OxmlElement("w:shd")
    s.set(qn("w:val"), "clear")
    s.set(qn("w:color"), "auto")
    s.set(qn("w:fill"), color)
    tcPr.append(s)


def cell_margin(cell):
    tcPr = cell._tc.get_or_add_tcPr()
    for old in tcPr.findall(qn("w:tcMar")):
        tcPr.remove(old)
    m = OxmlElement("w:tcMar")
    for side in ("top", "left", "bottom", "right"):
        e = OxmlElement(f"w:{side}")
        e.set(qn("w:w"), "68" if side in ("left", "right") else "28")
        e.set(qn("w:type"), "dxa")
        m.append(e)
    tcPr.append(m)


AVAIL = 15.0
for tb in doc.tables:
    tb.alignment = WD_TABLE_ALIGNMENT.CENTER
    tb.autofit = False
    n = len(tb.columns)

    # 表宽改为固定值（pandoc 默认 pct，会压住列宽设置）
    tblPr = tb._tbl.tblPr
    for old in tblPr.findall(qn("w:tblW")):
        tblPr.remove(old)
    tblW = OxmlElement("w:tblW")
    tblW.set(qn("w:w"), str(int(AVAIL * 567)))
    tblW.set(qn("w:type"), "dxa")
    tblPr.append(tblW)
    for old in tblPr.findall(qn("w:tblInd")):
        tblPr.remove(old)
    ind = OxmlElement("w:tblInd")
    ind.set(qn("w:w"), "0")
    ind.set(qn("w:type"), "dxa")
    tblPr.append(ind)
    # 固定布局，不自动撑宽
    for old in tblPr.findall(qn("w:tblLayout")):
        tblPr.remove(old)
    lay = OxmlElement("w:tblLayout")
    lay.set(qn("w:type"), "fixed")
    tblPr.append(lay)

    # 表头跨页重复
    trPr = tb.rows[0]._tr.get_or_add_trPr()
    th = OxmlElement("w:tblHeader")
    th.set(qn("w:val"), "true")
    trPr.append(th)

    if n == 2:
        widths = [4.0, 11.0]
    elif n == 3:
        widths = [3.2, 4.3, 7.5]
    else:
        widths = [AVAIL / n] * n
    # 列宽走 tblGrid，逐列写 dxa
    grid = tb._tbl.find(qn("w:tblGrid"))
    if grid is not None:
        for gc, w in zip(grid.findall(qn("w:gridCol")), widths):
            gc.set(qn("w:w"), str(int(w * 567)))
    for j, w in enumerate(widths):
        tb.columns[j].width = Cm(w)

    fs = 9 if n <= 4 else (8.5 if n <= 6 else 8)
    for ri, row in enumerate(tb.rows):
        for ci, cell in enumerate(row.cells):
            cell_border(cell)
            cell_margin(cell)
            if ci < len(widths):
                cell.width = Cm(widths[ci])
            if ri == 0:
                cell_shade(cell)
            for p in cell.paragraphs:
                pf = p.paragraph_format
                pf.space_before = Pt(2.5)
                pf.space_after = Pt(2.5)
                pf.line_spacing = 1.12
                pf.first_line_indent = Pt(0)
                p.alignment = WD_ALIGN_PARAGRAPH.LEFT
                for r in p.runs:
                    iscode = r.style is not None and r.style.name == "Verbatim Char"
                    set_run_font(r, "Consolas" if iscode else "宋体", fs, bold=(ri == 0))
        # 行不跨页
        trPr2 = row._tr.get_or_add_trPr()
        cs = OxmlElement("w:cantSplit")
        trPr2.append(cs)

# ============ 7. 封面与目录 ============
body = doc.element.body
kids = list(body)
first_content = kids[0]


def mk_para(text, font, size, bold=False, align=WD_ALIGN_PARAGRAPH.CENTER,
            before=0, after=0, line=1.5, indent=None):
    p = doc.add_paragraph()
    np_(p, line, before, after, indent, align)
    if text:
        r = p.add_run(text)
        set_run_font(r, font, size, bold)
    # 从 body 末尾挪到指定位置
    body.remove(p._p)
    return p


# 封面块（顺序：题名、副题、空、说明、空、作者）
cover = []
p = mk_para("", "宋体", 12, before=0, after=0)
p.paragraph_format.space_before = Pt(96)
cover.append(p)

cover.append(mk_para(REG_NAME, "黑体", 26, True, WD_ALIGN_PARAGRAPH.CENTER, 0, 10, 1.5))
cover.append(mk_para(SUBTITLE, "楷体", 14, False, WD_ALIGN_PARAGRAPH.CENTER, 0, 40, 1.5))

note = "本册为单册自含的框架稿，供外部审阅。体裁为公理-注疏体：卷首／原本／机制／注／疏／疏议／外录。"
p = doc.add_paragraph()
np_(p, 1.5, 0, 0, 0, WD_ALIGN_PARAGRAPH.JUSTIFY)
p.paragraph_format.left_indent = Cm(2.2)
p.paragraph_format.right_indent = Cm(2.2)
r = p.add_run(note)
set_run_font(r, "楷体", 11)
body.remove(p._p)
cover.append(p)

cover.append(mk_para("", "宋体", 12, after=0))
cover.append(mk_para(AUTHOR, "宋体", 12, False, WD_ALIGN_PARAGRAPH.CENTER, 0, 0, 1.5))

# 封面末分页
pb = doc.add_paragraph()
pb.paragraph_format.space_before = Pt(0)
pb.paragraph_format.space_after = Pt(0)
brk_wrap = OxmlElement("w:r")
brk = OxmlElement("w:br")
brk.set(qn("w:type"), "page")
brk_wrap.append(brk)
pb._p.append(brk_wrap)
body.remove(pb._p)
cover.append(pb)

# 目录标题
p = doc.add_paragraph()
np_(p, 1.5, 0, 18, 0, WD_ALIGN_PARAGRAPH.CENTER)
r = p.add_run("目　　录")
set_run_font(r, "黑体", 18, True)
body.remove(p._p)
cover.append(p)

# TOC 域
p = doc.add_paragraph()
np_(p, 1.4, 0, 0, 0, WD_ALIGN_PARAGRAPH.LEFT)
run = p.add_run()
f1 = OxmlElement("w:fldChar"); f1.set(qn("w:fldCharType"), "begin"); f1.set(qn("w:dirty"), "true")
it = OxmlElement("w:instrText"); it.set(qn("xml:space"), "preserve"); it.text = ' TOC \\o "1-3" \\h \\z \\u '
f2 = OxmlElement("w:fldChar"); f2.set(qn("w:fldCharType"), "separate")
t = OxmlElement("w:t"); t.text = "目录将在此生成：请全选后按 F9 更新域。"
f3 = OxmlElement("w:fldChar"); f3.set(qn("w:fldCharType"), "end")
for e in (f1, it, f2, t, f3):
    run._r.append(e)
set_run_font(run, "宋体", 11)
body.remove(p._p)
cover.append(p)

# 目录末分页
pb2 = doc.add_paragraph()
pb2.paragraph_format.space_before = Pt(0)
pb2.paragraph_format.space_after = Pt(0)
brk_wrap2 = OxmlElement("w:r")
bk2 = OxmlElement("w:br")
bk2.set(qn("w:type"), "page")
brk_wrap2.append(bk2)
pb2._p.append(brk_wrap2)
body.remove(pb2._p)
cover.append(pb2)

# 依次插到正文最前
for i, p in enumerate(cover):
    body.insert(i, p._p)

# ============ 7.5 分节：封面/目录不编页码，正文从 1 起 ============
def add_section_break(anchor_p, restart=False, fmt="decimal", start=1, footer_on=True):
    """在 anchor_p 之前插入分节符（下一页），返回新节"""
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)
    pPr = p._p.get_or_add_pPr()
    sectPr = OxmlElement("w:sectPr")
    # 复制页面设置
    for tag in ("w:pgSz", "w:pgMar", "w:cols", "w:docGrid"):
        src = sec._sectPr.find(qn(tag))
        if src is not None:
            import copy
            sectPr.append(copy.deepcopy(src))
    if restart:
        pgNum = OxmlElement("w:pgNumType")
        pgNum.set(qn("w:fmt"), fmt)
        pgNum.set(qn("w:start"), str(start))
        sectPr.append(pgNum)
    pPr.append(sectPr)
    body.remove(p._p)
    body.insert(list(body).index(anchor_p), p._p)
    return p


# 在正文第一章前插分节符（其 sectPr 定义的是「封面+目录」这一节）
ch1 = None
for p in doc.paragraphs:
    if p.style.name == "Heading 1" and p.text.strip() == "卷首":
        ch1 = p._p
        break
if ch1 is not None:
    add_section_break(ch1, restart=False)

# 正文节（文档最后一个 sectPr）设为从 1 起编号
body_sectPr = body.find(qn("w:sectPr"))
if body_sectPr is not None:
    for old in body_sectPr.findall(qn("w:pgNumType")):
        body_sectPr.remove(old)
    pn = OxmlElement("w:pgNumType")
    pn.set(qn("w:fmt"), "decimal")
    pn.set(qn("w:start"), "1")
    body_sectPr.append(pn)

# 封面节与目录节：页码不显示。做法是给前两节设不同的页脚（空）
# 简化：只保留正文节页脚有页码，前面两节页脚清空
sects = doc.sections
print("节数:", len(sects))
for idx, s in enumerate(sects):
    s.footer.is_linked_to_previous = False if idx > 0 else False
    f = s.footer
    for p in list(f.paragraphs):
        p._p.getparent().remove(p._p)
    p = f.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    if idx == len(sects) - 1:
        r = p.add_run("— ")
        set_run_font(r, "宋体", 9)
        run = p.add_run()
        a = OxmlElement("w:fldChar"); a.set(qn("w:fldCharType"), "begin")
        b = OxmlElement("w:instrText"); b.set(qn("xml:space"), "preserve"); b.text = " PAGE "
        c = OxmlElement("w:fldChar"); c.set(qn("w:fldCharType"), "end")
        for e in (a, b, c):
            run._r.append(e)
        set_run_font(run, "宋体", 9)
        r2 = p.add_run(" —")
        set_run_font(r2, "宋体", 9)

# ============ 8. 域更新 ============
st = doc.settings.element
uf = st.find(qn("w:updateFields"))
if uf is None:
    uf = OxmlElement("w:updateFields")
    st.append(uf)
uf.set(qn("w:val"), "true")

doc.save(OUT)

# ============ 9. 复核 ============
d2 = Document(OUT)
print("保存:", OUT)
print("段落:", len(d2.paragraphs), "| 表格:", len(d2.tables))
print("内嵌图片:", len(d2.element.body.findall(".//" + qn("w:drawing"))))
hs = [(p.style.name, p.text) for p in d2.paragraphs if p.style.name.startswith("Heading")]
print("标题数:", len(hs))
print("前 8:", hs[:8])
print("章标题:", [t for s, t in hs if s == "Heading 1"])
