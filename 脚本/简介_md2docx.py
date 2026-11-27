# -*- coding: utf-8 -*-
"""生成江苏版权登记件 docx：问题的分析研判与谋断过程框架 作品简介及创作过程"""
import re
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml.ns import qn

SRC = r"C:\Users\Lenovo\AppData\Roaming\Trae CN\ModularData\ai-agent\work-mode-projects\6a376a20f98dca15025dda04\QA-GPS 发布工程\发布件\江苏登记 作品简介及创作过程.md"
OUT = r"C:\Users\Lenovo\AppData\Roaming\Trae CN\ModularData\ai-agent\work-mode-projects\6a376a20f98dca15025dda04\QA-GPS 发布工程\发布件\问题的分析研判与谋断过程框架 作品简介及创作过程.docx"

TITLE = "问题的分析研判与谋断过程框架"
SUB = "作品简介及创作过程"


def set_font(run, name="宋体", size=12, bold=False):
    run.font.name = name
    run.font.size = Pt(size)
    run.font.bold = bold
    run.element.rPr.rFonts.set(qn("w:eastAsia"), name)


def body_para(doc, text, first_indent=True):
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.line_spacing_rule = WD_LINE_SPACING.ONE_POINT_FIVE
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)
    if first_indent:
        pf.first_line_indent = Pt(24)
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    r = p.add_run(text)
    set_font(r, "宋体", 12)
    return p


doc = Document()

# 页面：A4，标准页边距
sec = doc.sections[0]
sec.page_width = Cm(21.0)
sec.page_height = Cm(29.7)
sec.left_margin = Cm(3.0)
sec.right_margin = Cm(3.0)
sec.top_margin = Cm(2.54)
sec.bottom_margin = Cm(2.54)

# Normal 样式基线
normal = doc.styles["Normal"]
normal.font.name = "宋体"
normal.font.size = Pt(12)
normal.element.rPr.rFonts.set(qn("w:eastAsia"), "宋体")

# 题名
p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
p.paragraph_format.space_before = Pt(0)
p.paragraph_format.space_after = Pt(6)
r = p.add_run(TITLE)
set_font(r, "黑体", 19, bold=True)

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
p.paragraph_format.space_after = Pt(18)
r = p.add_run("——" + SUB)
set_font(r, "楷体", 14)

# 正文
raw = open(SRC, encoding="utf-8").read()
lines = raw.split("\n")
section = None
for line in lines:
    s = line.strip()
    if not s:
        continue
    if s.startswith(">") or s.startswith("---") or s.startswith("# "):
        continue
    if s.startswith("**作者**"):
        continue
    if s.startswith("## "):
        section = s[3:].strip()
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(14)
        p.paragraph_format.space_after = Pt(6)
        p.paragraph_format.line_spacing_rule = WD_LINE_SPACING.ONE_POINT_FIVE
        r = p.add_run(section)
        set_font(r, "黑体", 14, bold=True)
        continue
    body_para(doc, s)

# 署名
doc.add_paragraph()
p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
p.paragraph_format.line_spacing_rule = WD_LINE_SPACING.ONE_POINT_FIVE
r = p.add_run("作者：邵寿鹏（笔名：魔法徽章，mofahuizhang）")
set_font(r, "宋体", 12)

doc.save(OUT)

# 复核
d2 = Document(OUT)
txt = "".join(x.text for x in d2.paragraphs)
core = re.sub(r"\s", "", txt)
core = core.replace(TITLE + "——" + SUB, "")
core = core.replace("作品简介", "").replace("创作过程", "")
core = core.replace("作者：邵寿鹏（笔名：魔法徽章，mofahuizhang）", "")
print("已生成:", OUT)
print("段落数:", len(d2.paragraphs))
print("全文字符(含标题署名):", len(re.sub(r"\s", "", txt)))
print("正文净字符(含标点):", len(core))
print("正文汉字数:", len(re.findall(r"[\u4e00-\u9fff]", core)))
