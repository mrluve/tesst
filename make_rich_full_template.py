# -*- coding: utf-8 -*-
"""生成完整长度的富格式测试模板(走文本层提取路径,>200字符)。

格式特征(验证"字体/缩进/下划线/间距"全部保留):
- 标题:黑体 16pt 加粗 居中,段后 12pt
- 字段行(甲方/乙方/联系人/电话/邮箱/签署):值部分下划线
- 条款标题(第X条/附件X):黑体 14pt
- 长正文行:首行缩进 2 字符 + 1.5 倍行距
- 特定数值(金额)下划线
"""
import re
from docx import Document
from docx.shared import Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn

SRC = r"C:\Users\mrluv\Desktop\dify优化\cms-contract-draft\template_text.txt"
OUT = r"C:\Users\mrluv\Desktop\dify优化\cms-contract-draft\test_rich_full_template.docx"

FIELD_RE = re.compile(r"^(甲\s*方|乙\s*方|联系人|电\s*话|邮\s*箱|签署日期|签订日期|收\s*款\s*人|汇入银行|银行帐号)(：|:)")
CLAUSE_RE = re.compile(r"^(第[一二三四五六七八九十]+[条章]|附件|（[一二三四五六七八九十]+）)")

def set_font(run, name, size, bold=False, underline=False):
    run.font.name = name
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.underline = underline
    run._element.rPr.rFonts.set(qn('w:eastAsia'), name)

with open(SRC, encoding="utf-8") as f:
    lines = f.read().split("\n")

doc = Document()
style = doc.styles['Normal']
style.font.name = 'Calibri'
style.font.size = Pt(12)
style.element.get_or_add_rPr().get_or_add_rFonts().set(qn('w:eastAsia'), '宋体')

for sec in doc.sections:
    sec.top_margin = Pt(85); sec.bottom_margin = Pt(85)
    sec.left_margin = Pt(99); sec.right_margin = Pt(72)

first = True
for ln in lines:
    s = ln.rstrip()
    if first and s.strip():
        # 标题
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_after = Pt(12)
        set_font(p.add_run(s.strip()), '黑体', 16, bold=True)
        first = False
        continue
    p = doc.add_paragraph()
    if not s.strip():
        continue
    if FIELD_RE.match(s.strip()):
        # 字段行:冒号前的标签不加下划线,值加下划线
        m = re.match(r"^(.*?)(：|:)(.*)$", s.strip())
        if m and m.group(3).strip():
            set_font(p.add_run(m.group(1) + m.group(2)), '宋体', 12)
            set_font(p.add_run(m.group(3)), '宋体', 12, underline=True)
        else:
            set_font(p.add_run(s), '宋体', 12)
    elif CLAUSE_RE.match(s.strip()) and len(s.strip()) < 20:
        # 条款标题:黑体 14pt
        set_font(p.add_run(s), '黑体', 14)
    elif len(s.strip()) > 30:
        # 长正文:首行缩进 2 字符 + 1.5 倍行距
        p.paragraph_format.first_line_indent = Pt(24)
        p.paragraph_format.line_spacing = 1.5
        # 金额下划线
        if "60,000" in s or "陆万元整" in s:
            parts = re.split(r"(60,000|陆万元整)", s)
            for part in parts:
                if part in ("60,000", "陆万元整"):
                    set_font(p.add_run(part), '宋体', 12, underline=True)
                elif part:
                    set_font(p.add_run(part), '宋体', 12)
        else:
            set_font(p.add_run(s), '宋体', 12)
    else:
        set_font(p.add_run(s), '宋体', 12)

doc.save(OUT)
print("saved:", OUT)
# 统计
with open(SRC, encoding="utf-8") as f:
    print("text length:", len(f.read()))
