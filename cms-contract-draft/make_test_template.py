# -*- coding: utf-8 -*-
"""构建模拟真实场景的测试模板 docx（典型中文合同样式）：
- 标题：黑体(SimHei) 16pt 加粗 居中
- 首部字段行：宋体 12pt，无缩进
- 正文：宋体 12pt，无首行缩进，单倍行距
- 签署区：宋体 12pt
刻意与现有流水线硬编码的"仿宋 12pt/1.5 倍行距/2 字符缩进/26pt 标题"不同，用于验证样式跟随效果。
"""
import sys
from docx import Document
from docx.shared import Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn

SRC = r"C:\Users\mrluv\Desktop\dify优化\cms-contract-draft\template_text.txt"
OUT = r"C:\Users\mrluv\Desktop\dify优化\cms-contract-draft\test_template.docx"

def set_font(run, name, size, bold=False):
    run.font.name = name
    run.font.size = Pt(size)
    run.font.bold = bold
    r = run._element.rPr.rFonts
    r.set(qn('w:eastAsia'), name)

with open(SRC, encoding='utf-8') as f:
    lines = f.read().split('\n')

doc = Document()
# Normal 样式：宋体 12pt 单倍行距
style = doc.styles['Normal']
style.font.name = '宋体'
style.font.size = Pt(12)
style.element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')
style.paragraph_format.line_spacing = 1.0

# 页边距设置（区别于 pandoc 默认，验证 reference-doc 页面设置继承）
for sec in doc.sections:
    sec.top_margin = Pt(85)
    sec.bottom_margin = Pt(85)
    sec.left_margin = Pt(99)   # 3.5cm 约值
    sec.right_margin = Pt(72)

first = True
for ln in lines:
    if first and ln.strip():
        # 标题：黑体 16pt 加粗 居中
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = p.add_run(ln.strip())
        set_font(run, '黑体', 16, bold=True)
        first = False
        continue
    p = doc.add_paragraph()
    run = p.add_run(ln.rstrip())
    set_font(run, '宋体', 12)

doc.save(OUT)
print("saved", OUT)
