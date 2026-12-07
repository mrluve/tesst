# -*- coding: utf-8 -*-
"""生成插件内置的回退基础模板 base.docx(Normal=宋体 12pt,A4 常规页边距)。"""
from docx import Document
from docx.shared import Pt
from docx.oxml.ns import qn

doc = Document()
style = doc.styles['Normal']
style.font.name = 'Calibri'
style.font.size = Pt(12)
rpr = style.element.get_or_add_rPr()
rfonts = rpr.get_or_add_rFonts()
rfonts.set(qn('w:eastAsia'), '宋体')
pPr = style.paragraph_format
pPr.line_spacing = 1.5

for sec in doc.sections:
    sec.top_margin = Pt(72)
    sec.bottom_margin = Pt(72)
    sec.left_margin = Pt(72)
    sec.right_margin = Pt(72)

doc.add_paragraph("")
doc.save(r"C:\Users\mrluv\Desktop\dify优化\cms-docx-fill\cms_docx_fill\base.docx")
print("base.docx saved")
