# -*- coding: utf-8 -*-
"""分析测试模板 docx 的 XML 结构（标题、正文段落的格式）"""
import zipfile, re, sys

path = r"C:\Users\mrluv\Desktop\dify优化\cms-contract-draft\test_template.docx"
with zipfile.ZipFile(path) as z:
    doc = z.read("word/document.xml").decode("utf-8")
    styles = z.read("word/styles.xml").decode("utf-8")

# 提取前几个段落
paras = re.findall(r"<w:p\b.*?</w:p>", doc, re.S)
print("=== 模板前 3 个段落 ===")
for p in paras[:3]:
    print(p[:400])
    print("---")

# docDefaults
dd = re.search(r"<w:docDefaults>.*?</w:docDefaults>", styles, re.S)
print("=== 模板 docDefaults ===")
print(dd.group(0)[:600] if dd else "None")

# Normal 样式
norm = re.search(r'<w:style [^>]*w:styleId="Normal".*?</w:style>', styles, re.S)
print("=== 模板 Normal 样式 ===")
print(norm.group(0)[:400] if norm else "None")

# sectPr
sect = re.search(r"<w:sectPr.*?</w:sectPr>", doc, re.S)
print("=== 模板 sectPr ===")
print(sect.group(0)[:500] if sect else "None")
