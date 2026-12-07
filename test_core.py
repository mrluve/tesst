# -*- coding: utf-8 -*-
"""本地测试:构建含丰富格式的模板 → 直填 → 验证格式逐项保留。

模板格式特征(刻意多样,验证"字体/缩进/下划线/间距"全部保留):
- 标题:黑体 16pt 加粗 居中,段后 12pt
- 字段行:宋体 12pt,下划线空栏(＿＿＿＿ 用带下划线的 run)
- 某些正文:首行缩进 2 字符 + 1.5 倍行距
- 某些行:楷体 14pt
- 值带下划线:"30 个自然日" 下划线
"""
import io
import re
import sys
import zipfile

sys.path.insert(0, r"C:\Users\mrluv\Desktop\dify优化\cms-docx-fill")
from cms_docx_fill.core import compute_line_pairs, fill_docx
from lxml import etree as ET

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
W = "{%s}" % W_NS
W_P = W + "p"
W_R = W + "r"
W_T = W + "t"
W_RPR = W + "rPr"

# ---------- 1. 构建模板 ----------
TPL_DIR = r"C:\Users\mrluv\Desktop\dify优化\cms-docx-fill"
OUT = TPL_DIR + r"\test_rich_template.docx"

from docx import Document
from docx.shared import Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn

def set_font(run, name, size, bold=False, underline=False):
    run.font.name = name
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.underline = underline
    run._element.rPr.rFonts.set(qn('w:eastAsia'), name)

doc = Document()
style = doc.styles['Normal']
style.font.name = 'Calibri'
style.font.size = Pt(12)
style.element.get_or_add_rPr().get_or_add_rFonts().set(qn('w:eastAsia'), '宋体')

for sec in doc.sections:
    sec.top_margin = Pt(85); sec.bottom_margin = Pt(85)
    sec.left_margin = Pt(99); sec.right_margin = Pt(72)

def para():
    return doc.add_paragraph()

# 标题
p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
p.paragraph_format.space_after = Pt(12)
set_font(p.add_run("软件开发合同"), '黑体', 16, bold=True)

# 字段行(下划线空栏)
p = para(); set_font(p.add_run("甲　方："), '宋体', 12)
set_font(p.add_run("＿＿＿＿＿＿＿＿"), '宋体', 12, underline=True)
p = para(); set_font(p.add_run("乙　方："), '宋体', 12)
set_font(p.add_run("＿＿＿＿＿＿＿＿"), '宋体', 12, underline=True)

# 带缩进和 1.5 行距的正文
p = para()
p.paragraph_format.first_line_indent = Pt(24)
p.paragraph_format.line_spacing = 1.5
set_font(p.add_run("双方经友好协商，就甲方委托乙方进行系统开发事宜达成如下协议："), '宋体', 12)

# 楷体条款行
p = para(); set_font(p.add_run("第一条　开发内容与价款"), '楷体', 14, bold=True)

# 值下划线的条款
p = para(); p.paragraph_format.first_line_indent = Pt(24)
set_font(p.add_run("本合同总金额为人民币 "), '宋体', 12)
set_font(p.add_run("100,000"), '宋体', 12, underline=True)
set_font(p.add_run(" 元，乙方应于 "), '宋体', 12)
set_font(p.add_run("30"), '宋体', 12, underline=True)
set_font(p.add_run(" 个自然日内完成开发。"), '宋体', 12)

p = para(); p.paragraph_format.line_spacing = 1.5
p.paragraph_format.first_line_indent = Pt(24)
set_font(p.add_run("验收合格后甲方付清余款。"), '宋体', 12)

doc.save(OUT)
print("template saved:", OUT)

# ---------- 2. 模拟骨架与初稿 ----------
skeleton = """软件开发合同
甲　方：＿＿＿＿＿＿＿＿
乙　方：＿＿＿＿＿＿＿＿
双方经友好协商，就甲方委托乙方进行系统开发事宜达成如下协议：
第一条　开发内容与价款
本合同总金额为人民币 100,000 元，乙方应于 30 个自然日内完成开发。
验收合格后甲方付清余款。"""

draft = """软件开发合同
甲　方：测试甲方科技有限公司
乙　方：测试乙方信息技术有限公司
双方经友好协商，就甲方委托乙方进行系统开发事宜达成如下协议：
第一条　开发内容与价款
本合同总金额为人民币 80,000 元，乙方应于 45 个自然日内完成开发。
验收合格后甲方付清余款。"""

pairs, structural = compute_line_pairs(skeleton, draft)
print("\nline pairs:", len(pairs), "structural:", structural)
for old, new in pairs:
    print("  -", old.strip()[:30], "=>", new.strip()[:30])

# ---------- 3. 直填 ----------
with open(OUT, "rb") as f:
    tpl_bytes = f.read()
blob, stats = fill_docx(tpl_bytes, pairs)
print("\nfill stats:", stats)
assert blob is not None, "fill failed (not_found present)!"

# ---------- 4. 验证输出 ----------
with zipfile.ZipFile(io.BytesIO(blob)) as z:
    doc_xml = z.read("word/document.xml")
root = ET.fromstring(doc_xml)
body = root.find(W + "body")
paras = list(body.iter(W_P))

def ptext(p):
    return "".join((n.text or "") for n in p.iter(W + "t"))

def prun_info(p):
    out = []
    for r in p.iter(W + "r"):
        rpr = r.find(W + "rPr")
        info = {}
        if rpr is not None:
            fonts = rpr.find(W + "rFonts")
            if fonts is not None:
                info["eastAsia"] = fonts.get(W + "eastAsia")
            sz = rpr.find(W + "sz")
            if sz is not None:
                info["sz"] = sz.get(W + "val")
            if rpr.find(W + "b") is not None:
                info["bold"] = True
            if rpr.find(W + "u") is not None:
                info["underline"] = True
        text = "".join((n.text or "") for n in r.iter(W + "t"))
        out.append((text, info))
    return out

def ppr_info(p):
    ppr = p.find(W + "pPr")
    info = {}
    if ppr is None:
        return info
    ind = ppr.find(W + "ind")
    if ind is not None:
        info["firstLine"] = ind.get(W + "firstLine")
    sp = ppr.find(W + "spacing")
    if sp is not None:
        info["line"] = sp.get(W + "line")
        info["after"] = sp.get(W + "after")
    jc = ppr.find(W + "jc")
    if jc is not None:
        info["jc"] = jc.get(W + "val")
    return info

print("\n=== 输出文档段落(文本/格式)===")
checks = []
for p in paras:
    t = ptext(p)
    if not t.strip():
        continue
    runs = prun_info(p)
    print(f"\n段落: {t[:50]}")
    print(f"  段落格式: {ppr_info(p)}")
    for text, info in runs:
        print(f"  run: {text[:30]!r} {info}")

# 逐项断言
texts = [ptext(p) for p in paras]

def find_para(substr):
    for p in paras:
        if substr in ptext(p):
            return p
    return None

# 1) 甲方行:值应带下划线
p = find_para("甲　方：")
assert p is not None, "甲方行未找到"
runs = prun_info(p)
u_runs = [r for t, r in [(t, i) for t, i in runs] if r.get("underline")]
val_runs = [(t, i) for t, i in runs if "测试甲方" in t]
assert val_runs and val_runs[0][1].get("underline"), "甲方值未保留下划线!"
assert val_runs[0][1].get("eastAsia") == "宋体", "甲方值字体错误!"
checks.append("PASS 甲方值:宋体+下划线 ✓")

# 2) 标题格式
p = find_para("软件开发合同")
info = ppr_info(p)
assert info.get("jc") == "center", "标题未居中!"
runs = prun_info(p)
assert runs[0][1].get("eastAsia") == "黑体" and runs[0][1].get("bold") and runs[0][1].get("sz") == "32", "标题格式错误!"
checks.append("PASS 标题:黑体16pt加粗居中 ✓")

# 3) 缩进+行距
p = find_para("双方经友好协商")
info = ppr_info(p)
assert info.get("firstLine") is not None, "首行缩进丢失!"
assert info.get("line") == "360", "1.5倍行距丢失!"
checks.append("PASS 正文:首行缩进+1.5倍行距 ✓")

# 4) 金额值下划线
p = find_para("80,000")
runs = prun_info(p)
val = [(t, i) for t, i in runs if "80,000" in t]
assert val and val[0][1].get("underline"), "金额值未保留原 100,000 的下划线!"
assert "80,000" in ptext(p) and "100,000" not in ptext(p), "金额未替换!"
p2 = find_para("45 个自然日")
val2 = [(t, i) for t, i in prun_info(p2) if t.strip() == "45"]
assert val2 and val2[0][1].get("underline"), "天数 45 未保留下划线!"
checks.append("PASS 数值替换:替换进原下划线 run ✓")

# 5) 楷体条款
p = find_para("第一条")
runs = prun_info(p)
assert runs[0][1].get("eastAsia") == "楷体" and runs[0][1].get("sz") == "28", "楷体条款格式丢失!"
checks.append("PASS 楷体条款 ✓")

# 6) 页面设置保留
sect = body.find(W + "sectPr")
pgmar = sect.find(W + "pgMar") if sect is not None else None
assert pgmar is not None, "sectPr 丢失!"
checks.append(f"PASS 页面设置: top={pgmar.get(W+'top')} left={pgmar.get(W+'left')} ✓")

print("\n" + "\n".join(checks))
print("\n=== 全部断言通过 ===")
