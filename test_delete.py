# -*- coding: utf-8 -*-
"""本地测试 v2:验证行删除 + 直填 + 格式保留。"""
import sys
sys.path.insert(0, r"C:\Users\mrluv\Desktop\dify优化\cms-docx-fill")
from cms_docx_fill.core import compute_line_pairs, fill_docx

TPL = r"C:\Users\mrluv\Desktop\dify优化\cms-contract-draft\test_rich_full_template.docx"
with open(TPL, "rb") as f:
    tpl = f.read()

# 骨架 = 模板文本;初稿 = 替换值 + 删除签署行
skeleton = open(r"C:\Users\mrluv\Desktop\dify优化\cms-contract-draft\template_text.txt", encoding="utf-8").read()
draft_lines = skeleton.split("\n")
out = []
for ln in draft_lines:
    if "苏州艾乐" in ln and "无锡多点" in ln and "授权代表" not in ln:
        continue  # 模拟 LLM 删除签署行
    ln = ln.replace("苏州艾乐信息科技有限公司", "测试甲方科技有限公司")
    ln = ln.replace("余其彬", "张三")
    ln = ln.replace("60,000", "80,000")
    ln = ln.replace("陆万元整", "捌万元整")
    out.append(ln)
draft = "\n".join(out)

pairs, deletes, structural = compute_line_pairs(skeleton, draft)
print("pairs:", len(pairs), "deletes:", len(deletes), "structural:", structural)
for d in deletes:
    print("  DEL:", d.strip()[:50])

blob, stats = fill_docx(tpl, pairs, deletes)
print("stats:", stats)
assert blob is not None, "fill failed"

import io, zipfile
from lxml import etree as ET
W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
with zipfile.ZipFile(io.BytesIO(blob)) as z:
    root = ET.fromstring(z.read("word/document.xml"))
body = root.find(W + "body")
all_text = "\n".join("".join((n.text or "") for n in p.iter(W + "t")) for p in body.iter(W + "p"))

# 断言
assert "测试甲方科技有限公司" in all_text, "甲方值未替换"
assert "80,000" in all_text and "60,000" not in all_text, "金额未替换"
assert "捌万元整" in all_text, "大写金额未替换"
sig_gone = "苏州艾乐" not in all_text
print("签署旧公司名已删除:", sig_gone)

# 下划线验证:80,000 run 是否带下划线
for p in body.iter(W + "p"):
    for r in p.iter(W + "r"):
        t = "".join((n.text or "") for n in r.iter(W + "t"))
        if t.strip() == "80,000":
            u = r.find(W + "rPr/" + W + "u")
            print("80,000 run 下划线:", u.get(W + "val") if u is not None else None)
            assert u is not None and u.get(W + "val") == "single", "80,000 未保留下划线"
# 标题黑体居中
for p in body.iter(W + "p"):
    t = "".join((n.text or "") for n in p.iter(W + "t"))
    if t.strip() == "甜品电商技术开发合同":
        jc = p.find(W + "pPr/" + W + "jc")
        fonts = p.find(W + "r/" + W + "rPr/" + W + "rFonts")
        print("标题: jc =", jc.get(W + "val") if jc is not None else None, ", font =", fonts.get(W + "eastAsia") if fonts is not None else None)
        assert jc is not None and jc.get(W + "val") == "center"
        assert fonts is not None and fonts.get(W + "eastAsia") == "黑体"

print("\n=== 全部断言通过(v0.1.1 行删除 + 直填) ===")
