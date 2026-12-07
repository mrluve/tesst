# -*- coding: utf-8 -*-
"""从 v1 备份 + 新代码块 构建 v2 备份文件(模板样式继承版)"""
import json, io

BASE = r"C:\Users\mrluv\Desktop\dify优化\cms-contract-draft"
with io.open(BASE + r"\versions\v1_original_workflow.json", encoding="utf-8") as f:
    draft = json.load(f)
with io.open(BASE + r"\new_block_v4.py", encoding="utf-8") as f:
    new_block = f.read().rstrip("\n")

node = next(n for n in draft["graph"]["nodes"] if n["id"] == "draftcheck")
code = node["data"]["code"]
start_marker = "    # ---- Word 排版层 v3(第四轮):完全按模板格式 ----"
end_marker = "    docx_md = _build_docx_md(doc)"
si = code.index(start_marker)
ei = code.index(end_marker) + len(end_marker)
node["data"]["code"] = code[:si] + new_block + code[ei:]
draft["hash"] = "c909f72c711c7a3361c346d431a69beda24f29e61be45bd0418cb4eb8acdc396"
draft["updated_at"] = 1796304112

out = BASE + r"\versions\v2_template_style_inheritance.json"
with io.open(out, "w", encoding="utf-8") as f:
    json.dump(draft, f, ensure_ascii=False, indent=2)
# 校验
with io.open(out, encoding="utf-8") as f:
    check = json.load(f)
vcode = next(n for n in check["graph"]["nodes"] if n["id"] == "draftcheck")["data"]["code"]
print("saved:", out)
print("has v4:", "Word 排版层 v4" in vcode, "| no v3:", "Word 排版层 v3" not in vcode, "| no 仿宋:", "仿宋" not in vcode)
