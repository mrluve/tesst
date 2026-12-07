# -*- coding: utf-8 -*-
"""从 v1 备份提取旧的排版层 v3 代码块(用于快速回滚:粘贴回填充值校验节点)"""
import json, io

BASE = r"C:\Users\mrluv\Desktop\dify优化\cms-contract-draft"
with io.open(BASE + r"\versions\v1_original_workflow.json", encoding="utf-8") as f:
    draft = json.load(f)

node = next(n for n in draft["graph"]["nodes"] if n["id"] == "draftcheck")
code = node["data"]["code"]
start_marker = "    # ---- Word 排版层 v3(第四轮):完全按模板格式 ----"
end_marker = "    docx_md = _build_docx_md(doc)"
si = code.index(start_marker)
ei = code.index(end_marker) + len(end_marker)
old_block = code[si:ei]

out = BASE + r"\versions\v1_word_layer_v3_block.py"
with io.open(out, "w", encoding="utf-8") as f:
    f.write(old_block)
print("saved:", out, "len:", len(old_block))
