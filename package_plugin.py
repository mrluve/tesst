# -*- coding: utf-8 -*-
"""打包 Dify 插件为 .difypkg(zip,manifest 在根目录,正斜杠路径)。"""
import os
import zipfile

SRC = r"C:\Users\mrluv\Desktop\dify优化\cms-docx-fill"
OUT = r"C:\Users\mrluv\Desktop\dify优化\cms_docx_fill-0.1.5.difypkg"

EXCLUDE = {"test_rich_template.docx", ".git", "__pycache__"}

if os.path.exists(OUT):
    os.remove(OUT)

with zipfile.ZipFile(OUT, "w", zipfile.ZIP_DEFLATED) as z:
    for root, dirs, files in os.walk(SRC):
        dirs[:] = [d for d in dirs if d not in EXCLUDE]
        for fn in files:
            if fn in EXCLUDE:
                continue
            full = os.path.join(root, fn)
            rel = os.path.relpath(full, SRC).replace("\\", "/")
            z.write(full, rel)

with zipfile.ZipFile(OUT) as z:
    names = z.namelist()
    print("package:", OUT)
    print("entries:", len(names))
    for n in names:
        print(" -", n)
    print("manifest head:", z.read("manifest.yaml")[:60])
