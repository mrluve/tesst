# -*- coding: utf-8 -*-
"""最终对比验证:v3 输出 vs 富格式模板 —— 逐项核对字体/缩进/下划线/间距/页面设置。"""
import io, zipfile
from lxml import etree as ET

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
TPL = r"C:\Users\mrluv\Desktop\dify优化\cms-contract-draft\test_rich_full_template.docx"
OUT = r"C:\Users\mrluv\Desktop\dify优化\cms-contract-draft\v3_output.docx"

def load(path):
    with zipfile.ZipFile(path) as z:
        return ET.fromstring(z.read("word/document.xml"))

def paras(root):
    body = root.find(W + "body")
    return list(body.iter(W + "p"))

def ptext(p):
    return "".join((n.text or "") for n in p.iter(W + "t"))

def ppr_key(p):
    """段落格式签名:pPr 全部属性(缩进/行距/对齐/段后等)"""
    ppr = p.find(W + "pPr")
    if ppr is None:
        return "NONE"
    return ET.tostring(ppr)

def run_sigs(p):
    """run 格式签名列表:[(rPr签名, 文本)]"""
    out = []
    for r in p.iter(W + "r"):
        rpr = r.find(W + "rPr")
        sig = ET.tostring(rpr) if rpr is not None else b"NONE"
        text = "".join((n.text or "") for n in r.iter(W + "t"))
        out.append((sig, text))
    return out

tpl_root, out_root = load(TPL), load(OUT)
tpl_ps, out_ps = paras(tpl_root), paras(out_root)
tpl_texts = [ptext(p) for p in tpl_ps]
out_texts = [ptext(p) for p in out_ps]

print(f"模板段落数: {len(tpl_ps)}, 输出段落数: {len(out_ps)} (差异 = 删除的签署行)")

# 1. 逐段对比格式签名(按文本匹配对齐)
matched = 0
fmt_mismatch = []
for i, t in enumerate(tpl_texts):
    if not t.strip():
        continue
    if t.strip() in ("甲方：苏州艾乐信息科技有限公司                    乙方： 无锡多点科技有限公司",):
        # 删除的签署行(注意模板里该行实际文本)
        try:
            j = out_texts.index(t)
            fmt_mismatch.append(("应删除却保留", t[:30]))
            continue
        except ValueError:
            print(f"[删除行确认] {t.strip()[:40]}...")
            continue
    # 找输出中对应段落(值替换后的文本在模板段落 run 里,用 run 文本交集匹配)
    found = False
    for j, ot in enumerate(out_texts):
        # 前缀匹配(字段行"甲  方："开头一致)
        if ot.startswith(t[:2]) and len(ot) > 2:
            pass
        if t[:4] == ot[:4] and len(t) > 4:
            found = True
            # 对比段落格式
            if ppr_key(tpl_ps[i]) != ppr_key(out_ps[j]):
                fmt_mismatch.append(("pPr", t[:25]))
            # 对比 run 数与 rPr 签名(文本变化但格式应一致)
            ts, os_ = run_sigs(tpl_ps[i]), run_sigs(out_ps[j])
            if len(ts) != len(os_):
                fmt_mismatch.append(("run数 %d->%d" % (len(ts), len(os_)), t[:25]))
                continue
            for (tsig, ttext), (osig, otext) in zip(ts, os_):
                if tsig != osig:
                    fmt_mismatch.append(("rPr", ttext[:20] + " -> " + otext[:20]))
            matched += 1
            break
    if not found:
        # 未按前缀找到——标题行等,直接文本相等找
        if t in out_texts:
            j = out_texts.index(t)
            if ppr_key(tpl_ps[i]) != ppr_key(out_ps[j]):
                fmt_mismatch.append(("pPr(直配)", t[:25]))
            matched += 1

print(f"\n对齐段落数: {matched}")
print(f"格式签名不匹配项: {len(fmt_mismatch)}")
for kind, detail in fmt_mismatch[:10]:
    print(f"  [{kind}] {detail}")

# 2. 关键抽查:金额行 run 结构
for p in out_ps:
    t = ptext(p)
    if "80,000" in t:
        print("\n[金额行] 文本:", t[:50])
        for sig, text in run_sigs(p):
            u = "underline" if (b'<w:u w:val="single"' in sig or b'<w:u w:val="single"/>' in sig) else "-"
            f = "黑体" if b"\xe9\xbb\x91\xe4\xbd\x93" in sig else ("\xe5\xae\x8b\xe4\xbd\x93".encode("latin1", "ignore") if False else "宋体" if "宋体".encode() in sig else "其他")
            print(f"    run: {text[:20]!r} 下划线={u}")
        break

# 3. 页面设置对比
def sect(root):
    body = root.find(W + "body")
    s = body.find(W + "sectPr")
    return ET.tostring(s)
print("\n[页面设置] 一致:", sect(tpl_root) == sect(out_root))

# 4. styles.xml 完全一致
def styles(path):
    with zipfile.ZipFile(path) as z:
        return z.read("word/styles.xml")
print("[styles.xml] 一致:", styles(TPL) == styles(OUT))

print("\n=== 对比完成 ===")
