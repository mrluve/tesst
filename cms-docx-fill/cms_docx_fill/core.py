# -*- coding: utf-8 -*-
"""CMS 合同模板直填核心。

原理:把初稿(draft)与骨架(skeleton)逐行对齐,提取变更行对;
再在模板 docx 的 XML 里定位文本与"旧行"一致的段落,把段落文本
按差异算法(difflib)替换为"新行"——只改 w:t 文本节点,段落属性
(w:pPr:缩进/间距/对齐)与 run 属性(w:rPr:字体/字号/加粗/下划线)
全部原样保留,生成文档的样式与模板 100% 一致。

任何行未命中(内容无法与初稿对齐)时返回 None,由调用方走
"docx_md openxml 重建"回退路径,保证内容正确性优先。
"""
import difflib
import io
import re
import zipfile

from lxml import etree as ET

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
W = "{%s}" % W_NS
W_T = W + "t"
W_P = W + "p"
W_R = W + "r"
XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"
WORD_MIME = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"

_PART_RE = re.compile(r"^word/(header|footer)\d*\.xml$")


# ---------- 基础工具 ----------

def _norm(s):
    return str(s or "").strip()


def _ws_key(s):
    """空白宽松键:去掉全部空白(空格/全角空格/tab),用于骨架含 \t 或空格数差异时的兜底匹配。"""
    return re.sub(r"[\s\u3000]+", "", str(s or ""))


def _parser():
    return ET.XMLParser(resolve_entities=False, no_network=True)


def _xml_bytes(root):
    return ET.tostring(root, encoding="UTF-8", xml_declaration=True)


def _is_own_node(paragraph, node):
    """node 是否为 paragraph 直属内容(排除文本框等嵌套段落里的节点)。"""
    anc = node.getparent()
    while anc is not None and anc is not paragraph:
        if anc.tag == W_P:
            return False
        anc = anc.getparent()
    return True


def _own_text_nodes(paragraph):
    return [n for n in paragraph.iter(W_T) if _is_own_node(paragraph, n)]


def _paragraph_text(paragraph):
    controls = {W + "br": "\n", W + "cr": "\n", W + "tab": "\t"}
    parts = []
    for node in paragraph.iter():
        if node.tag == W_P and node is not paragraph:
            continue
        if node.tag == W_T:
            if _is_own_node(paragraph, node):
                parts.append(node.text or "")
        elif node.tag in controls:
            parts.append(controls[node.tag])
    return "".join(parts)


def _set_text(node, text):
    node.text = text
    if text and (text[:1].isspace() or text[-1:].isspace()):
        node.set(XML_SPACE, "preserve")
    else:
        node.attrib.pop(XML_SPACE, None)


def _new_run(paragraph, text):
    """在段落末尾追加一个 run(无格式参考时使用,极少发生)。"""
    run = ET.SubElement(paragraph, W_R)
    node = ET.SubElement(run, W_T)
    _set_text(node, text)
    return run


# ---------- 运行级替换(核心:保留每个 run 的格式) ----------

def _replace_text_range(paragraph, start, end, replacement):
    """把段落文本 [start, end) 替换为 replacement,保留 run 结构与格式。"""
    nodes = _own_text_nodes(paragraph)
    if not nodes:
        _new_run(paragraph, replacement)
        return
    text = "".join(n.text or "" for n in nodes)
    if not (0 <= start <= end <= len(text)):
        raise ValueError("text range out of paragraph")
    positions = []
    offset = 0
    for node in nodes:
        value = node.text or ""
        positions.append((node, offset, offset + len(value)))
        offset += len(value)

    if start == end:
        # 纯插入:优先落在包含该位置的 run
        for node, ns, ne in positions:
            if ns < start < ne:
                rel = start - ns
                _set_text(node, (node.text or "")[:rel] + replacement + (node.text or "")[rel:])
                return
        if start == 0:
            node = nodes[0]
            _set_text(node, replacement + (node.text or ""))
            return
        for node, ns, ne in positions:
            if ne == start:
                _set_text(node, (node.text or "") + replacement)
                return
        node = nodes[-1]
        _set_text(node, (node.text or "") + replacement)
        return

    first = True
    for node, ns, ne in positions:
        if ne <= start or ns >= end:
            continue
        value = node.text or ""
        left = value[: max(0, start - ns)]
        right = value[max(0, end - ns):] if end < ne else ""
        if first:
            _set_text(node, left + replacement + right)
            first = False
        else:
            _set_text(node, left + right)


# ---------- 行级匹配(核心:段落内按 br 分行,支持多行段落) ----------

def _line_spans(p):
    """按 w:br/w:cr 把段落分行,返回 (full_text, [(start, end, line_text)])。
    start/end 基于 w:t 拼接文本的偏移(不含 br/tab 的虚拟字符),
    与 _replace_text_range 的坐标系一致。"""
    full_parts = []
    for n in _own_text_nodes(p):
        full_parts.append(n.text or "")
    full = "".join(full_parts)
    boundaries = [0]
    offset = 0
    for node in p.iter():
        if node.tag == W_P and node is not p:
            continue
        if node.tag == W_T:
            if _is_own_node(p, node):
                offset += len(node.text or "")
        elif node.tag in (W + "br", W + "cr"):
            if _is_own_node(p, node):
                boundaries.append(offset)
    boundaries.append(len(full))
    spans = []
    for i in range(len(boundaries) - 1):
        s, e = boundaries[i], boundaries[i + 1]
        spans.append((s, e, full[s:e]))
    return full, spans


def _apply_line_to_span(p, start, old_text, new_text):
    """把段落内 [start, start+len(old)) 的一行替换为 new_text,保留 run 格式。"""
    sm = difflib.SequenceMatcher(a=old_text, b=new_text, autojunk=False)
    for tag, i1, i2, j1, j2 in reversed(sm.get_opcodes()):
        if tag == "equal":
            continue
        _replace_text_range(p, start + i1, start + i2, new_text[j1:j2])


def _apply_line_to_paragraph(paragraph, new_text):
    old_text = _paragraph_text(paragraph)
    sm = difflib.SequenceMatcher(a=old_text, b=new_text, autojunk=False)
    for tag, i1, i2, j1, j2 in reversed(sm.get_opcodes()):
        if tag == "equal":
            continue
        _replace_text_range(paragraph, i1, i2, new_text[j1:j2])


# ---------- 行对齐:骨架 → 初稿 ----------

def compute_line_pairs(skeleton_text, draft_text):
    """返回 (pairs, deletes, structural):pairs 为 1:1 变更行 [(old, new)];
    deletes 为整行删除的文本;structural 为无法直填的新增行/块改写。"""
    old_lines = str(skeleton_text or "").split("\n")
    new_lines = str(draft_text or "").split("\n")
    pairs = []
    deletes = []
    structural = []
    sm = difflib.SequenceMatcher(a=old_lines, b=new_lines, autojunk=False)
    for tag, i1, i2, j1, j2 in sm.get_opcodes():
        if tag == "equal":
            continue
        if tag == "replace":
            n = min(i2 - i1, j2 - j1)
            for k in range(n):
                if old_lines[i1 + k].strip() != new_lines[j1 + k].strip():
                    pairs.append((old_lines[i1 + k], new_lines[j1 + k]))
            for line in old_lines[i1 + n:i2]:
                if line.strip():
                    deletes.append(line)
            for line in new_lines[j1 + n:j2]:
                if line.strip():
                    structural.append("新增行:" + line.strip()[:60])
        elif tag == "delete":
            for line in old_lines[i1:i2]:
                if line.strip():
                    deletes.append(line)
        elif tag == "insert":
            for line in new_lines[j1:j2]:
                if line.strip():
                    structural.append("新增行:" + line.strip()[:60])
    return pairs, deletes, structural


# ---------- 模板直填 ----------

def fill_docx(template_bytes, pairs, deletes=None):
    """把行对替换进模板,并删除初稿中已删除的整行。返回 (blob 或 None, stats)。
    None 表示有替换行未命中 → 调用方应回退,保证内容与初稿一致;
    删除行未命中仅记录告警(不影响回退判定)。"""
    deletes = [d for d in (deletes or []) if _norm(d)]
    zin = zipfile.ZipFile(io.BytesIO(template_bytes))
    infos = zin.infolist()
    entries = {info.filename: zin.read(info.filename) for info in infos}

    pending = {}
    for old, new in pairs:
        key = _norm(old)
        if key and key not in pending:
            pending[key] = new
    # 空白宽松兜底键(骨架行含 \t/空格数差异时使用)
    pending_ws = {}
    for k, v in pending.items():
        wk = _ws_key(k)
        if wk and wk not in pending_ws:
            pending_ws[wk] = (k, v)

    part_names = [n for n in entries if n == "word/document.xml" or _PART_RE.match(n)]
    replaced_keys = set()
    deleted_keys = set()
    para_total = 0
    for name in part_names:
        root = ET.fromstring(entries[name], parser=_parser())
        body = root.find(W + "body")
        containers = [body] if body is not None else [root]
        for container in containers:
            # 先收集再改(删除元素时安全)
            for p in list(container.iter(W_P)):
                para_total += 1
                key = _norm(_paragraph_text(p))
                if not key:
                    continue
                if key in deletes and key not in replaced_keys:
                    # 整行删除:移除段落(段落级删除,保留其余一切)
                    parent = p.getparent()
                    if parent is not None:
                        parent.remove(p)
                        deleted_keys.add(key)
                    continue
                # 行级 span 匹配:单行段落=1 个 span,多行段落(br 分行)=多个 span。
                # span 基于w:t 拼接文本(与 _replace_text_range 坐标一致,
                # tab/br 等 XML 元素不占字符,偏移不会错位)。
                try:
                    full, spans = _line_spans(p)
                except Exception:
                    continue
                for s, e, ltext in reversed(spans):
                    lkey = _norm(ltext)
                    if lkey and lkey in pending:
                        try:
                            _apply_line_to_span(p, s, ltext, pending[lkey])
                            replaced_keys.add(lkey)
                        except Exception:
                            pass
                        continue
                    # 空白宽松兜底:骨架行带 \t(提取时 tab 的渲染)或空格数差异时,
                    # 去掉全部空白后比对;回写时把新行里的 \t 去掉(模板中是真 tab 元素)
                    wk = _ws_key(ltext)
                    if wk and wk in pending_ws:
                        orig_key, val = pending_ws[wk]
                        if orig_key not in replaced_keys:
                            try:
                                b = re.sub(r"[\t\r\n]+", "", val)
                                _apply_line_to_span(p, s, ltext, b)
                                replaced_keys.add(orig_key)
                            except Exception:
                                pass
        entries[name] = _xml_bytes(root)

    not_found = [k for k in pending if k not in replaced_keys]
    delete_missed = [d for d in deletes if _norm(d) not in deleted_keys]
    stats = {
        "pairs": len(pending),
        "replaced": len(replaced_keys),
        "paragraphs": para_total,
        "deleted": len(deleted_keys),
        "delete_missed": delete_missed[:5],
        "not_found": not_found[:10],
    }
    if not_found:
        return None, stats

    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zout:
        for info in infos:
            zout.writestr(info.filename, entries[info.filename])
    return buf.getvalue(), stats


# ---------- 回退:从 docx_md 的 openxml 块重建 ----------

_FENCE_RE = re.compile(r"```\{=openxml\}\s*\n(.*?)\n?```", re.S)


def build_docx_from_openxml_md(md_text, base_docx_bytes):
    """回退路径:提取 docx_md 中的 {=openxml} 块,拼进基础模板的 body。
    基础模板(=用户模板 docx 或内置默认)提供 styles/sectPr 等全部样式。"""
    blocks = _FENCE_RE.findall(str(md_text or ""))
    if not blocks:
        raise ValueError("docx_md 中未找到 {=openxml} 块")
    zin = zipfile.ZipFile(io.BytesIO(base_docx_bytes))
    infos = zin.infolist()
    entries = {info.filename: zin.read(info.filename) for info in infos}
    root = ET.fromstring(entries["word/document.xml"], parser=_parser())
    body = root.find(W + "body")
    if body is None:
        raise ValueError("基础模板缺少 body")
    sect = body.find(W + "sectPr")
    for child in list(body):
        body.remove(child)
    for block in blocks:
        frag = ET.fromstring("<root xmlns:w=\"%s\">%s</root>" % (W_NS, block))
        for el in frag:
            body.append(el)
    if sect is not None:
        body.append(sect)
    entries["word/document.xml"] = _xml_bytes(root)
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zout:
        for info in infos:
            zout.writestr(info.filename, entries[info.filename])
    return buf.getvalue()


def is_docx_file(file_obj):
    """判断 Dify File 是否为 docx。"""
    try:
        ext = str(getattr(file_obj, "extension", "") or "").lower()
        if ext in (".docx", "docx"):
            return True
        mime = str(getattr(file_obj, "mime_type", "") or "").lower()
        if "wordprocessingml.document" in mime:
            return True
        name = str(getattr(file_obj, "filename", "") or "").lower()
        return name.endswith(".docx")
    except Exception:
        return False
