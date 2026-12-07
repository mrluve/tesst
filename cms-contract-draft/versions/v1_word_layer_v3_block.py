    # ---- Word 排版层 v3(第四轮):完全按模板格式 ----
    # 字体:正文/封面 = 仿宋(run 级直接格式,同模板);表格 = 宋体(模板表内如此)
    # 下划线:仅复刻模板中真实存在的两处——"X个自然日…要求为准"条款块、增值税税率"X%",
    # 其余任何位置(含填充值、表格内)一律不加下划线(模板中均无)
    # 版式:正文 1.5 倍行距+首行缩进 2 字符;封面居中 26pt;附加页样式1标题+18pt居中副标题;
    # 表格黑粗边框(sz=8)。每元素独立 fence;首尾 HTML 注释防御围栏剥离;异常降级纯段落。

    def _xml_text(s):
        s = str(s or "")
        s = "".join(ch for ch in s if ord(ch) >= 32 or ch == chr(9))
        return s.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")

    _FANG = '<w:rFonts w:ascii="仿宋" w:eastAsia="仿宋" w:hAnsi="仿宋" w:cs="仿宋" w:hint="eastAsia"/>'
    _SONG = '<w:rFonts w:ascii="宋体" w:eastAsia="宋体" w:hAnsi="宋体" w:cs="宋体" w:hint="eastAsia"/>'
    _HINT = '<w:rFonts w:hint="eastAsia"/>'

    _U_PATTERNS = [
        re.compile(r"\s*\d+\s*个自然日[\s\S]*?要求为准\s*"),
        re.compile(r"税率([：:]?)(\s*\d+\s*%\s*)"),
    ]

    def _u_spans(text):
        spans = []
        for pat in _U_PATTERNS:
            for m in pat.finditer(text):
                s, e = m.span(m.lastindex or 0)
                if not any(s < se and st < e for st, se in spans):
                    spans.append((s, e))
        return sorted(spans)

    def _runs_xml(text, fonts=_FANG, sz=24, bold=False, underline=True):
        segs = []
        if underline:
            spans = _u_spans(text)
            if spans:
                pos = 0
                for s, e in spans:
                    if pos < s:
                        segs.append((text[pos:s], False))
                    segs.append((text[s:e], True))
                    pos = e
                if pos < len(text):
                    segs.append((text[pos:], False))
            else:
                segs = [(text, False)]
        else:
            segs = [(text, False)]
        out = []
        for seg, u in segs:
            if not seg:
                continue
            rpr = "<w:rPr>" + fonts
            if bold:
                rpr += "<w:b/>"
            if sz:
                rpr += '<w:sz w:val="%d"/><w:szCs w:val="%d"/>' % (sz, sz)
            if u:
                rpr += '<w:u w:val="single"/>'
            out.append('<w:r>%s<w:t xml:space="preserve">%s</w:t></w:r>' % (rpr + "</w:rPr>", _xml_text(seg)))
        return "".join(out)

    _FIELD_PAT = re.compile(
        r"^(甲方|乙方|丙方|委托方|受托方|地\s*址|法定代表人|授权代表|电\s*话|传\s*真|"
        r"名\s*称|纳税人识别号|统一社会信用代码|注册地址|开户银行|开户账号|开户行|"
        r"账\s*号|邮\s*编|签订日期|签订地点|合同编号)[：:].+")

    def _is_section_heading(s):
        s = str(s).strip()
        if not (0 < len(s) <= 24):
            return False
        if _FIELD_PAT.match(s):
            return False
        if re.match(r"^\d{1,3}\s*[、.．]\s*", s):
            return False
        if s.startswith("（") and not (s.endswith("：") or s.endswith(":")):
            return False
        if re.match(r"^(第[一二三四五六七八九十百零]+[条章]|附[件加表录]|（[一二三四五六七八九十]+）)", s):
            return True
        if s.endswith("：") or s.endswith(":"):
            return True
        if re.search(r"[。；;，,]", s):
            return False
        if re.fullmatch(r"[\d\s年月日/—\-–至]*", s):
            return False
        return True

    def _is_pipe_row(ln):
        s = str(ln or "").strip()
        return s.startswith("|") and s.count("|") >= 2

    def _w_p(text, jc=None, fonts=_FANG, sz=24, bold=False, indent=False, underline=True, style=None, page_break=False, line=360):
        pPr = ""
        if style:
            pPr += '<w:pStyle w:val="%s"/>' % style
        if page_break:
            pPr += "<w:pageBreakBefore/>"
        if line:
            pPr += '<w:spacing w:line="%d" w:lineRule="auto"/>' % line
        if indent:
            pPr += '<w:ind w:firstLineChars="200" w:firstLine="480"/>'
        if jc:
            pPr += '<w:jc w:val="%s"/>' % jc
        runs = _runs_xml(text, fonts, sz, bold, underline) if text else ""
        return "<w:p><w:pPr>%s</w:pPr>%s</w:p>" % (pPr, runs)

    _TBORD = "".join('<w:%s w:val="single" w:sz="8" w:space="0" w:color="000000"/>' % e
                     for e in ("top", "left", "bottom", "right", "insideH", "insideV"))

    def _tbl_cell(c, span, colw):
        tcPr = '<w:tcPr><w:tcW w:w="%d" w:type="dxa"/>' % (colw * span)
        if span > 1:
            tcPr += '<w:gridSpan w:val="%d"/>' % span
        tcPr += "</w:tcPr>"
        ps = []
        center = len(c) <= 8
        for part in re.split(r"<br\s*/?>", c):
            pPr = "<w:pPr><w:widowControl/>"
            if center:
                pPr += '<w:jc w:val="center"/>'
            pPr += "</w:pPr>"
            if part:
                ps.append("<w:p>%s%s</w:p>" % (pPr, _runs_xml(part, fonts=_SONG, sz=28, underline=False)))
            else:
                ps.append("<w:p>%s</w:p>" % pPr)
        if not ps:
            ps.append("<w:p><w:pPr><w:widowControl/></w:pPr></w:p>")
        return "<w:tc>%s%s</w:tc>" % (tcPr, "".join(ps))

    def _table_xml(pipe_lines):
        rows = []
        for ln in pipe_lines:
            s = str(ln or "").strip()
            if s.startswith("|"):
                s = s[1:]
            if s.endswith("|"):
                s = s[:-1]
            cells = [c.strip() for c in s.split("|")]
            non_empty = [c for c in cells if c]
            if non_empty and all(re.fullmatch(r"-{2,}", c) for c in non_empty):
                continue
            rows.append(cells)
        if not rows:
            return ""
        ncol = max(len(r) for r in rows)
        colw = 9533 // ncol
        x = ['<w:tbl><w:tblPr><w:tblStyle w:val="af1"/><w:tblW w:w="9533" w:type="dxa"/>'
             '<w:tblInd w:w="96" w:type="dxa"/><w:tblBorders>%s</w:tblBorders>'
             '<w:tblLayout w:type="fixed"/></w:tblPr>' % _TBORD,
             "<w:tblGrid>%s</w:tblGrid>" % "".join('<w:gridCol w:w="%d"/>' % colw for _ in range(ncol))]
        for ri, r in enumerate(rows):
            r = list(r) + [""] * (ncol - len(r))
            spans = []
            for c in r:
                if spans and spans[-1][0] == c:
                    spans[-1][1] += 1
                else:
                    spans.append([c, 1])
            total = sum(sp[1] for sp in spans)
            if total < ncol and spans:
                spans[-1][1] += ncol - total
            trPr = "<w:trPr><w:tblHeader/></w:trPr>" if ri == 0 else ""
            x.append("<w:tr>%s%s</w:tr>" % (trPr, "".join(_tbl_cell(c, sp, colw) for c, sp in spans)))
        x.append("</w:tbl>")
        return "".join(x)

    def _render_docx_parts(text):
        NLX = chr(10)
        lines = str(text or "").split(NLX)
        n = len(lines)
        out = []
        cover_end = 0
        for i in range(min(n, 30)):
            s = lines[i].strip()
            if _FIELD_PAT.match(s) or len(s) >= 30 or re.match(r"^.{0,14}[：:]\s*\S", s):
                cover_end = i
                break
        for i in range(cover_end):
            s = lines[i].strip()
            if not s:
                out.append(_w_p("", jc="center"))
            else:
                out.append(_w_p(s, jc="center", sz=52, underline=False))
        annex_start = -1
        for i in range(n - 1, -1, -1):
            s = lines[i].strip()
            if s and len(s) <= 12 and re.match(r"^附[件加表录][一二三四五六七八九十\d]*", s):
                annex_start = i
                break
        limit = annex_start if annex_start >= 0 else n
        i = cover_end
        while i < limit:
            if _is_pipe_row(lines[i]):
                j = i
                while j < n and _is_pipe_row(lines[j]):
                    j += 1
                if j - i >= 2:
                    out.append(_table_xml(lines[i:j]))
                    i = j
                    continue
            s = lines[i].strip()
            if not s:
                out.append(_w_p(""))
            elif _FIELD_PAT.match(s):
                out.append(_w_p(s))
            elif _is_section_heading(s):
                out.append(_w_p(s, bold=True, indent=True))
            else:
                out.append(_w_p(s, indent=True))
            i += 1
        if annex_start >= 0:
            i = annex_start
            while i < n and not _is_pipe_row(lines[i]):
                s = lines[i].strip()
                if s:
                    if i == annex_start:
                        out.append(_w_p(s, fonts=_HINT, sz=28, style="1", page_break=True, underline=False))
                    else:
                        out.append(_w_p(s, fonts=_HINT, sz=36, bold=True, jc="center", underline=False))
                i += 1
            j = i
            while j < n and _is_pipe_row(lines[j]):
                j += 1
            if j > i:
                out.append(_table_xml(lines[i:j]))
            i = j
            while i < n:
                s = lines[i].strip()
                if s:
                    out.append(_w_p(s, indent=True))
                i += 1
        return [p for p in out if p]

    def _build_docx_md(text):
        NLX = chr(10)
        if not str(text or "").strip():
            return ""
        try:
            parts = _render_docx_parts(text)
        except Exception:
            parts = []
            for ln in str(text or "").split(NLX):
                if ln.strip():
                    parts.append(_w_p(ln, indent=True))
                else:
                    parts.append(_w_p(""))
        if not parts:
            return ""
        fence = chr(96) * 3
        chunks = ["<!-- cms-docx -->", ""]
        for p in parts:
            chunks.append(fence + "{=openxml}")
            chunks.append(p)
            chunks.append(fence)
            chunks.append("")
        chunks.append("<!-- cms-docx-end -->")
        return NLX.join(chunks)

    docx_md = _build_docx_md(doc)