    # ---- Word 排版层 v4(第五轮):模板样式继承 ----
    # 正文段落零直接格式:不再硬编码任何字体/字号/行距/缩进,字体、字号、行距、
    # 页边距、页面尺寸全部继承 pandoc reference-doc(=用户上传的模板 docx)的
    # Normal/docDefaults/sectPr——生成文档的样式即模板的样式,模板换样式即跟随。
    # 仅保留三处结构性直接格式(均不指定字体/字号):
    #   1) 标题行(首个非空行,≤30字)加粗+居中——中文合同标题通行格式;
    #   2) 附件标题行(附件X)加粗+分页;
    #   3) 表格黑色边框(合同表格惯例)、短单元格居中、表宽 100% 自适应。
    # 空行输出空段落,与模板空段落行为一致;异常降级为逐行纯段落。

    def _xml_text(s):
        s = str(s or "")
        s = "".join(ch for ch in s if ord(ch) >= 32 or ch == chr(9))
        return s.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")

    def _is_pipe_row(ln):
        s = str(ln or "").strip()
        return s.startswith("|") and s.count("|") >= 2

    def _w_p(text, jc=None, bold=False, page_break=False):
        pPr = ""
        if page_break:
            pPr += "<w:pageBreakBefore/>"
        if jc:
            pPr += '<w:jc w:val="%s"/>' % jc
        rpr = "<w:rPr><w:b/></w:rPr>" if bold else ""
        t = str(text or "")
        run = '<w:r>%s<w:t xml:space="preserve">%s</w:t></w:r>' % (rpr, _xml_text(t)) if t.strip() else ""
        if pPr:
            return "<w:p><w:pPr>%s</w:pPr>%s</w:p>" % (pPr, run)
        if run:
            return "<w:p>%s</w:p>" % run
        return "<w:p/>"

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
                ps.append('<w:p>%s<w:r><w:t xml:space="preserve">%s</w:t></w:r></w:p>' % (pPr, _xml_text(part)))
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
        x = ['<w:tbl><w:tblPr><w:tblStyle w:val="af1"/><w:tblW w:w="5000" w:type="pct"/>'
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
        title_done = False
        annex_start = -1
        for i in range(n - 1, -1, -1):
            s = lines[i].strip()
            if s and len(s) <= 12 and re.match(r"^附[件加表录][一二三四五六七八九十\d]*", s):
                annex_start = i
                break
        i = 0
        while i < n:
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
            elif not title_done:
                if len(s) <= 30:
                    out.append(_w_p(s, jc="center", bold=True))
                else:
                    out.append(_w_p(s))
                title_done = True
            elif i == annex_start:
                out.append(_w_p(s, bold=True, page_break=True))
            else:
                out.append(_w_p(s))
            i += 1
        return [p for p in out if p]

    def _build_docx_md(text):
        NLX = chr(10)
        if not str(text or "").strip():
            return ""
        try:
            parts = _render_docx_parts(text)
        except Exception:
            parts = [_w_p(ln.strip()) for ln in str(text or "").split(NLX) if ln.strip()]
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