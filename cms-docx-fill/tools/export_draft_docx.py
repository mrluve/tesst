import os
from dify_plugin import Tool
from dify_plugin.entities.tool import ToolInvokeMessage
from dify_plugin.file.file import File
from typing import Any, Generator

from cms_docx_fill import build_docx_from_openxml_md, compute_line_pairs, fill_docx, is_docx_file, WORD_MIME

_BASE_DOCX = os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "cms_docx_fill", "base.docx")


class ExportDraftDocxTool(Tool):
    """合同初稿导出:模板直填(保格式优先)+ openxml 重建回退(内容正确优先)。"""

    def _filename(self, parameters, default):
        requested = str(parameters.get("output_filename") or default).strip()
        name = os.path.basename(requested) or default
        if not name.lower().endswith(".docx"):
            name += ".docx"
        return name

    def _invoke(self, tool_parameters: dict[str, Any]) -> Generator[ToolInvokeMessage, None, None]:
        template_file = tool_parameters.get("template_file")
        skeleton_text = str(tool_parameters.get("skeleton_text") or "")
        draft_text = str(tool_parameters.get("draft_text") or "")
        md_text = str(tool_parameters.get("md_text") or "")
        output_filename = self._filename(tool_parameters, "合同初稿.docx")

        blob = None
        stats = {}

        template_is_docx = isinstance(template_file, File) and is_docx_file(template_file)
        if template_is_docx and draft_text.strip():
            try:
                pairs, deletes, structural = compute_line_pairs(skeleton_text, draft_text)
                stats["line_pairs"] = len(pairs)
                stats["line_deletes"] = len(deletes)
                stats["structural_changes"] = structural[:10]
                if pairs or deletes:
                    blob, fill_stats = fill_docx(template_file.blob, pairs, deletes)
                    stats.update(fill_stats)
                else:
                    stats["not_found"] = ["初稿与骨架无逐行差异"]
            except Exception as e:
                stats["direct_fill_error"] = str(e)[:200]
                blob = None

        if blob is None:
            # 回退:用 docx_md 的 {=openxml} 块重建,基础模板优先用用户模板(继承其样式/页面设置)
            base = None
            if template_is_docx:
                try:
                    base = template_file.blob
                except Exception:
                    base = None
            if base is None:
                with open(_BASE_DOCX, "rb") as f:
                    base = f.read()
            stats["mode"] = "fallback-rebuild"
            blob = build_docx_from_openxml_md(md_text, base)
        else:
            stats["mode"] = "direct-fill"

        yield self.create_json_message(stats)
        yield self.create_blob_message(blob=blob, meta={"mime_type": WORD_MIME, "filename": output_filename})
