# -*- coding: utf-8 -*-
from .core import (
    build_docx_from_openxml_md,
    compute_line_pairs,
    fill_docx,
    is_docx_file,
    WORD_MIME,
)

__all__ = [
    "build_docx_from_openxml_md",
    "compute_line_pairs",
    "fill_docx",
    "is_docx_file",
    "WORD_MIME",
]
