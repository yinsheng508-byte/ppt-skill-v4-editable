"""PDF 工具兜底：优先 poppler（pdftoppm / pdftotext），没有时用 pymupdf。两者都没有时给出可执行的修复提示。"""
from __future__ import annotations

import sys

from .validation import ValidationError


def require_pymupdf():
    try:
        import pymupdf
        return pymupdf
    except ImportError:
        py = "python" if sys.platform.startswith("win") else "python3"
        raise ValidationError(f"没有可用的 PDF 工具：请安装 pymupdf（{py} -m pip install pymupdf），"
                              "或安装 poppler（macOS：brew install poppler；Linux：apt install poppler-utils）") from None
