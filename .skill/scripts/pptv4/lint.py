"""成品检查入口（兼容旧调用）。实际规则见 checks.py。"""
from __future__ import annotations

from .checks import lint_pptx


def lint(pptx, scene=None, kinds=None):
    return lint_pptx(pptx, scene, kinds)
