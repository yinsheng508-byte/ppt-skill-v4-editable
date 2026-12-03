"""content.json → 可编辑 PPTX。AI 只写 content.json，排版全部由版式组件完成。"""
from __future__ import annotations

import json
from pathlib import Path

from pptx import Presentation

from .engine import E, H, W, Ctx, apply_animations, apply_transition, set_notes
from .layouts import REGISTRY
from .transitions import resolve_slide_transition
from .validation import ValidationError

from .paths import ASSETS_DIR

THEME_DIR = ASSETS_DIR / "themes"


def load_theme(theme_id, overrides=None):
    from .themes import available_ids, theme_path
    path = theme_path(theme_id)
    if not path:
        raise ValidationError(f"主题不存在：{theme_id}（可选：{', '.join(available_ids())}）")
    theme = json.loads(path.read_text(encoding="utf-8"))
    for k, v in (overrides or {}).items():
        if isinstance(v, dict):
            theme.setdefault(k, {}).update(v)
        else:
            theme[k] = v
    return theme


def parse_pages(spec, total):
    if not spec:
        return list(range(1, total + 1))
    out = []
    for part in str(spec).split(","):
        if "-" in part:
            a, b = part.split("-")
            out += list(range(int(a), int(b) + 1))
        else:
            out.append(int(part))
    return [p for p in out if 1 <= p <= total]


def build(content, out_path, base_dir, pages=None, theme_id=None):
    deck = content.get("deck", {})
    from . import scene as scene_mod
    from .compose import T
    sc = scene_mod.load(deck)
    # by_theme：按主题覆盖 deck / 单页字段（4 封面对比时各候选可换背景、ui、字体、封面参数）
    _tid = theme_id or deck.get("theme") or sc["default_theme"]
    if (deck.get("by_theme") or {}).get(_tid):
        deck = {**deck, **deck["by_theme"][_tid]}
        content = {**content, "deck": deck}
    if any((pg.get("by_theme") or {}).get(_tid) for pg in content.get("slides", [])):
        content = {**content, "slides": [{**pg, **pg["by_theme"][_tid]} if (pg.get("by_theme") or {}).get(_tid) else pg
                                         for pg in content.get("slides", [])]}
    theme = load_theme(theme_id or deck.get("theme") or sc["default_theme"], deck.get("theme_overrides"))
    tpl = deck.get("template")
    if tpl:                                   # 模板增量模式：在用户模板上改
        from . import template as T_
        prs = T_.open_template(Path(base_dir) / tpl)
        tpl_slides = list(prs.slides)
        used = set()
        blank = T_.pick_layout(prs, deck.get("template_layout"))
    else:
        prs = Presentation()
        prs.slide_width, prs.slide_height = E(W), E(H)
        blank = prs.slide_layouts[6]
    order = []
    ctx = Ctx(prs, theme, deck, base_dir)
    from . import compose as _cp                      # 页边距 / 内容下界可按 deck 调（绘本面板留内边距）
    _cp.MX = deck.get("margin_x", 64)
    from . import engine as _eng
    _eng.EA_FONT = deck.get("font_ea")
    _cp.BOTTOM = deck.get("content_bottom", 860)
    ctx.template_mode = bool(tpl)
    ctx.scene = sc
    ctx.ty = T(ctx)
    ctx.page_kinds = {}
    slides = content.get("slides", [])
    chosen = parse_pages(pages, len(slides))
    # 章节归属：试样只排部分页时，也按全套顺序推算每页所属章节
    sec_of, cur = {}, None
    for i, pg in enumerate(slides, 1):
        if pg.get("layout") == "section" or (pg.get("layout") == "page" and pg.get("kind") == "section"):
            cur = (pg.get("number", f"{i:02d}"), pg.get("title", ""))
        sec_of[i] = cur
    for idx in chosen:
        page = slides[idx - 1]
        layout = page.get("layout", "bullets")
        ctx.slide_no = idx
        ctx.anim_steps = []
        ctx.page = page
        ctx.section = sec_of.get(idx)
        if layout == "template":
            if not tpl:
                raise ValidationError(f"第{idx}页 layout: template 需要 deck.template（模板 pptx 路径）")
            n = int(page.get("template_slide", 0))
            if not 1 <= n <= len(tpl_slides):
                raise ValidationError(f"第{idx}页 template_slide={n} 超出模板页数 {len(tpl_slides)}")
            src = tpl_slides[n - 1]
            s = src if n not in used else T_.duplicate_slide(prs, src)
            used.add(n)
            for msg in T_.fill_slide(s, page, base_dir):
                ctx.issue("template", msg)
            ctx.page_kinds[idx] = "template"
        else:
            if layout not in REGISTRY:
                raise ValidationError(f"第{idx}页版式不存在：{layout}")
            s = prs.slides.add_slide(blank)
            if tpl:   # 自绘页沿用模板版式（背景、校徽、页脚）：清掉版式自带的空占位符
                for ph in list(s.placeholders):
                    ph._element.getparent().remove(ph._element)
            REGISTRY[layout][0](ctx, s, page)
            ctx.page_kinds.setdefault(idx, "legacy:" + layout)
        order.append(s)
        if page.get("animate") != "none":
            apply_animations(s, ctx.anim_steps)
        tr_kind, tr_spd = resolve_slide_transition(deck, page, idx)
        apply_transition(s, tr_kind, tr_spd)
        set_notes(s, page.get("notes"))
        for m in page.get("manual", []):     # 规划时直接写明的人工项
            ctx.manual.append({"slide": idx, "task": m if isinstance(m, str) else m.get("task"),
                               "where": "" if isinstance(m, str) else m.get("where", ""),
                               "hint": "" if isinstance(m, str) else m.get("hint", "")})
    if tpl:
        T_.finalize(prs, order)
    out_path = Path(out_path)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    prs.save(out_path)
    return {"pptx": str(out_path), "slides": chosen, "theme": theme["id"], "scene": sc["id"], "issues": ctx.issues,
            "page_kinds": {str(k): v for k, v in ctx.page_kinds.items()},
            "manual": ctx.manual, "pending_images": ctx.pending_images}


def manual_todo_md(report, title):
    lines = [f"# {title}｜人工待办", "", "以下内容 AI 判断需要人工处理，PPT 里已留好灰色虚线占位框或已标注。完成后可直接在 PPT 里替换。", ""]
    if report["manual"]:
        lines += ["| 页码 | 待办 | 位置 | 建议 |", "|---|---|---|---|"]
        for m in sorted(report["manual"], key=lambda r: r["slide"]):
            lines.append(f"| 第{m['slide']}页 | {m['task']} | {m.get('where','')} | {m.get('hint','')} |")
    else:
        lines.append("（无人工待办）")
    if report["pending_images"]:
        lines += ["", "## 尚未放入的图片（自动流程可补）", ""]
        for m in report["pending_images"]:
            lines.append(f"- 第{m['slide']}页：{m['source']} → `{m.get('file') or '未指定文件'}`")
    if report["issues"]:
        lines += ["", "## 版面提醒", ""]
        for m in report["issues"]:
            lines.append(f"- 第{m['slide']}页：{m['msg']}")
    return "\n".join(lines) + "\n"
