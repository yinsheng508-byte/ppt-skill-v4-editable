"""检查体系（成品 lint + 内容审计）：

1. lint_pptx(pptx, scene, kinds)  —— 看成品：越界、字号低于场景下限、真重叠（排除点击出现的答案层）、孤字、
   残留占位、模板化装饰、版面填充率 / 下部留白、邮票小图。
2. audit_content(content, scene, root) —— 看内容：标题/引导句/结论条字数、每栏要点条数与长度、强调预算、
   版式连续与种类、过渡页限额、每页有图、网络图出处、AI 味词、免责/改稿字样、医护隐私。

自动检查只是结构门槛，不能代替逐页看渲染图（见 references/quality-checklist.md）。
"""
from __future__ import annotations

import re
from pathlib import Path

from pptx import Presentation

from . import textfit as tf
from .engine import EMU_PER_PX, PT_PER_PX

W, H = 1600, 900
DECOR_BANNED = ("装饰_水印", "装饰_竖排水印", "装饰_大编号", "装饰_光晕", "装饰_引号")
OVERLAY_OK = ("答案_", "图框_", "背景_", "装饰_", "标识_", "占位_")
DISCLAIM = ["AI生成", "AI 生成", "由AI", "此处插入", "此处添加", "待补", "TODO", "xxx", "XXX", "示例文字", "请输入", "点击输入"]


def _px(v):
    return (v or 0) / EMU_PER_PX


def _anim_ids(slide):
    xml = slide._element.xml
    return set(int(x) for x in re.findall(r'spTgt spid="(\d+)"', xml))


def _iter(shapes):
    for sh in shapes:
        if sh.shape_type == 6:          # group
            yield from _iter(sh.shapes)
        else:
            yield sh


# ================================================================ 成品检查
def lint_pptx(pptx, scene=None, kinds=None):
    prs = Presentation(pptx)
    floor = (scene or {}).get("min_pt", {}).get("small", 12)
    body_floor = (scene or {}).get("min_pt", {}).get("body", 14)
    fill_min = (scene or {}).get("fill_min", 0.6)
    min_w_in = (scene or {}).get("image", {}).get("min_w_in", 2.0)
    kinds = kinds or {}
    out = []

    def add(level, no, msg):
        out.append({"slide": no, "level": level, "msg": msg})

    for no, s in enumerate(prs.slides, 1):
        kind = kinds.get(str(no), kinds.get(no, ""))
        legacy = str(kind).startswith("legacy")
        anim = _anim_ids(s)
        boxes, occ = [], set()
        for sh in _iter(s.shapes):
            x, y, w, h = _px(sh.left), _px(sh.top), _px(sh.width), _px(sh.height)
            name = sh.name or ""
            if name.startswith("占位_"):
                add("info", no, f"仍有占位框（人工待办）：{sh.text_frame.text[:24] if sh.has_text_frame else ''}")
            if name.startswith(DECOR_BANNED):
                add("warn", no, f"模板化装饰「{name}」：英文水印 / 巨大编号 / 光晕没有信息量，去掉（旧版式自带，建议改用 layout: page）")
            if (x < -2 or y < -2 or x + w > W + 2 or y + h > H + 2) and not (w >= W - 2 and h >= H - 2) \
                    and not name.startswith(("背景_", "装饰_")):
                add("error", no, f"「{name}」超出页面")
            if sh.shape_type == 13 and not name.startswith(("背景_", "标识_")) and w < min_w_in * 120 and h < min_w_in * 120 \
                    and w * h > 0 and kind == "content":
                add("warn", no, f"图片只有 {w / 120:.1f}×{h / 120:.1f} in：小图看不清，放大或删掉（场景下限 {min_w_in} in）")
            if not name.startswith(("背景_", "装饰_")) and w * h < W * H * 0.9:
                for cx in range(int(max(0, x) // 40), int(min(W, x + w) // 40) + 1):
                    for cy in range(int(max(0, y) // 40), int(min(H, y + h) // 40) + 1):
                        occ.add((cx, cy))
            if sh.has_text_frame and sh.text_frame.text.strip():
                sizes = [r.font.size.pt for p in sh.text_frame.paragraphs for r in p.runs if r.font.size and r.text.strip()]
                if sizes and min(sizes) < floor - 0.4 and not name.startswith(("标识_",)):
                    add("error" if min(sizes) < 10 else "warn", no, f"字号 {min(sizes):.0f}pt 低于场景下限 {floor}pt：「{sh.text_frame.text[:14]}」")
                txt = sh.text_frame.text
                if len(sh.text_frame.paragraphs) == 1 and sizes and w > 0 and sh.shape_type == 17:
                    size_px = max(sizes) / PT_PER_PX
                    o = tf.orphan(txt, size_px, w * 0.96)
                    if o and len(tf.wrap(txt, size_px, w * 0.96)) <= 6:
                        add("warn", no, f"孤字：末行只剩「{o.strip()}」（改写或调宽）：{txt[:16]}…")
                for k in DISCLAIM:
                    if k in txt:
                        add("error", no, f"成品里出现免责/改稿字样「{k}」：{txt[:20]}")
                if sh.shape_type == 17 and sh.shape_id not in anim and not name.startswith(OVERLAY_OK):
                    boxes.append((x, y, w, h, txt[:12]))
        for i in range(len(boxes)):
            for j in range(i + 1, len(boxes)):
                a, b = boxes[i], boxes[j]
                ix = max(0, min(a[0] + a[2], b[0] + b[2]) - max(a[0], b[0]))
                iy = max(0, min(a[1] + a[3], b[1] + b[3]) - max(a[1], b[1]))
                small = min(a[2] * a[3], b[2] * b[3]) or 1
                if ix * iy / small > 0.3:
                    add("warn", no, f"文字框重叠：「{a[4]}」与「{b[4]}」")
        if kind == "content":
            body = {(cx, cy) for cx in range(1, 39) for cy in range(3, 22)}
            ratio = len(occ & body) / len(body)
            if ratio < fill_min:
                add("warn", no, f"版面填充率 {ratio:.0%}（场景要求 ≥{fill_min:.0%}）：放大主图 / 补图 / 换版式，不要放大字号")
            low = max([cy for (_, cy) in occ] or [0]) * 40
            if low < H - 170:
                add("warn", no, f"内容只到 y={low}px，页面下部约 {H - low}px 空白")
        if legacy and kind != "legacy:full_image":
            pass
    lv = {"error": 0, "warn": 0, "info": 0}
    for p in out:
        lv[p["level"]] += 1
    return {"pptx": str(pptx), "slides": len(prs.slides), "counts": lv, "problems": out, "ok": lv["error"] == 0}


# ================================================================ 内容审计
_EMPH = re.compile(r"\*\*(.+?)\*\*")


def _walk_text(v, acc):
    if isinstance(v, str):
        acc.append(v)
    elif isinstance(v, dict):
        for k, x in v.items():
            if k in ("file", "source", "prompt", "note", "hint", "type", "layout", "kind", "preset", "url", "page_url",
                     "credit", "fit", "frame", "style", "marker", "head_style", "fill", "valign", "align", "color", "tone",
                     "purpose", "notes", "manual", "aspect", "grid", "answer_color", "label_fill", "direction", "pos", "shape",
                     "mode", "transition", "transition_speed", "theme", "scene", "scene_id", "scene_variant"):
                continue
            _walk_text(x, acc)
    elif isinstance(v, list):
        for x in v:
            _walk_text(x, acc)


def _images(v, acc):
    if isinstance(v, dict):
        if "source" in v and isinstance(v.get("source"), str) and ("file" in v or "prompt" in v or v.get("source") == "manual"):
            acc.append(v)
        for k, x in v.items():
            if k != "source":
                _images(x, acc)
    elif isinstance(v, list):
        for x in v:
            _images(x, acc)


def _components(p):
    out = []
    for name, reg in (p.get("regions") or {}).items():
        items = reg if isinstance(reg, list) else (reg or {}).get("items", [])
        for it in items or []:
            if isinstance(it, dict):
                out.append((name, it))
    for it in p.get("items", []) or []:
        if isinstance(it, dict):
            out.append(("main", it))
    return out


PII = [(re.compile(r"\d{17}[\dXx]"), "疑似身份证号"), (re.compile(r"(?<!\d)1[3-9]\d{9}(?!\d)"), "疑似手机号"),
       (re.compile(r"(住院号|病案号|ID号|门诊号)[:：]?\s*\d{4,}"), "疑似住院号/病案号"),
       (re.compile(r"(姓名|患者)[:：]\s*[一-龥]{2,3}(?![某×X＊*])"), "疑似真实姓名（改成“患者某”“张某”）"),
       (re.compile(r"\d{1,3}\s*床\s*[一-龥]{2,3}"), "床号+姓名")]


def audit_content(content, scene, root=None):
    from .transitions import SPEEDS, VALID_DECK_TRANSITIONS, VALID_SINGLE_TRANSITIONS, is_valid_transition
    errs, warns = [], []
    deck = content.get("deck", {})
    if not is_valid_transition(deck.get("transition"), allow_preset=True):
        errs.append(f"deck.transition「{deck.get('transition')}」不支持（可用套餐或动画见 ppt.py transition-list）")
    if deck.get("transition_speed") and str(deck["transition_speed"]).strip().lower() not in SPEEDS:
        errs.append(f"deck.transition_speed「{deck.get('transition_speed')}」不支持（可用：fast / med / slow）")
    sl = content.get("slides", [])
    dens = scene.get("density", {})
    max_pts = dens.get("max_points_region", 5)
    max_chars = dens.get("max_chars_point", 40)
    max_emph = dens.get("max_emph", 4)
    ai_words = scene.get("ai_words", [])
    credits = {}
    if root is not None:
        from .webimg import credits_for
        credits = credits_for(root)
    presets, n_section, kinds_used = [], 0, set()
    for i, p in enumerate(sl, 1):
        L = p.get("layout")
        if p.get("transition") and not is_valid_transition(p.get("transition"), allow_preset=True):
            errs.append(f"第{i}页 transition「{p.get('transition')}」不支持（可用值见 ppt.py transition-list）")
        if p.get("transition_speed") and str(p["transition_speed"]).strip().lower() not in SPEEDS:
            errs.append(f"第{i}页 transition_speed「{p.get('transition_speed')}」不支持（可用：fast / med / slow）")
        kind = p.get("kind", "content") if L == "page" else ("legacy:" + str(L))
        if L != "page":
            warns.append(f"第{i}页用旧版式 {L}：建议改用 layout: page（场景字号档 + 网格分区 + 组件）")
        if kind in ("section", "legacy:section"):
            n_section += 1
        if L == "page" and kind == "content":
            pr = p.get("preset", "full")
            presets.append((i, pr))
            kinds_used.add(pr + "|" + ",".join(sorted({c["type"] for _, c in _components(p) if c.get("type")})))
            t = str(p.get("title", ""))
            tl = 30 if scene["id"] == "report" else 18
            if len(tf.clean(t)) > tl:
                warns.append(f"第{i}页标题 {len(tf.clean(t))} 字 > {tl}：{t[:20]}")
            ld = p.get("lead")
            if ld:
                lt = ld if isinstance(ld, str) else ld.get("text", "")
                if len(tf.clean(lt)) > 60:
                    warns.append(f"第{i}页引导句 {len(tf.clean(lt))} 字 > 60：拆成要点或删减")
            sm = p.get("summary")
            if sm:
                st = sm if isinstance(sm, str) else sm.get("text", "")
                if len(tf.clean(st)) > 44:
                    warns.append(f"第{i}页结论条 {len(tf.clean(st))} 字 > 44（结论条只写一句话）")
            for rn, c in _components(p):
                if c.get("type") in ("bullets", "section"):
                    its = c.get("items") or []
                    if len(its) > max_pts:
                        warns.append(f"第{i}页 {rn} 要点 {len(its)} 条 > {max_pts}：拆页或合并")
                    for x in its:
                        tx = x if isinstance(x, str) else (x.get("text", "") + x.get("label", ""))
                        if len(tf.clean(tx)) > max_chars:
                            warns.append(f"第{i}页要点 {len(tf.clean(tx))} 字 > {max_chars}，一句话说不清就拆：{tf.clean(tx)[:16]}…")
                if c.get("type") == "quiz" and not c.get("answer"):
                    errs.append(f"第{i}页选择题缺 answer")
                if c.get("type") == "qa" and not c.get("a"):
                    warns.append(f"第{i}页问答缺参考答案 a")
                if c.get("type") == "blanks" and not any("{{" in str(x) for x in c.get("lines", [])):
                    warns.append(f"第{i}页挖空组件没有 {{{{答案}}}} 标记")
        texts = []
        _walk_text({k: v for k, v in p.items() if k not in ("notes", "purpose", "manual")}, texts)
        alltxt = "\n".join(texts)
        emph = sum(len(_EMPH.findall(t)) for t in texts)
        if emph > max_emph:
            warns.append(f"第{i}页强调 {emph} 处 > {max_emph}：只留最该记住的")
        for w_ in ai_words:
            if re.search(w_, alltxt):
                warns.append(f"第{i}页疑似 AI 味表达「{w_}」：改成具体说法")
        for k in DISCLAIM:
            if k in alltxt:
                errs.append(f"第{i}页出现免责/改稿字样「{k}」")
        if scene.get("pii_check"):
            for rx, why in PII:
                m = rx.search(alltxt)
                if m:
                    errs.append(f"第{i}页{why}：「{m.group(0)}」→ 去标识化")
        imgs = []
        _images(p, imgs)
        if scene.get("image", {}).get("each_page") and kind == "content" and not imgs:
            types = {c.get("type") for _, c in _components(p)}
            if not types & {"table", "chart", "tree", "chain", "steps", "timeline", "metrics"}:
                warns.append(f"第{i}页没有图（场景要求每页至少一张图或一个图形组件）：按 参考PPT → 课本 → 网络图片 → AI 的顺序补图")
        for im in imgs:
            if im.get("source") == "web" and im.get("file") and im["file"] not in credits and not (im.get("url") or im.get("credit")):
                warns.append(f"第{i}页网络图片 {Path(im['file']).name} 没有登记出处")
    # 版式连续 / 种类 / 过渡页
    run, last = 1, None
    for i, pr in presets:
        run = run + 1 if pr == last else 1
        if run >= 3:
            warns.append(f"第{i}页起同一分区预设「{pr}」连续 {run} 页：换一种图文关系")
        last = pr
    need = scene.get("min_layout_kinds", 6)
    if len(presets) >= 10 and len(kinds_used) < need:
        warns.append(f"内容页只有 {len(kinds_used)} 种版式组合（要求 ≥{need}）：换版式要换图文关系，不只是换名字")
    cap = scene.get("section_pages_max", 3)
    if n_section > cap:
        warns.append(f"过渡页 {n_section} 页 > {cap}：过渡页没有信息量，合并或删掉")
    return {"errors": errs, "warnings": warns}
