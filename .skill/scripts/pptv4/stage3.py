"""阶段3：3A 给锁定稿做动画（复用 /动画 的 inspect/apply/verify）→ 3B 逐字稿（点击标记与动画步数对齐）→ 3C 教案。
PPT 类型（deck.ppt_type）：courseware 课件 / general 常规 / template 模板，决定 3B/3C 是否需要。"""
from __future__ import annotations

import json
import re
import shutil
import zipfile
from pathlib import Path

from .json_io import read_json, write_json
from .validation import ValidationError

P_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"
CLICK_MARK = re.compile(r"[（(]\s*点击\s*[)）]")
PPT_TYPES = {"courseware": "课件类", "general": "常规PPT", "template": "模板类"}
NEEDS = {"courseware": ("script", "lesson_plan"), "general": ("script",), "template": ()}


def ppt_type(content):
    deck = content.get("deck", {})
    t = deck.get("ppt_type")
    if t:
        if t not in PPT_TYPES:
            raise ValidationError(f"deck.ppt_type「{t}」不支持（可用：{', '.join(PPT_TYPES)}）")
        return t
    from . import scene as SC
    return "courseware" if SC.scene_id(deck) == "k12" else "general"


def _locked(root, st):
    rel = (st.get("user_artifacts") or {}).get("editable_pptx")
    if not rel:
        raise ValidationError("还没有锁定稿（阶段2 全套 build 并 approve_stage2 后再做动画）")
    p = root / rel
    if not p.is_file():
        raise ValidationError(f"锁定稿不存在：{p}")
    return p


# ---------------------------------------------------------------- 点击步数（直接读 PPTX 动画时间树）
def click_counts(pptx):
    """每页点击次数 = mainSeq 里 nodeType=clickEffect 的个数（同一次点击的其余对象是 withEffect）。"""
    out = {}
    with zipfile.ZipFile(pptx) as z:
        order = _slide_order(z)
        for i, part in enumerate(order, 1):
            xml = z.read(part).decode("utf-8", "ignore")
            out[i] = len(re.findall(r'nodeType="clickEffect"', xml))
    return out


def _slide_order(z):
    from xml.etree import ElementTree as ET
    pres = ET.fromstring(z.read("ppt/presentation.xml"))
    rels = ET.fromstring(z.read("ppt/_rels/presentation.xml.rels"))
    rid2t = {r.get("Id"): r.get("Target") for r in rels}
    R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    parts = []
    for s in pres.iter(f"{{{P_NS}}}sldId"):
        t = rid2t[s.get(f"{{{R}}}id")]
        parts.append("ppt/" + t.lstrip("/").removeprefix("ppt/"))
    return parts


# ---------------------------------------------------------------- 3A 动画
def _next_task_id(root):
    base = root / "_state" / "工具任务" / "animation"
    n = 1
    while (base / f"stage3_anim_{n:02d}").exists():
        n += 1
    return f"stage3_anim_{n:02d}"


def anim_inspect(root, st, page=None):
    from .animation.task import inspect_task
    pptx = _locked(root, st)
    backup = root / "_state" / "阶段3" / "动画前备份.pptx"
    backup.parent.mkdir(parents=True, exist_ok=True)
    from .animation.reader import digest
    a = st.setdefault("animation", {})
    if not backup.is_file() or a.get("stale"):      # 动画前备份：首次或阶段2重建后刷新
        shutil.copy2(pptx, backup)
        a["stale"] = False
    tid = a.get("task_id")
    task_file = root / "_state" / "工具任务" / "animation" / str(tid) / "task.json"
    reuse = False
    if tid and task_file.is_file():
        t = read_json(task_file)
        reuse = t.get("status") == "inspected" and t.get("before_sha256") == digest(pptx.read_bytes())
    if not reuse:
        tid = _next_task_id(root)
    res = inspect_task(str(root), tid, project_ppt=str(pptx), page=page)
    a.update(task_id=tid, source=str(pptx.relative_to(root)), backup=str(backup.relative_to(root)))
    res["backup"] = str(backup)
    res["guide"] = ("按 references/animation.md（有题答再读 animation-quiz.md）写计划 JSON："
                    "schema_version=1.0、profile=linear_fade_b_v1、source 抄 inventory.source、"
                    "existing_timing_policy：引擎已做好题答点击出答案的页默认不选；必须重编排的页选 replace_selected 并把答案步骤写进计划。"
                    "然后 anim-apply --plan-file <计划>")
    return res


def anim_apply(root, st, plan_file, save_plan=True):
    from .animation.task import apply_task
    a = st.get("animation") or {}
    if not a.get("task_id"):
        raise ValidationError("先运行 anim-inspect")
    res = apply_task(str(root), a["task_id"], plan_file)
    saved = root / "_state" / "阶段3" / "animation_plan.json"
    if save_plan:
        shutil.copy2(plan_file, saved)
    pptx = _locked(root, st)
    counts = click_counts(pptx)
    write_json(root / "_state" / "阶段3" / "animation_steps.json", {"pptx": str(pptx.relative_to(root)), "clicks": counts})
    a.update(applied=True, plan=str(saved.relative_to(root)))
    res["clicks"] = counts
    return res


def anim_reapply(root, st):
    """阶段2 返工重建后：按保存的动画计划重新加回。形状 id 变了的页列出来，需重写计划。"""
    from .animation.reader import inspect_source
    saved = root / "_state" / "阶段3" / "animation_plan.json"
    if not saved.is_file():
        raise ValidationError("没有保存的动画计划（_state/阶段3/animation_plan.json），请重新 anim-inspect / anim-apply")
    pptx = _locked(root, st)
    plan = read_json(saved)
    inv = inspect_source(pptx)
    rows = {p["slide_index"]: p for p in inv["pages"]}
    keep, replan = [], []
    for page in plan["pages"]:
        row = rows.get(page["slide_index"])
        targets = {t for u in page["units"] for t in u["targets"]}
        if row and row["part"] == page["part"] and targets == {o["id"] for o in row["objects"]}:
            keep.append(page)
        else:
            replan.append(page["slide_index"])
    if not keep:
        raise ValidationError(f"重建后所有页的对象都变了，需重新 anim-inspect 编排（涉及页：{replan}）")
    plan = dict(plan, pages=keep, source=inv["source"], existing_timing_policy="replace_selected")
    st.setdefault("animation", {}).pop("task_id", None)
    insp = anim_inspect(root, st)
    tmp = root / "_state" / "阶段3" / "animation_plan_reapply.json"
    write_json(tmp, plan)
    res = anim_apply(root, st, tmp, save_plan=False)      # 保留原计划，需重编排的页仍可对照
    res.update(reapplied=[p["slide_index"] for p in keep], needs_replan=replan, inspect_task=insp.get("task_id"))
    return res


# ---------------------------------------------------------------- 3B 逐字稿骨架与核对
def script_skeleton(root, st, content):
    pptx = _locked(root, st)
    counts = click_counts(pptx)
    slides = []
    for i, p in enumerate(content.get("slides", []), 1):
        n = counts.get(i, 0)
        slides.append({"no": i, "title": p.get("title", ""), "clicks": n,
                       "script": "\n".join(["（开场：……）"] + [f"（点击）第{k}次点击后讲：……" for k in range(1, n + 1)]),
                       "tips": ""})
    out = root / "_state" / "阶段3" / "speaker_script_skeleton.json"
    write_json(out, {"title": content.get("deck", {}).get("title", ""), "meta": {}, "slides": slides})
    return {"skeleton": str(out), "clicks": counts}


def check_script_clicks(root, st, js):
    try:
        counts = click_counts(_locked(root, st))
    except ValidationError:
        return []
    warns = []
    for s in js.get("slides", []):
        no = int(s["no"])
        got = len(CLICK_MARK.findall(str(s.get("script", ""))))
        want = counts.get(no, 0)
        if got != want:
            warns.append(f"第{no}页 逐字稿「（点击）」{got} 处，PPT 动画 {want} 次点击")
    return warns


# ---------------------------------------------------------------- 阶段3 完成条件
def stage3_requirements(root, st, content):
    t = ppt_type(content)
    ap, art = st.get("approvals", {}), st.get("user_artifacts", {})
    missing = []
    if "animation_done" not in ap:
        missing.append("3A 动画（anim-inspect → anim-apply → decide animation_done；不加动画也要 decide animation_done --note 说明原因）")
    if "script" in NEEDS[t] and not art.get("speaker_script"):
        missing.append("3B 逐字稿（script --notes）")
    if "lesson_plan" in NEEDS[t] and not art.get("lesson_plan"):
        missing.append("3C 教案（lesson-plan）")
    return t, missing
