"""项目目录、状态与决策、资料登记、规划同步与检查。"""
from __future__ import annotations

import hashlib
import json
import re
import shutil
import subprocess
from pathlib import Path

from .json_io import read_json, write_json
from .time_utils import now_iso
from .validation import ValidationError

S0, S1, S2, S3, S4 = "阶段0_资料整理", "阶段1_规划确认", "阶段2_可编辑PPT", "阶段3_逐字稿与教案输出", "阶段4_文件整理交付"
STAGES = ["stage0", "stage1", "stage2", "stage3", "stage4", "completed"]
from . import paths
from .paths import SKILL_DIR

# 决策 → (要求当前阶段, 决策后阶段)
DECISIONS = {
    "start_stage1": ("stage0", "stage1"),          # 资料整理完，开始规划（无需用户确认）
    "approve_stage1": ("stage1", "stage2"),        # 用户确认 内容规划.md + 风格规范.md
    "approve_style": ("stage2", "stage2"),         # 用户选定主题样张
    "approve_trial": ("stage2", "stage2"),         # 用户确认前几页试样
    "approve_stage2": ("stage2", "stage3"),        # 用户确认可编辑PPT终稿
    "animation_done": ("stage3", "stage3"),        # 3A 动画完成（或说明不加动画的原因）
    "stage3_done": ("stage3", "stage4"),           # 按 PPT 类型完成 3A/3B/3C
    "stage4_done": ("stage4", "completed"),        # 交付整理完成
    "rework_stage1": (None, "stage1"),
    "rework_stage2": (None, "stage2"),
    "rework_stage3": (None, "stage3"),
}


# ---------------------------------------------------------------- 路径与状态
def run_dir(path):
    root = Path(path).expanduser().resolve()
    if root == SKILL_DIR or (root / "SKILL.md").is_file() or (root / ".skill").is_dir() or (root / paths.OUTPUT_DIRNAME).is_dir():
        raise ValidationError("这是 Skill/工作区根目录，不是具体项目。项目应在 PPT输出/<项目名>/")
    if not (root / "_state" / "project_state.json").is_file():
        raise ValidationError(f"不是 v4 项目目录（缺 _state/project_state.json）：{root}")
    return root


def state(root):
    return read_json(root / "_state" / "project_state.json")


def save_state(root, st):
    st["updated_at"] = now_iso()
    write_json(root / "_state" / "project_state.json", st)


def event(root, kind, **kw):
    with open(root / "_state" / "events.jsonl", "a", encoding="utf-8") as f:
        f.write(json.dumps({"at": now_iso(), "event": kind, **kw}, ensure_ascii=False) + "\n")


def content_path(root):
    return root / "_state" / "阶段1" / "content.json"


def load_content(root):
    p = content_path(root)
    if not p.is_file():
        raise ValidationError("还没有 _state/阶段1/content.json（阶段1由主控撰写）")
    return read_json(p)


def project_name_from_ppt(ppt_path):
    """由原始/参考 PPT 文件名推出项目名（即 PPT 名称）。"""
    raw = re.sub(r"^(?:mat_\d{4}_)+", "", Path(ppt_path).stem).strip()
    name = re.sub(r"^(?:原始PPT|参考PPT|原PPT|参考课件)[_—\-｜\s]+", "", raw).strip()
    name = re.sub(r"[/\\:*?\"<>|]", " ", name).strip()
    return name or raw


WIN_RESERVED = {"CON", "PRN", "AUX", "NUL", *(f"COM{i}" for i in range(1, 10)), *(f"LPT{i}" for i in range(1, 10))}


def init(name, workspace=None):
    ws = Path(workspace).resolve() if workspace else paths.workspace()
    name = str(name).strip().rstrip(". ")             # Windows 不允许文件夹名以点或空格结尾
    if not re.fullmatch(r"[^/\\:*?\"<>|\x00-\x1f]{1,80}", name) or name.upper().split(".")[0] in WIN_RESERVED:
        raise ValidationError("项目名不合法：不能含 / \\ : * ? \" < > |，不能是 CON、NUL 等系统保留名，长度 1–80")
    root = ws / paths.OUTPUT_DIRNAME / name
    in_dir = ws / paths.INPUT_DIRNAME / name
    if (root / "_state" / "project_state.json").is_file():
        return {"run_dir": str(root), "input_dir": str(in_dir), "created": False}
    for d in (S0, S1, S2, S3, S4, "_state/decisions", "_state/阶段0/原始资料", "_state/阶段0/提取文本",
              "_state/阶段0/素材库", "_state/阶段1", "_state/阶段2", "_state/阶段3", "_state/阶段4"):
        (root / d).mkdir(parents=True, exist_ok=True)
    in_dir.mkdir(parents=True, exist_ok=True)
    save_state(root, {"skill": "ppt-skill-v4", "name": name, "created_at": now_iso(), "stage": "stage0",
                      "approvals": {}, "user_artifacts": {}, "materials": []})
    (root / "项目总览.md").write_text(f"# {name}\n\n- 当前阶段：阶段0 资料整理\n- 流程：资料整理 → 规划确认（内容规划+风格规范） → 可编辑PPT → 动画/逐字稿/教案 → 整理交付\n", encoding="utf-8")
    event(root, "init")
    return {"run_dir": str(root), "input_dir": str(in_dir), "created": True,
            "hint": f"项目名、输入目录、输出目录同名；首条回复标题用「# {name}」，进度前缀「【{name}】」"}


def decide(root, decision, note=""):
    if decision not in DECISIONS:
        raise ValidationError(f"未知决策：{decision}（可用：{', '.join(DECISIONS)}）")
    need, to = DECISIONS[decision]
    st = state(root)
    if need and st["stage"] != need:
        raise ValidationError(f"当前阶段是 {st['stage']}，不能执行 {decision}（需要 {need}）")
    if decision == "approve_stage1":
        missing = [f for f in STAGE1_DOCS if not (root / S1 / f).is_file()]
        if missing:
            raise ValidationError("阶段1 还缺文档：" + "、".join(missing) + f"（写在 {S1}/ 下）")
        if content_path(root).is_file():
            check = check_plan(root, quick=True)
            if check["errors"]:
                raise ValidationError("content.json 还有错误，先修再确认：" + "；".join(check["errors"][:5]))
    if decision == "approve_stage2" and not st["user_artifacts"].get("editable_pptx"):
        raise ValidationError("还没有完整的可编辑PPT（先 build 全套）")
    if decision == "stage3_done":
        from .stage3 import PPT_TYPES, stage3_requirements
        t, missing = stage3_requirements(root, st, load_content(root))
        if missing:
            raise ValidationError(f"{PPT_TYPES[t]}阶段3 还缺：" + "；".join(missing))
    st["approvals"][decision] = {"at": now_iso(), "note": note}
    st["stage"] = to
    save_state(root, st)
    n = len(list((root / "_state" / "decisions").glob("*.json"))) + 1
    write_json(root / "_state" / "decisions" / f"{n:03d}_{decision}.json", {"decision": decision, "at": now_iso(), "note": note, "stage_after": to})
    event(root, "decision", decision=decision, note=note)
    _overview(root)
    return {"decision": decision, "stage": to}


def _overview(root):
    st = state(root)
    names = {"stage0": "阶段0 资料整理", "stage1": "阶段1 规划确认", "stage2": "阶段2 可编辑PPT", "stage3": "阶段3 动画、逐字稿与教案",
             "stage4": "阶段4 整理交付", "completed": "已完成"}
    lines = [f"# {st['name']}", "", f"- 当前阶段：{names[st['stage']]}", "- 已有确认："]
    lines += [f"  - {k}（{v['at'][:16]}）{('：' + v['note']) if v.get('note') else ''}" for k, v in st["approvals"].items()] or ["  - 无"]
    if st["user_artifacts"].get("editable_pptx"):
        lines.append(f"- 可编辑PPT：{st['user_artifacts']['editable_pptx']}")
    (root / "项目总览.md").write_text("\n".join(lines) + "\n", encoding="utf-8")


def status(root):
    st = state(root)
    nxt = {
        "stage0": "登记资料(add-material)、提取素材(extract-media)，写 阶段0 资料清单/摘要，然后 decide start_stage1",
        "stage1": "写 阶段1_规划确认/内容规划.md（管内容）+ 风格规范.md（管风格与一致性）→ 交用户确认 → decide approve_stage1",
        "stage2": "写封面页 JSON → theme-preview 出 4 封面对比 → 用户选定后 theme-preview --themes <选中> --with-content 看内容页 → approve_style → 写前5页 JSON（sync-plan/check-plan）→ images → build --pages 1-5 → approve_trial → 分批写剩余页（每批 sync-plan/check-plan）→ build 全套（自动过渡动画）→ lint + 去AI感 → approve_stage2",
        "stage3": "3A anim-inspect → 写动画计划 → anim-apply → decide animation_done；3B script --skeleton → 写 speaker_script.json → script --notes（课件/常规）；3C lesson-plan（仅课件）→ decide stage3_done（模板类只需 3A）",
        "stage4": "organize → decide stage4_done",
        "completed": "项目已完成",
    }[st["stage"]]
    return {"name": st["name"], "stage": st["stage"], "approvals": list(st["approvals"]), "next": nxt,
            "artifacts": st.get("user_artifacts", {})}


# ---------------------------------------------------------------- 资料登记（阶段0）
SKIP_NAMES = {".gitkeep", ".ds_store", "thumbs.db", "desktop.ini"}


def _sha(path):
    h = hashlib.sha256()
    if path.is_dir():
        for p in sorted(path.rglob("*")):
            if p.is_file():
                h.update(p.relative_to(path).as_posix().encode())
                h.update(p.read_bytes())
    else:
        h.update(path.read_bytes())
    return h.hexdigest()


def scan_project_materials(root):
    """登记 输入资料/<项目名>/ 下全部资料（跳过已登记且内容未变的）。"""
    st = state(root)
    d = paths.workspace_of(root) / paths.INPUT_DIRNAME / st["name"]
    if not d.is_dir():
        return []
    files = [p for p in sorted(d.iterdir()) if p.name.lower() not in SKIP_NAMES and not p.name.startswith(("~$", "."))]
    return [add_material(root, p) for p in files]


def add_material(root, file):
    """登记资料：输入目录保留原文件名（只复制，不移动/删除用户文件）；按内容哈希去重，同名新内容登记为新版本。"""
    src = Path(file).expanduser().resolve()
    if not src.exists():
        raise ValidationError(f"文件不存在：{src}")
    st = state(root)
    in_dir = (paths.workspace_of(root) / paths.INPUT_DIRNAME / st["name"]).resolve()
    in_dir.mkdir(parents=True, exist_ok=True)
    if src == in_dir:
        return scan_project_materials(root)
    sha = _sha(src)
    for m in st["materials"]:
        if m.get("sha256") == sha:
            return {**m, "deduplicated": True}
    clean = re.sub(r"^(?:mat_\d{4}_)+", "", src.name)
    entry = in_dir / clean
    replaces = None
    if src.parent != in_dir:
        if entry.exists() and _sha(entry) != sha:                  # 同名不同内容：另存为新版本，不覆盖用户文件
            replaces = next((m["id"] for m in reversed(st["materials"]) if m.get("entry") == str(entry)), None)
            k = 2
            while (in_dir / f"{Path(clean).stem}_v{k}{Path(clean).suffix}").exists():
                k += 1
            entry = in_dir / f"{Path(clean).stem}_v{k}{Path(clean).suffix}"
        if not entry.exists():
            (shutil.copytree(src, entry) if src.is_dir() else shutil.copy2(src, entry))
    else:
        entry = src
    nums = [int(m["id"].split("_")[1]) for m in st["materials"] if re.fullmatch(r"mat_\d{4}", m.get("id", ""))]
    mid = f"mat_{(max(nums) if nums else 0) + 1:04d}"
    name = re.sub(r"^(?:mat_\d{4}_)+", "", entry.name)          # 记录与归档用干净文件名（不改用户目录里的文件）
    archive = root / "_state" / "阶段0" / "原始资料" / f"{mid}_{name}"
    (shutil.copytree(entry, archive, dirs_exist_ok=True) if entry.is_dir() else shutil.copy2(entry, archive))
    txt = root / "_state" / "阶段0" / "提取文本" / f"{mid}.md"
    kind = entry.suffix.lower().lstrip(".") or "dir"
    extracted = _extract_text(archive, txt)
    old = [m["id"] for m in st["materials"] if m.get("name") == name]
    replaces = replaces or (old[-1] if old else None)
    rec = {"id": mid, "name": name, "type": kind, "archive": str(archive.relative_to(root)), "entry": str(entry),
           "text": str(txt.relative_to(root)) if extracted else None, "sha256": sha, "added_at": now_iso()}
    if replaces:
        rec["replaces"] = replaces
    st["materials"].append(rec)
    save_state(root, st)
    _material_list(root)
    event(root, "add_material", id=mid, name=name)
    return rec


def _extract_text(path, out):
    ext = path.suffix.lower()
    try:
        if ext == ".pptx":
            from pptx import Presentation
            prs = Presentation(path)
            lines = []
            for i, s in enumerate(prs.slides, 1):
                hidden = s._element.get("show") == "0"
                lines.append(f"\n## 第{i}页{'（隐藏）' if hidden else ''}\n")
                for sh in s.shapes:
                    lines += _shape_texts(sh)
                if s.has_notes_slide and s.notes_slide.notes_text_frame.text.strip():
                    lines.append("> 备注：" + s.notes_slide.notes_text_frame.text.strip().replace("\n", " "))
            out.write_text("\n".join(lines), encoding="utf-8")
        elif ext == ".docx":
            import docx
            d = docx.Document(path)
            out.write_text("\n".join(p.text for p in d.paragraphs if p.text.strip()), encoding="utf-8")
        elif ext == ".pdf":
            if shutil.which("pdftotext"):
                subprocess.run(["pdftotext", "-layout", str(path), str(out)], check=True, capture_output=True)
            else:
                from .pdftools import require_pymupdf
                pymupdf = require_pymupdf()
                with pymupdf.open(path) as doc:
                    out.write_text("\n".join(f"\n## PDF 第{i}页\n\n{pg.get_text('text').strip()}" for i, pg in enumerate(doc, 1)
                                             if pg.get_text("text").strip()), encoding="utf-8")
            if len(out.read_text(encoding="utf-8", errors="ignore").strip()) < 20:
                out.write_text("（扫描版/图片型 PDF，无文字层；请用 extract-media / pdf-page 看页面图）\n", encoding="utf-8")
        elif ext in (".md", ".txt"):
            shutil.copy2(path, out)
        else:
            return False
        return True
    except Exception as e:
        out.write_text(f"（提取失败：{e}）", encoding="utf-8")
        return False


def _shape_texts(sh):
    res = []
    if sh.shape_type == 6:  # group
        for c in sh.shapes:
            res += _shape_texts(c)
    elif sh.has_text_frame and sh.text_frame.text.strip():
        res.append("- " + sh.text_frame.text.strip().replace("\n", " / "))
    elif getattr(sh, "has_table", False) and sh.has_table:
        for r in sh.table.rows:
            res.append("| " + " | ".join(c.text.strip() for c in r.cells) + " |")
    return res


def _material_list(root):
    st = state(root)
    lines = ["# 资料清单", "", "| 编号 | 文件 | 类型 | 提取文本 | 备注 |", "|---|---|---|---|---|"]
    for m in st["materials"]:
        lines.append(f"| {m['id']} | {m['name']} | {m['type']} | {m['text'] or '—'} | {('新版本，替代 ' + m['replaces']) if m.get('replaces') else ''} |")
    (root / S0 / "资料清单.md").write_text("\n".join(lines) + "\n", encoding="utf-8")


# ---------------------------------------------------------------- 规划同步与检查（阶段1）
META = {"layout", "image", "images", "animate", "notes", "manual", "side", "fit", "frame", "image_ratio", "transition", "transition_speed",
        "font_size", "highlight_col", "no_badge", "no_prefix", "photo", "mode"}


def iter_images(page):
    """遍历页面里所有图片槽位（dict 含 source）。"""
    def walk(v):
        if isinstance(v, dict):
            if "source" in v and ("file" in v or "prompt" in v or "note" in v or v.get("source") in ("manual",)):
                yield v
            for k, x in v.items():
                if k != "source":
                    yield from walk(x)
        elif isinstance(v, list):
            for x in v:
                yield from walk(x)
    yield from walk(page)


def _comp_md(c, out):
    t = c.get("type", "text")
    def s(x):
        return str(x) if not isinstance(x, dict) else (f"**{x.get('label') or x.get('title', '')}**：{x.get('text', '')}"
                                                     if (x.get('label') or x.get('title')) else str(x.get("text", "")))
    if t == "text":
        v = c.get("text", c.get("paras", ""))
        out += v if isinstance(v, list) else [v]
    elif t in ("bullets", "section"):
        if c.get("head"):
            out.append(f"**{c['head']}**")
        out += [f"- {s(x)}" + ("（点击出现）" if c.get("reveal") else "") for x in c.get("items", [])]
    elif t == "kv":
        out += [f"- **{k}**：{v}" + ("（点击出现）" if c.get("reveal") else "") for k, v in
                ((x[0], x[1]) if isinstance(x, (list, tuple)) else (x.get("label"), x.get("text")) for x in c.get("items", []))]
    elif t in ("note", "callout"):
        out.append(("**" + c["title"] + "**：" if c.get("title") else "") + str(c.get("text", "")))
    elif t == "tags":
        out.append("、".join(c.get("items", [])))
    elif t == "figure":
        img = c.get("image") or {}
        out.append(f"（图：{img.get('note') or img.get('prompt', '')[:30] or img.get('file', '')}）" + (f" 图注：{c['caption']}" if c.get("caption") else ""))
        if c.get("labels"):
            out.append("标注：" + "、".join(l["text"] for l in c["labels"]))
    elif t in ("gallery",):
        out.append("（图组：" + "、".join(i.get("caption", "图") for i in c.get("images", [])) + "）")
    elif t == "photo_steps":
        out.append("（步骤照片：" + " → ".join(x.get("caption", "") for x in c.get("steps", [])) + "）")
    elif t == "table":
        out.append("| " + " | ".join(map(str, c["columns"])) + " |")
        out.append("|" + "---|" * len(c["columns"]))
        out += ["| " + " | ".join(map(str, r)) + " |" for r in c.get("rows", [])]
        if c.get("reveal_cols") or c.get("reveal_cells"):
            out.append("（部分格子点击出现）")
    elif t == "chart":
        ch = c.get("chart") or c
        out.append(f"（图表：{ch.get('type', 'column')}，类别 {', '.join(map(str, ch.get('categories', [])))}）")
    elif t in ("steps",):
        out += [f"{i}. **{x.get('title', '')}**" + (f"：{x['text']}" if x.get("text") else "") if isinstance(x, dict) else f"{i}. {x}"
                for i, x in enumerate(c.get("items") or c.get("steps", []), 1)]
    elif t == "timeline":
        out += [f"- {e.get('time', '')} **{e.get('title', '')}**：{e.get('text', '')}" for e in c.get("events", [])]
    elif t == "tree":
        out.append(f"**{c.get('root', '')}**")
        out += [f"- {b.get('label')}：{'；'.join(b.get('items', []))}" for b in c.get("branches", []) if isinstance(b, dict)]
    elif t == "chain":
        out.append(" → ".join(x["text"] if isinstance(x, dict) else str(x) for x in c.get("items", [])))
    elif t == "versus":
        for k in ("left", "right"):
            sd = c.get(k, {})
            out.append(f"**{sd.get('title', '')}**")
            out += [f"- {x}" for x in sd.get("points", [])]
    elif t == "blanks":
        out += [str(x).replace("{{", "【").replace("}}", "】（点击出现）") for x in c.get("lines", [])]
    elif t == "qa":
        out.append(f"**{c.get('label', '问题')}**：{c.get('q', '')}")
        out.append(f"   - （点击出现）答：{c.get('a', '')}")
    elif t == "quiz":
        out.append(str(c.get("stem", "")) + "（　）")
        out += [f"   {'ABCDEF'[i]}. {o}" for i, o in enumerate(c.get("options", []))]
        out.append(f"   - （点击出现）答案：{c.get('answer', '')}；解析：{c.get('explanation', '')}")
    elif t == "metrics":
        out += [f"- **{m.get('value', '')}** {m.get('label', '')}：{m.get('desc', '')}" for m in c.get("items", [])]
    elif t == "checklist":
        out += [("✓ " if x.get("ok", True) else "✗ ") + str(x.get("text", "")) for x in c.get("items", [])]
    elif t == "cards":
        out += [f"- **{x.get('title', '')}**：{x.get('text', '')}" for x in c.get("items", [])]
    elif t == "glossed":
        out.append("".join(seg for seg, _ in c.get("segments", [])) + str(c.get("source", "")))
        out += [f"- {n}. {w}：{g}" for n, w, g in c.get("notes", [])]
    elif t == "headcards":
        for it in c.get("items", []):
            out.append(f"**{it.get('head', '')}**：" + "；".join(f"{a}（{b}）" for a, b in it.get("rows", [])))
    elif t == "timer":
        out.append(f"（计时 {c.get('minutes', 3)} 分钟：{c.get('text', '')}）")


def _page_md(page):
    out = []
    if page.get("kicker"):
        out.append(f"> {page['kicker']}")
    if page.get("number"):
        out.append(f"**{page['number']}**")
    out.append(f"### {page.get('title', '')}")
    for k in ("subtitle", "question", "meta"):
        if page.get(k):
            out.append(str(page[k]))
    ld = page.get("lead")
    if ld:
        out.append(("【" + ld["tag"] + "】" if isinstance(ld, dict) and ld.get("tag") else "") + (ld if isinstance(ld, str) else ld.get("text", "")))
    for name, reg in (page.get("regions") or {}).items():
        items = reg if isinstance(reg, list) else (reg or {}).get("items", [])
        if isinstance(reg, dict) and reg.get("head"):
            out.append(f"**{reg['head']}**")
        for c in items or []:
            if isinstance(c, dict):
                _comp_md(c, out)
            elif isinstance(c, str):
                out.append(c)
    for it in page.get("items", []) or []:
        if isinstance(it, dict) and page.get("kind") in (None, "content"):
            _comp_md(it, out)
        elif page.get("kind") in ("agenda",):
            out.append(f"- {it['title'] if isinstance(it, dict) else it}")
    for x in page.get("points", []) or []:
        out.append(f"- {x}")
    for x in page.get("info", []) or []:
        out.append(str(x))
    sm = page.get("summary")
    if sm:
        out.append("> " + (sm if isinstance(sm, str) else sm.get("text", "")))
    if page.get("layout") == "template":
        out.append(f"（模板第 {page.get('template_slide')} 页）")
        out += [f"- {k}：{v if not isinstance(v, dict) else v.get('text', v.get('file', ''))}" for k, v in (page.get("fill") or {}).items()]
    return "\n".join(x for x in out if x)


def _has_reveal(page):
    import json as _j
    s = _j.dumps(page, ensure_ascii=False)
    return any(k in s for k in ('"reveal": true', '"type": "qa"', '"type": "quiz"', '"type": "blanks"', '"reveal_cols"', '"reveal_cells"'))


def visible_md(page):
    """页面最终可见文字 → Markdown（给用户审内容）。"""
    if page.get("layout") in ("page", "template"):
        return _page_md(page)
    L = page.get("layout")
    out = []

    def add(s, prefix=""):
        if s:
            out.append(prefix + str(s))
    add(page.get("eyebrow"), "> ")
    add(page.get("number"), "**")
    add(page.get("title"), "### ")
    add(page.get("subtitle"))
    add(page.get("intro"))
    for k in ("points", "items", "steps", "events", "stats", "members"):
        for i, it in enumerate(page.get(k, []) or [], 1):
            if isinstance(it, dict):
                head = " ".join(str(it[x]) for x in ("time", "value", "name", "title", "label", "role") if it.get(x))
                body = it.get("text") or it.get("desc") or ""
                out.append(f"{i}. **{head}**" + (f"：{body}" if body else ""))
            else:
                out.append(f"{i}. {it}")
    for side in ("left", "right"):
        if page.get(side):
            out.append(f"**{page[side].get('title', '')}**")
            out += [f"- {x}" for x in page[side].get("points", [])]
    for i, q in enumerate(page.get("qa", []) or [], 1):
        out.append(f"{i}. **{q.get('label', '问题')}**：{q['q']}")
        out.append(f"   - （点击出现）答：{q.get('a', '')}")
    if L == "quiz":
        out.append(page.get("stem", ""))
        out += [f"   {'ABCD'[i]}. {o}" for i, o in enumerate(page.get("options", []))]
        out.append(f"   - （点击出现）答案：{page.get('answer', '')}；解析：{page.get('explanation', '')}")
    if page.get("columns"):
        out.append("| " + " | ".join(map(str, page["columns"])) + " |")
        out.append("|" + "---|" * len(page["columns"]))
        out += ["| " + " | ".join(map(str, r)) + " |" for r in page.get("rows", [])]
        add(page.get("note"))
    if page.get("chart"):
        ch = page["chart"]
        out.append(f"（图表：{ch.get('type', 'column')}，类别 {', '.join(map(str, ch['categories']))}）")
        out += [f"- {x}" for x in page.get("insights", [])]
    add(page.get("text"))
    if page.get("source") and isinstance(page.get("source"), str):
        add("—— " + page["source"])
    for im in page.get("images", []) or []:
        add(im.get("caption"), "- 图注：")
    add(page.get("highlight"), "> ")
    add(page.get("meta"))
    return "\n".join(x for x in out if x)


STAGE1_DOCS = ("内容规划.md", "风格规范.md")
GEN_MARK = "<!-- 由 content.json 同步生成"


def sync_plan(root):
    """content.json → 内容规划.md（总表 + 每页可见文字）。阶段1手写的确认版首次被覆盖前另存到 _state/阶段1/。"""
    c = load_content(root)
    deck = c.get("deck", {})
    from .engine import SOURCE_LABEL
    from .transitions import resolve_slide_transition
    out = root / S1 / "内容规划.md"
    if out.is_file() and GEN_MARK not in out.read_text(encoding="utf-8"):
        keep = root / "_state" / "阶段1" / "内容规划_阶段1确认版.md"
        if not keep.exists():
            shutil.copy2(out, keep)
    rows = ["# 内容规划", "", f"{GEN_MARK}，以 _state/阶段1/content.json 为唯一来源；阶段1确认版见 _state/阶段1/内容规划_阶段1确认版.md -->", "",
            f"- 主题：{deck.get('title', '')}　版式主题：{deck.get('theme', '未定')}　场景：{deck.get('scene', '')}　"
            f"过渡动画：{deck.get('transition', 'auto（按场景自动匹配）')}（{deck.get('transition_speed', 'med')}）",
            f"- 已写入 {len(c['slides'])} 页。", "", "## 总表", "",
            "| 页码 | 版式 | 页面标题 | 本页目的 | 插图来源 | 人工项 | 点击 | 过渡 |", "|---|---|---|---|---|---|---|---|"]
    detail = ["", "## 每页可见文字", ""]
    for i, p in enumerate(c["slides"], 1):
        imgs = list(iter_images(p))
        src = "、".join(sorted({SOURCE_LABEL.get(im.get("source"), im.get("source")) for im in imgs})) or "—"
        manual = [m if isinstance(m, str) else m.get("task") for m in p.get("manual", [])]
        manual += [im.get("note", "补图") for im in imgs if im.get("source") == "manual"]
        anim = {"steps": "逐条出现", "none": "无"}.get(p.get("animate"), "点击出答案" if (p.get("layout") in ("question", "quiz") or _has_reveal(p)) else "—")
        lay = p.get("layout")
        if lay == "page":
            lay = p.get("kind", "content") + ("·" + p.get("preset", "full") if p.get("kind", "content") == "content" else "")
        tr = resolve_slide_transition(deck, p, i)[0]
        rows.append(f"| {i:02d} | {lay} | {p.get('title', '') or p.get('text', '')[:16]} | {p.get('purpose', '')} | {src} | {'；'.join(manual) or '—'} | {anim} | {tr} |")
        detail += [f"### 第 {i:02d} 页｜{p.get('title') or p.get('layout')}", "", visible_md(p), ""]
    out.write_text("\n".join(rows + detail) + "\n", encoding="utf-8")
    return {"内容规划": str(out), "slides": len(c["slides"])}


VALID_SOURCES = {"ref_ppt", "textbook", "web", "ai", "full_page", "manual", "photo"}


def check_plan(root, quick=False):
    from .layouts import REGISTRY
    c = load_content(root)
    errors, warns = [], []
    if not c.get("deck", {}).get("title"):
        errors.append("deck.title 缺失")
    stat = {k: 0 for k in VALID_SOURCES}
    for i, p in enumerate(c.get("slides", []), 1):
        L = p.get("layout")
        if L not in REGISTRY:
            errors.append(f"第{i}页版式 {L} 不存在")
            continue
        for key, lim in REGISTRY[L][2].items():
            v = p.get(key)
            if isinstance(lim, tuple) and v is not None and not (lim[0] <= len(v) <= lim[1]):
                errors.append(f"第{i}页 {key} 数量 {len(v)} 超出 {lim[0]}–{lim[1]}，请拆页或合并")
            if isinstance(lim, int):
                for t in _texts(p, key):
                    if len(t.replace("**", "")) > lim:
                        warns.append(f"第{i}页 {key} 过长（{len(t)}字>{lim}）：{t[:16]}…")
        if p.get("title") and len(p["title"]) > 24 and L not in ("cover", "statement"):
            warns.append(f"第{i}页标题偏长（{len(p['title'])}字）")
        for im in iter_images(p):
            s = im.get("source")
            if s not in VALID_SOURCES:
                errors.append(f"第{i}页图片来源 {s} 不合法（可用：{', '.join(sorted(VALID_SOURCES))}）")
                continue
            stat[s] += 1
            if s in ("ai", "full_page") and not im.get("prompt") and not im.get("file"):
                errors.append(f"第{i}页 AI 图缺 prompt")
            if s in ("ref_ppt", "textbook") and not im.get("file") and not im.get("note"):
                warns.append(f"第{i}页 {s} 图未指定 file 或 note（素材出处）")
            if s == "web":
                from .webimg import credits_for
                if not im.get("file"):
                    errors.append(f"第{i}页 网络图片缺 file：先用 fetch-image 下载登记")
                elif im["file"] not in credits_for(root) and not im.get("url"):
                    warns.append(f"第{i}页 网络图片 {im['file']} 没有登记出处（用 fetch-image 下载，或在图片槽写 url / credit）")
    from . import scene as SC
    from .checks import audit_content
    au = audit_content(c, SC.load(c.get("deck", {})), root)
    errors += au["errors"]
    warns += au["warnings"]
    res = {"slides": len(c.get("slides", [])), "scene": SC.scene_id(c.get("deck", {})), "errors": errors, "warnings": warns,
           "image_sources": stat}
    if not quick and not errors:
        import tempfile
        from .build import build
        tmp = Path(tempfile.mkdtemp()) / "check.pptx"
        rep = build(c, tmp, root)
        res["layout_issues"] = rep["issues"]
        res["manual_items"] = len(rep["manual"])
        shutil.rmtree(tmp.parent, ignore_errors=True)
    return res


def _texts(p, key):
    v = p.get(key)
    if isinstance(v, str):
        return [v]
    if key == "text":   # 卡片/步骤等子项正文
        out = []
        for k in ("items", "steps", "events", "points"):
            for it in p.get(k, []) or []:
                if isinstance(it, dict) and isinstance(it.get("text"), str):
                    out.append(it["text"])
        return out
    out = []
    for it in v or []:
        if isinstance(it, str):
            out.append(it)
        elif isinstance(it, dict):
            out += [x for x in (it.get("text"), it.get("desc")) if isinstance(x, str)]
    return out
