#!/usr/bin/env python3
"""PPT Skill v4（直出可编辑版）命令行。所有命令输出 JSON。
用法：python3 <SKILL_DIR>/scripts/ppt.py <命令> -h（Windows 用 python）。"""
from __future__ import annotations

import argparse
import json
import shutil
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))

for _stream in (sys.stdout, sys.stderr):                   # Windows 控制台默认 GBK：统一输出 UTF-8
    try:
        _stream.reconfigure(encoding="utf-8")
    except (AttributeError, ValueError):
        pass

if len(sys.argv) > 1 and sys.argv[1] == "animation":       # /动画 短路由（独立动画工具，只用标准库）
    from pptv4.animation.cli import main as anim_main
    sys.exit(anim_main(sys.argv[1:]))

from pptv4 import project as P                     # noqa: E402
from pptv4.json_io import read_json, write_json    # noqa: E402
from pptv4.validation import ValidationError       # noqa: E402


def _title(root):
    c = P.load_content(root)
    return c.get("deck", {}).get("title") or P.state(root)["name"]


def cmd_init(a):
    name = a.name or (P.project_name_from_ppt(a.ppt) if a.ppt else None)
    if not name:
        raise ValidationError("请提供 --name <PPT名称> 或 --ppt <原始PPT路径>")
    res = P.init(name)
    if a.ppt and res.get("created"):
        res["material"] = P.add_material(P.run_dir(res["run_dir"]), a.ppt)
    return res


def cmd_doctor(a):
    from pptv4.doctor import run
    return run()


def cmd_status(a):
    return P.status(P.run_dir(a.run_dir))


def cmd_decide(a):
    return P.decide(P.run_dir(a.run_dir), a.decision, a.note or "")


def cmd_add_material(a):
    root = P.run_dir(a.run_dir)
    if not a.file:
        return P.scan_project_materials(root)
    out = []
    for f in a.file:
        r = P.add_material(root, f)
        out.extend(r) if isinstance(r, list) else out.append(r)
    return out


def cmd_extract_media(a):
    from pptv4 import media
    root = P.run_dir(a.run_dir)
    src = Path(a.file)
    out = root / "_state" / "阶段0" / "素材库" / (a.name or src.stem[:40])
    if src.suffix.lower() == ".pptx":
        return media.extract_pptx(src, out)
    if src.suffix.lower() == ".pdf":
        return media.pdf_pages(src, out, a.first, a.last)
    raise ValidationError("只支持 .pptx（提取原图）或 .pdf（电子课本页总览）")


def cmd_pdf_page(a):
    from pptv4 import media
    root = P.run_dir(a.run_dir)
    out = root / "_state" / "阶段0" / "素材库" / "_pages" / f"{Path(a.pdf).stem[:30]}_p{a.page}.png"
    out.parent.mkdir(parents=True, exist_ok=True)
    return {"image": media.pdf_page_image(a.pdf, a.page, out)}


def cmd_crop(a):
    from pptv4 import media
    root = P.run_dir(a.run_dir)
    out = Path(a.out) if Path(a.out).is_absolute() else root / a.out
    return {"file": media.crop(a.src, a.box, out, page=a.page)}


def cmd_sync_plan(a):
    return P.sync_plan(P.run_dir(a.run_dir))


def cmd_check_plan(a):
    return P.check_plan(P.run_dir(a.run_dir))


def cmd_theme_list(a):
    from pptv4.themes import all_themes
    return [{"id": t["id"], "name": t.get("name"), "scenes": t.get("scenes", []), "source": src} for t, src in all_themes()]


def cmd_theme_preview(a):
    """默认：按场景/题材自动挑 4 个主题，各排封面 → 2×2 对比图（用户选风格）。
    --with-content：对选中的主题再排 封面 + 内容页样张，确认主题放到内容页也成立。"""
    from pptv4 import scene as SC
    from pptv4.build import build, load_theme
    from pptv4.render import contact_sheet, render
    from pptv4.themes import pick_candidates
    root = P.run_dir(a.run_dir)
    c = P.load_content(root)
    deck = c.get("deck", {})
    sc = SC.load(deck)
    themes = [t.strip() for t in a.themes.split(",") if t.strip()] if a.themes else pick_candidates(deck, sc["id"], sc["default_theme"])
    out = root / P.S2 / "风格样张"
    out.mkdir(parents=True, exist_ok=True)
    if a.with_content:
        pages = a.pages or _sample_pages(c)
        res = []
        for th in themes:
            pptx = out / f"样张_{th}.pptx"
            build(c, pptx, root, pages=pages, theme_id=th)
            r = render(pptx, root / "_state" / "阶段2" / "render" / f"theme_{th}")
            shutil.copy2(r["sheet"], out / f"样张_{th}.jpg")
            res.append({"theme": th, "name": load_theme(th).get("name", th), "sheet": str(out / f"样张_{th}.jpg")})
        return {"mode": "with_content", "pages": pages, "previews": res, "show": "把每张样张图直接展示给用户"}
    pages = a.pages or "1"
    res, pngs, labels = [], [], []
    for i, th in enumerate(themes, 1):
        pptx = out / f"封面_{th}.pptx"
        build(c, pptx, root, pages=pages.split(",")[0], theme_id=th)
        r = render(pptx, root / "_state" / "阶段2" / "render" / f"cover_{th}", dpi=110)
        dst = out / f"封面_{i}_{th}.png"
        shutil.copy2(r["pages"][0], dst)
        name = load_theme(th).get("name", th)
        pngs.append(dst)
        labels.append(f"{i}. {name} ({th})")
        res.append({"index": i, "theme": th, "name": name, "image": str(dst)})
    grid = out / f"{len(pngs)}种封面风格对比图.jpg"
    contact_sheet(pngs, grid, cols=2, numbers=labels)
    return {"mode": "covers", "candidates": themes, "previews": res, "comparison_sheet": str(grid),
            "show": "把对比图直接展示给用户选风格；选定后 theme-preview --themes <选中> --with-content 再看内容页"}


def _sample_pages(c):
    sl = c["slides"]
    want = [1]
    for i, p in enumerate(sl, 1):
        is_content = p.get("layout") == "page" and p.get("kind", "content") == "content"
        legacy_content = p.get("layout") not in ("page", "template", "cover", "agenda", "section", "closing", "full_image")
        if (is_content or legacy_content) and i not in want and len(want) < 3:
            want.append(i)
    return ",".join(map(str, want))


def cmd_images(a):
    """为 content.json 中 source=ai/full_page 的图片调生图接口生成；缺 file 时自动分配路径并写回。"""
    from pptv4 import imagegen
    from pptv4.build import load_theme, parse_pages
    root = P.run_dir(a.run_dir)
    cp = P.content_path(root)
    c = read_json(cp)
    from pptv4 import scene as SC
    deck = c.get("deck", {})
    theme = load_theme(deck.get("theme") or SC.load(deck)["default_theme"], deck.get("theme_overrides"))
    jobs, changed = [], False
    for key, fname, cut, aspect, full in (("kv", "kv.png", False, "wide", True), ("motif", "motif.png", True, "square", False),
                                          ("bg_image", "bg.png", False, "wide", True)):
        im = deck.get(key)
        if a.pages or not isinstance(im, dict) or im.get("source") not in ("ai", "full_page") or not im.get("prompt"):
            continue
        if not im.get("file"):
            im["file"] = f"{P.S2}/插图/{fname}"
            changed = True
        jobs.append({"slide": 0, "slot": f"deck.{key}", "file": str(root / im["file"]), "prompt": im["prompt"],
                     "cutout": im.get("cutout", cut), "aspect": im.get("aspect", aspect), "full_page": full})
    for no in parse_pages(a.pages, len(c["slides"])):
        page = c["slides"][no - 1]
        for k, im in enumerate(P.iter_images(page), 1):
            if im.get("source") not in ("ai", "full_page") or not im.get("prompt"):
                continue
            if not im.get("file"):
                im["file"] = f"{P.S2}/插图/p{no:02d}_{k}.png"
                changed = True
            jobs.append({"slide": no, "file": str(root / im["file"]), "prompt": im["prompt"], "cutout": im.get("cutout", False),
                         "aspect": im.get("aspect"), "full_page": im.get("source") == "full_page"})
    if changed:
        write_json(cp, c)
    if a.cutout_pending:
        return imagegen.cutout_pending(jobs)
    if a.dry_run:
        return {"jobs": jobs, **imagegen.summary(jobs, a.force)}
    res = imagegen.generate(jobs, theme, root / "_state" / "阶段2" / "images.jsonl", force=a.force)
    res.update(imagegen.summary(jobs, False))
    return res


def cmd_fetch_image(a):
    """网络图片：下载候选 → 校验 → 登记出处 → 候选总览图。"""
    from pptv4.webimg import fetch
    root = P.run_dir(a.run_dir)
    res = fetch(root, a.url, name=a.name, page_url=a.page_url, credit=a.credit)
    P.event(root, "fetch_image", ok=res["ok"], name=a.name)
    return res


def cmd_template_inspect(a):
    from pptv4.template import inspect
    return inspect(a.pptx)


def cmd_scene_list(a):
    from pptv4.scene import list_scenes
    return {"scenes": list_scenes()}


def cmd_page_types(a):
    from pptv4.scene import page_types
    from pptv4.compose import COMPONENT_DOC, PRESET_DOC
    pts = page_types(a.scene)
    if a.id:
        return next((p for p in pts if p["id"] == a.id), {"error": f"没有页型 {a.id}"})
    return {"scene": a.scene, "page_types": [{k: p[k] for k in ("id", "name", "use_when", "focus")} for p in pts],
            "presets": PRESET_DOC, "components": COMPONENT_DOC}


def cmd_cutout(a):
    from pptv4.imagegen import cutout
    return {"file": cutout(a.src, a.out or a.src)}


def cmd_image_key(a):
    from pptv4.imagegen import save_key, status
    if a.stdin:
        return {"saved": save_key(sys.stdin.read())}
    return status()


def cmd_image_config(a):
    from pptv4.imagegen import save_config, status
    if a.base_url or a.model:
        save_config(a.base_url, a.model)
    return status()


def cmd_transition_list(a):
    from pptv4.transitions import PRESET_CATALOG, SPEED_CATALOG, TRANSITION_CATALOG, format_customer_menu
    if a.markdown:
        print(format_customer_menu())
        return None
    return {"presets": PRESET_CATALOG, "transitions": TRANSITION_CATALOG, "speeds": SPEED_CATALOG}


def cmd_theme_extract(a):
    from pptv4.themes import extract
    return extract(a.src, a.id, a.name or a.id, a.out)


def cmd_theme_save(a):
    from pptv4.themes import save
    return save(a.id, a.src, a.overwrite)


def cmd_anim_inspect(a):
    from pptv4 import stage3
    root = P.run_dir(a.run_dir)
    st = P.state(root)
    if st["stage"] != "stage3":
        raise ValidationError(f"3A 动画在阶段3进行（当前 {st['stage']}；先 approve_stage2）")
    res = stage3.anim_inspect(root, st, a.page)
    P.save_state(root, st)
    P.event(root, "anim_inspect", task=st["animation"]["task_id"])
    return res


def cmd_anim_apply(a):
    from pptv4 import stage3
    root = P.run_dir(a.run_dir)
    st = P.state(root)
    res = stage3.anim_apply(root, st, a.plan_file)
    P.save_state(root, st)
    P.event(root, "anim_apply", task=st["animation"]["task_id"])
    return res


def cmd_anim_reapply(a):
    from pptv4 import stage3
    root = P.run_dir(a.run_dir)
    st = P.state(root)
    res = stage3.anim_reapply(root, st)
    P.save_state(root, st)
    P.event(root, "anim_reapply", **{k: res.get(k) for k in ("reapplied", "needs_replan")})
    return res


def cmd_build(a):
    from pptv4.build import build, manual_todo_md
    from pptv4.render import render
    from pptv4.lint import lint
    root = P.run_dir(a.run_dir)
    c = P.load_content(root)
    title = _title(root)
    st = P.state(root)
    trial = bool(a.pages)
    if not trial and "approve_trial" not in st["approvals"] and not a.force:
        raise ValidationError("还没有试样确认（approve_trial）。先 build --pages 1-5 给用户看，或加 --force")
    if not a.force:                                  # 构建前关卡：content.json 必须 0 errors
        chk = P.check_plan(root, quick=True)
        if chk["errors"]:
            raise ValidationError("check-plan 有错误，先修 content.json（或 --force）：" + "；".join(chk["errors"][:6]))
    out = root / P.S2 / ("试样" if trial else "") / (f"{title}｜试样.pptx" if trial else f"{title}｜可编辑PPT.pptx")
    rep = build(c, out, root, pages=a.pages)
    write_json(root / "_state" / "阶段2" / ("build_trial.json" if trial else "build_report.json"), rep)
    (out.parent / "人工待办.md").write_text(manual_todo_md(rep, title), encoding="utf-8")
    res = {"pptx": str(out), "issues": rep["issues"], "manual": len(rep["manual"]), "pending_images": len(rep["pending_images"])}
    if not a.no_render:
        r = render(out, root / "_state" / "阶段2" / "render" / ("trial" if trial else "final"), numbers=rep["slides"])
        pdf = out.with_name(out.stem.replace("可编辑PPT", "预览").replace("试样", "试样预览") + ".pdf")
        shutil.copy2(r["pdf"], pdf)
        res.update({"preview_pdf": str(pdf), "sheet": r["sheet"]})
    from pptv4 import scene as SC
    lr = lint(out, SC.load(c.get("deck", {})), rep.get("page_kinds"))
    res["lint"] = {"counts": lr["counts"], "problems": [p for p in lr["problems"] if p["level"] != "info"][:60]}
    if not trial:
        st["user_artifacts"]["editable_pptx"] = str(out.relative_to(root))
        if (st.get("animation") or {}).get("applied"):
            st["animation"].update(stale=True, applied=False)
            res["animation_notice"] = "锁定稿已重建，阶段3动画已丢失：approve_stage2 后运行 anim-reapply 按原计划加回"
        P.save_state(root, st)
    P.event(root, "build", trial=trial, pptx=str(out))
    return res


def cmd_render(a):
    from pptv4.render import render
    return render(a.pptx, a.out or (Path(a.pptx).parent / "_render"))


def cmd_lint(a):
    from pptv4.lint import lint
    scene, kinds = None, None
    if a.run_dir:
        from pptv4 import scene as SC
        root = P.run_dir(a.run_dir)
        scene = SC.load(P.load_content(root).get("deck", {}))
        rp = root / "_state" / "阶段2" / "build_report.json"
        if rp.is_file():
            kinds = read_json(rp).get("page_kinds")
    return lint(a.pptx, scene, kinds)


def _primary(root):
    from pptv4 import scene as SC
    from pptv4.build import load_theme
    deck = P.load_content(root)["deck"]
    return load_theme(deck.get("theme") or SC.load(deck)["default_theme"], deck.get("theme_overrides"))["colors"]["primary"]


def cmd_script(a):
    from pptv4 import docs, stage3
    root = P.run_dir(a.run_dir)
    st = P.state(root)
    if a.skeleton:
        return stage3.script_skeleton(root, st, P.load_content(root))
    title = _title(root)
    js = read_json(a.json or root / "_state" / "阶段3" / "speaker_script.json")
    res = docs.render_doc(docs.speaker_to_doc(js), root / P.S3 / "逐字稿", f"{title}｜逐字稿", _primary(root))
    pptx = st["user_artifacts"].get("editable_pptx")
    if a.notes and pptx:
        res["notes_written"] = docs.write_notes(root / pptx, js)
    res["click_warnings"] = stage3.check_script_clicks(root, st, js)
    st["user_artifacts"]["speaker_script"] = res.get("docx") or res.get("md") or "done"
    P.save_state(root, st)
    P.event(root, "speaker_script", **{k: v for k, v in res.items() if k != "click_warnings"})
    return res


def cmd_lesson_plan(a):
    from pptv4 import docs
    root = P.run_dir(a.run_dir)
    title = _title(root)
    js = read_json(a.json or root / "_state" / "阶段3" / "lesson_plan.json")
    if not js.get("sections"):
        raise ValidationError("lesson_plan.json 需要 sections[]")
    js.setdefault("title", title + "｜教案设计")
    res = docs.render_doc(js, root / P.S3 / "教案设计", f"{title}｜教案设计", _primary(root))
    st = P.state(root)
    st["user_artifacts"]["lesson_plan"] = res.get("docx") or res.get("md") or "done"
    P.save_state(root, st)
    P.event(root, "lesson_plan", **res)
    return res


def cmd_organize(a):
    from pptv4 import docs
    root = P.run_dir(a.run_dir)
    return docs.organize(root, _title(root))


def main():
    ap = argparse.ArgumentParser(prog="ppt.py", description="PPT Skill v4 直出可编辑版")
    sp = ap.add_subparsers(dest="cmd", required=True)

    def add(name, fn, *args, help=""):
        p = sp.add_parser(name, help=help)
        for spec in args:
            flags, kw = spec
            p.add_argument(*flags, **kw)
        p.set_defaults(fn=fn)
        return p

    R = (["--run-dir"], {"required": True})
    add("init", cmd_init, (["--name"], {}), (["--ppt"], {}),
        help="新建项目：项目名=PPT名称，同时建 输入资料/<名称>/ 与 PPT输出/<名称>/（--ppt 由原始PPT文件名推名并登记）")
    add("doctor", cmd_doctor, help="环境自检：Python、依赖、LibreOffice、PDF 工具、字体、生图配置（附当前系统的修复命令）")
    add("status", cmd_status, R, help="当前阶段与下一步")
    add("decide", cmd_decide, R, (["decision"], {"choices": list(P.DECISIONS)}), (["--note"], {}), help="记录主控决策/用户确认")
    add("add-material", cmd_add_material, R, (["file"], {"nargs": "*"}),
        help="登记资料并提取文字（不带文件则扫描 输入资料/<项目名>/；只复制不移动，按内容去重）")
    add("extract-media", cmd_extract_media, R, (["file"], {}), (["--name"], {}), (["--first"], {"type": int}), (["--last"], {"type": int}),
        help="参考PPT→原图库+总览；PDF课本→页面总览")
    add("pdf-page", cmd_pdf_page, R, (["pdf"], {}), (["--page"], {"type": int, "required": True}), help="导出 PDF 单页看图")
    add("crop", cmd_crop, R, (["src"], {}), (["--box"], {"required": True}), (["--out"], {"required": True}), (["--page"], {"type": int}),
        help="按比例框裁图（图片或PDF页）")
    add("sync-plan", cmd_sync_plan, R, help="content.json → 阶段1_规划确认/内容规划.md（每批写完都跑）")
    add("check-plan", cmd_check_plan, R, help="检查 content.json（版式/数量/字数/图片来源/试排溢出）")
    add("theme-list", cmd_theme_list, help="列出主题（内置 + 主题库）")
    add("theme-preview", cmd_theme_preview, R, (["--themes"], {}), (["--pages"], {}), (["--with-content"], {"action": "store_true"}),
        help="默认自动挑 4 个主题出封面 2×2 对比图；--with-content 对选中主题出 封面+内容页 样张")
    add("theme-extract", cmd_theme_extract, (["src"], {}), (["--id"], {"required": True}), (["--name"], {}), (["--out"], {}),
        help="从优秀 PPT（pptx/pdf/图片/图片文件夹）提炼主题草稿 → 主题库/_草稿/<id>/")
    add("theme-save", cmd_theme_save, (["id"], {}), (["--src"], {}), (["--overwrite"], {"action": "store_true"}),
        help="主题草稿校验后入库 主题库/<id>.json")
    add("transition-list", cmd_transition_list, (["--markdown"], {"action": "store_true"}),
        help="过渡动画参考清单（默认 auto 按场景自动匹配，不询问用户）")
    add("images", cmd_images, R, (["--pages"], {}), (["--force"], {"action": "store_true"}), (["--dry-run"], {"action": "store_true"}),
        (["--cutout-pending"], {"action": "store_true"}),
        help="调生图接口生成 AI 插画/整页图（已有图跳过；--cutout-pending 只给 cutout 图批量去白底）")
    add("fetch-image", cmd_fetch_image, R, (["--url"], {"nargs": "+", "required": True}), (["--name"], {}), (["--page-url"], {}),
        (["--credit"], {}), help="下载网络图片（Google/百度/官网搜到的图）并登记出处，多张时出候选总览图")
    add("template-inspect", cmd_template_inspect, (["pptx"], {}), help="模板增量模式：列出模板每页形状（名称/id/文字）与可用版式")
    add("scene-list", cmd_scene_list, help="列出场景包（K12 / 开题答辩 / 工作汇报 / 医护）")
    add("page-types", cmd_page_types, (["--scene"], {"required": True}), (["--id"], {}),
        help="列出场景页型（--id 取完整骨架 JSON）+ 分区预设 + 组件说明")
    add("cutout", cmd_cutout, (["src"], {}), (["--out"], {}), help="去白底→透明PNG")
    add("image-key", cmd_image_key, (["--stdin"], {"action": "store_true"}), help="查看生图配置状态 / 从标准输入写入密钥（不回显密钥）")
    add("image-config", cmd_image_config, (["--base-url"], {}), (["--model"], {}), help="设置生图接口地址与模型（OpenAI 兼容接口，存本机配置目录）")
    add("build", cmd_build, R, (["--pages"], {}), (["--force"], {"action": "store_true"}), (["--no-render"], {"action": "store_true"}),
        help="排版生成可编辑PPT，自动加过渡动画（--pages 为试样；构建前 check-plan 必须 0 errors）")
    add("anim-inspect", cmd_anim_inspect, R, (["--page"], {"type": int}), help="3A：备份锁定稿并盘点每页对象，供写动画计划")
    add("anim-apply", cmd_anim_apply, R, (["--plan-file"], {"required": True}), help="3A：按动画计划给锁定稿原位加动画并校验")
    add("anim-reapply", cmd_anim_reapply, R, help="阶段2重建后按保存的动画计划重新加回")
    add("render", cmd_render, (["pptx"], {}), (["--out"], {}), help="渲染 PDF+总览图")
    add("lint", cmd_lint, (["pptx"], {}), (["--run-dir"], {}), help="成品检查：越界/字号下限/重叠/孤字/填充率/装饰/免责字样")
    add("script", cmd_script, R, (["--json"], {}), (["--notes"], {"action": "store_true"}), (["--skeleton"], {"action": "store_true"}),
        help="3B 逐字稿 md/docx/pdf（--notes 写回备注；--skeleton 按动画点击数生成骨架；自动核对「（点击）」数）")
    add("lesson-plan", cmd_lesson_plan, R, (["--json"], {}), help="3C 教案 md/docx/pdf（课件类）")
    add("organize", cmd_organize, R, help="阶段4 整理交付")
    a = ap.parse_args()
    if getattr(a, "run_dir", None):
        from pptv4 import paths
        paths.set_workspace(paths.workspace_of(a.run_dir))
    try:
        out = a.fn(a)
        if out is not None:
            print(json.dumps(out, ensure_ascii=False, indent=1))
        return 0
    except (ValidationError, FileNotFoundError, KeyError) as e:
        print(json.dumps({"status": "failed", "error": str(e)}, ensure_ascii=False))
        return 1


if __name__ == "__main__":
    sys.exit(main())
