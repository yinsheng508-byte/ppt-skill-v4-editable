"""主题库：内置主题（assets/themes）+ 用户主题库（<工作区>/主题库 或 PPT_THEME_DIR，Skill 升级不覆盖），
以及「从优秀 PPT 提炼主题」：脚本算配色/字体/圆角/阴影，主控看总览图补插画风格与适用场景。"""
from __future__ import annotations

import colorsys
import json
import re
import shutil
import subprocess
import tempfile
import zipfile
from collections import Counter
from pathlib import Path
from xml.etree import ElementTree as ET

from .validation import ValidationError

from . import paths

BUILTIN_DIR = paths.ASSETS_DIR / "themes"


def _user_dir():
    return paths.user_theme_dir()


def _draft_dir():
    return paths.user_theme_dir() / "_草稿"


COLOR_KEYS = ["primary", "primary_dark", "accent", "bg", "bg2", "surface", "tint", "accent_tint", "text", "muted", "line"]
TODO = "TODO"

NS = {"a": "http://schemas.openxmlformats.org/drawingml/2006/main",
      "p": "http://schemas.openxmlformats.org/presentationml/2006/main"}


# ---------------------------------------------------------------- 查找 / 列表
def theme_path(theme_id):
    """查找顺序：用户主题库 → 内置主题 → 提炼草稿（便于入库前先出样张验证）。"""
    for p in (_user_dir() / f"{theme_id}.json", BUILTIN_DIR / f"{theme_id}.json", _draft_dir() / theme_id / "theme.json"):
        if p.is_file():
            return p
    return None


def all_themes():
    """[(theme_dict, source)]，用户主题覆盖同名内置主题。"""
    out = {}
    for src, d in (("内置", BUILTIN_DIR), ("主题库", _user_dir())):
        for p in sorted(d.glob("*.json")) if d.is_dir() else []:
            try:
                t = json.loads(p.read_text(encoding="utf-8"))
            except ValueError:
                continue
            out[t.get("id", p.stem)] = (t, src)
    return list(out.values())


def available_ids():
    return [t["id"] for t, _ in all_themes()]


# ---------------------------------------------------------------- 4 封面候选
DEFAULT_COVER_THEMES = {
    "k12": ["k12_forest", "k12_sky", "k12_ink", "contest_vivid"],
    "thesis": ["academic_blue", "biz_navy", "k12_ink", "contest_vivid"],
    "report": ["biz_navy", "academic_blue", "contest_vivid", "k12_forest"],
    "medical": ["medical_teal", "k12_sky", "academic_blue", "k12_forest"],
}


def pick_candidates(deck, scene_id, default_theme, n=4):
    """场景默认主题 → 题材关键词命中的主题（用户主题库优先）→ 场景常用主题，去重取 n 个。"""
    text = " ".join(str(deck.get(k, "")) for k in ("title", "subtitle", "subject", "scene", "meta"))
    tag_user, tag_builtin, scene_user = [], [], []
    for t, src in all_themes():
        tags = [s for s in t.get("scenes", []) if s and s not in ("K12课件",)]
        if any(tag in text for tag in tags):                     # 题材标签命中优先
            (tag_user if src == "主题库" else tag_builtin).append(t["id"])
        elif src == "主题库" and scene_id in t.get("scene_ids", []):
            scene_user.append(t["id"])
    order = ([deck["theme"]] if deck.get("theme") else []) + [default_theme] + tag_user + tag_builtin + scene_user \
        + DEFAULT_COVER_THEMES.get(scene_id, DEFAULT_COVER_THEMES["report"])
    ids = set(available_ids())
    out = []
    for th in order:
        if th in ids and th not in out:
            out.append(th)
    return out[:n]


# ---------------------------------------------------------------- 颜色工具
def _rgb(h):
    h = h.strip().lstrip("#")
    return tuple(int(h[i:i + 2], 16) for i in (0, 2, 4))


def _hex(rgb):
    return "".join(f"{max(0, min(255, int(round(c)))):02X}" for c in rgb)


def _hls(h):
    r, g, b = (c / 255 for c in _rgb(h))
    return colorsys.rgb_to_hls(r, g, b)


def _mix(a, b, t):
    """a 与 b 混合，t 为 b 的占比。"""
    ra, rb = _rgb(a), _rgb(b)
    return _hex(tuple(x * (1 - t) + y * t for x, y in zip(ra, rb)))


def _with_l(h, light):
    hh, _, s = _hls(h)
    r, g, b = colorsys.hls_to_rgb(hh, max(0, min(1, light)), s)
    return _hex((r * 255, g * 255, b * 255))


def _lum(h):
    def ch(c):
        c /= 255
        return c / 12.92 if c <= 0.03928 else ((c + 0.055) / 1.055) ** 2.4
    r, g, b = _rgb(h)
    return 0.2126 * ch(r) + 0.7152 * ch(g) + 0.0722 * ch(b)


def contrast(a, b):
    la, lb = sorted((_lum(a), _lum(b)), reverse=True)
    return (la + 0.05) / (lb + 0.05)


def _ensure_contrast(fg, bg, target):
    """不够对比度就逐步压暗（浅底）或提亮（深底）前景色。"""
    dark_bg = _lum(bg) < 0.25
    _, l, _ = _hls(fg)
    while contrast(fg, bg) < target and 0.02 < l < 0.98:
        l = l + 0.04 if dark_bg else l - 0.04
        fg = _with_l(fg, l)
    return fg


def _saturated(h):
    _, l, s = _hls(h)
    return s > 0.25 and 0.12 < l < 0.75


def _hue_gap(a, b):
    ha, hb = _hls(a)[0], _hls(b)[0]
    d = abs(ha - hb)
    return min(d, 1 - d) * 360


# ---------------------------------------------------------------- 读 PPTX
def _color_of(el, scheme):
    if el is None:
        return None
    s = el.find("a:srgbClr", NS)
    if s is not None:
        return s.get("val", "").upper() or None
    sc = el.find("a:schemeClr", NS)
    if sc is not None:
        key = {"tx1": "dk1", "bg1": "lt1", "tx2": "dk2", "bg2": "lt2"}.get(sc.get("val"), sc.get("val"))
        return scheme.get(key)
    sy = el.find("a:sysClr", NS)
    if sy is not None:
        return (sy.get("lastClr") or "").upper() or None
    return None


def _read_pptx(pptx):
    scheme, fonts_theme = {}, {}
    fills, texts, sizes, fonts = Counter(), Counter(), Counter(), Counter()
    geom, shadow_n, shape_n, slides = Counter(), 0, 0, 0
    with zipfile.ZipFile(pptx) as z:
        names = z.namelist()
        th = sorted(n for n in names if re.fullmatch(r"ppt/theme/theme\d+\.xml", n))
        if th:
            root = ET.fromstring(z.read(th[0]))
            cs = root.find(".//a:clrScheme", NS)
            if cs is not None:
                for c in cs:
                    key = c.tag.split("}")[1]
                    v = _color_of(c, {})
                    if v:
                        scheme[key] = v
            for role, tag in (("major", "a:majorFont"), ("minor", "a:minorFont")):
                f = root.find(f".//{tag}", NS)
                if f is not None:
                    fonts_theme[role] = {k: (f.find(f"a:{k}", NS).get("typeface") if f.find(f"a:{k}", NS) is not None else "")
                                         for k in ("latin", "ea")}
        for n in sorted(names):
            if not re.fullmatch(r"ppt/slides/slide\d+\.xml", n):
                continue
            slides += 1
            root = ET.fromstring(z.read(n))
            bg = root.find(".//p:bg//a:solidFill", NS)
            c = _color_of(bg, scheme)
            if c:
                fills[c] += 12192000 * 6858000
            for sp in root.iter(f"{{{NS['p']}}}sp"):
                shape_n += 1
                pr = sp.find("p:spPr", NS)
                if pr is None:
                    continue
                ext = pr.find("a:xfrm/a:ext", NS)
                area = int(ext.get("cx", 0)) * int(ext.get("cy", 0)) if ext is not None else 0
                c = _color_of(pr.find("a:solidFill", NS), scheme)
                if c:
                    fills[c] += area
                g = pr.find("a:prstGeom", NS)
                if g is not None:
                    geom[g.get("prst")] += 1
                if pr.find("a:effectLst/a:outerShdw", NS) is not None:
                    shadow_n += 1
                for r in sp.iter(f"{{{NS['a']}}}r"):
                    t = (r.findtext("a:t", "", NS) or "").strip()
                    if not t:
                        continue
                    rpr = r.find("a:rPr", NS)
                    if rpr is None:
                        continue
                    tc = _color_of(rpr.find("a:solidFill", NS), scheme)
                    if tc:
                        texts[tc] += len(t)
                    if rpr.get("sz"):
                        sizes[int(rpr.get("sz")) // 100] += len(t)
                    for k in ("a:ea", "a:latin"):
                        f = rpr.find(k, NS)
                        if f is not None and f.get("typeface") and not f.get("typeface").startswith("+"):
                            fonts[f.get("typeface")] += len(t)
            for pic in root.iter(f"{{{NS['p']}}}pic"):
                pr = pic.find("p:spPr", NS)
                g = pr.find("a:prstGeom", NS) if pr is not None else None
                if g is not None:
                    geom[g.get("prst")] += 1
    return {"slides": slides, "scheme": scheme, "theme_fonts": fonts_theme, "fills": fills, "texts": texts,
            "sizes": sizes, "fonts": fonts, "geom": geom, "shadow_ratio": shadow_n / max(1, shape_n)}


# ---------------------------------------------------------------- 图片调色板
def _palette(images, k=10):
    from PIL import Image
    cnt = Counter()
    for p in images:
        with Image.open(p) as im:
            im = im.convert("RGB")
            im.thumbnail((240, 240))
            q = im.quantize(colors=k, method=Image.Quantize.MEDIANCUT)
            pal = q.getpalette()
            for n, idx in q.getcolors():
                cnt[_hex(pal[idx * 3: idx * 3 + 3])] += n
    return cnt


def _render_images(src, work):
    """pptx/pdf → 页面 PNG；图片或图片文件夹原样返回。"""
    from .render import pdf_to_pngs, to_pdf
    src = Path(src)
    if src.is_dir():
        return sorted(p for p in src.iterdir() if p.suffix.lower() in (".png", ".jpg", ".jpeg", ".webp"))
    ext = src.suffix.lower()
    if ext in (".png", ".jpg", ".jpeg", ".webp"):
        return [src]
    pdf = src if ext == ".pdf" else to_pdf(src, work / "src.pdf")
    return pdf_to_pngs(pdf, work / "pages", dpi=50)


# ---------------------------------------------------------------- 推导主题
def _derive(info, pal):
    total_fill = sum(info["fills"].values()) if info else 0
    weights = Counter()
    if info:
        for c, a in info["fills"].items():
            weights[c] += a / max(1, total_fill)
    pt = sum(pal.values()) or 1
    for c, n in pal.items():
        weights[c] += n / pt
    ranked = [c for c, _ in weights.most_common()]
    light = [c for c in ranked if _hls(c)[1] > 0.86]
    bg = light[0] if light else "F6F7F9"
    if info and info["texts"]:
        darks = [c for c, _ in info["texts"].most_common() if _hls(c)[1] < 0.35]
        text = darks[0] if darks else "1F2328"
    else:
        darks = [c for c in ranked if _hls(c)[1] < 0.25]
        text = darks[0] if darks else "1F2328"
    sat = [c for c in ranked if _saturated(c)]
    if info:   # 文字里的强调色也算（标题色常是主色）
        sat += [c for c, _ in info["texts"].most_common() if _saturated(c) and c not in sat]
        sat += [v for k, v in info["scheme"].items() if k.startswith("accent") and _saturated(v) and v not in sat]
    primary = sat[0] if sat else "1E4E8C"
    accent = next((c for c in sat[1:] if _hue_gap(c, primary) > 40), None) or _with_l(primary, 0.55)
    primary = _ensure_contrast(primary, bg, 3.0)
    text = _ensure_contrast(text, bg, 7.0)
    hp, lp, _ = _hls(primary)
    colors = {
        "primary": primary,
        "primary_dark": _with_l(primary, lp * 0.62),
        "accent": accent,
        "bg": bg,
        "bg2": _mix(bg, "FFFFFF", 0.6),
        "surface": "FFFFFF",
        "tint": _mix(primary, "FFFFFF", 0.86),
        "accent_tint": _mix(accent, "FFFFFF", 0.86),
        "text": text,
        "muted": _ensure_contrast(_mix(text, bg, 0.45), bg, 4.5),
        "line": _mix(text, bg, 0.85),
    }
    return colors


def _font_installed(name):
    if not shutil.which("fc-list"):
        return None
    try:
        out = subprocess.run(["fc-list", ":", "family"], capture_output=True, timeout=30).stdout.decode("utf-8", "ignore")
    except (OSError, subprocess.TimeoutExpired):
        return None
    return name.lower() in out.lower()


def _pick_fonts(info):
    title = body = None
    if info:
        ranked = [f for f, _ in info["fonts"].most_common()]
        tf = info["theme_fonts"]
        title = (tf.get("major") or {}).get("ea") or (ranked[0] if ranked else None)
        body = (tf.get("minor") or {}).get("ea") or (ranked[1] if len(ranked) > 1 else title)
    title, body = title or "微软雅黑", body or title or "微软雅黑"
    notes = []
    for role, f in (("title", title), ("body", body)):
        ok = _font_installed(f)
        if ok is False:
            notes.append(f"字体「{f}」本机未安装：预览会回退；跨平台交付建议改「微软雅黑」，Mac 上另设 deck.font_ea=\"PingFang SC\"")
    return {"title": title, "body": body, "num": "Arial"}, notes


def extract(src, theme_id, name, out_dir=None):
    if not re.fullmatch(r"[a-z][a-z0-9_]{2,40}", theme_id):
        raise ValidationError("主题 id 只能用小写字母/数字/下划线，字母开头，3–41 位（如 my_mint）")
    src = Path(src).expanduser().resolve()
    if not src.exists():
        raise ValidationError(f"文件不存在：{src}")
    out = Path(out_dir) if out_dir else _draft_dir() / theme_id
    out.mkdir(parents=True, exist_ok=True)
    work = Path(tempfile.mkdtemp(prefix="pptv4_theme_"))
    try:
        info = _read_pptx(src) if src.suffix.lower() == ".pptx" else None
        imgs = _render_images(src, work)
        if not imgs and not info:
            raise ValidationError("没有可分析的页面（支持 .pptx / .pdf / 图片 / 图片文件夹）")
        pal = _palette(imgs[:40]) if imgs else Counter()
        colors = _derive(info, pal)
        fonts, font_notes = _pick_fonts(info)
        geom = info["geom"] if info else Counter()
        round_ratio = (geom.get("roundRect", 0) + geom.get("ellipse", 0)) / max(1, sum(geom.values()))
        radius = 18 if round_ratio > 0.4 else 10 if round_ratio > 0.15 else 4
        shadow = bool(info and info["shadow_ratio"] > 0.2)
        overlay = "dark" if _hls(colors["primary"])[1] < 0.3 else "light"
        theme = {"id": theme_id, "name": name, "scenes": [TODO + "：适用题材/场景标签，如 历史、语文"],
                 "scene_ids": [], "colors": colors, "fonts": fonts, "radius": radius, "shadow": shadow, "overlay": overlay,
                 "illustration_style": TODO + "：主控看 原PPT总览.jpg 后写一句插画风格（画风、色调、质感，结尾加“无文字”）",
                 "style": "board" if radius >= 14 else "editorial", "photo_frame": "round",
                 "source": {"file": src.name, "kind": "extracted"}}
        (out / "theme.json").write_text(json.dumps(theme, ensure_ascii=False, indent=1), encoding="utf-8")
        sheet = None
        if imgs:
            from .render import contact_sheet
            sheet = contact_sheet(imgs[:16], out / "原PPT总览.jpg", cols=4)
        _swatch(colors, out / "色板.png")
        report = _report(theme, info, pal, font_notes, src)
        (out / "风格提炼报告.md").write_text(report, encoding="utf-8")
        return {"draft": str(out / "theme.json"), "report": str(out / "风格提炼报告.md"), "swatch": str(out / "色板.png"),
                "overview": str(sheet) if sheet else None, "colors": colors, "fonts": fonts, "radius": radius, "shadow": shadow,
                "todo": ["看 原PPT总览.jpg 与 色板.png，必要时改 colors；填写 illustration_style、scenes、scene_ids；"
                         "theme-preview --themes " + theme_id + " 验证；theme-save " + theme_id + " 入库"]}
    finally:
        shutil.rmtree(work, ignore_errors=True)


def _swatch(colors, out):
    from PIL import Image, ImageDraw
    w, h = 140, 120
    im = Image.new("RGB", (w * len(COLOR_KEYS), h + 30), "white")
    d = ImageDraw.Draw(im)
    for i, k in enumerate(COLOR_KEYS):
        d.rectangle([i * w, 0, (i + 1) * w - 1, h], fill="#" + colors[k])
        d.text((i * w + 6, h + 6), f"{k} {colors[k]}", fill=(40, 40, 40))
    im.save(out)


def _report(theme, info, pal, font_notes, src):
    c = theme["colors"]
    L = [f"# 风格提炼报告｜{theme['name']}（{theme['id']}）", "", f"- 来源：{src.name}", ""]
    L += ["## 推导配色", "", "| 角色 | 色值 |", "|---|---|"] + [f"| {k} | #{c[k]} |" for k in COLOR_KEYS]
    L += ["", f"- 正文/背景对比度：{contrast(c['text'], c['bg']):.1f}（≥7 佳，≥4.5 合格）",
          f"- 主色/背景对比度：{contrast(c['primary'], c['bg']):.1f}（标题用，≥3 合格）", ""]
    if info:
        L += ["## 原 PPT 统计", "", f"- 页数：{info['slides']}",
              "- 模板配色方案：" + "、".join(f"{k}=#{v}" for k, v in info["scheme"].items()),
              "- 面积最大的填充色：" + "、".join(f"#{k}" for k, _ in info["fills"].most_common(6)),
              "- 最常用文字色：" + "、".join(f"#{k}" for k, _ in info["texts"].most_common(5)),
              "- 常用字号(pt)：" + "、".join(f"{k}" for k, _ in info["sizes"].most_common(6)),
              "- 字体：" + "、".join(f"{k}" for k, _ in info["fonts"].most_common(5)),
              f"- 形状：{dict(info['geom'].most_common(5))}；阴影占比 {info['shadow_ratio']:.0%}", ""]
    if pal:
        L += ["## 页面主色调（渲染图）", "", "、".join(f"#{k}" for k, _ in pal.most_common(10)), ""]
    if font_notes:
        L += ["## 字体提醒", ""] + [f"- {n}" for n in font_notes] + [""]
    L += ["## 主控待办", "", "1. 对照总览图核对 primary / accent / bg，不像就直接改 theme.json 的 colors。",
          "2. 填写 illustration_style（AI 插画的画风描述）与 scenes（题材标签，用于 4 封面自动候选）、scene_ids（k12/thesis/report/medical）。",
          "3. 只提炼配色、字体与风格描述；不复制原 PPT 的图片、logo 与具体版式。", ""]
    return "\n".join(L)


# ---------------------------------------------------------------- 入库
def validate_theme(t):
    errs = []
    for k in ("id", "name", "colors", "fonts", "illustration_style"):
        if k not in t:
            errs.append(f"缺字段 {k}")
    for k in COLOR_KEYS:
        v = (t.get("colors") or {}).get(k)
        if not (isinstance(v, str) and re.fullmatch(r"[0-9A-Fa-f]{6}", v)):
            errs.append(f"colors.{k} 不是 6 位色值")
    if json.dumps(t, ensure_ascii=False).find(TODO) >= 0:
        errs.append("还有 TODO 未填写（illustration_style / scenes）")
    if not errs:
        c = t["colors"]
        if contrast(c["text"], c["bg"]) < 4.5:
            errs.append(f"正文与背景对比度 {contrast(c['text'], c['bg']):.1f} < 4.5")
    return errs


def save(theme_id, src=None, overwrite=False):
    p = Path(src) if src else _draft_dir() / theme_id / "theme.json"
    if not p.is_file():
        raise ValidationError(f"找不到主题草稿：{p}（先 theme-extract）")
    t = json.loads(p.read_text(encoding="utf-8"))
    if t.get("id") != theme_id:
        raise ValidationError(f"草稿 id 是 {t.get('id')}，与 {theme_id} 不一致")
    errs = validate_theme(t)
    if errs:
        raise ValidationError("主题还不能入库：" + "；".join(errs))
    _user_dir().mkdir(parents=True, exist_ok=True)
    dst = _user_dir() / f"{theme_id}.json"
    if dst.exists() and not overwrite:
        raise ValidationError(f"主题库已有 {theme_id}，确认覆盖请加 --overwrite")
    warn = f"与内置主题同名，主题库版本将优先生效" if (BUILTIN_DIR / f"{theme_id}.json").is_file() else None
    dst.write_text(json.dumps(t, ensure_ascii=False, indent=1), encoding="utf-8")
    return {"saved": str(dst), "warning": warn}
