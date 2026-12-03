"""版式组件库 v2（精致版）。设计语言：
- 大图主导：照片裁切铺满 + 圆角 + 柔和投影；抠图主体完整显示 + 背后柔光。
- 大字号层级：封面/章节超大标题，英文大字水印，数字用西文字体。
- 克制装饰：浅渐变底 + 一处柔光；卡片白底柔影，不用色条和圆形编号徽章。
- 统一网格：左右边距 96，内容区 y=204–816。
"""
from __future__ import annotations

from lxml import etree
from pptx.oxml.ns import qn

from .engine import (H, W, add_step, box, chart, gradient, image, label_box, line, natural_h, placeholder, rgb,
                     round_picture, soft_shadow, stamp, table, text, text_w)

M = 96
CX, CW = M, W - 2 * M
CY, CB = 204, 816


# ================================================================ 工具
def _num_font(ctx):
    return ctx.theme["fonts"].get("num", "Arial")


def _is_cutout(ctx, img):
    f = img and img.get("file")
    p = (ctx.base_dir / f) if f else None
    if not p or not p.is_file():
        return False
    if img.get("cutout") is not None:
        return bool(img["cutout"])
    try:
        from PIL import Image
        with Image.open(p) as im:
            if im.mode in ("RGBA", "LA", "P"):
                return im.convert("RGBA").getchannel("A").getextrema()[0] < 20
    except Exception:
        pass
    return False


def _kv(ctx, p):
    """本页可用的满版主视觉：页面自己的照片，否则 deck.kv。"""
    img = p.get("image")
    if img and img.get("mode", "background") == "background" and img.get("file") and not _is_cutout(ctx, img):
        if (ctx.base_dir / img["file"]).is_file():
            return img
    kv = ctx.deck.get("kv")
    if kv and kv.get("file") and (ctx.base_dir / kv["file"]).is_file():
        return kv
    return None


def _bg(ctx, s, dark=False):
    c = ctx.c
    if dark:
        gradient(s.background, [(0, c["primary_dark"], 100), (100, c["primary"], 100)], 315)
    else:
        gradient(s.background, [(0, c["bg"], 100), (100, c["bg2"], 100)], 90)


def _glow(ctx, s, x, y, d, color=None, op=70):
    """柔和色圆（纯色 + 透明度，PowerPoint/WPS/LibreOffice 渲染一致）。"""
    from .engine import set_alpha
    col = color or ctx.c["tint"]
    g = box(ctx, s, x, y, d, d, fill=col, shape="oval", name="装饰_光晕")
    set_alpha(g, op)
    return g


def _overlay(ctx, s, mode="left", dark=False):
    c = ctx.c
    col = c["primary_dark"] if dark else c["bg2"]
    o = box(ctx, s, 0, 0, W, H, fill=col, name="装饰_遮罩")
    if mode == "left":
        gradient(o, [(0, col, 97), (40, col, 90), (68, col, 25), (100, col, 0)], 0)
    else:
        gradient(o, [(0, col, 88), (55, col, 62), (100, col, 30)], 0)
    return o


def _watermark(ctx, s, x, y, w, h, word, size=150, color=None, op=7, align="l"):
    if word:
        text(ctx, s, x, y, w, h, word, size=size, bold=True, color=color or ctx.c["primary"], font=_num_font(ctx),
             alpha=op, align=align, valign="m", min_size=40, spacing=1.0, check=False, name="装饰_水印")


def _card(ctx, s, x, y, w, h, fill=None):
    c = ctx.c
    sh = box(ctx, s, x, y, w, h, fill=fill or c["surface"], shape="round", radius=ctx.theme.get("radius", 16))
    if ctx.theme.get("shadow"):
        soft_shadow(sh, blur=46, dist=14, alpha=9, color=c["primary_dark"])
    else:
        sh.line.color.rgb = rgb(c["line"])
        sh.line.width = 12700
    return sh


def _pic(ctx, s, x, y, w, h, img, prefer="cover"):
    """照片→裁切铺满（邮票框 / 圆角+投影 / 圆形）；抠图→完整显示+背后浅色圆。"""
    if not img:
        return None
    if _is_cutout(ctx, img):
        d = min(w, h) * 0.9
        _glow(ctx, s, x + (w - d) / 2, y + (h - d) / 2, d, op=100)
        return image(ctx, s, x, y, w, h, img, fit="contain")
    fit = img.get("fit", prefer)
    exists = bool(img.get("file")) and (ctx.base_dir / img["file"]).is_file()
    if img.get("shape") == "circle" and exists:
        d = min(w, h)
        cx, cy = x + (w - d) / 2, y + (h - d) / 2
        ring = box(ctx, s, cx - 10, cy - 10, d + 20, d + 20, fill="FFFFFF", shape="oval", name="装饰_圆框")
        soft_shadow(ring, blur=30, dist=8, alpha=18)
        pic = image(ctx, s, cx, cy, d, d, img, fit="cover")
        from .engine import circle_picture
        circle_picture(pic)
        return pic
    frame = img.get("frame", ctx.theme.get("photo_frame", "round"))
    if fit == "cover" and exists and frame == "stamp":
        pad = 16
        stamp(ctx, s, x, y, w, h)
        return image(ctx, s, x + pad, y + pad, w - 2 * pad, h - 2 * pad, img, fit="cover")
    return image(ctx, s, x, y, w, h, img, fit=fit, radius=ctx.theme.get("radius", 16) if fit == "cover" else None,
                 shadow=fit == "cover")


def _num(i, it=None):
    return (it or {}).get("tag") or f"{i + 1:02d}"


# ================================================================ 内容页外框
def chrome(ctx, s, p):
    if ctx.theme.get("style") == "board":
        return _chrome_board(ctx, s, p)
    c = ctx.c
    _bg(ctx, s)
    sec = ctx.section
    eyebrow = p.get("eyebrow") or (f"{sec[0]}  ·  {sec[1]}" if sec else ctx.deck.get("short_title", ""))
    if eyebrow:
        text(ctx, s, M, 50, 900, 30, eyebrow, size=19, bold=True, color=c["accent"], spc=2, valign="m")
    text(ctx, s, M, 80, 1180, 80, p.get("title", ""), size=52, bold=True, color=c["text"], font=ctx.font_t,
         valign="m", min_size=30, spacing=1.1)
    rule = box(ctx, s, M, 170, 420, 5, fill=c["primary"], name="装饰_标题线")
    gradient(rule, [(0, c["primary"], 100), (100, c["primary"], 0)], 0)
    if ctx.deck.get("page_number", True):
        text(ctx, s, 1340, 62, 164, 60, f"{ctx.slide_no:02d}", size=44, bold=True, color=c["primary"], font=_num_font(ctx),
             alpha=25, align="r", valign="m", check=False)
    if ctx.deck.get("short_title") and sec:
        text(ctx, s, M, 852, 800, 26, ctx.deck["short_title"], size=15, color=c["muted"], valign="m", check=False)
    ctx.X, ctx.W, ctx.B = CX, CW, CB
    return CX, CY, CW, CB - CY


STICKERS = {"question": "思考", "quiz": "练习"}


def _chrome_board(ctx, s, p):
    """课件画板式：渐变底 + 白色画板（细描边+柔影）+ 编号胶囊页眉 + 右侧竖条 + 底部暖色条。"""
    c = ctx.c
    gradient(s.background, [(0, c["bg"], 100), (60, c["bg2"], 100), (100, c["bg"], 100)], 135)
    strip = box(ctx, s, 0, H - 26, W, 26, fill=c["accent_tint"], name="装饰_底条")
    gradient(strip, [(0, c["accent_tint"], 100), (50, c["accent"], 35), (100, c["accent_tint"], 100)], 0)
    board = box(ctx, s, 40, 34, 1520, 826, fill=c["surface"], line=c["line"], line_w=3, shape="round", radius=30,
                name="装饰_画板")
    soft_shadow(board, blur=40, dist=10, alpha=12, color=c["primary_dark"])
    sticker = p.get("sticker", STICKERS.get(p.get("layout")))
    hx = 76
    if sticker:
        st = label_box(ctx, s, 20, 14, 118, 118, sticker, fill=c["accent"], size=34, shape="oval", shadow=True)
        st.line.color.rgb = rgb("FFFFFF")
        st.line.width = 76200
        hx = 160
        text(ctx, s, 60, 160, 100, 640, p.get("en", "THINKING" if sticker == "思考" else "PRACTICE"), size=72, bold=True,
             color=c["accent"], font=_num_font(ctx), alpha=16, check=False, name="装饰_竖排水印", vertical=True, valign="m")
    sec = ctx.section
    tag = p.get("tag") or (sec[0] if sec else f"{ctx.slide_no:02d}")
    tw = text_w(tag, 28) + 50
    pill = label_box(ctx, s, hx, 66, tw, 52, tag, fill=c["primary"], size=28, radius=26)
    gradient(pill, [(0, c["primary"], 100), (100, c["primary_dark"], 100)], 0)
    t_w = min(1080, text_w(p.get("title", ""), 40) + 20)
    text(ctx, s, hx + tw + 22, 58, t_w, 68, p.get("title", ""), size=40, bold=True, color=c["text"], valign="m", min_size=26,
         font=ctx.font_t)
    lx = hx + tw + 22 + t_w + 24
    if lx < 1440:
        ln = box(ctx, s, lx, 90, 1490 - lx, 4, fill=c["primary"], shape="round", radius=2, name="装饰_页眉线")
        gradient(ln, [(0, c["primary"], 10), (100, c["primary"], 100)], 0)
    box(ctx, s, 1500, 62, 10, 60, fill=c["primary"], shape="round", radius=5, name="装饰_页眉竖条")
    if ctx.deck.get("short_title"):
        text(ctx, s, 1060, 818, 440, 30, ctx.deck["short_title"] + f"   {ctx.slide_no:02d}", size=15, color=c["muted"],
             align="r", valign="m", check=False)
    X = 190 if sticker else 88
    ctx.X, ctx.W, ctx.B = X, 1512 - X, 800
    return X, 150, 1512 - X, 650


def _intro(ctx, s, p, y):
    if p.get("intro"):
        text(ctx, s, ctx.X, y, ctx.W, 46, p["intro"], size=24, color=ctx.c["muted"], valign="m", min_size=18)
        return 64
    return 0


def _conclusion(ctx, s, p, bottom):
    hl = p.get("highlight")
    if not hl:
        return 0
    c = ctx.c
    h = 80
    y = bottom - h
    X, Wd = ctx.X, ctx.W
    bg = box(ctx, s, X, y, Wd, h, fill=c["tint"], shape="round", radius=min(18, ctx.theme.get("radius", 16)))
    tag = label_box(ctx, s, X + 22, y + 20, 96, 40, p.get("highlight_tag", "结论"), fill=c["primary"], size=20, radius=20)
    t = text(ctx, s, X + 140, y + 6, Wd - 164, h - 12, hl, size=26, bold=True, color=c["primary_dark"], valign="m", min_size=18)
    if p.get("animate") == "steps":
        add_step(ctx, bg, tag, t)
    return h + 24


# ================================================================ 封面 / 章节 / 目录 / 结束 / 金句
def cover(ctx, s, p):
    """海报式封面：超大粗斜体标题（描边+投影）。
    - 有照片 KV：满版铺图，白字蓝描边压在图上；
    - 有抠图主体 image：浅渐变底 + 大标题 + 主体“破框”压在标题上；
    - thumbs：右下角一排圆形小图。"""
    c = ctx.c
    img = p.get("image")
    kv = _kv(ctx, p)
    hero = img if (img and _is_cutout(ctx, img)) else None
    title = p.get("title", "")
    t_size = 180 if len(title) <= 5 else (150 if len(title) <= 7 else 116)
    if kv and not hero:
        _bg(ctx, s)
        image(ctx, s, 0, 0, W, H, kv, fit="cover")
        o = box(ctx, s, 0, 0, W, H, fill=c["primary_dark"], name="装饰_遮罩")
        gradient(o, [(0, c["primary_dark"], 55), (55, c["primary_dark"], 20), (100, c["primary_dark"], 0)], 0)
        tcol, ocol, sub_fill, sub_col = "FFFFFF", c["primary"], "FFFFFF", c["primary_dark"]
        tx, ty, tw = M - 10, 250, 1420
    else:
        gradient(s.background, [(0, c["bg2"], 100), (55, c["bg"], 100), (100, c["tint"], 100)], 120)
        _glow(ctx, s, 820, -160, 1000, op=55)
        _glow(ctx, s, -260, 600, 640, color=c["accent_tint"], op=80)
        tcol, ocol, sub_fill, sub_col = c["primary"], "FFFFFF", c["primary"], "FFFFFF"
        tx, ty, tw = M - 10, 150, (1000 if hero else 1420)
    _watermark(ctx, s, 300, 300, 1300, 300, ctx.deck.get("en_title") or p.get("en"), size=210,
               color="FFFFFF" if (kv and not hero) else c["primary"], op=14 if (kv and not hero) else 7, align="r")
    if p.get("eyebrow"):
        text(ctx, s, M, 46, 1000, 40, p["eyebrow"], size=24, bold=True, color="FFFFFF" if (kv and not hero) else c["primary_dark"],
             spc=3, valign="m", tshadow=("000000", 35, 8, 2) if (kv and not hero) else None)
    nh = min(2.4 * t_size, natural_h([title], t_size, tw, 1.0))
    text(ctx, s, tx, ty, tw, nh + 30, title, size=t_size, bold=True, italic=True, color=tcol, font=ctx.font_t, min_size=80,
         spacing=1.0, outline=(ocol, 7), tshadow=(c["primary_dark"], 45, 18, 10))
    y2 = ty + nh + 50
    if p.get("subtitle"):
        sw = min(1000, text_w(p["subtitle"], 34) + 80)
        label_box(ctx, s, M, y2, sw, 70, p["subtitle"], fill=sub_fill, color=sub_col, size=34, radius=35, shadow=True)
        y2 += 100
    if p.get("meta"):
        text(ctx, s, M + 6, y2, 1000, 44, p["meta"], size=24, color="FFFFFF" if (kv and not hero) else c["muted"], valign="m",
             tshadow=("000000", 35, 8, 2) if (kv and not hero) else None)
    if hero:
        _glow(ctx, s, 980, 200, 640, color="FFFFFF", op=70)
        image(ctx, s, 900, 120, 700, 780, hero, fit="contain")
    thumbs = p.get("thumbs", [])
    for i, th in enumerate(thumbs[:4]):
        d = 150
        x = M + i * (d + 34)
        ring = box(ctx, s, x - 8, H - d - 78, d + 16, d + 16, fill="FFFFFF", shape="oval", name="装饰_圆框")
        soft_shadow(ring, blur=24, dist=6, alpha=16)
        image(ctx, s, x + 6, H - d - 64, d - 12, d - 12, th, fit="contain")


def section(ctx, s, p):
    c = ctx.c
    num = p.get("number", f"{ctx.slide_no:02d}")
    ctx.section = (num, p.get("title", ""))
    kv = _kv(ctx, p)
    _bg(ctx, s, dark=True)
    if kv:
        image(ctx, s, 0, 0, W, H, kv, fit="cover")
        _overlay(ctx, s, "full", dark=True)
    _glow(ctx, s, 900, -200, 900, color=c["primary"], op=25)
    text(ctx, s, 60, 70, 1100, 420, num, size=380, bold=True, color="FFFFFF", font=_num_font(ctx), alpha=14,
         valign="m", check=False, name="装饰_大编号", spacing=1.0)
    text(ctx, s, M + 4, 440, 900, 40, p.get("eyebrow") or f"PART {num}", size=24, bold=True, color=c["accent"], spc=6,
         valign="m", font=_num_font(ctx))
    text(ctx, s, M, 490, 1300, 130, p.get("title", ""), size=88, bold=True, color="FFFFFF", font=ctx.font_t, min_size=48,
         valign="m", spacing=1.05)
    if p.get("subtitle"):
        text(ctx, s, M, 640, 1100, 110, p["subtitle"], size=30, color="FFFFFF", alpha=82, min_size=20, spacing=1.4)


def agenda(ctx, s, p):
    c = ctx.c
    _bg(ctx, s)
    left = box(ctx, s, 0, 0, 560, H, fill=c["primary_dark"])
    gradient(left, [(0, c["primary_dark"], 100), (100, c["primary"], 100)], 300)
    _glow(ctx, s, 60, 380, 700, color=c["primary"], op=30)
    text(ctx, s, M, 300, 440, 120, p.get("title", "目录"), size=96, bold=True, color="FFFFFF", font=ctx.font_t, valign="m")
    text(ctx, s, M + 6, 430, 420, 44, p.get("eyebrow", "CONTENTS"), size=28, bold=True, color="FFFFFF", alpha=55, spc=8,
         font=_num_font(ctx), valign="m")
    box(ctx, s, M + 6, 500, 70, 6, fill=c["accent"])
    items = p.get("items", [])
    n = max(1, len(items))
    rh = min(132, 660 / n)
    y0 = 450 - rh * n / 2
    steps = p.get("animate") == "steps"
    for i, it in enumerate(items):
        it = it if isinstance(it, dict) else {"title": it}
        y = y0 + i * rh
        a = text(ctx, s, 660, y, 130, rh, f"{i + 1:02d}", size=60, bold=True, color=c["primary"], font=_num_font(ctx), valign="m")
        has_d = bool(it.get("desc"))
        b = text(ctx, s, 800, y + (rh * 0.1 if has_d else 0), 700, rh * (0.52 if has_d else 1), it["title"], size=36, bold=True,
                 color=c["text"], valign="b" if has_d else "m", min_size=22)
        d = text(ctx, s, 800, y + rh * 0.64, 700, rh * 0.32, it["desc"], size=21, color=c["muted"], min_size=15) if has_d else None
        ln = line(ctx, s, 660, y + rh, 1504, y + rh, c["line"], 1.2)
        if steps:
            add_step(ctx, a, b, d, ln)


def closing(ctx, s, p):
    c = ctx.c
    kv = _kv(ctx, p)
    _bg(ctx, s)
    if kv:
        image(ctx, s, 0, 0, W, H, kv, fit="cover")
        _overlay(ctx, s, "full")
    else:
        _glow(ctx, s, 300, -260, 1000, op=60)
        _glow(ctx, s, 1000, 480, 760, color=c["accent_tint"], op=70)
    _watermark(ctx, s, 0, 150, W, 220, p.get("en", "THANK YOU"), size=170, op=7, align="c")
    text(ctx, s, 160, 290, 1280, 180, p.get("title", "谢谢观看"), size=112, bold=True, color=c["primary_dark"], align="c",
         valign="m", font=ctx.font_t, min_size=56)
    bar = box(ctx, s, 740, 494, 120, 8, fill=c["primary"], shape="round", radius=4)
    gradient(bar, [(0, c["primary"], 100), (100, c["accent"], 100)], 0)
    if p.get("subtitle"):
        text(ctx, s, 200, 536, 1200, 100, p["subtitle"], size=32, color=c["text"], align="c", min_size=20, spacing=1.35)
    if p.get("meta"):
        text(ctx, s, 200, 760, 1200, 40, p["meta"], size=21, color=c["muted"], align="c", valign="m")


def full_image(ctx, s, p):
    _bg(ctx, s)
    img = p.get("image") or {"source": "full_page"}
    if not img.get("file") or not (ctx.base_dir / img["file"]).is_file():
        placeholder(ctx, s, 40, 40, W - 80, H - 80, img)
    else:
        image(ctx, s, 0, 0, W, H, img, fit="cover")


def statement(ctx, s, p):
    c = ctx.c
    kv = _kv(ctx, p)
    _bg(ctx, s, dark=True)
    if kv:
        image(ctx, s, 0, 0, W, H, kv, fit="cover")
        _overlay(ctx, s, "full", dark=True)
    _glow(ctx, s, 300, -100, 1000, color=c["primary"], op=25)
    text(ctx, s, 110, 40, 320, 320, "“", size=360, bold=True, color=c["accent"], font="Georgia", alpha=70, check=False,
         name="装饰_引号")
    text(ctx, s, 200, 220, 1200, 400, p.get("text", ""), size=60, bold=True, color="FFFFFF", align="c", valign="m",
         min_size=32, spacing=1.4, font=ctx.font_t)
    if p.get("source"):
        text(ctx, s, 200, 660, 1200, 50, "—— " + p["source"], size=26, color="FFFFFF", alpha=75, align="c", valign="m")


# ================================================================ 内容版式
def cards(ctx, s, p):
    c = ctx.c
    X, Y, Wd, Ht = chrome(ctx, s, p)
    Y += _intro(ctx, s, p, Y)
    bottom = ctx.B - _conclusion(ctx, s, p, ctx.B)
    items = [it if isinstance(it, dict) else {"text": it} for it in p.get("items", [])]
    n = len(items)
    cols = n if n <= 4 else 3
    rows = 1 if n <= 4 else 2
    gap = 36
    cw = (Wd - gap * (cols - 1)) / cols
    avail = bottom - Y
    has_img = any(it.get("image") for it in items)
    ih = min(230, (avail / rows) * 0.42) if has_img else 0
    cap_h = (avail - gap * (rows - 1)) / rows
    fixed = (ih + 24 if has_img else 0) + 34 + 70 + 66 + 50
    tsz = 30 if cols <= 2 else (28 if cols == 3 else 26)
    while tsz > 18 and max(natural_h([it.get("text", "")], tsz, cw - 72, 1.5) for it in items) + fixed > cap_h * 0.92:
        tsz -= 1
    need = max(natural_h([it.get("text", "")], tsz, cw - 72, 1.5) for it in items) if items else 0
    ch = min(cap_h, max(cap_h * 0.72, fixed + need))
    Y += (avail - (ch * rows + gap * (rows - 1))) / 2
    steps = p.get("animate") == "steps"
    for i, it in enumerate(items):
        r, k = divmod(i, cols)
        x, y = X + k * (cw + gap), Y + r * (ch + gap)
        sh = [_card(ctx, s, x, y, cw, ch)]
        yy = y + 30
        if has_img:
            if it.get("image"):
                sh.append(_pic(ctx, s, x + 20, y + 20, cw - 40, ih, it["image"]))
            yy = y + 20 + ih + 20
        sh.append(text(ctx, s, x + 36, yy, 140, 70, _num(i, it), size=58, bold=True,
                       color=c["primary"] if i % 2 == 0 else c["accent"], font=_num_font(ctx), valign="m"))
        ty = yy + 76
        if it.get("title"):
            sh.append(text(ctx, s, x + 36, ty, cw - 72, 56, it["title"], size=33, bold=True, color=c["text"], valign="m", min_size=20))
            ty += 68
        if it.get("text"):
            sh.append(text(ctx, s, x + 36, ty, cw - 72, y + ch - ty - 24, it["text"], size=tsz, color=c["text"], min_size=16,
                           spacing=1.5, valign="t"))
        if steps:
            add_step(ctx, *sh)


def bullets(ctx, s, p):
    c = ctx.c
    X, Y, Wd, Ht = chrome(ctx, s, p)
    Y += _intro(ctx, s, p, Y)
    bottom = ctx.B - _conclusion(ctx, s, p, ctx.B)
    img = p.get("image")
    side = p.get("side", "right")
    iw = int(Wd * p.get("image_ratio", 0.46)) if img else 0
    gap = 64
    tw = Wd - (iw + gap if img else 0)
    tx = X if (side == "right" or not img) else X + iw + gap
    avail = bottom - Y
    if img:
        _pic(ctx, s, X + Wd - iw if side == "right" else X, Y, iw, avail, img)
    pts = [pt if isinstance(pt, dict) else {"text": pt} for pt in p.get("points", [])]
    if not pts:
        return
    cols = 2 if (not img and len(pts) >= 4) else 1
    colw = (tw - 60 * (cols - 1)) / cols
    size = 36 if not img else 32

    def heights(sz):
        return [natural_h([pt.get("text", "")], sz if not pt.get("title") else sz - 3, colw - 96, 1.45)
                + (sz * 1.55 if pt.get("title") else 0) for pt in pts]
    while True:
        hs = heights(size)
        worst = max(sum(hs[j] for j in range(k, len(pts), cols)) + (len(range(k, len(pts), cols)) - 1) * 46 for k in range(cols))
        if worst <= avail * 0.82 or size <= 18:
            break
        size -= 1
    steps = p.get("animate") == "steps"
    for k in range(cols):
        idx = list(range(k, len(pts), cols))
        tot = sum(hs[j] for j in idx) + (len(idx) - 1) * 46
        y = Y + max(0, (avail - tot) / 2)
        x = tx + k * (colw + 60)
        for j in idx:
            pt, hh = pts[j], hs[j]
            sh = [text(ctx, s, x, y - 6, 84, size * 1.7, f"{j + 1:02d}", size=int(size * 1.2), bold=True, color=c["primary"],
                       font=_num_font(ctx), check=False)]
            ty = y
            if pt.get("title"):
                sh.append(text(ctx, s, x + 92, ty, colw - 96, size * 1.5, pt["title"], size=size + 2, bold=True, color=c["text"], valign="m"))
                ty += size * 1.55
            sh.append(text(ctx, s, x + 92, ty, colw - 96, hh - (ty - y) + 10, pt.get("text", ""),
                           size=size if not pt.get("title") else size - 3,
                           color=c["text"] if not pt.get("title") else c["muted"], min_size=16, spacing=1.45))
            if j + cols < len(pts):
                sh.append(line(ctx, s, x + 92, y + hh + 23, x + colw, y + hh + 23, c["line"], 1.2))
            if steps:
                add_step(ctx, *sh)
            y += hh + 46


def compare(ctx, s, p):
    c = ctx.c
    X, Y, Wd, Ht = chrome(ctx, s, p)
    Y += _intro(ctx, s, p, Y)
    bottom = ctx.B - _conclusion(ctx, s, p, ctx.B)
    gap = 110
    cw = (Wd - gap) / 2
    ch = bottom - Y
    has_img = any(p.get(k, {}).get("image") for k in ("left", "right"))
    need = max(natural_h(p.get(k, {}).get("points", []), 30, cw - 100, 1.45, 0.55) for k in ("left", "right"))
    ch2 = min(ch, 136 + (300 if has_img else 0) + need + 70)
    Y += (ch - ch2) / 2
    ch = ch2
    steps = p.get("animate") == "steps"
    for k, key in enumerate(("left", "right")):
        side = p.get(key, {})
        x = X + k * (cw + gap)
        col = c["primary"] if k == 0 else c["accent"]
        sh = [_card(ctx, s, x, Y, cw, ch)]
        sh.append(text(ctx, s, x + 44, Y + 34, cw - 88, 60, side.get("title", ""), size=36, bold=True, color=col, valign="m", min_size=22))
        sh.append(box(ctx, s, x + 46, Y + 104, 80, 6, fill=col, shape="round", radius=3))
        yy = Y + 136
        if side.get("image"):
            ih = max(120, min(270, Y + ch - yy - 34 - need))
            sh.append(_pic(ctx, s, x + 40, yy, cw - 80, ih, side["image"]))
            yy += ih + 28
        if side.get("points"):
            sh.append(text(ctx, s, x + 46, yy, cw - 92, Y + ch - yy - 28, side["points"], size=30, bullet=col, min_size=16,
                           spacing=1.45, para_gap=0.55))
        if steps:
            add_step(ctx, *sh)
    vs = label_box(ctx, s, X + cw + gap / 2 - 48, Y + ch / 2 - 48, 96, 96, p.get("vs", "VS"), fill=c["primary"], size=32,
                   shape="oval", shadow=True)
    gradient(vs, [(0, c["primary"], 100), (100, c["accent"], 100)], 45)


def process(ctx, s, p):
    c = ctx.c
    X, Y, Wd, Ht = chrome(ctx, s, p)
    Y += _intro(ctx, s, p, Y)
    bottom = ctx.B - _conclusion(ctx, s, p, ctx.B)
    st = [it if isinstance(it, dict) else {"title": it} for it in p.get("steps", [])]
    n = max(1, len(st))
    gap = 30
    cw = (Wd - gap * (n - 1)) / n
    need = max([natural_h([it.get("text", "")], 26, cw - 56, 1.5) for it in st] or [0])
    total = 146 + 120 + need + 40
    avail = bottom - Y
    if total < avail:
        Y += (avail - total) / 2
        bottom = Y + total
    cy = Y + 56
    line(ctx, s, X + cw / 2, cy, X + Wd - cw / 2, cy, c["line"], 3, dash=True)
    steps = p.get("animate") == "steps"
    for i, it in enumerate(st):
        x = X + i * (cw + gap)
        circ = label_box(ctx, s, x + cw / 2 - 56, cy - 56, 112, 112, _num(i, it), fill=c["primary"], size=40, shape="oval", shadow=True)
        gradient(circ, [(0, c["primary"], 100), (100, c["primary_dark"], 100)], 45)
        sh = [circ]
        top = cy + 90
        sh.append(_card(ctx, s, x, top, cw, bottom - top))
        sh.append(text(ctx, s, x + 24, top + 26, cw - 48, 56, it.get("title", ""), size=29, bold=True, color=c["text"], align="c",
                       valign="m", min_size=18))
        sh.append(box(ctx, s, x + cw / 2 - 20, top + 92, 40, 4, fill=c["accent"]))
        if it.get("text"):
            sh.append(text(ctx, s, x + 28, top + 116, cw - 56, bottom - top - 134, it["text"], size=26, color=c["text"], min_size=15,
                           spacing=1.5, align="c" if natural_h([it["text"]], 26, cw - 56) < 80 else "l"))
        if steps:
            add_step(ctx, *sh)


def timeline(ctx, s, p):
    c = ctx.c
    X, Y, Wd, Ht = chrome(ctx, s, p)
    Y += _intro(ctx, s, p, Y)
    bottom = ctx.B - _conclusion(ctx, s, p, ctx.B)
    ev = p.get("events", [])
    n = max(1, len(ev))
    cw = Wd / n
    need = max([natural_h([it.get("text", "")], 23, cw - 72, 1.5) for it in ev] or [0])
    total = 120 + 56 + 86 + need + 40
    if total < bottom - Y:
        Y += (bottom - Y - total) / 2
        bottom = Y + total
    ly = Y + 120
    tl = box(ctx, s, X, ly - 3, Wd, 6, fill=c["primary"], shape="round", radius=3)
    gradient(tl, [(0, c["primary"], 100), (100, c["accent"], 100)], 0)
    steps = p.get("animate") == "steps"
    for i, it in enumerate(ev):
        x = X + i * cw
        tm = str(it.get("time", ""))
        sh = [text(ctx, s, x + 10, Y, cw - 20, 90, tm, size=44, bold=True, color=c["primary"] if i % 2 == 0 else c["accent"],
                   align="c", valign="b", min_size=22, font=_num_font(ctx) if tm.isascii() else ctx.font_t)]
        sh.append(box(ctx, s, x + cw / 2 - 16, ly - 16, 32, 32, fill="FFFFFF", line=c["primary"], line_w=6, shape="oval"))
        top = ly + 56
        sh.append(_card(ctx, s, x + 14, top, cw - 28, bottom - top))
        sh.append(text(ctx, s, x + 36, top + 24, cw - 72, 50, it.get("title", ""), size=28, bold=True, color=c["text"], align="c",
                       valign="m", min_size=17))
        if it.get("text"):
            sh.append(text(ctx, s, x + 36, top + 86, cw - 72, bottom - top - 104, it["text"], size=23, color=c["muted"], min_size=15,
                           spacing=1.5, align="c" if natural_h([it["text"]], 23, cw - 72) < 80 else "l"))
        if steps:
            add_step(ctx, *sh)


def data_chart(ctx, s, p):
    c = ctx.c
    X, Y, Wd, Ht = chrome(ctx, s, p)
    Y += _intro(ctx, s, p, Y)
    bottom = ctx.B
    ins = p.get("insights", [])
    cw = Wd * (0.62 if ins else 1.0)
    _card(ctx, s, X, Y, cw, bottom - Y)
    chart(ctx, s, X + 30, Y + 24, cw - 60, bottom - Y - (70 if p["chart"].get("source") else 44), p["chart"])
    if p["chart"].get("source"):
        text(ctx, s, X + 34, bottom - 44, cw - 60, 30, "数据来源：" + p["chart"]["source"], size=15, color=c["muted"])
    if ins:
        x = X + cw + 56
        w = Wd - cw - 56
        n = len(ins)
        hh = min(170, (bottom - Y - 30 * (n - 1)) / n)
        y = Y + (bottom - Y - (hh * n + 30 * (n - 1))) / 2
        for i, t in enumerate(ins):
            sh = [text(ctx, s, x, y, 80, 60, f"{i + 1:02d}", size=40, bold=True, color=c["accent"] if i else c["primary"],
                       font=_num_font(ctx))]
            sh.append(text(ctx, s, x, y + 62, w, hh - 62, t, size=25, color=c["text"], min_size=16, spacing=1.45))
            if i < n - 1:
                sh.append(line(ctx, s, x, y + hh + 15, x + w, y + hh + 15, c["line"], 1.2))
            if p.get("animate") == "steps":
                add_step(ctx, *sh)
            y += hh + 30


def data_table(ctx, s, p):
    c = ctx.c
    X, Y, Wd, Ht = chrome(ctx, s, p)
    Y += _intro(ctx, s, p, Y)
    bottom = ctx.B - _conclusion(ctx, s, p, ctx.B)
    rows = p.get("rows", [])
    note_h = 44 if p.get("note") else 0
    th = min(bottom - Y - note_h - 20, (len(rows) + 1) * 84)
    Y += max(0, (bottom - Y - th - note_h) / 2)
    card = _card(ctx, s, X - 4, Y - 4, Wd + 8, th + 8)
    table(ctx, s, X, Y, Wd, th, p["columns"], rows, size=p.get("font_size", 26), highlight_col=p.get("highlight_col"))
    if p.get("note"):
        text(ctx, s, X, Y + th + 14, Wd, 32, p["note"], size=17, color=c["muted"])


def question(ctx, s, p):
    c = ctx.c
    X, Y, Wd, Ht = chrome(ctx, s, p)
    Y += _intro(ctx, s, p, Y)
    bottom = ctx.B
    img = p.get("image")
    iw = int(Wd * 0.4) if img else 0
    tw = Wd - (iw + 56 if img else 0)
    if img:
        _pic(ctx, s, X + Wd - iw, Y, iw, bottom - Y, img)
    qa = p.get("qa", [])
    n = max(1, len(qa))
    gap = 34
    bh = (bottom - Y - gap * (n - 1)) / n
    for i, it in enumerate(qa):
        y = Y + i * (bh + gap)
        lab = it.get("label") or ("思考" if n == 1 else f"问题 {i + 1}")
        lw = text_w(lab, 21) + 40
        label_box(ctx, s, X, y + 6, lw, 42, lab, fill=c["accent"], size=21, radius=21)
        qh = max(56, min(bh * 0.45, natural_h([it["q"]], 31, tw - lw - 24, 1.35) + 16))
        text(ctx, s, X + lw + 20, y, tw - lw - 20, qh, it["q"], size=31, bold=True, color=c["text"], min_size=20, spacing=1.35)
        ay = y + qh + 14
        ah = y + bh - ay
        if it.get("a"):
            card = box(ctx, s, X, ay, tw, ah, fill=c["surface"], shape="round", radius=min(16, ctx.theme.get("radius", 16)))
            soft_shadow(card, blur=30, dist=8, alpha=9, color=c["primary_dark"])
            bar = box(ctx, s, X, ay + 18, 8, ah - 36, fill=c["primary"], shape="round", radius=4)
            tag = text(ctx, s, X + 34, ay + 14, 200, 34, "参考答案", size=19, bold=True, color=c["primary"], spc=2, valign="m")
            body = text(ctx, s, X + 34, ay + 52, tw - 68, ah - 62, it["a"], size=27, color=c["text"], min_size=16, spacing=1.45)
            add_step(ctx, card, bar, tag, body)


def quiz(ctx, s, p):
    c = ctx.c
    X, Y, Wd, Ht = chrome(ctx, s, p)
    bottom = ctx.B
    img = p.get("image")
    iw = int(Wd * 0.32) if img else 0
    tw = Wd - (iw + 56 if img else 0)
    if img:
        _pic(ctx, s, X + Wd - iw, Y, iw, bottom - Y, img)
    tag = p.get("kind", "单选题")
    tgw = text_w(tag, 20) + 36
    label_box(ctx, s, X, Y + 8, tgw, 40, tag, fill=c["primary"], size=20, radius=20)
    stem_h = max(56, natural_h([p.get("stem", "")], 32, tw - tgw - 30, 1.4) + 10)
    text(ctx, s, X + tgw + 20, Y, tw - tgw - 20, stem_h, p.get("stem", ""), size=32, bold=True, color=c["text"], min_size=20,
         spacing=1.4)
    opts = p.get("options", [])
    letters = "ABCD"
    cols = 1 if any(text_w(o, 27) > tw / 2 - 150 for o in opts) else 2
    oy = Y + stem_h + 40
    exp_h = 124 if p.get("explanation") else 0
    rows = (len(opts) + cols - 1) // cols
    gap = 22
    oh = min(116, (bottom - oy - exp_h - 26 - gap * (rows - 1)) / max(1, rows))
    ow = (tw - gap * (cols - 1)) / cols
    ans = (p.get("answer") or "").strip().upper()
    for i, o in enumerate(opts):
        r, k = divmod(i, cols)
        x, y = X + k * (ow + gap), oy + r * (oh + gap)
        _card(ctx, s, x, y, ow, oh)
        label_box(ctx, s, x + 20, y + oh / 2 - 28, 56, 56, letters[i], fill=c["tint"], color=c["primary"], size=26, radius=12)
        text(ctx, s, x + 96, y + 6, ow - 120, oh - 12, o, size=30, color=c["text"], valign="m", min_size=16)
        if letters[i] == ans:
            hl = box(ctx, s, x - 3, y - 3, ow + 6, oh + 6, line=c["accent"], line_w=5, shape="round",
                     radius=ctx.theme.get("radius", 16) + 3)
            mark = label_box(ctx, s, x + ow - 170, y + oh / 2 - 22, 150, 44, "✓ 正确答案", fill=c["accent"], size=20, radius=22)
            add_step(ctx, hl, mark)
    if exp_h:
        ey = bottom - exp_h
        card = box(ctx, s, X, ey, tw, exp_h, fill=c["tint"], shape="round", radius=min(16, ctx.theme.get("radius", 16)))
        t1 = text(ctx, s, X + 30, ey + 14, 120, 34, "解析", size=20, bold=True, color=c["primary"], spc=2, valign="m")
        t2 = text(ctx, s, X + 30, ey + 52, tw - 60, exp_h - 62, p["explanation"], size=23, color=c["text"], min_size=15, spacing=1.4)
        add_step(ctx, card, t1, t2)


def image_grid(ctx, s, p):
    c = ctx.c
    X, Y, Wd, Ht = chrome(ctx, s, p)
    Y += _intro(ctx, s, p, Y)
    bottom = ctx.B - _conclusion(ctx, s, p, ctx.B)
    imgs = p.get("images", [])
    n = max(1, len(imgs))
    gap = 32
    cw = (Wd - gap * (n - 1)) / n
    cap = any(i.get("caption") for i in imgs)
    ih = bottom - Y - (34 if cap else 0)
    for i, im in enumerate(imgs):
        x = X + i * (cw + gap)
        sh = [_pic(ctx, s, x, Y, cw, ih, im)]
        if im.get("caption"):
            pw = min(cw - 40, text_w(im["caption"], 23) + 70)
            pill = label_box(ctx, s, x + (cw - pw) / 2, Y + ih - 27, pw, 54, im["caption"], fill=c["primary"], size=23, radius=27,
                             shadow=True)
            gradient(pill, [(0, c["primary"], 100), (100, c["primary_dark"], 100)], 0)
            sh.append(pill)
        if p.get("animate") == "steps":
            add_step(ctx, *sh)


def metrics(ctx, s, p):
    c = ctx.c
    X, Y, Wd, Ht = chrome(ctx, s, p)
    Y += _intro(ctx, s, p, Y)
    bottom = ctx.B - _conclusion(ctx, s, p, ctx.B)
    st = p.get("stats", [])
    n = max(1, len(st))
    gap = 36
    cw = (Wd - gap * (n - 1)) / n
    need = max([natural_h([it.get("desc", "")], 22, cw - 80, 1.5) for it in st] or [0])
    ch = min(bottom - Y, 46 + 150 + 70 + need + 50)
    Y += (bottom - Y - ch) / 2
    for i, it in enumerate(st):
        x = X + i * (cw + gap)
        col = c["primary"] if i % 2 == 0 else c["accent"]
        v = str(it.get("value", ""))
        sh = [_card(ctx, s, x, Y, cw, ch)]
        sh.append(text(ctx, s, x + 40, Y + 46, cw - 80, 150, v, size=104, bold=True, color=col, min_size=44,
                       font=_num_font(ctx) if v.isascii() else ctx.font_t, valign="m", spacing=1.0))
        sh.append(text(ctx, s, x + 40, Y + 206, cw - 80, 50, it.get("label", ""), size=28, bold=True, color=c["text"], min_size=18,
                       valign="m"))
        if it.get("desc"):
            sh.append(text(ctx, s, x + 40, Y + 266, cw - 80, ch - 290, it["desc"], size=22, color=c["muted"], min_size=15, spacing=1.5))
        if p.get("animate") == "steps":
            add_step(ctx, *sh)


def summary(ctx, s, p):
    c = ctx.c
    X, Y, Wd, Ht = chrome(ctx, s, p)
    Y += _intro(ctx, s, p, Y)
    bottom = ctx.B
    items = [it if isinstance(it, dict) else {"text": it} for it in p.get("items", [])]
    n = len(items)
    cols = 2 if n > 4 else 1
    rows = (n + cols - 1) // cols
    gx, gy = 48, 24
    cw = (Wd - gx * (cols - 1)) / cols
    rh = min(150 if cols == 1 else 136, (bottom - Y - gy * (rows - 1)) / max(1, rows))
    Y += ((bottom - Y) - (rh * rows + gy * (rows - 1))) / 2
    for i, it in enumerate(items):
        r, k = divmod(i, cols)
        x, y = X + k * (cw + gx), Y + r * (rh + gy)
        sh = [_card(ctx, s, x, y, cw, rh)]
        sh.append(text(ctx, s, x + 30, y, 100, rh, f"{i + 1:02d}", size=50, bold=True,
                       color=c["primary"] if i % 2 == 0 else c["accent"], font=_num_font(ctx), valign="m"))
        sh.append(box(ctx, s, x + 128, y + rh * 0.28, 2, rh * 0.44, fill=c["line"]))
        body = ([f"**{it['title']}**"] if it.get("title") else []) + ([it["text"]] if it.get("text") else [])
        sh.append(text(ctx, s, x + 156, y + 8, cw - 186, rh - 16, body, size=31, color=c["text"], valign="m", min_size=16,
                       spacing=1.35, para_gap=0.15, emph=c["text"]))
        if p.get("animate") == "steps":
            add_step(ctx, *sh)


def team(ctx, s, p):
    c = ctx.c
    X, Y, Wd, Ht = chrome(ctx, s, p)
    bottom = ctx.B
    ms = p.get("members", [])
    n = max(1, len(ms))
    gap = 36
    cw = (Wd - gap * (n - 1)) / n
    for i, m in enumerate(ms):
        x = X + i * (cw + gap)
        _card(ctx, s, x, Y, cw, bottom - Y)
        ph = min(200, cw - 120)
        px = x + (cw - ph) / 2
        photo = m.get("photo")
        if photo and photo.get("file") and (ctx.base_dir / photo["file"]).is_file():
            pic = image(ctx, s, px, Y + 44, ph, ph, photo, fit="cover")
            round_picture(pic, ph / 2)
        else:
            box(ctx, s, px, Y + 44, ph, ph, fill=c["tint"], shape="oval")
            text(ctx, s, px, Y + 44, ph, ph, (m.get("name") or "?")[:1], size=72, bold=True, color=c["primary"], align="c", valign="m")
        text(ctx, s, x + 20, Y + 70 + ph, cw - 40, 56, m.get("name", ""), size=34, bold=True, color=c["text"], align="c", valign="m")
        rw = text_w(m.get("role", ""), 20) + 48
        label_box(ctx, s, x + (cw - rw) / 2, Y + 134 + ph, rw, 42, m.get("role", ""), fill=c["primary"], size=20, radius=21)
        text(ctx, s, x + 36, Y + 200 + ph, cw - 72, bottom - Y - 220 - ph, m.get("desc", ""), size=21, color=c["muted"], min_size=14,
             spacing=1.5, align="c")


REGISTRY = {
    "cover":      (cover,      "封面：title, subtitle?, eyebrow?, meta?, image?(照片=满版底图；抠图=右侧主体)", {"title": 30, "subtitle": 40}),
    "agenda":     (agenda,     "目录：title?, items[2-6]{title, desc?}", {"items": (2, 6)}),
    "section":    (section,    "章节页：number, title, subtitle?, eyebrow?", {"title": 20, "subtitle": 50}),
    "cards":      (cards,      "要点卡片：title, intro?, items[2-6]{title, text, tag?, image?}, highlight?", {"items": (2, 6), "text": 90}),
    "bullets":    (bullets,    "要点/图文：title, intro?, points[str|{title,text}], image?, side=left|right, highlight?", {"points": (1, 6)}),
    "compare":    (compare,    "左右对比：title, left{title,points,image?}, right{...}, vs?, highlight?", {}),
    "process":    (process,    "流程步骤：title, steps[2-6]{title,text}", {"steps": (2, 6), "text": 60}),
    "timeline":   (timeline,   "时间轴：title, events[2-6]{time,title,text}", {"events": (2, 6), "text": 50}),
    "chart":      (data_chart, "原生图表：title, chart{type,categories,series[{name,values}],unit?,source?}, insights[0-3]", {"insights": (0, 3)}),
    "table":      (data_table, "原生表格：title, columns[], rows[][], highlight_col?, note?", {"rows": (1, 8)}),
    "question":   (question,   "问题链/填空（点击出答案）：title, qa[1-3]{q,a,label?}, image?", {"qa": (1, 3)}),
    "quiz":       (quiz,       "选择题（点击揭晓）：title, stem, options[2-4], answer, explanation?, image?, kind?", {"options": (2, 4)}),
    "statement":  (statement,  "金句/核心观点（深色满版）：text, source?", {"text": 60}),
    "image_grid": (image_grid, "多图并列：title, images[1-4]{...,caption?}, intro?, highlight?", {"images": (1, 4)}),
    "metrics":    (metrics,    "关键数字：title, stats[2-4]{value,label,desc?}, highlight?", {"stats": (2, 4)}),
    "summary":    (summary,    "总结：title, items[2-8](str|{title,text})", {"items": (2, 8)}),
    "closing":    (closing,    "结束页：title?, subtitle?, meta?, en?", {}),
    "full_image": (full_image, "整页生图：image{source=full_page,prompt}", {}),
    "team":       (team,       "团队：title, members[2-4]{name,role,desc,photo?}", {"members": (2, 4)}),
}

# 新版排版系统（推荐）：场景字号档 + 网格分区 + 组件，见 references/content-schema.md
from .compose import page as _page   # noqa: E402

REGISTRY["template"] = (lambda ctx, s, p: None, "模板页：template_slide(模板第几页), fill{形状名或 id:N: 文字|图片|null}, drop[]", {})
REGISTRY["page"] = (_page, "新版页面：kind(cover/section/agenda/content/closing), title, kicker, lead, preset, regions{slot:{items[组件]}}, summary", {})
