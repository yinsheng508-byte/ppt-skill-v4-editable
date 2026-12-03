"""新版排版系统（layout: "page"）：场景字号档 + 24 列网格分区 + 组件自由组合 + 整页统一缩放。

设计原则（去 AI 感）：
- 字号由场景定档（K12 正文 24pt、答辩 18pt…），只在放不下时整页统一收缩到下限，从不放大填空；
- 图片是弹性组件：分区剩余高度全部给图，空白由图吃掉，而不是靠装饰或放大字；
- 不画无信息的装饰（英文水印、PART 01、巨大编号、光晕）；装饰只允许情境主题物 motif / 浅底纹 bg_image / 机构 logo；
- 图文咬合：引线标注、圆形放大、步骤照片串、大括号分类、挖空答案点击出现。

页面结构：
{"layout":"page", "kind":"content|cover|section|agenda|closing", "title", "kicker", "lead", "preset", "regions":{...}, "summary"}
"""
from __future__ import annotations

import math
import re

from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from lxml import etree

from . import textfit as tf
from .engine import (H, W, PT_PER_PX, E, _set_font, add_step, box, chart as native_chart, circle_picture, gradient, image,
                     line, placeholder, rgb, round_picture, soft_shadow)

MX = 64                    # 左右页边距
BOTTOM = 860               # 内容下边界
GAP = 26                   # 分区间距
ITEM_GAP = 20              # 组件间距

# ================================================================ 基础
_RICH = re.compile(r"(\*\*.+?\*\*)")


def px(pt):
    return pt / PT_PER_PX


class T:
    """当前页字号（像素），带整页缩放系数 k。"""

    def __init__(self, ctx, k=1.0):
        sc = ctx.scene
        self.k = k
        self.base = {n: px(v) for n, v in sc["sizes_pt"].items()}
        self.floor_body = px(sc["min_pt"]["body"])
        self.floor_small = px(sc["min_pt"]["small"])
        self.spacing = sc.get("line_spacing", 1.3)
        self.gap = sc.get("para_gap", 0.3)

    def __call__(self, name):
        b = self.base.get(name, self.base["body"])
        if name in ("big", "cover_title", "title"):
            return b
        floor = self.floor_small if name in ("caption", "label", "note", "kicker") else self.floor_body
        return b if b <= floor else max(floor, b * self.k)


def col(ctx, name):
    c = ctx.c
    return {"text": c["text"], "primary": c["primary"], "dark": c["primary_dark"], "muted": c["muted"],
            "accent": c["accent"], "white": "FFFFFF", "red": "C8332B"}.get(name, name if re.fullmatch(r"[0-9A-Fa-f]{6}", str(name or "")) else c["text"])


def emph_color(ctx):
    e = ctx.scene.get("emph", "accent")
    return col(ctx, "accent" if e == "accent" else e)


def write(ctx, tframe, paras, size, color=None, bold=False, align="l", spacing=None, para_gap=None, font=None,
          marker=None, marker_color=None, hang=0, first=True):
    """写段落：支持 **重点**（加粗 + 场景强调色）；marker 为行首符（● ✓ ➤ ①…），hang 为悬挂缩进像素。"""
    t = ctx.ty
    spacing = spacing or t.spacing
    para_gap = t.gap if para_gap is None else para_gap
    font = font or ctx.font_b
    color = col(ctx, color or "text")
    tframe.word_wrap = True
    for i, ptxt in enumerate(paras):
        p = tframe.paragraphs[0] if (i == 0 and first) else tframe.add_paragraph()
        p.alignment = {"l": PP_ALIGN.LEFT, "c": PP_ALIGN.CENTER, "r": PP_ALIGN.RIGHT, "j": PP_ALIGN.JUSTIFY}[align]
        p.line_spacing = spacing
        if i > 0:
            p.space_before = E(0) if para_gap == 0 else _pt(size * para_gap)
        if hang:
            pPr = p._p.get_or_add_pPr()
            pPr.set("marL", str(int(hang * 7620)))
            pPr.set("indent", str(int(-hang * 7620)))
        if marker:
            r = p.add_run()
            r.text = (marker[i] if isinstance(marker, list) else marker) + " "
            _set_font(r, font, size * (0.62 if marker in ("●", "■") else 0.95), col(ctx, marker_color or "primary"), True)
        for seg in _RICH.split(str(ptxt)):
            if not seg:
                continue
            r = p.add_run()
            if seg.startswith("**") and seg.endswith("**") and len(seg) > 4:
                r.text = seg[2:-2]
                _set_font(r, font, size, emph_color(ctx), True)
            else:
                r.text = seg
                _set_font(r, font, size, color, bold)


def _pt(v_px):
    from pptx.util import Pt
    return Pt(v_px * PT_PER_PX)


def tbox(ctx, s, x, y, w, h, paras, size, color=None, bold=False, align="l", valign="t", name=None, **kw):
    paras = paras if isinstance(paras, list) else [paras]
    if len(paras) == 1 and paras[0] and not kw.get("marker"):
        for k in (1.0, 0.97, 0.94):         # 末行只剩 1–2 个字：微调字号消掉孤字
            if not tf.orphan(paras[0], size * k, w * 0.96):
                size = size * k
                break
    tb = s.shapes.add_textbox(E(x), E(y), E(w), E(h))
    if name:
        tb.name = name
    fr = tb.text_frame
    fr.margin_left = fr.margin_right = fr.margin_top = fr.margin_bottom = 0
    fr.vertical_anchor = {"t": MSO_ANCHOR.TOP, "m": MSO_ANCHOR.MIDDLE, "b": MSO_ANCHOR.BOTTOM}[valign]
    write(ctx, fr, paras, size, color, bold, align, **kw)
    return tb


def pill(ctx, s, x, y, text, size, fill=None, color="white", h=None, w=None, bold=True, radius=None, name=None, shape="round"):
    h = h or size * 1.7
    w = w or tf.width(text, size) * 1.06 + size * 1.5
    sh = box(ctx, s, x, y, w, h, fill=col(ctx, fill or "primary"), shape=shape, radius=radius if radius is not None else h / 2,
             name=name)
    fr = sh.text_frame
    fr.margin_left = fr.margin_right = E(0 if shape == "oval" else size * 0.4)
    fr.margin_top = fr.margin_bottom = 0
    fr.vertical_anchor = MSO_ANCHOR.MIDDLE
    fr.word_wrap = False
    write(ctx, fr, [text], size, color, bold, "c", spacing=1.0)
    return sh


def text_h(ctx, paras, size, w, spacing=None, gap=None):
    t = ctx.ty
    return tf.height([p for p in (paras if isinstance(paras, list) else [paras]) if p is not None], size, w * 0.96,
                     spacing or t.spacing, t.gap if gap is None else gap)


def _img_ok(ctx, img):
    f = img and img.get("file")
    return bool(f) and (ctx.base_dir / f).is_file()


def _aspect(ctx, img, default=1.5):
    if img and img.get("aspect"):
        a = img["aspect"]
        if isinstance(a, str) and ":" in a:
            x, y = a.split(":")
            return float(x) / float(y)
        return float(a)
    if _img_ok(ctx, img):
        from PIL import Image
        with Image.open(ctx.base_dir / img["file"]) as im:
            return im.width / max(1, im.height)
    return default


def place_image(ctx, s, x, y, w, h, img, fit="auto", frame="round", name=None):
    """把图片放进 w×h：auto = 比例接近就裁切铺满，差得多就完整显示居中。返回 (shape, 实际矩形)。"""
    if not img:
        return None, (x, y, w, h)
    if not _img_ok(ctx, img):
        return placeholder(ctx, s, x, y, w, h, img), (x, y, w, h)
    a = _aspect(ctx, img)
    fit = img.get("fit", fit)
    if fit == "auto":
        fit = "cover" if 0.8 <= (w / max(h, 1)) / a <= 1.25 and img.get("source") not in ("textbook",) else "contain"
    if frame == "circle":
        d = min(w, h)
        cx, cy = x + (w - d) / 2, y + (h - d) / 2
        ring = box(ctx, s, cx - 6, cy - 6, d + 12, d + 12, fill="FFFFFF", shape="oval", name="图框_圆")
        soft_shadow(ring, blur=24, dist=6, alpha=18)
        pic = image(ctx, s, cx, cy, d, d, img, fit="cover")
        circle_picture(pic)
        return pic, (cx, cy, d, d)
    if fit == "contain":
        if w / h > a:
            nw, nh = h * a, h
        else:
            nw, nh = w, w / a
        x, y, w, h = x + (w - nw) / 2, y + (h - nh) / 2, nw, nh
    pic = image(ctx, s, x, y, w, h, img, fit="cover")
    if name:
        pic.name = name
    if frame == "round" and fit == "cover":
        round_picture(pic, min(18, ctx.theme.get("radius", 14)))
    if img.get("shadow", ctx.deck.get("ui") == "storybook" and frame == "round" and img.get("source") != "manual"):
        soft_shadow(pic, blur=24, dist=6, alpha=16, color="2B4A7A")
    return pic, (x, y, w, h)


# ================================================================ 组件
class Comp:
    flex = 0          # >0：可伸缩（吃掉剩余高度）

    def __init__(self, it):
        self.it = it
        if it.get("flex"):            # 单个组件可声明吃掉剩余高度（如积分表拉高行距）
            self.flex = it["flex"]

    def measure(self, ctx, w):
        return 0

    def min_h(self, ctx, w):
        return self.measure(ctx, w)

    def draw(self, ctx, s, x, y, w, h):
        return []


def _items(v):
    return [x for x in (v or []) if x not in (None, "")]


class Text(Comp):
    def _size(self, ctx):   # scale：游戏/朗读大字页可放大（如绕口令 1.3），仍随整页收缩
        return ctx.ty(self.it.get("style", "body")) * float(self.it.get("scale", 1))

    def paras(self):
        v = self.it.get("text", self.it.get("paras", ""))
        return v if isinstance(v, list) else [v]

    def measure(self, ctx, w):
        return text_h(ctx, self.paras(), self._size(ctx), w)

    def draw(self, ctx, s, x, y, w, h):
        return [tbox(ctx, s, x, y, w, h, self.paras(), self._size(ctx), self.it.get("color", "text"),
                     self.it.get("bold", False), self.it.get("align", "l"), self.it.get("valign", "m"))]


MARKERS = {"dot": "●", "square": "■", "check": "✓", "arrow": "➤", "none": None}
NUMS = "①②③④⑤⑥⑦⑧⑨⑩"


class Bullets(Comp):
    def rows(self):
        out = []
        for i, x in enumerate(_items(self.it.get("items"))):
            if isinstance(x, dict):
                lab, txt = x.get("label") or x.get("title"), x.get("text", "")
                out.append(f"**{lab}**：{txt}" if lab and txt else (f"**{lab}**" if lab else txt))
            else:
                out.append(str(x))
        return out

    def marker(self, i):
        m = self.it.get("marker", "dot")
        if m == "num":
            return NUMS[i % 10]
        return MARKERS.get(m, m)

    def _hang(self, ctx):
        return ctx.ty("body") * float(self.it.get("scale", 1)) * 1.25 if self.marker(0) else 0

    def measure(self, ctx, w):
        sz = ctx.ty(self.it.get("style", "body")) * float(self.it.get("scale", 1))
        rows = self.rows()
        hs = [text_h(ctx, [r], sz, w - self._hang(ctx)) for r in rows]
        return sum(hs) + max(0, len(rows) - 1) * sz * 0.55

    def draw(self, ctx, s, x, y, w, h):
        sz = ctx.ty(self.it.get("style", "body")) * float(self.it.get("scale", 1))
        rows = self.rows()
        hang = self._hang(ctx)
        hs = [text_h(ctx, [r], sz, w - hang) for r in rows]
        gap = sz * 0.55
        total = sum(hs) + gap * max(0, len(rows) - 1)
        if self.it.get("spread") and len(rows) > 1 and h > total:
            gap = min((h - sum(hs)) / (len(rows) - 1), sz * float(self.it.get("max_gap", 99)))
            total = sum(hs) + gap * (len(rows) - 1)
        yy = y + max(0, (h - total) / 2) if self.it.get("valign", "m") == "m" else y
        out = []
        for i, (r, hh) in enumerate(zip(rows, hs)):
            m = self.marker(i)
            tb = tbox(ctx, s, x, yy, w, hh + 2, [r], sz, self.it.get("color", "text"), False,
                      marker=m, marker_color=self.it.get("marker_color", "primary"), hang=hang if m else 0)
            if self.it.get("reveal"):
                tb.name = "答案_要点"
                add_step(ctx, tb)
            out.append(tb)
            yy += hh + gap
        return out


class Section(Comp):
    """小标题 + 要点（最常用单元）。"""

    def head_h(self, ctx):
        return ctx.ty("head") * 1.75 if self.it.get("head") else 0

    def measure(self, ctx, w):
        b = Bullets(self.it).measure(ctx, w - 8)
        return self.head_h(ctx) + (ctx.ty("body") * 0.5 + b if self.it.get("items") else 0)

    def draw(self, ctx, s, x, y, w, h):
        out = []
        st = self.it.get("head_style") or ctx.scene.get("section_head", "pill")
        hh = self.head_h(ctx)
        if self.it.get("head"):
            sz = ctx.ty("head")
            if st == "band":
                b = box(ctx, s, x, y, w, hh, fill=ctx.c["tint"], shape="round", radius=8)
                out += [b, tbox(ctx, s, x + 16, y, w - 32, hh, [self.it["head"]], sz, "dark", True,
                                self.it.get("head_align", "l"), "m")]
            elif st == "text":
                out += [tbox(ctx, s, x, y, w, hh, [self.it["head"]], sz, "primary", True, "l", "m")]
            else:
                out += [pill(ctx, s, x, y + (hh - sz * 1.6) / 2, self.it["head"], sz, "primary", h=sz * 1.6)]
        if self.it.get("items"):
            gap = ctx.ty("body") * 0.5
            out += Bullets(dict(self.it, valign="t")).draw(ctx, s, x + 4, y + hh + gap, w - 8, h - hh - gap)
        return out


class KV(Comp):
    """标签 + 说明（特点 / 功能 / 结论…）；reveal=True 时说明逐条点击出现。"""

    def lab_w(self, ctx):
        sz = ctx.ty("label")
        return max(tf.width(k, sz) for k, _ in self.pairs()) + sz * 1.6

    def pairs(self):
        return [(str(a[0]), str(a[1])) if isinstance(a, (list, tuple)) else (a.get("label", ""), a.get("text", ""))
                for a in _items(self.it.get("items"))]

    def measure(self, ctx, w):
        sz = ctx.ty("body")
        lw = self.lab_w(ctx)
        return sum(max(sz * 1.7, text_h(ctx, [v], sz, w - lw - 18)) for _, v in self.pairs()) + \
            sz * 0.6 * max(0, len(self.pairs()) - 1)

    def draw(self, ctx, s, x, y, w, h):
        sz, lsz = ctx.ty("body"), ctx.ty("label")
        lw = self.lab_w(ctx)
        rows = self.pairs()
        hs = [max(sz * 1.7, text_h(ctx, [v], sz, w - lw - 18)) for _, v in rows]
        gap = sz * 0.6
        total = sum(hs) + gap * max(0, len(rows) - 1)
        yy = y + max(0, (h - total) / 2)
        out = []
        for (k, v), hh in zip(rows, hs):
            p = pill(ctx, s, x, yy + (min(hh, sz * 1.7) - lsz * 1.7) / 2, k, lsz, self.it.get("label_fill", "primary"),
                     w=lw, h=lsz * 1.7)
            t = tbox(ctx, s, x + lw + 18, yy, w - lw - 18, hh, [v], sz, "text", False, "l", "m")
            if self.it.get("reveal"):
                t.name = "答案_说明"
                add_step(ctx, t)
            out += [p, t]
            yy += hh + gap
        return out


class Note(Comp):
    def measure(self, ctx, w):
        sz = ctx.ty("note")
        th = ctx.ty("head") * 1.3 if self.it.get("title") else 0
        return th + text_h(ctx, [self.it.get("text", "")], sz, w - 48) + 36

    def draw(self, ctx, s, x, y, w, h):
        sz = ctx.ty("note")
        b = box(ctx, s, x, y, w, h, fill=ctx.c["tint"] if self.it.get("tone") != "accent" else ctx.c["accent_tint"],
                shape="round", radius=12)
        out = [b]
        yy = y + 18
        if self.it.get("title"):
            out.append(tbox(ctx, s, x + 24, yy, w - 48, ctx.ty("head") * 1.3, [self.it["title"]], ctx.ty("head"), "dark", True,
                            "l", "m"))
            yy += ctx.ty("head") * 1.3
        out.append(tbox(ctx, s, x + 24, yy, w - 48, y + h - yy - 18, [self.it.get("text", "")], sz, "text", False, "l", "m"))
        if self.it.get("reveal"):
            for o in out:
                o.name = "答案_" + o.name
            add_step(ctx, *out)
        return out


class Tags(Comp):
    def layout(self, ctx, w):
        sz = ctx.ty("label")
        rows, cur, cw = [], [], 0
        for t in _items(self.it.get("items")):
            tw = tf.width(t, sz) + sz * 1.6
            if cur and cw + tw > w:
                rows.append(cur)
                cur, cw = [], 0
            cur.append((t, tw))
            cw += tw + 14
        if cur:
            rows.append(cur)
        return rows

    def measure(self, ctx, w):
        return len(self.layout(ctx, w)) * (ctx.ty("label") * 1.8 + 12) - 12

    def draw(self, ctx, s, x, y, w, h):
        sz = ctx.ty("label")
        out = []
        yy = y + max(0, (h - self.measure(ctx, w)) / 2)
        for row in self.layout(ctx, w):
            tot = sum(t[1] for t in row) + 14 * (len(row) - 1)
            xx = x + (w - tot) / 2 if self.it.get("align", "c") == "c" else x
            for t, tw in row:
                out.append(pill(ctx, s, xx, yy, t, sz, self.it.get("fill", "tint"),
                                color="dark" if self.it.get("fill", "tint") == "tint" else "white", w=tw, h=sz * 1.8))
                xx += tw + 14
            yy += sz * 1.8 + 12
        return out


class Figure(Comp):
    """图片（弹性）。labels：引线标注；magnify：圆形放大；caption：图注。"""
    flex = 1

    def cap_h(self, ctx, w):
        c = self.it.get("caption")
        return text_h(ctx, [c], ctx.ty("caption"), w) + 10 if c else 0

    def lab_w(self, ctx):
        labs = self.it.get("labels") or []
        if not labs:
            return 0, 0
        sz = ctx.ty("label")
        wl = max([tf.width(l["text"], sz) for l in labs if l.get("side", "left" if l.get("x", 0.5) < 0.5 else "right") == "left"]
                 or [0])
        wr = max([tf.width(l["text"], sz) for l in labs if l.get("side", "left" if l.get("x", 0.5) < 0.5 else "right") == "right"]
                 or [0])
        pad = sz * 1.6 + 60
        return (wl + pad if wl else 0), (wr + pad if wr else 0)

    def measure(self, ctx, w):
        return self.it.get("min_h", 150) + self.cap_h(ctx, w)

    def ideal_h(self, ctx, w):
        lw, rw = self.lab_w(ctx)
        a = _aspect(ctx, self.it.get("image"))
        return (w - lw - rw) / a + self.cap_h(ctx, w)

    def draw(self, ctx, s, x, y, w, h):
        out = []
        ch = self.cap_h(ctx, w)
        lw, rw = self.lab_w(ctx)
        ih = h - ch
        img = self.it.get("image") or {}
        frame = self.it.get("frame", "round")
        pic, (rx, ry, rw_, rh_) = place_image(ctx, s, x + lw, y, w - lw - rw, ih, img, self.it.get("fit", "auto"), frame)
        if pic is not None:
            out.append(pic)
        if self.it.get("caption"):
            out.append(tbox(ctx, s, x, ry + rh_ + 8, w, ch, [self.it["caption"]], ctx.ty("caption"), "muted", False, "c", "t"))
        out += self._labels(ctx, s, x, w, (rx, ry, rw_, rh_))
        if self.it.get("magnify"):
            out += self._magnify(ctx, s, (rx, ry, rw_, rh_))
        if self.it.get("reveal"):
            add_step(ctx, *out)
        return out

    def _labels(self, ctx, s, x, w, r):
        labs = self.it.get("labels") or []
        if not labs:
            return []
        rx, ry, rw, rh = r
        sz = ctx.ty("label")
        lh = sz * 1.7
        out = []
        for side in ("left", "right"):
            group = [l for l in labs if l.get("side", "left" if l.get("x", 0.5) < 0.5 else "right") == side]
            group.sort(key=lambda l: l.get("y", 0.5))
            ys, last = [], -1e9
            for l in group:          # 按目标点纵坐标排，避免互相重叠
                yy = max(ry + l.get("y", 0.5) * rh - lh / 2, last + lh + 10)
                ys.append(yy)
                last = yy
            over = (ys[-1] + lh - (ry + rh)) if ys else 0
            if over > 0:
                ys = [v - over for v in ys]
            for l, yy in zip(group, ys):
                lw = tf.width(l["text"], sz) + sz * 1.6
                px_, py_ = rx + l.get("x", 0.5) * rw, ry + l.get("y", 0.5) * rh
                lx = x if side == "left" else x + w - lw
                p = pill(ctx, s, lx, yy, l["text"], sz, l.get("fill", "primary"), h=lh, w=lw)
                ex = lx + lw if side == "left" else lx
                ln = line(ctx, s, ex, yy + lh / 2, px_, py_, ctx.c["text"], 1.6)
                dot = box(ctx, s, px_ - 5, py_ - 5, 10, 10, fill=ctx.c["accent"], line="FFFFFF", line_w=1.5, shape="oval")
                if l.get("reveal", self.it.get("reveal_labels")):
                    p.name = "答案_标注"
                    add_step(ctx, p, ln, dot)
                out += [p, ln, dot]
        return out

    def _magnify(self, ctx, s, r):
        m = self.it["magnify"]
        rx, ry, rw, rh = r
        d = min(rw, rh) * m.get("size", 0.5)
        pos = m.get("pos", "br")
        cx = rx + rw - d * 0.75 if "r" in pos else rx - d * 0.25
        cy = ry + rh - d * 0.85 if "b" in pos else ry - d * 0.15
        cx = min(max(cx, 20), W - 20 - d)
        cy = min(max(cy, 110), BOTTOM - d)
        ax, ay = rx + m.get("at", [0.5, 0.5])[0] * rw, ry + m.get("at", [0.5, 0.5])[1] * rh
        ln = line(ctx, s, ax, ay, cx + d / 2, cy + d / 2, "FFFFFF", 3)
        ring = box(ctx, s, cx - 8, cy - 8, d + 16, d + 16, fill="FFFFFF", shape="oval", name="图框_放大")
        soft_shadow(ring, blur=30, dist=8, alpha=22)
        pic, _ = place_image(ctx, s, cx, cy, d, d, m.get("image"), "cover", "circle")
        out = [ln, ring] + ([pic] if pic is not None else [])
        if m.get("label"):
            sz = ctx.ty("label")
            out.append(pill(ctx, s, cx + d / 2 - (tf.width(m["label"], sz) + sz * 1.6) / 2, cy + d - sz, m["label"], sz, "dark"))
        return out


class Gallery(Comp):
    """多图并列（真实照片优先）；caption 写在图下。"""
    flex = 1

    def cols(self):
        n = len(self.it.get("images", []))
        return self.it.get("cols") or (n if n <= 4 else math.ceil(n / 2))

    def measure(self, ctx, w):
        rows = math.ceil(len(self.it.get("images", [])) / self.cols())
        return rows * (120 + (ctx.ty("caption") * 1.8 if self._cap() else 0))

    def _cap(self):
        return any(i.get("caption") for i in self.it.get("images", []))

    def ideal_h(self, ctx, w):
        cols = self.cols()
        rows = math.ceil(len(self.it.get("images", [])) / cols)
        cw = (w - 22 * (cols - 1)) / cols
        a = self.it.get("aspect", 4 / 3)
        return rows * (cw / a + (ctx.ty("caption") * 1.9 if self._cap() else 0)) + 22 * (rows - 1)

    def draw(self, ctx, s, x, y, w, h):
        imgs = self.it.get("images", [])
        cols = self.cols()
        rows = math.ceil(len(imgs) / cols)
        g = 22
        cw = (w - g * (cols - 1)) / cols
        capsz = ctx.ty("caption" if not self.it.get("big_caption") else "label")
        caph = capsz * 1.9 if self._cap() else 0
        rh = (h - g * (rows - 1)) / rows
        ih = min(rh - caph, cw / self.it.get("min_aspect", 0.75))
        y0 = y + max(0, (h - (rows * (ih + caph) + g * (rows - 1))) / 2)
        out = []
        for i, im in enumerate(imgs):
            r, k = divmod(i, cols)
            n_in_row = min(cols, len(imgs) - r * cols)
            off = (w - (n_in_row * cw + g * (n_in_row - 1))) / 2
            xx, yy = x + off + k * (cw + g), y0 + r * (ih + caph + g)
            sh = []
            pic, rr = place_image(ctx, s, xx, yy, cw, ih, im, im.get("fit", "cover"), im.get("frame", "round"))
            if pic is not None:
                sh.append(pic)
            if im.get("caption"):
                sh.append(tbox(ctx, s, xx, yy + ih + 6, cw, caph - 6, [im["caption"]], capsz, "text", True, "c", "m"))
            if self.it.get("reveal") or im.get("reveal"):
                add_step(ctx, *sh)
            out += sh
        return out


class PhotoSteps(Comp):
    """步骤照片串：图 → 图 → 图，图下写步骤。"""
    flex = 1

    def measure(self, ctx, w):
        return 140 + ctx.ty("caption") * 3

    def ideal_h(self, ctx, w):
        n = len(self.it.get("steps", []))
        cw = (w - 56 * (n - 1)) / max(1, n)
        return cw / self.it.get("aspect", 4 / 3) + ctx.ty("caption") * 3.2

    def draw(self, ctx, s, x, y, w, h):
        st = self.it.get("steps", [])
        n = max(1, len(st))
        ag = 56
        cw = (w - ag * (n - 1)) / n
        csz = ctx.ty("caption")
        caph = max(text_h(ctx, [x_.get("caption", "")], csz, cw) for x_ in st) + 10 if st else 0
        ih = min(h - caph, cw / self.it.get("min_aspect", 0.8))
        y0 = y + (h - ih - caph) / 2
        out = []
        for i, it in enumerate(st):
            xx = x + i * (cw + ag)
            sh = []
            pic, _ = place_image(ctx, s, xx, y0, cw, ih, it.get("image"), "cover", "round")
            if pic is not None:
                sh.append(pic)
            badge = pill(ctx, s, xx + 10, y0 + 10, str(i + 1), csz, "primary", w=csz * 1.8, h=csz * 1.8)
            sh.append(badge)
            if it.get("caption"):
                sh.append(tbox(ctx, s, xx, y0 + ih + 8, cw, caph, [it["caption"]], csz, "text", False, "c", "t"))
            if i < n - 1:
                ar = box(ctx, s, xx + cw + 12, y0 + ih / 2 - 16, ag - 24, 32, fill=ctx.c["primary"], shape="arrow", alpha=70)
                sh.append(ar)
            if self.it.get("reveal"):
                add_step(ctx, *sh)
            out += sh
        return out


class Table(Comp):
    """原生表格。reveal_cols / reveal_cells：这些格子先空着，点击后答案出现（叠在格子上的文本框）。"""

    def _sz(self, ctx):   # scale：字卡 / 生字表可放大
        return ctx.ty("table") * float(self.it.get("scale", 1))

    def widths(self, ctx, w):
        cols = self.it["columns"]
        if self.it.get("col_widths"):
            ws = self.it["col_widths"]
            return [w * v / sum(ws) for v in ws]
        sz = self._sz(ctx)
        lens = []
        for j in range(len(cols)):
            vals = [str(cols[j])] + [str(r[j]) if j < len(r) else "" for r in self.it.get("rows", [])]
            lens.append(min(max(tf.width(v, 1) for v in vals), 22) + 2)
        tot = sum(lens)
        return [w * l / tot for l in lens]

    def row_hs(self, ctx, w):
        sz = self._sz(ctx)
        ws = self.widths(ctx, w)
        allrows = [self.it["columns"]] + self.it.get("rows", [])
        out = []
        for r in allrows:
            out.append(max(sz * 2.1, max(text_h(ctx, [str(r[j]) if j < len(r) else ""], sz, ws[j] - 24, 1.2) + sz * 0.9
                                         for j in range(len(ws)))))
        return out

    def measure(self, ctx, w):
        return sum(self.row_hs(ctx, w))

    def draw(self, ctx, s, x, y, w, h):
        cols, rows = self.it["columns"], self.it.get("rows", [])
        sz = self._sz(ctx)
        ws = self.widths(ctx, w)
        rhs = self.row_hs(ctx, w)
        extra = max(0, h - sum(rhs))
        if self.it.get("stretch", True):
            rhs = [r + extra / len(rhs) for r in rhs]
        th = sum(rhs)
        y0 = y + (h - th) / 2
        gt = s.shapes.add_table(len(rows) + 1, len(cols), E(x), E(y0), E(w), E(th))
        tbl = gt.table
        tblPr = tbl._tbl.tblPr
        for k in ("bandRow", "firstRow"):
            tblPr.set(k, "0")
        sid = tblPr.find(qn("a:tableStyleId"))
        if sid is not None:
            sid.text = "{5940675A-B579-460E-94D1-54222C63F5DA}"
        for j, cw in enumerate(ws):
            tbl.columns[j].width = E(cw)
        for i, rh in enumerate(rhs):
            tbl.rows[i].height = E(rh)
        hide = {tuple(c) for c in self.it.get("reveal_cells", [])}
        for j in self.it.get("reveal_cols", []):
            hide |= {(i, j) for i in range(1, len(rows) + 1)}
        hlc = self.it.get("highlight_col")
        overlays = []
        for i in range(len(rows) + 1):
            for j in range(len(cols)):
                cell = tbl.cell(i, j)
                val = str(cols[j]) if i == 0 else (str(rows[i - 1][j]) if j < len(rows[i - 1]) else "")
                cell.fill.solid()
                if i == 0:
                    cell.fill.fore_color.rgb = rgb(ctx.c["primary"])
                elif j == 0 and self.it.get("first_col", True):
                    cell.fill.fore_color.rgb = rgb(ctx.c["tint"])
                elif hlc is not None and j == hlc:
                    cell.fill.fore_color.rgb = rgb(ctx.c["accent_tint"])
                else:
                    cell.fill.fore_color.rgb = rgb(ctx.c["surface"])
                cell.margin_left = cell.margin_right = E(12)
                cell.margin_top = cell.margin_bottom = E(4)
                cell.vertical_anchor = MSO_ANCHOR.MIDDLE
                fr = cell.text_frame
                fr.paragraphs[0].text = ""
                color = "white" if i == 0 else ("dark" if j == 0 else "text")
                bold = i == 0 or (j == 0 and self.it.get("first_col", True))
                if (i, j) in hide:
                    overlays.append((i, j, val))
                    val = ""
                write(ctx, fr, [val], sz, color, bold, self.it.get("align", "c"), spacing=1.15)
                _cell_lines(cell, ctx.c["line"])
        xs = [x + sum(ws[:j]) for j in range(len(ws))]
        ys = [y0 + sum(rhs[:i]) for i in range(len(rhs))]
        out = [gt]
        for i, j, val in overlays:
            t = tbox(ctx, s, xs[j] + 8, ys[i] + 2, ws[j] - 16, rhs[i] - 4, [val], sz, self.it.get("answer_color", "accent"), True,
                     self.it.get("align", "c"), "m", name="答案_表格")
            add_step(ctx, t)
            out.append(t)
        return out


def _cell_lines(cell, color):
    tcPr = cell._tc.get_or_add_tcPr()
    for tag in ("a:lnL", "a:lnR", "a:lnT", "a:lnB"):
        for old in tcPr.findall(qn(tag)):
            tcPr.remove(old)
        ln = etree.SubElement(tcPr, qn(tag), w=str(int(1.0 * 12700)))
        sf = etree.SubElement(ln, qn("a:solidFill"))
        etree.SubElement(sf, qn("a:srgbClr"), val=color)


class Chart(Comp):
    flex = 1

    def measure(self, ctx, w):
        return 260

    def draw(self, ctx, s, x, y, w, h):
        spec = dict(self.it.get("chart") or self.it)
        cap = spec.get("source")
        ch = h - (ctx.ty("caption") * 1.6 if cap else 0)
        gf = native_chart(ctx, s, x, y, w, ch, spec)
        gf.chart.font.size = _pt(ctx.ty("note"))
        try:
            gf.chart.plots[0].data_labels.font.size = _pt(ctx.ty("note"))
        except Exception:
            pass
        out = [gf]
        if cap:
            out.append(tbox(ctx, s, x, y + ch + 4, w, ctx.ty("caption") * 1.4, ["数据来源：" + cap], ctx.ty("caption"), "muted"))
        return out


class Steps(Comp):
    """步骤 / 流程。direction=h：编号圆 + 横向箭头；direction=v：竖向 SOP。"""

    def items(self):
        return [x if isinstance(x, dict) else {"title": x} for x in _items(self.it.get("items") or self.it.get("steps"))]

    def measure(self, ctx, w):
        st = self.items()
        n = max(1, len(st))
        sz, hz = ctx.ty("body"), ctx.ty("head")
        if self.it.get("direction", "h") == "v":
            return sum(max(hz * 2.0, hz * 1.4 + (text_h(ctx, [x.get("text", "")], sz, w - hz * 2.6) if x.get("text") else 0))
                       for x in st) + 16 * (n - 1)
        cw = (w - 40 * (n - 1)) / n
        return hz * 2.4 + hz * 1.5 + max(text_h(ctx, [x.get("text", "")], sz, cw - 20) if x.get("text") else 0 for x in st) + 20

    def draw(self, ctx, s, x, y, w, h):
        st = self.items()
        n = max(1, len(st))
        sz, hz = ctx.ty("body"), ctx.ty("head")
        out = []
        if self.it.get("direction", "h") == "v":
            hs = [max(hz * 2.0, hz * 1.4 + (text_h(ctx, [x_.get("text", "")], sz, w - hz * 2.6) if x_.get("text") else 0))
                  for x_ in st]
            gap = max(16, (h - sum(hs)) / max(1, n - 1)) if n > 1 else 0
            gap = min(gap, hz * 1.2)
            yy = y + max(0, (h - sum(hs) - gap * (n - 1)) / 2)
            for i, (it, hh) in enumerate(zip(st, hs)):
                d = hz * 1.7
                c = pill(ctx, s, x, yy, str(i + 1), hz, "primary", w=d, h=d, shape="oval")
                sh = [c]
                if i < n - 1:
                    sh.append(line(ctx, s, x + d / 2, yy + d + 4, x + d / 2, yy + hh + gap - 4, ctx.c["line"], 2.5))
                sh.append(tbox(ctx, s, x + d + 18, yy, w - d - 18, hz * 1.4, [it.get("title", "")], hz, "dark", True, "l", "m"))
                if it.get("text"):
                    sh.append(tbox(ctx, s, x + d + 18, yy + hz * 1.45, w - d - 18, hh - hz * 1.45, [it["text"]], sz, "text"))
                if self.it.get("reveal"):
                    add_step(ctx, *sh)
                out += sh
                yy += hh + gap
            return out
        ag = 40
        cw = (w - ag * (n - 1)) / n
        need = self.measure(ctx, w)
        yy = y + max(0, (h - need) / 2)
        d = hz * 2.2
        for i, it in enumerate(st):
            xx = x + i * (cw + ag)
            sh = [pill(ctx, s, xx + cw / 2 - d / 2, yy, str(i + 1), hz * 1.1, "primary", w=d, h=d, shape="oval")]
            if i < n - 1:
                sh.append(box(ctx, s, xx + cw + 6, yy + d / 2 - 12, ag - 12, 24, fill=ctx.c["line"], shape="arrow"))
            sh.append(tbox(ctx, s, xx, yy + d + 10, cw, hz * 1.5, [it.get("title", "")], hz, "dark", True, "c", "m"))
            if it.get("text"):
                sh.append(tbox(ctx, s, xx + 6, yy + d + 14 + hz * 1.5, cw - 12, y + h - (yy + d + 14 + hz * 1.5),
                               [it["text"]], sz, "text", False, "c" if tf.width(it["text"], sz) < cw * 1.2 else "l", "t"))
            if self.it.get("reveal"):
                add_step(ctx, *sh)
            out += sh
        return out


class Timeline(Comp):
    def measure(self, ctx, w):
        ev = _items(self.it.get("events"))
        n = max(1, len(ev))
        cw = w / n
        sz, hz = ctx.ty("note"), ctx.ty("head")
        return hz * 1.6 + 40 + hz * 1.4 + max([text_h(ctx, [e.get("text", "")], sz, cw - 24) for e in ev] or [0]) + 10

    def draw(self, ctx, s, x, y, w, h):
        ev = _items(self.it.get("events"))
        n = max(1, len(ev))
        cw = w / n
        sz, hz = ctx.ty("note"), ctx.ty("head")
        yy = y + max(0, (h - self.measure(ctx, w)) / 2)
        ly = yy + hz * 1.6 + 20
        out = [box(ctx, s, x, ly - 3, w, 6, fill=ctx.c["primary"], shape="round", radius=3)]
        for i, e in enumerate(ev):
            xx = x + i * cw
            sh = [tbox(ctx, s, xx, yy, cw, hz * 1.5, [str(e.get("time", ""))], hz, "primary", True, "c", "m"),
                  box(ctx, s, xx + cw / 2 - 12, ly - 12, 24, 24, fill="FFFFFF", line=ctx.c["primary"], line_w=5, shape="oval"),
                  tbox(ctx, s, xx + 8, ly + 22, cw - 16, hz * 1.4, [e.get("title", "")], hz * 0.92, "dark", True, "c", "m")]
            if e.get("text"):
                sh.append(tbox(ctx, s, xx + 12, ly + 26 + hz * 1.4, cw - 24, y + h - (ly + 26 + hz * 1.4), [e["text"]], sz, "text",
                               False, "c", "t"))
            if self.it.get("reveal"):
                add_step(ctx, *sh)
            out += sh
        return out


class Tree(Comp):
    """大括号分类：根 { 分支1：要点…；分支2：…（结构层次、分类、概念图）。"""

    def branches(self):
        return [b if isinstance(b, dict) else {"label": b} for b in _items(self.it.get("branches"))]

    def _tx(self, ctx, w):
        root = self.it.get("root", "")
        rw = tf.width(root, ctx.ty("head")) * 1.06 + ctx.ty("head") * 1.6 if root else 0
        lsz = ctx.ty("label")
        blw = max([tf.width(b["label"], lsz) * 1.06 + lsz * 1.8 for b in self.branches()] or [0])
        return rw + (50 if root else 0) + blw + 14 + 30

    def br_h(self, ctx, b, w):
        sz = ctx.ty("body")
        its = b.get("items") or []
        if not its:
            return sz * 1.9
        iw = w - self._tx(ctx, w)
        return max(sz * 1.9, sum(max(sz * 1.5, text_h(ctx, [t], sz, iw)) for t in its) + 6)

    def measure(self, ctx, w):
        return sum(self.br_h(ctx, b, w) for b in self.branches()) + 18 * (len(self.branches()) - 1)

    def draw(self, ctx, s, x, y, w, h):
        sz, lsz = ctx.ty("body"), ctx.ty("label")
        brs = self.branches()
        hs = [self.br_h(ctx, b, w) for b in brs]
        gap = min(40, max(18, (h - sum(hs)) / max(1, len(brs) - 1))) if len(brs) > 1 else 0
        tot = sum(hs) + gap * (len(brs) - 1)
        y0 = y + (h - tot) / 2
        root = self.it.get("root", "")
        rw = tf.width(root, ctx.ty("head")) * 1.06 + ctx.ty("head") * 1.6 if root else 0
        out = []
        if root:
            out.append(pill(ctx, s, x, y0 + tot / 2 - ctx.ty("head") * 0.9, root, ctx.ty("head"), "dark", h=ctx.ty("head") * 1.8, w=rw))
            br = s.shapes.add_shape(MSO_SHAPE.LEFT_BRACE, E(x + rw + 10), E(y0), E(26), E(tot))
            br.line.color.rgb = rgb(ctx.c["primary"])
            br.line.width = _pt(3)
            br.fill.background()
            out.append(br)
        bx = x + rw + (50 if root else 0)
        blw = max(tf.width(b["label"], lsz) * 1.06 for b in brs) + lsz * 1.8 if brs else 0
        yy = y0
        for b, hh in zip(brs, hs):
            sh = [pill(ctx, s, bx, yy + hh / 2 - lsz * 0.9, b["label"], lsz, b.get("fill", "primary"), h=lsz * 1.8, w=blw)]
            its = b.get("items") or []
            if its:
                tx = bx + blw + 14
                if len(its) > 1:
                    sb = s.shapes.add_shape(MSO_SHAPE.LEFT_BRACE, E(tx), E(yy + 4), E(18), E(hh - 8))
                    sb.line.color.rgb = rgb(ctx.c["line"] if ctx.c["line"] != "FFFFFF" else ctx.c["muted"])
                    sb.line.width = _pt(2)
                    sb.fill.background()
                    sh.append(sb)
                    tx += 30
                ihs = [max(sz * 1.5, text_h(ctx, [t], sz, x + w - tx)) for t in its]
                ty_ = yy + (hh - sum(ihs)) / 2
                for k, (t, ih) in enumerate(zip(its, ihs)):
                    tb = tbox(ctx, s, tx, ty_, x + w - tx, ih, [t], sz, "text", False, "l", "m")
                    ty_ += ih
                    if self.it.get("reveal_items"):
                        tb.name = "答案_分支"
                        add_step(ctx, tb)
                    sh.append(tb)
            if self.it.get("reveal"):
                add_step(ctx, *sh)
            out += sh
            yy += hh + gap
        return out


class Chain(Comp):
    """概念链 / 层级：细胞 → 组织 → 器官 → 个体；below：每节下方小字。"""

    def measure(self, ctx, w):
        hz = ctx.ty("head")
        below = any(isinstance(x, dict) and x.get("below") for x in _items(self.it.get("items")))
        return hz * 2.0 + (ctx.ty("note") * 2.6 if below else 0)

    def draw(self, ctx, s, x, y, w, h):
        its = [x_ if isinstance(x_, dict) else {"text": x_} for x_ in _items(self.it.get("items"))]
        n = max(1, len(its))
        hz = ctx.ty("head")
        ag = 54
        cw = (w - ag * (n - 1)) / n
        yy = y + max(0, (h - self.measure(ctx, w)) / 2)
        out = []
        for i, it in enumerate(its):
            xx = x + i * (cw + ag)
            sh = [pill(ctx, s, xx, yy, it["text"], hz, it.get("fill", "primary" if i % 2 == 0 else "dark"), w=cw, h=hz * 2.0,
                       radius=14)]
            if it.get("below"):
                sh.append(tbox(ctx, s, xx, yy + hz * 2.0 + 6, cw, ctx.ty("note") * 2.6, [it["below"]], ctx.ty("note"), "muted",
                               False, "c", "t"))
            if i < n - 1:
                sh.append(box(ctx, s, xx + cw + 8, yy + hz - 14, ag - 16, 28, fill=ctx.c["accent"], shape="arrow"))
            if self.it.get("reveal") and i > 0:
                for o in sh:
                    o.name = "答案_" + o.name
                add_step(ctx, *sh)
            out += sh
        return out


class Versus(Comp):
    """左右对比（正反方 / 前后 / A 与 B），中间 VS。"""
    flex = 1

    def measure(self, ctx, w):
        cw = (w - 90) / 2
        sz = ctx.ty("body")
        need = max(text_h(ctx, self.it.get(k, {}).get("points", []), sz, cw - 40) for k in ("left", "right"))
        img = any(self.it.get(k, {}).get("image") for k in ("left", "right"))
        return ctx.ty("head") * 1.8 + need + (160 if img else 30)

    def draw(self, ctx, s, x, y, w, h):
        gap = 90
        cw = (w - gap) / 2
        out = []
        sz, hz = ctx.ty("body"), ctx.ty("head")
        need = max(text_h(ctx, self.it.get(k, {}).get("points", []), sz, cw - 40) for k in ("left", "right"))
        for k, key in enumerate(("left", "right")):
            sd = self.it.get(key, {})
            xx = x + k * (cw + gap)
            colr = "primary" if k == 0 else "accent"
            sh = [box(ctx, s, xx, y, cw, h, fill=ctx.c["surface"], line=ctx.c["line"], shape="round", radius=16)]
            sh.append(pill(ctx, s, xx + 20, y + 18, sd.get("title", ""), hz, colr))
            yy = y + 18 + hz * 1.9
            if sd.get("image"):
                ih = max(100, h - (yy - y) - need - 40)
                pic, _ = place_image(ctx, s, xx + 20, yy, cw - 40, ih, sd["image"], sd["image"].get("fit", "auto"), "round")
                if pic is not None:
                    sh.append(pic)
                yy += ih + 14
            if sd.get("points"):
                sh.append(tbox(ctx, s, xx + 24, yy, cw - 44, y + h - yy - 16, sd["points"], sz, "text", marker="●",
                               marker_color=colr, hang=sz * 1.2, valign="m"))
            if self.it.get("reveal"):
                add_step(ctx, *sh)
            out += sh
        if self.it.get("vs", "VS"):                       # vs="" 时不画中间圆标
            out.append(pill(ctx, s, x + cw + gap / 2 - 38, y + h / 2 - 38, self.it.get("vs", "VS"), hz * 0.75, "dark", w=76, h=76,
                            shape="oval"))
        return out


_BLANK = re.compile(r"\{\{(.+?)\}\}")


class Blanks(Comp):
    """挖空填写：行内 {{答案}} → 下划线空位，答案点击出现。"""

    def _tokens(self, line_):
        out = []
        pos = 0
        for m in _BLANK.finditer(line_):
            if m.start() > pos:
                out.append(("t", line_[pos:m.start()]))
            out.append(("b", m.group(1)))
            pos = m.end()
        if pos < len(line_):
            out.append(("t", line_[pos:]))
        return out

    def layout(self, ctx, w):
        """把每行排成若干视觉行：[(行内片段[(kind, text, x, w)], 行高)]。"""
        sz = ctx.ty(self.it.get("style", "body"))
        lh = sz * 1.9
        rows_all = []
        for raw in _items(self.it.get("lines")):
            cur, cx = [], 0.0
            rows = []
            for kind, txt in self._tokens(raw):
                if kind == "b":
                    bw = max(tf.width(txt, sz) + sz * 1.6, sz * 4)
                    if cx + bw > w and cur:
                        rows.append(cur)
                        cur, cx = [], 0.0
                    cur.append(("b", txt, cx, bw))
                    cx += bw
                else:
                    buf, bx = "", cx
                    for ch in txt:
                        cwid = tf.char_w(ch) * sz
                        if cx + cwid > w and (buf or cur):
                            if buf:
                                cur.append(("t", buf, bx, cx - bx))
                            rows.append(cur)
                            cur, cx, buf, bx = [], 0.0, "", 0.0
                        buf += ch
                        cx += cwid
                    if buf:
                        cur.append(("t", buf, bx, cx - bx))
            if cur:
                rows.append(cur)
            rows_all.append(rows)
        return rows_all, lh

    def measure(self, ctx, w):
        rows_all, lh = self.layout(ctx, w)
        return sum(len(r) for r in rows_all) * lh + (len(rows_all) - 1) * lh * 0.35

    def draw(self, ctx, s, x, y, w, h):
        sz = ctx.ty(self.it.get("style", "body"))
        rows_all, lh = self.layout(ctx, w)
        need = self.measure(ctx, w)
        gap = lh * 0.35
        if self.it.get("spread") and len(rows_all) > 1 and h > need:
            gap += (h - need) / (len(rows_all) - 1)
            need = h
        yy = y + max(0, (h - need) / 2)
        out = []
        for rows in rows_all:
            for row in rows:
                for kind, txt, ox, ow in row:
                    if kind == "t":
                        out.append(tbox(ctx, s, x + ox, yy, ow + sz, lh, [txt], sz, "text", False, "l", "m"))
                    else:
                        ln = line(ctx, s, x + ox + 4, yy + lh - 8, x + ox + ow - 4, yy + lh - 8, ctx.c["text"], 1.8)
                        ans = tbox(ctx, s, x + ox, yy, ow, lh - 8, [txt], sz, self.it.get("answer_color", "accent"), True, "c", "m",
                                   name="答案_挖空")
                        add_step(ctx, ans)
                        out += [ln, ans]
                yy += lh
            yy += gap
        return out


class QA(Comp):
    """问题 + 参考答案（点击出现）。"""

    def measure(self, ctx, w):
        sz = ctx.ty("lead") * self.it.get("q_scale", 1.0)
        q = text_h(ctx, [self.it.get("q", "")], sz, w - 120)
        lw = tf.width(self.it.get("label", "问题"), ctx.ty("label")) + ctx.ty("label") * 1.6   # 与 draw 同宽测量，避免答案换行溢出
        a = text_h(ctx, [self.it.get("a", "")], ctx.ty("body"), w - lw - 70) + 40 if self.it.get("a") else 0
        return q + 16 + a

    def draw(self, ctx, s, x, y, w, h):
        sz = ctx.ty("lead") * self.it.get("q_scale", 1.0)
        lab = self.it.get("label", "问题")
        lsz = ctx.ty("label")
        lw = tf.width(lab, lsz) + lsz * 1.6
        qh = text_h(ctx, [self.it.get("q", "")], sz, w - lw - 16)
        sb = ctx.deck.get("ui") == "storybook"
        if sb and len(lab) <= 2:
            lw = lsz * 1.75
            out = [pill(ctx, s, x, y + (sz * 1.3 - lw) / 2, lab, lsz * 0.95, "accent", w=lw, h=lw, shape="oval")]
        else:
            out = [pill(ctx, s, x, y + 2, lab, lsz, "accent", w=lw)]
        out.append(tbox(ctx, s, x + lw + 16, y, w - lw - 16, qh + 4, [self.it.get("q", "")], sz, "dark", True))
        if self.it.get("a"):
            ay = y + qh + 16
            ah = y + h - ay
            if sb:
                ah = min(ah, text_h(ctx, [self.it["a"]], ctx.ty("body"), w - lw - 70) + 40)
                b = box(ctx, s, x + lw + 16, ay, w - lw - 16, ah, fill="FFFFFF", line=ctx.c["tint"], line_w=2.5, shape="round",
                        radius=min(ah / 2, 22), name="答案_底")
                t = tbox(ctx, s, x + lw + 40, ay + 10, w - lw - 64, ah - 20, [self.it["a"]], ctx.ty("body"), "primary", False, "l", "m",
                         name="答案_文")
                add_step(ctx, b, t)
                return out + [b, t]
            b = box(ctx, s, x, ay, w, ah, fill=ctx.c["tint"], shape="round", radius=12, name="答案_底")
            t = tbox(ctx, s, x + 28, ay + 14, w - 56, ah - 28, [self.it["a"]], ctx.ty("body"), "text", False, "l", "m", name="答案_文")
            add_step(ctx, b, t)
            out += [b, t]
        return out


class Quiz(Comp):
    """选择题：题干（ ）里点击出现大号答案字母；选项 2 列或 1 列；解析可再点击出现。"""

    def cols(self, ctx, w):
        sz = ctx.ty("body")
        return 1 if any(tf.width(o, sz) > w / 2 - sz * 3 for o in self.it.get("options", [])) else 2

    def measure(self, ctx, w):
        sz = ctx.ty("body")
        stem = text_h(ctx, [self.it.get("stem", "") + "（　　）"], ctx.ty("lead"), w)
        n = len(self.it.get("options", []))
        rows = math.ceil(n / self.cols(ctx, w))
        ex = text_h(ctx, ["解析：" + self.it["explanation"]], ctx.ty("note"), w - 40) + 30 if self.it.get("explanation") else 0
        return stem + 20 + rows * sz * 1.9 + (16 + ex if ex else 0)

    def draw(self, ctx, s, x, y, w, h):
        sz, lz = ctx.ty("body"), ctx.ty("lead")
        stem = self.it.get("stem", "") + "（　　）"
        sh_ = text_h(ctx, [stem], lz, w)
        out = [tbox(ctx, s, x, y, w, sh_ + 4, [stem], lz, "dark", True)]
        # 答案字母：估算括号位置（末行末尾）
        lines = tf.wrap(stem, lz, w * 0.96)
        lastw = tf.width(lines[-1], lz)
        ax = max(x + 4, x + min(lastw, w) - lz * 2.65)
        ay = y + (len(lines) - 1) * lz * ctx.ty.spacing - lz * 0.35
        ans = tbox(ctx, s, ax, ay, lz * 1.6, lz * 1.8, [self.it.get("answer", "")], lz * 1.5, "accent", True, "c", "m",
                   name="答案_选项")
        add_step(ctx, ans)
        out.append(ans)
        cols = self.cols(ctx, w)
        ow = w / cols
        rows = math.ceil(len(self.it.get("options", [])) / cols)
        extra = max(0, h - self.measure(ctx, w))
        rh = sz * 1.9 + min(sz * 1.2, extra / max(1, rows + 1))
        oy = y + sh_ + 20 + min(sz, extra / max(1, rows + 1))
        for i, o in enumerate(self.it.get("options", [])):
            r, k = divmod(i, cols)
            out.append(tbox(ctx, s, x + k * ow, oy + r * rh, ow - 10, sz * 1.8, [f"{'ABCDEF'[i]}．{o}"], sz, "text", False,
                            "l", "m"))
        if self.it.get("explanation"):
            ey = oy + rows * rh + 16
            eh = y + h - ey
            b = box(ctx, s, x, ey, w, eh, fill=ctx.c["tint"], shape="round", radius=12, name="答案_解析底")
            t = tbox(ctx, s, x + 20, ey + 10, w - 40, eh - 20, ["**解析**：" + self.it["explanation"]], ctx.ty("note"), "text",
                     False, "l", "m", name="答案_解析")
            add_step(ctx, b, t)
            out += [b, t]
        return out


class Metrics(Comp):
    def measure(self, ctx, w):
        n = max(1, len(self.it.get("items", [])))
        cw = (w - 24 * (n - 1)) / n
        return ctx.ty("big") * 1.3 + ctx.ty("head") * 1.5 + max([text_h(ctx, [m.get("desc", "")], ctx.ty("note"), cw - 30)
                                                                for m in self.it.get("items", [])] or [0]) + 40

    def draw(self, ctx, s, x, y, w, h):
        its = self.it.get("items", [])
        n = max(1, len(its))
        g = 24
        cw = (w - g * (n - 1)) / n
        out = []
        for i, m in enumerate(its):
            xx = x + i * (cw + g)
            b = box(ctx, s, xx, y, cw, h, fill=ctx.c["surface"], line=ctx.c["line"], shape="round", radius=14)
            al = self.it.get("align", "l")
            v = tbox(ctx, s, xx + 16, y + 20, cw - 32, ctx.ty("big") * 1.3, [str(m.get("value", ""))], ctx.ty("big"),
                     "accent" if m.get("hl") else "primary", True, al, "m", font=ctx.theme["fonts"].get("num", "Arial")
                     if str(m.get("value", "")).isascii() else None)
            lb = tbox(ctx, s, xx + 18, y + 24 + ctx.ty("big") * 1.3, cw - 36, ctx.ty("head") * 1.4, [m.get("label", "")],
                      ctx.ty("head"), "dark", True, al, "m")
            sh = [b, v, lb]
            if m.get("desc"):
                ty = y + 28 + ctx.ty("big") * 1.3 + ctx.ty("head") * 1.4
                sh.append(tbox(ctx, s, xx + 18, ty, cw - 36, y + h - ty - 14, [m["desc"]], ctx.ty("note"), "muted", False, "l", "t"))
            if self.it.get("reveal"):
                add_step(ctx, *sh)
            out += sh
        return out


class Checklist(Comp):
    """✓ 应该做 / ✗ 不要做（宣教、注意事项）。"""

    def measure(self, ctx, w):
        sz = ctx.ty("body")
        return sum(max(sz * 1.6, text_h(ctx, [i.get("text", "")], sz, w - sz * 2.2)) for i in self.it.get("items", [])) + \
            sz * 0.6 * max(0, len(self.it.get("items", [])) - 1)

    def draw(self, ctx, s, x, y, w, h):
        sz = ctx.ty("body")
        its = self.it.get("items", [])
        hs = [max(sz * 1.6, text_h(ctx, [i.get("text", "")], sz, w - sz * 2.2)) for i in its]
        gap = sz * 0.6
        yy = y + max(0, (h - sum(hs) - gap * (len(hs) - 1)) / 2)
        out = []
        for it, hh in zip(its, hs):
            ok = it.get("ok", True)
            d = sz * 1.4
            out.append(pill(ctx, s, x, yy + (hh - d) / 2, "✓" if ok else "✗", sz * 0.85, "primary" if ok else "red", w=d, h=d,
                            shape="oval"))
            out.append(tbox(ctx, s, x + d + 14, yy, w - d - 14, hh, [it.get("text", "")], sz, "text", False, "l", "m"))
            yy += hh + gap
        return out


class Cards(Comp):
    """卡片网格：每张 = 图（可选）+ 标题 + 说明。"""
    flex = 0

    def __init__(self, it):
        super().__init__(it)
        if any(x.get("image") for x in it.get("items", []) if isinstance(x, dict)):
            self.flex = 1

    def cols(self):
        n = len(self.it.get("items", []))
        return self.it.get("cols") or (n if n <= 4 else math.ceil(n / 2))

    def body_h(self, ctx, cw):
        sz, hz = ctx.ty("body"), ctx.ty("head")
        return max(hz * 1.5 + (text_h(ctx, [i.get("text", "")], sz, cw - 40) if i.get("text") else 0)
                   for i in self.it.get("items", [])) + 36

    def measure(self, ctx, w):
        c = self.cols()
        rows = math.ceil(len(self.it.get("items", [])) / c)
        cw = (w - 22 * (c - 1)) / c
        return rows * (self.body_h(ctx, cw) + (120 if self.flex else 0)) + 22 * (rows - 1)

    def draw(self, ctx, s, x, y, w, h):
        its = self.it.get("items", [])
        c = self.cols()
        rows = math.ceil(len(its) / c)
        g = 22
        cw = (w - g * (c - 1)) / c
        ch = (h - g * (rows - 1)) / rows
        bh = self.body_h(ctx, cw)
        if not self.flex:
            ch = min(ch, bh + 20)
        y0 = y + (h - (ch * rows + g * (rows - 1))) / 2
        sz, hz = ctx.ty("body"), ctx.ty("head")
        out = []
        for i, it in enumerate(its):
            r, k = divmod(i, c)
            xx, yy = x + k * (cw + g), y0 + r * (ch + g)
            sh = [box(ctx, s, xx, yy, cw, ch, fill=ctx.c["surface"], line=ctx.c["line"], shape="round", radius=14)]
            ty = yy + 16
            if it.get("image"):
                ih = ch - bh - 8
                pic, _ = place_image(ctx, s, xx + 12, yy + 12, cw - 24, ih, it["image"], "cover", "round")
                if pic is not None:
                    sh.append(pic)
                ty = yy + 12 + ih + 10
            al = self.it.get("align") or ("l" if it.get("text") else "c")
            sh.append(tbox(ctx, s, xx + 20, ty, cw - 40, hz * 1.4, [it.get("title", "")], hz, "primary", True, al, "m"))
            if it.get("text"):
                sh.append(tbox(ctx, s, xx + 20, ty + hz * 1.45, cw - 40, yy + ch - ty - hz * 1.45 - 12, [it["text"]], sz, "text",
                               False, al, "t"))
            if self.it.get("reveal"):
                add_step(ctx, *sh)
            out += sh
        return out


class Timer(Comp):
    def measure(self, ctx, w):
        return ctx.ty("big") * 2.6

    def draw(self, ctx, s, x, y, w, h):
        d = min(h, ctx.ty("big") * 2.6)
        cx = x + (w - d) / 2
        cy = y + (h - d) / 2
        ring = box(ctx, s, cx, cy, d, d, fill=ctx.c["surface"], line=ctx.c["accent"], line_w=8, shape="oval")
        t = tbox(ctx, s, cx, cy, d, d * 0.62, [f"{int(self.it.get('minutes', 3)):02d}:00"], ctx.ty("big") * 0.85, "dark", True,
                 "c", "b", font=ctx.theme["fonts"].get("num", "Arial"))
        lab = tbox(ctx, s, cx, cy + d * 0.6, d, d * 0.25, [self.it.get("text", "计时")], ctx.ty("note"), "muted", False, "c", "t")
        ctx.manual.append({"slide": ctx.slide_no, "task": "计时器为静态示意，需要真实倒计时可插入计时器控件或视频",
                           "where": "计时器", "hint": ""})
        return [ring, t, lab]


class Callout(Comp):
    """一句话核心观点（大字，可带出处）。"""

    def measure(self, ctx, w):
        return text_h(ctx, [self.it.get("text", "")], ctx.ty("lead") * 1.15, w - 80) + 50

    def draw(self, ctx, s, x, y, w, h):
        b = box(ctx, s, x, y, w, h, fill=ctx.c["tint"], shape="round", radius=16)
        t = tbox(ctx, s, x + 40, y, w - 80, h, [self.it.get("text", "")], ctx.ty("lead") * 1.15, "dark", True, "c", "m")
        out = [b, t]
        if self.it.get("reveal"):
            add_step(ctx, *out)
        return out


class Space(Comp):
    def measure(self, ctx, w):
        return self.it.get("h", 20)


CIRC = "①②③④⑤⑥⑦⑧⑨⑩⑪⑫⑬⑭⑮"


class Glossed(Comp):
    """原文 + 编号注释（文言文疏通文意）：segments [[文字, 编号|null]]，notes [[编号, 词, 释义]]，source 出处。
    原文里要注的字标红并带上标圈码，注释统一排在下方两列，不再满屏漂浮气泡。"""

    def _src_size(self, ctx):
        return ctx.ty("lead") * 1.25

    def _text(self):
        return "".join(t for t, _ in self.it.get("segments", [])) + "圈" * len([1 for _, n in self.it.get("segments", []) if n])

    def note_rows(self):
        n = len(self.it.get("notes", []))
        return math.ceil(n / 2)

    def measure(self, ctx, w):
        sz = self._src_size(ctx)
        top = text_h(ctx, [self._text() + (self.it.get("source") or "")], sz, w - 60, 1.5) + 40
        return top + 24 + self.note_rows() * ctx.ty("note") * 1.75 + 60

    def draw(self, ctx, s, x, y, w, h):
        sz = self._src_size(ctx)
        th = text_h(ctx, [self._text() + (self.it.get("source") or "")], sz, w - 60, 1.5) + 40
        nh = h - th - 24
        out = [box(ctx, s, x, y, w, th, fill=ctx.c["surface"], line=ctx.c["line"], shape="round", radius=14)]
        tb = s.shapes.add_textbox(E(x + 30), E(y), E(w - 60), E(th))
        fr = tb.text_frame
        fr.word_wrap = True
        fr.vertical_anchor = MSO_ANCHOR.MIDDLE
        fr.margin_left = fr.margin_right = 0
        p = fr.paragraphs[0]
        p.line_spacing = 1.5
        font = self.it.get("font") or ctx.font_t
        for t, n in self.it.get("segments", []):
            r = p.add_run()
            r.text = t
            _set_font(r, font, sz, ctx.c["accent"] if n else ctx.c["text"], bool(n))
            if n:
                r2 = p.add_run()
                r2.text = CIRC[int(n) - 1]
                _set_font(r2, ctx.font_b, sz * 0.6, ctx.c["accent"], False)
                r2.font._element.set("baseline", "30000")
        if self.it.get("source"):
            r = p.add_run()
            r.text = " " + self.it["source"]
            _set_font(r, font, sz * 0.72, ctx.c["muted"], False)
        out.append(tb)
        ny = y + th + 24
        out.append(box(ctx, s, x, ny, w, nh, fill=ctx.c["tint"], shape="round", radius=14))
        rows = self.note_rows()
        nsz = ctx.ty("note")
        cw = (w - 60) / 2
        rh = (nh - 40) / max(1, rows)
        for i, (n, word, gloss) in enumerate(self.it.get("notes", [])):
            c_, r_ = divmod(i, rows)
            t = tbox(ctx, s, x + 30 + c_ * cw, ny + 20 + r_ * rh, cw - 10, rh, [f"{CIRC[int(n) - 1]} **{word}**：{gloss}"], nsz,
                     "text", False, "l", "m")
            if self.it.get("reveal"):
                t.name = "答案_注释"
                add_step(ctx, t)
            out.append(t)
        return out


class HeadCards(Comp):
    """字头卡（一词多义 / 通假字 / 概念辨析）：items[{head, rows[[例句, 释义]]}]，例句里 **字** 标红。"""

    def measure(self, ctx, w):
        n = max(1, len(self.it.get("items", [])))
        mr = max([len(i.get("rows", [])) for i in self.it.get("items", [])] or [1])
        return ctx.ty("head") * 2.6 + mr * (ctx.ty("body") * 1.5 + ctx.ty("note") * 1.5 + 18) + 20

    def draw(self, ctx, s, x, y, w, h):
        its = self.it.get("items", [])
        n = max(1, len(its))
        g = 24
        cw = (w - g * (n - 1)) / n
        hh = ctx.ty("head") * 2.4
        out = []
        for i, it in enumerate(its):
            xx = x + i * (cw + g)
            out.append(box(ctx, s, xx, y, cw, h, fill=ctx.c["surface"], line=ctx.c["line"], shape="round", radius=14))
            out.append(pill(ctx, s, xx, y, it.get("head", ""), ctx.ty("head") * 1.3, "primary", w=cw, h=hh, radius=14))
            rows = it.get("rows", [])
            rh = (h - hh - 20) / max(1, len(rows))
            for k, (ex, gl) in enumerate(rows):
                ry = y + hh + 10 + k * rh
                if k:
                    out.append(line(ctx, s, xx + 24, ry, xx + cw - 24, ry, ctx.c["line"], 1.2))
                t = tbox(ctx, s, xx + 24, ry, cw - 48, rh, [ex, gl], ctx.ty("body"), "text", False, "l", "m", para_gap=0.2)
                for r in t.text_frame.paragraphs[1].runs:
                    r.font.size = _pt(ctx.ty("note"))
                    r.font.color.rgb = rgb(ctx.c["muted"])
                if self.it.get("reveal"):
                    t.name = "答案_字头"
                    add_step(ctx, t)
                out.append(t)
        return out


COMPONENTS = {"text": Text, "bullets": Bullets, "section": Section, "kv": KV, "note": Note, "tags": Tags,
              "figure": Figure, "gallery": Gallery, "photo_steps": PhotoSteps, "table": Table, "chart": Chart,
              "steps": Steps, "timeline": Timeline, "tree": Tree, "chain": Chain, "versus": Versus, "blanks": Blanks,
              "qa": QA, "quiz": Quiz, "metrics": Metrics, "checklist": Checklist, "cards": Cards, "timer": Timer,
              "callout": Callout, "space": Space, "glossed": Glossed, "headcards": HeadCards}

COMPONENT_DOC = {
    "text": "段落：text|paras, style(body/lead/note), align, color, bold",
    "bullets": "要点：items[str|{label,text}], marker(dot/check/arrow/num/none), reveal, spread",
    "section": "小标题+要点：head, items, marker, head_style(pill/band/text)",
    "kv": "标签+说明：items[[标签,说明]]，reveal=说明逐条点击出现（特点/功能、病例信息）",
    "note": "浅底说明块：title?, text, tone(accent)",
    "tags": "关键词胶囊行：items[]",
    "figure": "图（弹性吃掉剩余高度）：image, caption, labels[{text,x,y,side,reveal}] 引线标注, magnify{image,at,pos,size,label} 圆形放大, frame(round/circle/none), fit",
    "gallery": "多图网格：images[{图片槽…,caption}], cols",
    "photo_steps": "步骤照片串：steps[{image,caption}]（实验步骤、操作流程）",
    "table": "原生表格：columns, rows, highlight_col, reveal_cols/reveal_cells（点击出答案）, col_widths",
    "chart": "原生图表：chart{type,categories,series,unit,source}",
    "steps": "流程：items[{title,text}], direction(h/v)；v = 竖向 SOP",
    "timeline": "时间轴：events[{time,title,text}]",
    "tree": "大括号分类：root, branches[{label, items[]}], reveal_items",
    "chain": "概念链：items[str|{text,below}], reveal（细胞→组织→器官）",
    "versus": "左右对比：left{title,image,points}, right{…}, vs",
    "blanks": "挖空：lines['①生活环境：{{淡水}}。']，答案点击出现",
    "qa": "问答：q, a, label（答案点击出现）",
    "quiz": "选择题：stem, options, answer, explanation（答案字母点击出现在括号里）",
    "metrics": "关键数字：items[{value,label,desc,hl}]",
    "checklist": "✓/✗ 清单：items[{text, ok}]",
    "cards": "卡片：items[{title,text,image?}], cols",
    "timer": "计时器：minutes, text（静态示意）",
    "callout": "核心观点大字：text",
    "space": "留空：h",
    "glossed": "原文+编号注释（文言疏通）：segments[[文字,编号|null]], notes[[编号,词,释义]], source, reveal",
    "headcards": "字头卡（一词多义/通假字）：items[{head, rows[[例句(**字**标红), 释义]]}]",
}


def make(it):
    if isinstance(it, str):
        it = {"type": "text", "text": it}
    cls = COMPONENTS.get(it.get("type", "text"))
    if not cls:
        raise ValueError(f"未知组件：{it.get('type')}（可用：{', '.join(COMPONENTS)}）")
    return cls(it)


# ================================================================ 分区与预设（24 列 × 12 行）
PRESETS = {
    "full": {"main": [0, 24, 0, 12]},
    "split": {"left": [0, 12, 0, 12], "right": [12, 12, 0, 12]},
    "media_left": {"media": [0, 12, 0, 12], "text": [12, 12, 0, 12]},      # 图左文右（宽度按图片比例自动）
    "media_right": {"text": [0, 12, 0, 12], "media": [12, 12, 0, 12]},
    "hero": {"main": [0, 15, 0, 12], "side": [15, 9, 0, 12]},
    "hero_left": {"side": [0, 9, 0, 12], "main": [9, 15, 0, 12]},
    "three": {"a": [0, 8, 0, 12], "b": [8, 8, 0, 12], "c": [16, 8, 0, 12]},
    "four": {"a": [0, 6, 0, 12], "b": [6, 6, 0, 12], "c": [12, 6, 0, 12], "d": [18, 6, 0, 12]},
    "grid4": {"a": [0, 12, 0, 6], "b": [12, 12, 0, 6], "c": [0, 12, 6, 6], "d": [12, 12, 6, 6]},
    "stack": {"top": [0, 24, 0, 6], "bottom": [0, 24, 6, 6]},
    "mosaic": {"left": [0, 12, 0, 12], "rt": [12, 12, 0, 6], "rb": [12, 12, 6, 6]},
    "top_two": {"top": [0, 24, 0, 5], "bl": [0, 12, 5, 7], "br": [12, 12, 5, 7]},
    "two_bottom": {"tl": [0, 12, 0, 7], "tr": [12, 12, 0, 7], "bottom": [0, 24, 7, 5]},
    "three_bottom": {"a": [0, 8, 0, 8], "b": [8, 8, 0, 8], "c": [16, 8, 0, 8], "bottom": [0, 24, 8, 4]},
}

PRESET_DOC = {
    "full": "通栏（一张大图 / 一张表 / 一个流程）",
    "split": "左右对半",
    "media_left": "图左文右（分栏宽度按图片比例自动算，图吃掉空白）",
    "media_right": "文左图右（同上）",
    "hero": "主区大图 15 列 + 侧栏 9 列解读",
    "hero_left": "侧栏在左",
    "three": "三栏并列",
    "four": "四栏并列",
    "grid4": "2×2 四格",
    "stack": "上下两块",
    "mosaic": "左一块 + 右上下两块",
    "top_two": "上通栏 + 下两块",
    "two_bottom": "上两块 + 下通栏",
    "three_bottom": "三栏 + 下通栏",
}


def _region_spec(r):
    if isinstance(r, list):
        return {"items": r}
    return r or {}


def _find_fig(items):
    for it in items:
        if isinstance(it, dict) and it.get("type") in ("figure",) and it.get("image"):
            return it
    return None


def _media_aspect(ctx, items):
    for it in items:
        if not isinstance(it, dict):
            continue
        if it.get("type") == "figure" and it.get("image"):
            return _aspect(ctx, it["image"])
        if it.get("type") == "gallery" and it.get("images"):
            g = Gallery(it)
            cols = g.cols()
            rows = math.ceil(len(it["images"]) / cols)
            return cols / rows * 1.15
    return 1.3


def _narrow_ok(ctx, reg, w):
    """文字栏不能窄到每行少于 10 个字。"""
    return w >= ctx.ty("body") * 14


def region_rects(ctx, page, X, Y, Wd, Ht):
    preset = page.get("preset", "full")
    if preset not in PRESETS and not page.get("regions"):
        preset = "full"
    slots = dict(PRESETS.get(preset, {}))
    regions = {k: _region_spec(v) for k, v in (page.get("regions") or {}).items()}
    if not regions and page.get("items"):
        regions = {"main": {"items": page["items"]}}
        slots = {"main": [0, 24, 0, 12]}
    for k, v in regions.items():
        if v.get("grid"):
            slots[k] = v["grid"]
    cw, rh = (Wd + GAP) / 24, (Ht + GAP) / 12
    rects = {}
    for k, g in slots.items():
        if k not in regions:
            continue
        c0, cn, r0, rn = g
        rects[k] = [X + c0 * cw, Y + r0 * rh, cn * cw - GAP, rn * rh - GAP]
    # 图文分栏：按图片比例自动定宽（ratio 可手写 0.3–0.7）
    if preset in ("media_left", "media_right") and "media" in rects and "text" in rects:
        fig = _find_fig(regions["media"].get("items", []))
        ratio = page.get("ratio")
        if ratio is None:
            a = _media_aspect(ctx, regions["media"].get("items", []))
            lw, rw = Figure(fig).lab_w(ctx) if fig else (0, 0)
            cap = Figure(fig).cap_h(ctx, Wd / 2) if fig else 0
            want = (Ht - cap) * a + lw + rw
            ratio = min(0.62, max(0.34, want / Wd))
            # 文字栏放不下就让出宽度给文字（图缩小也不让字缩小）
            treg = regions["text"]
            cur, ctx.ty = ctx.ty, T(ctx, 1.0)      # 先按原字号让宽度，宁可图小一点也不缩字
            while ratio > 0.34:
                tw = Wd - GAP - (Wd - GAP) * ratio
                if _region_layout(ctx, treg, [X, Y, tw, Ht])[3] <= 0 and _narrow_ok(ctx, treg, tw):
                    break
                ratio -= 0.02
            ctx.ty = cur
        mw = (Wd - GAP) * ratio
        tw = Wd - GAP - mw
        if preset == "media_left":
            rects["media"] = [X, Y, mw, Ht]
            rects["text"] = [X + mw + GAP, Y, tw, Ht]
        else:
            rects["text"] = [X, Y, tw, Ht]
            rects["media"] = [X + tw + GAP, Y, mw, Ht]
    return regions, rects


def _region_layout(ctx, reg, rect):
    """返回 (组件列表, 内框, 各组件高度, 是否溢出, 剩余)"""
    x, y, w, h = rect
    pad = 22 if reg.get("fill") in ("card", "tint", "frame") else 0
    hh = ctx.ty("head") * 1.8 if reg.get("head") else 0
    ix, iy, iw, ih = x + pad, y + pad + hh, w - 2 * pad, h - 2 * pad - hh
    comps = [make(it) for it in _items(reg.get("items"))]
    hs = [c.measure(ctx, iw) for c in comps]
    gaps = ITEM_GAP * max(0, len(comps) - 1)
    used = sum(hs) + gaps
    over = used - ih
    return comps, (ix, iy, iw, ih), hs, over


def draw_region(ctx, s, name, reg, rect):
    x, y, w, h = rect
    fill = reg.get("fill")
    if fill in ("card", "frame"):
        box(ctx, s, x, y, w, h, fill=ctx.c["surface"], line=ctx.c["line"], shape="round", radius=16)
    elif fill == "tint":
        box(ctx, s, x, y, w, h, fill=ctx.c["tint"], shape="round", radius=16)
    if reg.get("head"):
        pad = 22 if fill in ("card", "tint", "frame") else 0
        hz = ctx.ty("head")
        if reg.get("head_style", "band") == "band":
            b = box(ctx, s, x, y, w, hz * 1.8, fill=ctx.c["primary"], shape="round", radius=12)
            tbox(ctx, s, x + 20, y, w - 40, hz * 1.8, [reg["head"]], hz, "white", True, reg.get("head_align", "c"), "m")
        else:
            pill(ctx, s, x + pad, y + pad * 0.5, reg["head"], hz, "primary")
    comps, (ix, iy, iw, ih), hs, over = _region_layout(ctx, reg, rect)
    if not comps:
        return
    flex = [i for i, c in enumerate(comps) if c.flex]
    gaps = ITEM_GAP * (len(comps) - 1)
    free = ih - sum(hs) - gaps
    if over > 2:
        ctx.issue("overflow", f"分区「{name}」内容超出 {over:.0f}px（已缩到下限）：删条目 / 拆页 / 换版式")
    if flex and free > 0:
        # 弹性组件按理想高度分配剩余空间（不超过理想高度太多，避免图被拉成长条）
        for i in flex:
            ideal = comps[i].ideal_h(ctx, iw) if hasattr(comps[i], "ideal_h") else hs[i] + free
            add = min(free, max(0, ideal - hs[i])) if ideal > hs[i] else 0
            hs[i] += add
            free -= add
        if free > 0:   # 理想高度都满足了还有空：仍给图（图会按比例居中）
            for i in flex:
                hs[i] += free / len(flex)
            free = 0
    valign = reg.get("valign", "middle")
    if not flex and free > 0:
        fill_ratio = (ih - free) / max(1, ih)
        if fill_ratio < ctx.scene.get("fill_min", 0.62) and not reg.get("allow_space"):
            ctx.issue("underfill", f"分区「{name}」内容只占 {fill_ratio:.0%} 高度：加图 / 放大图 / 补内容 / 换版式（不要放大字号）")
    if valign == "spread" and len(comps) > 1 and free > 0:
        g = ITEM_GAP + free / (len(comps) - 1)
        yy = iy
    else:
        g = ITEM_GAP
        yy = iy + (max(0, free) / 2 if valign == "middle" else (max(0, free) if valign == "bottom" else 0))
    for c, hh in zip(comps, hs):
        shapes = c.draw(ctx, s, ix, yy, iw, hh)
        if c.it.get("reveal") is True and c.it.get("type") in ("text", "section", "kv", "tags", "table", "chart", "callout"):
            if c.it.get("type") not in ("kv",):
                add_step(ctx, *shapes)
        yy += hh + g


# ================================================================ 页眉 / 引导句 / 结论条
def header(ctx, s, p):
    st = p.get("header") or ctx.scene.get("header", "capsule")
    c = ctx.c
    title = p.get("title", "")
    kicker = p.get("kicker") or (ctx.section[1] if ctx.section and st == "capsule" and ctx.scene["id"] == "k12" else None)
    tsz = ctx.ty("title")
    if st == "none":
        return 40
    if st == "capsule" and ctx.deck.get("ui") == "storybook":   # 绘本风：圆头像 + 双色胶囊（环节 | 活动）
        y0, hh = 24, 70
        ksz, tsz2 = tsz * 0.82, tsz
        d = 86
        x0 = MX - 14
        motif = ctx.deck.get("motif")
        has_m = motif and _img_ok(ctx, motif)
        px0 = x0 + (d - 26 if has_m else 0)
        kw = (tf.width(kicker, ksz) * 1.06 + ksz * 1.6) if kicker and kicker != title else 0
        tw_ = tf.width(title, tsz2) * 1.06 + tsz2 * 1.4
        lead_pad = 34 if has_m else 0
        whole = box(ctx, s, px0, y0, lead_pad + kw + tw_, hh, fill="FFFFFF", shape="round", radius=hh / 2, name="页眉_底")
        soft_shadow(whole, blur=22, dist=5, alpha=16, color="2B4A7A")
        if kw:
            kb = box(ctx, s, px0, y0, lead_pad + kw, hh, fill=c["primary"], shape="round", radius=hh / 2, name="页眉_环节")
            tbox(ctx, s, px0 + lead_pad, y0 - 3, kw, hh, [kicker], ksz, "white", True, "c", "m").text_frame.word_wrap = False
        tbox(ctx, s, px0 + lead_pad + kw, y0 - 3, tw_, hh, [title], tsz2, "dark", True, "c", "m").text_frame.word_wrap = False
        if has_m:
            ring = box(ctx, s, x0, y0 + hh / 2 - d / 2, d, d, fill="FFFFFF", shape="oval", name="页眉_头像框")
            soft_shadow(ring, blur=18, dist=4, alpha=20, color="2B4A7A")
            place_image(ctx, s, x0 + 5, y0 + hh / 2 - d / 2 + 5, d - 10, d - 10, dict(motif, fit="contain"), "contain", "none")
        return max(y0 + hh + 30, ctx.deck.get("content_top", 0))
    if st == "capsule":       # K12：圆形主题物 + 胶囊标题条（环节名——本页标题）
        x = MX
        motif = ctx.deck.get("motif")
        if motif and _img_ok(ctx, motif):
            d = 72
            box(ctx, s, x, 26, d, d, fill=c["tint"], shape="oval")
            place_image(ctx, s, x + 6, 32, d - 12, d - 12, dict(motif, fit="contain"), "contain", "none")
            x += d + 12
        txt = (f"**{kicker}**——{title}" if kicker and kicker != title else title)
        w = min(W - x - MX, tf.width(txt, tsz) + tsz * 2)
        bar = box(ctx, s, x, 34, w, tsz * 1.75, fill=c["tint"], shape="round", radius=tsz)
        write_header = tbox(ctx, s, x + tsz * 0.8, 34, w - tsz * 1.2, tsz * 1.75, [txt], tsz, "text", True, "l", "m")
        for r in write_header.text_frame.paragraphs[0].runs:
            if r.text == kicker:
                r.font.color.rgb = rgb(c["primary"])
        return 34 + tsz * 1.75 + 22
    if st == "numbered":      # 答辩：2.1 | 标题 + 细线 + 右上 logo
        num = p.get("number") or ""
        x = MX
        if num:
            nb = tbox(ctx, s, x, 24, tf.width(num, tsz * 1.05) + 10, tsz * 1.6, [num], tsz * 1.05, "primary", True, "l", "m",
                      font=ctx.theme["fonts"].get("num", "Arial"))
            x += tf.width(num, tsz * 1.05) + 22
            box(ctx, s, x, 24 + tsz * 0.3, 4, tsz * 1.0, fill=c["primary"])
            x += 20
        tbox(ctx, s, x, 24, W - x - 300, tsz * 1.6, [title], tsz, "dark", True, "l", "m")
        _logo(ctx, s)
        y = 24 + tsz * 1.6 + 10
        box(ctx, s, MX, y, W - 2 * MX, 2, fill=c["line"])
        return y + 20
    if st == "conclusion":    # 汇报：小字栏目 + 结论式标题 + 短色条
        ksz = ctx.ty("kicker")
        y = 26
        if kicker:
            tbox(ctx, s, MX, y, 900, ksz * 1.5, [kicker], ksz, "primary", True, "l", "m")
            y += ksz * 1.5 + 2
        lines = len(tf.wrap(title, tsz, W - 2 * MX - 220))
        th = tsz * 1.35 * min(2, lines)
        tbox(ctx, s, MX, y, W - 2 * MX - 220, th, [title], tsz, "dark", True, "l", "m", spacing=1.15)
        _logo(ctx, s)
        y += th + 10
        box(ctx, s, MX, y, 72, 5, fill=c["accent"])
        return y + 26
    # clean（医护）：小方块 + 栏目 + 标题 + 通栏细线
    ksz = ctx.ty("kicker")
    y = 24
    if kicker:
        box(ctx, s, MX, y + ksz * 0.35, ksz * 0.8, ksz * 0.8, fill=c["primary"])
        tbox(ctx, s, MX + ksz * 1.3, y, 900, ksz * 1.5, [kicker], ksz, "primary", True, "l", "m")
        y += ksz * 1.5
    tbox(ctx, s, MX, y, W - 2 * MX - 220, tsz * 1.5, [title], tsz, "dark", True, "l", "m")
    _logo(ctx, s)
    y += tsz * 1.5 + 8
    box(ctx, s, MX, y, W - 2 * MX, 2, fill=c["primary"], alpha=35)
    return y + 22


def _logo(ctx, s):
    logo = ctx.deck.get("logo")
    if logo and _img_ok(ctx, logo):
        place_image(ctx, s, W - MX - 200, 22, 200, 64, dict(logo, fit="contain"), "contain", "none", name="标识_logo")


def lead(ctx, s, p, y):
    ld = p.get("lead")
    if not ld:
        return y
    ld = ld if isinstance(ld, dict) else {"text": ld}
    st = ld.get("style") or ctx.scene.get("lead", "plain")
    sz = ctx.ty("lead")
    x, w = MX, W - 2 * MX
    tag = ld.get("tag")
    tw = (tf.width(tag, ctx.ty("label")) + ctx.ty("label") * 1.6 + 16) if tag else 0
    if st == "box":
        mk = "✓ "
        h = text_h(ctx, [mk + ld["text"]], sz, w - 40 - tw) + 22
        box(ctx, s, x, y, w, h, line=ctx.c["primary"], line_w=1.5, shape="rect")
        if tag:
            pill(ctx, s, x + 12, y + (h - ctx.ty("label") * 1.6) / 2, tag, ctx.ty("label"), "primary", h=ctx.ty("label") * 1.6,
                 radius=4)
        t = tbox(ctx, s, x + 20 + tw, y, w - 40 - tw, h, [mk + ld["text"]], sz, "text", True, "l", "m")
    elif st == "tint":
        h = text_h(ctx, [ld["text"]], sz, w - 48 - tw) + 26
        box(ctx, s, x, y, w, h, fill=ctx.c["tint"], shape="round", radius=10)
        if tag:
            pill(ctx, s, x + 14, y + (h - ctx.ty("label") * 1.6) / 2, tag, ctx.ty("label"), "primary", h=ctx.ty("label") * 1.6)
        t = tbox(ctx, s, x + 24 + tw, y, w - 48 - tw, h, [ld["text"]], sz, "dark", False, "l", "m")
    elif ctx.deck.get("ui") == "storybook":
        lz = ctx.ty("label") * 0.9
        tw = (tf.width(tag, lz) * 1.06 + lz * 1.5 + 14) if tag else 0
        h = text_h(ctx, [ld["text"]], sz, w - tw)
        if tag:
            ph = lz * 1.75
            pill(ctx, s, x, y + (sz * 1.3 - ph) / 2, tag, lz, "accent", h=ph)
        t = tbox(ctx, s, x + tw, y, w - tw, h + 4, [ld["text"]], sz, ld.get("color", "dark"), False, "l", "t")
    else:
        h = text_h(ctx, [ld["text"]], sz, w - tw)
        if tag:
            pill(ctx, s, x, y + 2, tag, ctx.ty("label"), "accent", h=min(h, ctx.ty("label") * 1.7))
        t = tbox(ctx, s, x + tw, y, w - tw, h + 4, [ld["text"]], sz, ld.get("color", "text"), False, "l", "t")
    if ld.get("reveal"):
        add_step(ctx, t)
    return y + h + 20


def summary_h(ctx, p):
    sm = p.get("summary")
    if not sm:
        return 0
    sm = sm if isinstance(sm, dict) else {"text": sm}
    sz = ctx.ty("lead")
    return text_h(ctx, [sm["text"]], sz, W - 2 * MX - 220) + 28


def summary(ctx, s, p):
    sm = p.get("summary")
    if not sm:
        return
    sm = sm if isinstance(sm, dict) else {"text": sm}
    st = sm.get("style") or ctx.scene.get("summary", "bar")
    sz = ctx.ty("lead")
    h = summary_h(ctx, p)
    y = BOTTOM - h
    x, w = MX, W - 2 * MX
    tag = sm.get("tag", "结论" if st != "box" else None)
    out = []
    if st == "band":
        out.append(box(ctx, s, x, y, w, h, fill=ctx.c["primary"], shape="round", radius=10))
        out.append(tbox(ctx, s, x + 30, y, w - 60, h, [sm["text"]], sz, "white", True, "c", "m"))
    elif st == "box":
        out.append(box(ctx, s, x, y, w, h, line=ctx.c["primary"], line_w=1.5))
        out.append(tbox(ctx, s, x + 20, y, w - 40, h, ["■ " + sm["text"]], sz * 0.95, "text", True, "l", "m"))
    elif ctx.deck.get("ui") == "storybook":
        b = box(ctx, s, x, y, w, h, fill="FFFFFF", shape="round", radius=h / 2)
        soft_shadow(b, blur=22, dist=4, alpha=12, color="2B4A7A")
        out.append(b)
        tw = 0
        if tag:
            lz = ctx.ty("label") * 0.9
            tw = tf.width(tag, lz) * 1.06 + lz * 1.6
            out.append(pill(ctx, s, x + 14, y + (h - lz * 1.8) / 2, tag, lz, "accent", w=tw, h=lz * 1.8))
            tw += 14
        out.append(tbox(ctx, s, x + 30 + tw, y, w - 60 - tw, h, [sm["text"]], sz, "primary", True, "l", "m"))
    else:
        out.append(box(ctx, s, x, y, w, h, fill=ctx.c["tint"], shape="round", radius=14))
        tw = 0
        if tag:
            lz = ctx.ty("label")
            tw = tf.width(tag, lz) + lz * 1.6
            out.append(pill(ctx, s, x + 16, y + (h - lz * 1.7) / 2, tag, lz, "primary", w=tw, h=lz * 1.7))
            tw += 16
        out.append(tbox(ctx, s, x + 30 + tw, y, w - 60 - tw, h, [sm["text"]], sz, "dark", True, "l", "m"))
    if sm.get("reveal", ctx.scene.get("reveal_default", False) and ctx.scene["id"] == "k12"):
        for o in out:
            o.name = "答案_结论_" + o.name
        add_step(ctx, *out)


# ================================================================ 页面
def _bg(ctx, s):
    c = ctx.c
    if getattr(ctx, "template_mode", False) and not ctx.deck.get("template_bg_override"):
        return                                  # 模板模式：保留模板母版背景
    s.background.fill.solid()
    s.background.fill.fore_color.rgb = rgb(c.get("bg2", "FFFFFF"))
    pg = getattr(ctx, "page", None) or {}
    bgimg = pg.get("bg_image") or ctx.deck.get("bg_image")   # 单页可覆盖整页背景（如封面用整幅情境图）
    if bgimg and _img_ok(ctx, bgimg):
        image(ctx, s, 0, 0, W, H, bgimg, fit="cover").name = "背景_底纹"


def content(ctx, s, p):
    _bg(ctx, s)
    y = header(ctx, s, p)
    y = lead(ctx, s, p, y)
    bottom = BOTTOM - (summary_h(ctx, p) + 22 if p.get("summary") else 0)
    X, Wd, Ht = MX, W - 2 * MX, bottom - y
    # 整页统一缩放：找能放下所有分区的最大系数（字号不低于场景下限）
    base_ty = ctx.ty
    k = 1.0
    while True:
        ctx.ty = T(ctx, k)
        regions, rects = region_rects(ctx, p, X, y, Wd, Ht)
        worst = max([_region_layout(ctx, regions[n], rects[n])[3] for n in rects] or [-1])
        if worst <= 2 or ctx.ty("body") <= ctx.ty.floor_body + 0.01 or k < 0.6:
            break
        k -= 0.04
    if k < 1.0:
        ctx.issue("shrink", f"内容偏多，整页字号已收缩到 {k:.0%}（正文 {ctx.ty('body') * PT_PER_PX:.0f}pt）：建议删条目或拆页")
    for name, rect in rects.items():
        draw_region(ctx, s, name, regions[name], rect)
    summary(ctx, s, p)
    ctx.ty = base_ty
    ctx.page_kinds[ctx.slide_no] = "content"


def cover(ctx, s, p):
    _bg(ctx, s)
    c = ctx.c
    style = (p.get("style_by_theme") or {}).get(ctx.theme.get("id")) or p.get("style") or ctx.scene.get("cover", "k12")
    title, sub = p.get("title", ""), p.get("subtitle")
    img = (p.get("images_by_theme") or {}).get(ctx.theme.get("id")) or p.get("image") or ctx.deck.get("kv")
    tsz = px(ctx.scene["sizes_pt"]["cover_title"])
    ctx.page_kinds[ctx.slide_no] = "cover"
    if style in ("hero_light", "hero_dark", "band", "glass") and img and _img_ok(ctx, img):
        _cover_hero(ctx, s, p, style, img, title, sub, tsz)
        return
    if style == "academic":
        box(ctx, s, 0, 0, W, 16, fill=c["primary"])
        _logo(ctx, s)
        lines = tf.wrap(title, tsz, 1300)
        th = len(lines) * tsz * 1.3
        y0 = 300 - th / 2
        tbox(ctx, s, 150, y0, 1300, th, [title], tsz, "primary", True, "c", "m", spacing=1.2)
        box(ctx, s, 740, y0 + th + 26, 120, 5, fill=c["primary"])
        if sub:
            tbox(ctx, s, 200, y0 + th + 52, 1200, 60, [sub], ctx.ty("lead"), "text", False, "c", "m")
        info = p.get("info") or []
        if info:
            sz = ctx.ty("body")
            tot = sum(tf.width(i, sz) for i in info) + 80 * (len(info) - 1)
            xx = (W - tot) / 2
            for i, t_ in enumerate(info):
                tbox(ctx, s, xx, 620, tf.width(t_, sz) + 4, 50, [t_], sz, "text", False, "l", "m")
                xx += tf.width(t_, sz) + 80
        box(ctx, s, 0, H - 60, W, 60, fill=c["primary"])
        return
    if style == "business":
        if img and _img_ok(ctx, img):
            place_image(ctx, s, 820, 0, W - 820, H, dict(img, fit="cover"), "cover", "none")
            box(ctx, s, 780, 0, 80, H, fill=c["bg2"])
        else:
            box(ctx, s, 1000, 0, W - 1000, H, fill=c["tint"])
        box(ctx, s, MX, 210, 90, 8, fill=c["accent"])
        _logo(ctx, s)
        lines = tf.wrap(title, tsz, 700)
        th = len(lines) * tsz * 1.25
        tbox(ctx, s, MX, 250, 720, th, [title], tsz, "dark", True, "l", "t", spacing=1.15)
        y = 250 + th + 30
        if sub:
            tbox(ctx, s, MX, y, 700, 120, [sub], ctx.ty("lead"), "muted", False, "l", "t")
        info = p.get("info") or []
        if info:
            tbox(ctx, s, MX, 700, 700, 120, info, ctx.ty("note"), "text", False, "l", "b", spacing=1.4)
        return
    if ctx.deck.get("ui") == "storybook" or p.get("centered"):     # 绘本风封面 / centered：留白区居中排版 + 右下角情境人物
        c = ctx.c
        cx, cw_ = p.get("cloud_cx", 442), p.get("cloud_w", 640)   # 云朵中心 / 文字宽（与封面背景的云朵对齐，可单页覆盖）
        if img and _img_ok(ctx, img):
            bx = (880, 360, 700, 510) if _aspect(ctx, img) > 1.1 else (1010, 250, 560, 640)
            pic, _ = place_image(ctx, s, *bx, dict(img, fit="contain"), "contain", "none")
            if pic is not None:
                soft_shadow(pic, blur=26, dist=8, alpha=22, color="2B4A7A")
        y = p.get("cloud_y", 206)
        if p.get("meta"):                       # 顶部：教材信息做成蓝底白字标签，醒目
            mz = ctx.ty("label") * 1.12
            mw = tf.width(p["meta"], mz) * 1.06 + mz * 2.2
            mb = pill(ctx, s, cx - mw / 2, y, p["meta"], mz, "primary", w=mw, h=mz * 1.85)
            soft_shadow(mb, blur=12, dist=3, alpha=18, color="1A4FA0")
            y += mz * 1.85 + 18
        if p.get("kicker"):
            lz = ctx.ty("label")
            kw = tf.width(p["kicker"], lz) * 1.08 + lz * 1.8
            pill(ctx, s, cx - kw / 2, y, p["kicker"], lz, "primary", w=kw, h=lz * 1.8)
            y += lz * 1.8 + 20
        tsz2 = min(p.get("title_max", 122), cw_ / max(1, max(tf.width(t_, 1) for t_ in title.replace("**", "").split("\n"))) * 0.9)
        paras = title.split("\n")
        th = len(paras) * tsz2 * 1.2
        tbox(ctx, s, cx - cw_ / 2, y, cw_, th, paras, tsz2, "primary_dark", True, "c", "t", spacing=0.95,
             font=ctx.font_t, para_gap=0)
        y += th + 22
        if sub:
            sz2 = ctx.ty("lead") * 1.2
            sz2 = min(sz2, (cw_ * 0.86) / max(1, tf.width(sub, 1) * 1.1 + 2.2))
            sw = tf.width(sub, sz2) * 1.1 + sz2 * 2.2
            b = pill(ctx, s, cx - sw / 2, y, sub, sz2, "accent", w=sw, h=sz2 * 1.9)
            soft_shadow(b, blur=14, dist=4, alpha=20, color="B85C00")
        return
    # k12：左大标题 + 右大图（真实照片 / 情境图）+ 教材信息
    if img and _img_ok(ctx, img):
        if img.get("fit") == "contain" or img.get("cutout"):
            place_image(ctx, s, 760, 60, 800, 780, dict(img, fit="contain"), "contain", "none")
        else:
            place_image(ctx, s, 740, 0, W - 740, H, dict(img, fit="cover"), "cover", "none")
    motif = ctx.deck.get("motif") if p.get("motif", True) is not False else None   # 页面 motif:false 可关掉封面角标
    if motif and _img_ok(ctx, motif):
        place_image(ctx, s, 60, 640, 200, 200, dict(motif, fit="contain"), "contain", "none")
    if p.get("kicker"):
        pill(ctx, s, MX + 6, 170, p["kicker"], ctx.ty("label"), "primary")
    w = 620
    tsz = min(tsz * 1.3, w / max(1, tf.width(title, 1)) * 0.98 * (2 if tf.width(title, 1) > 6 else 1))
    lines = tf.wrap(title, tsz, w)
    th = len(lines) * tsz * 1.2
    tbox(ctx, s, MX, 230, w + 20, th, [title], tsz, "primary", True, "l", "t", spacing=1.1)
    y = 230 + th + 24
    if sub:
        box(ctx, s, MX + 6, y, 90, 7, fill=ctx.c["accent"])
        y += 34
        h = text_h(ctx, [sub], ctx.ty("lead") * 1.15, w)
        tbox(ctx, s, MX + 4, y, w, h + 6, [sub], ctx.ty("lead") * 1.15, "dark", False, "l", "t")
        y += h + 20
    if p.get("meta"):
        tbox(ctx, s, MX + 4, 780, 680, 40, [p["meta"]], ctx.ty("note"), "muted", False, "l", "m")


def _cover_hero(ctx, s, p, style, img, title, sub, tsz):
    """满版图封面（汇报高级感）：hero_light 浅色满版居中 / hero_dark 深色渐隐左对齐 / band 上图下白卡 / glass 磨砂卡。"""
    c = ctx.c
    info = p.get("info") or []
    big = min(tsz * 1.35, 1300 / max(1, tf.width(title, 1)) * 0.95)
    if style == "band":
        place_image(ctx, s, 0, 0, W, 560, dict(img, fit="cover"), "cover", "none")
        g = box(ctx, s, 0, 440, W, 120, fill="FFFFFF")
        gradient(g, [(0, "FFFFFF", 0), (100, "FFFFFF", 100)], 90)
        box(ctx, s, 0, 560, W, H - 560, fill="FFFFFF")
        card = box(ctx, s, 120, 420, W - 240, 300, fill="FFFFFF", radius=18, shadow=True)
        box(ctx, s, 120, 420, 10, 300, fill=c["primary"])
        tbox(ctx, s, 180, 452, W - 360, big * 1.3, [title], big * 0.92, "dark", True, "l", "m")
        if sub:
            tbox(ctx, s, 182, 452 + big * 1.3 + 14, W - 360, 50, [sub], ctx.ty("lead") * 1.05, "primary", False, "l", "t")
        if info:
            tbox(ctx, s, 120, 770, W - 240, 50, ["　｜　".join(info)], ctx.ty("note") * 1.1, "muted", False, "c", "m")
        box(ctx, s, 0, H - 14, W, 14, fill=c["primary"])
        return
    place_image(ctx, s, 0, 0, W, H, dict(img, fit="cover"), "cover", "none")
    if style == "hero_light":
        ov = box(ctx, s, 0, 0, W, H, fill="FFFFFF")
        gradient(ov, [(0, "FFFFFF", 85), (38, "FFFFFF", 55), (62, "FFFFFF", 0), (100, "FFFFFF", 0)], 90)
        if p.get("kicker"):
            pill(ctx, s, (W - tf.width(p["kicker"], ctx.ty("label")) * 1.06 - ctx.ty("label") * 1.5) / 2, 120,
                 p["kicker"], ctx.ty("label"), "primary")
        tbox(ctx, s, 100, 170, W - 200, big * 1.35, [title], big, "dark", True, "c", "m")
        y = 170 + big * 1.35 + 16
        if sub:
            sz2 = min(ctx.ty("lead") * 1.15, 1200 / max(1, tf.width(sub, 1) * 1.08 + 2.2))
            sw = tf.width(sub, sz2) * 1.08 + sz2 * 2.4
            b = pill(ctx, s, (W - sw) / 2, y, sub, sz2, "primary", w=sw, h=sz2 * 2.0, bold=False)
            soft_shadow(b, blur=18, dist=4, alpha=22, color="0E347F")
            y += sz2 * 2.0 + 26
        if info:
            sz = ctx.ty("body") * 0.95
            tbox(ctx, s, 100, y, W - 200, 50, ["　｜　".join(info)], sz, "dark", False, "c", "m")
        return
    if style == "hero_dark":
        ov = box(ctx, s, 0, 0, W, H, fill=c["primary_dark"])
        gradient(ov, [(0, c["primary_dark"], 96), (42, c["primary_dark"], 80), (72, c["primary_dark"], 15),
                      (100, c["primary_dark"], 0)], 0)
        box(ctx, s, MX, 250, 100, 8, fill=c["accent"])
        lines = tf.wrap(title, big, 820)
        th = len(lines) * big * 1.22
        tbox(ctx, s, MX, 285, 840, th, [title], big, "white", True, "l", "t", spacing=1.12)
        y = 285 + th + 26
        if sub:
            h = text_h(ctx, [sub], ctx.ty("lead") * 1.05, 760)
            tbox(ctx, s, MX, y, 760, h + 8, [sub], ctx.ty("lead") * 1.05, "DCE6F7", False, "l", "t")
        if info:
            box(ctx, s, MX, 712, 760, 1.5, fill="FFFFFF", alpha=40)
            tbox(ctx, s, MX, 728, 1000, 50, ["　｜　".join(info)], ctx.ty("note") * 1.1, "FFFFFF", False, "l", "m")
        return
    # glass：满版图 + 左侧半透明磨砂白卡
    ov = box(ctx, s, 0, 0, W, H, fill=c["primary_dark"])
    gradient(ov, [(0, c["primary_dark"], 55), (100, c["primary_dark"], 0)], 0)
    card = box(ctx, s, 90, 150, 860, 600, fill="FFFFFF", radius=24, alpha=88, shadow=True)
    box(ctx, s, 150, 230, 80, 8, fill=c["accent"])
    lines = tf.wrap(title, big * 0.9, 740)
    th = len(lines) * big * 0.9 * 1.22
    tbox(ctx, s, 150, 262, 760, th, [title], big * 0.9, "dark", True, "l", "t", spacing=1.12)
    y = 262 + th + 24
    if sub:
        h = text_h(ctx, [sub], ctx.ty("lead"), 720)
        tbox(ctx, s, 150, y, 720, h + 8, [sub], ctx.ty("lead"), "primary", False, "l", "t")
    if info:
        tbox(ctx, s, 150, 640, 780, 60, ["　｜　".join(info)], ctx.ty("note"), "muted", False, "l", "m")


def section_page(ctx, s, p):
    """环节过渡页（限量）：序号 + 环节名 + 驱动问题 + 情境图。"""
    _bg(ctx, s)
    c = ctx.c
    ctx.page_kinds[ctx.slide_no] = "section"
    num = p.get("number", "")
    img = p.get("image")
    has_img = img and _img_ok(ctx, img)
    tw = 760 if has_img else 1300
    if has_img:
        place_image(ctx, s, 880, 90, 660, 720, dict(img, fit=img.get("fit", "cover")), img.get("fit", "cover"), "round")
    big = px(ctx.scene["sizes_pt"]["cover_title"])
    title = p.get("title", "")
    big = min(big, tw / max(1, tf.width(title, 1)) * 0.95)
    y = 190
    if num:
        nz = ctx.ty("head") * 1.1
        pill(ctx, s, MX + 20, y, str(num), nz, "primary", h=nz * 1.8)
        y += nz * 1.8 + 30
    tbox(ctx, s, MX + 20, y, tw, big * 1.35, [title], big, "dark", True, "l", "m")
    y += big * 1.35 + 18
    box(ctx, s, MX + 24, y, 100, 7, fill=c["accent"])
    y += 40
    if p.get("question") or p.get("subtitle"):
        q = p.get("question") or p.get("subtitle")
        h = text_h(ctx, [q], ctx.ty("lead") * 1.1, tw)
        tbox(ctx, s, MX + 20, y, tw, h + 10, [q], ctx.ty("lead") * 1.1, "text", False, "l", "t")


def agenda_page(ctx, s, p):
    _bg(ctx, s)
    c = ctx.c
    ctx.page_kinds[ctx.slide_no] = "agenda"
    items = [i if isinstance(i, dict) else {"title": i} for i in p.get("items", [])]
    n = max(1, len(items))
    tbox(ctx, s, MX, 70, 600, 100, [p.get("title", "目录")], px(ctx.scene["sizes_pt"]["cover_title"]) * 0.8, "primary", True, "l", "m")
    img = p.get("image")
    x0 = MX
    if img and _img_ok(ctx, img):
        place_image(ctx, s, MX, 200, 560, 620, dict(img, fit="cover"), "cover", "round")
        x0 = MX + 620
    rh = min(120, 620 / n)
    y0 = 200 + (620 - rh * n) / 2
    hz = ctx.ty("head") * 1.15
    for i, it in enumerate(items):
        y = y0 + i * rh
        pill(ctx, s, x0, y + rh / 2 - hz, f"{i + 1:02d}", hz, "primary", w=hz * 2.6, h=hz * 2.0, radius=10)
        tbox(ctx, s, x0 + hz * 3.2, y, W - MX - x0 - hz * 3.2, rh * (0.6 if it.get("desc") else 1), [it["title"]], hz, "dark", True,
             "l", "b" if it.get("desc") else "m")
        if it.get("desc"):
            tbox(ctx, s, x0 + hz * 3.2, y + rh * 0.6, W - MX - x0 - hz * 3.2, rh * 0.4, [it["desc"]], ctx.ty("note"), "muted",
                 False, "l", "t")
        if i < n - 1:
            line(ctx, s, x0, y + rh, W - MX, y + rh, c["line"], 1.2)


def closing_page(ctx, s, p):
    _bg(ctx, s)
    ctx.page_kinds[ctx.slide_no] = "closing"
    c = ctx.c
    img = p.get("image")
    has = img and _img_ok(ctx, img)
    if has:
        place_image(ctx, s, 800, 0, W - 800, H, dict(img, fit="cover"), "cover", "none")
    w = 680 if has else 1300
    x = MX + 20 if has else (W - w) / 2
    al = "l" if has else "c"
    tsz = px(ctx.scene["sizes_pt"]["cover_title"]) * 0.9
    tbox(ctx, s, x, 300, w, tsz * 1.4, [p.get("title", "谢谢聆听")], tsz, "primary", True, al, "m")
    if p.get("subtitle"):
        h = text_h(ctx, [p["subtitle"]], ctx.ty("lead"), w)
        tbox(ctx, s, x, 300 + tsz * 1.5, w, h + 10, [p["subtitle"]], ctx.ty("lead"), "text", False, al, "t")
    pts = p.get("points") or []
    if pts:
        Bullets({"items": pts, "marker": "check"}).draw(ctx, s, x, 500, w, 260)
    if p.get("meta"):
        tbox(ctx, s, x, 800, w, 40, [p["meta"]], ctx.ty("note"), "muted", False, al, "m")


KINDS = {"content": content, "cover": cover, "section": section_page, "agenda": agenda_page, "closing": closing_page}


def page(ctx, s, p):
    if not hasattr(ctx, "page_kinds"):
        ctx.page_kinds = {}
    ctx.ty = T(ctx, 1.0)
    KINDS.get(p.get("kind", "content"), content)(ctx, s, p)
