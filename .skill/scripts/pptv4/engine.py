"""绘图基础：1600×900 像素画布 → 原生可编辑 PPT 对象（文本、形状、图片、表格、图表、动画）。"""
from __future__ import annotations

import math
import re
from copy import deepcopy
from pathlib import Path

from lxml import etree
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.dml import MSO_LINE_DASH_STYLE
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Emu, Pt

W, H = 1600, 900
EMU_PER_PX = 7620          # 1600px = 13.333in
PT_PER_PX = 0.6            # 1600px = 960pt


def E(px):
    return Emu(int(round(px * EMU_PER_PX)))


def rgb(hex_):
    return RGBColor.from_string(hex_.lstrip("#").upper())


# ---------------------------------------------------------------- 文字测量
_WIDE = re.compile(r"[⺀-鿿豈-﫿＀-￯　-〿，。：；！？、（）“”‘’《》【】—…·•✓✔★☆→←↑↓①②③④⑤⑥⑦⑧⑨⑩]")


def char_w(c):
    if _WIDE.match(c):
        return 1.0
    if c in "mwMW@%":
        return 0.85
    if c.isupper() or c.isdigit():
        return 0.62
    if c == " ":
        return 0.3
    return 0.52


def strip_markup(s):
    return s.replace("**", "")


def text_w(s, size):
    return sum(char_w(c) for c in strip_markup(s)) * size * 1.04


def lines_needed(paras, size, box_w):
    n = 0
    for p in paras:
        n += max(1, math.ceil(text_w(p, size) / max(box_w, 1) - 1e-6))
    return n


def natural_h(paras, size, box_w, spacing=1.25, para_gap=0.35):
    paras = [p for p in paras if p]
    return lines_needed(paras, size, box_w) * size * spacing + max(0, len(paras) - 1) * size * para_gap


def fit_size(paras, box_w, box_h, max_px, min_px, spacing=1.25, para_gap=0.35):
    """返回能放下的最大字号与是否溢出。"""
    paras = [p for p in paras if p is not None]
    size = max_px
    while size >= min_px:
        n = lines_needed(paras, size, box_w)
        h = n * size * spacing + max(0, len(paras) - 1) * size * para_gap
        if h <= box_h:
            return size, False
        size -= 1
    return min_px, True


# ---------------------------------------------------------------- 上下文
class Ctx:
    def __init__(self, prs, theme, deck, base_dir):
        self.prs = prs
        self.theme = theme
        self.c = theme["colors"]
        self.deck = deck
        self.base_dir = Path(base_dir)
        self.issues = []      # 版面问题（溢出、缺图）
        self.manual = []      # 人工待办
        self.pending_images = []
        self.slide_no = 0
        self.anim_steps = []  # 当前页点击步骤：[[shape_id,...], ...]
        self.section = None   # 最近的章节 (编号, 标题)，内容页眉题用

    def issue(self, kind, msg):
        self.issues.append({"slide": self.slide_no, "kind": kind, "msg": msg})

    @property
    def font_t(self):
        return self.theme["fonts"]["title"]

    @property
    def font_b(self):
        return self.theme["fonts"]["body"]


# ---------------------------------------------------------------- 形状
def _no_shadow(shape):
    sp = shape._element.spPr
    for el in sp.findall(qn("a:effectLst")):
        sp.remove(el)
    sp.append(etree.SubElement(sp, qn("a:effectLst")))


def soft_shadow(shape, blur=40, dist=10, alpha=10, color="1F2D3D"):
    sp = shape._element.spPr
    for el in sp.findall(qn("a:effectLst")):
        sp.remove(el)
    eff = etree.SubElement(sp, qn("a:effectLst"))
    sh = etree.SubElement(eff, qn("a:outerShdw"), blurRad=str(int(blur * EMU_PER_PX)), dist=str(int(dist * EMU_PER_PX)),
                          dir="5400000", algn="t", rotWithShape="0")
    clr = etree.SubElement(sh, qn("a:srgbClr"), val=color)
    etree.SubElement(clr, qn("a:alpha"), val=str(alpha * 1000))


def set_alpha(shape, alpha_pct):
    """填充透明度：alpha_pct=不透明度百分比。"""
    solid = shape._element.spPr.find(qn("a:solidFill"))
    if solid is not None and len(solid):
        clr = solid[0]
        for a in clr.findall(qn("a:alpha")):
            clr.remove(a)
        etree.SubElement(clr, qn("a:alpha"), val=str(int(alpha_pct * 1000)))


def gradient(target, stops, angle=0):
    """stops: [(位置0-100, 颜色, 不透明度0-100)]。target 为形状或 slide.background。"""
    fill = target.fill
    fill.gradient()
    fill.gradient_angle = angle
    gsLst = fill._fill._gradFill.find(qn("a:gsLst"))
    for g in list(gsLst):
        gsLst.remove(g)
    for pos, color, op in stops:
        g = etree.SubElement(gsLst, qn("a:gs"), pos=str(int(pos * 1000)))
        c = etree.SubElement(g, qn("a:srgbClr"), val=color)
        if op < 100:
            etree.SubElement(c, qn("a:alpha"), val=str(int(op * 1000)))
    return target


def stamp(ctx, s, x, y, w, h, color="FFFFFF", r=7, gap=9, shadow=True):
    """邮票边（半圆齿孔）白框：单个可编辑自由形状。"""
    import math as _m
    pts = []
    def edge(x0, y0, x1, y1, nx, ny):
        L = _m.hypot(x1 - x0, y1 - y0)
        n = max(1, int(L // (2 * r + gap)))
        step = L / n
        ux, uy = (x1 - x0) / L, (y1 - y0) / L
        for k in range(n):
            a = k * step
            cx0 = a + (step - 2 * r) / 2
            pts.append((x0 + ux * a, y0 + uy * a))
            pts.append((x0 + ux * cx0, y0 + uy * cx0))
            for t in range(1, 8):          # 向内凹的半圆
                th = _m.pi * t / 8
                d = r - r * _m.cos(th)
                dep = r * _m.sin(th)
                pts.append((x0 + ux * (cx0 + d) - nx * dep, y0 + uy * (cx0 + d) - ny * dep))
            pts.append((x0 + ux * (cx0 + 2 * r), y0 + uy * (cx0 + 2 * r)))
    edge(x, y, x + w, y, 0, -1)
    edge(x + w, y, x + w, y + h, 1, 0)
    edge(x + w, y + h, x, y + h, 0, 1)
    edge(x, y + h, x, y, -1, 0)
    fb = s.shapes.build_freeform(E(pts[0][0]), E(pts[0][1]), scale=1.0)
    fb.add_line_segments([(E(px), E(py)) for px, py in pts[1:]], close=True)
    sh = fb.convert_to_shape()
    sh.name = "装饰_邮票框"
    sh.fill.solid()
    sh.fill.fore_color.rgb = rgb(color)
    sh.line.fill.background()
    if shadow:
        soft_shadow(sh, blur=30, dist=8, alpha=16)
    return sh


def circle_picture(pic):
    geom = pic._element.spPr.find(qn("a:prstGeom"))
    geom.set("prst", "ellipse")


def round_picture(pic, radius_px):
    w, h = pic.width / EMU_PER_PX, pic.height / EMU_PER_PX
    geom = pic._element.spPr.find(qn("a:prstGeom"))
    geom.set("prst", "roundRect")
    av = geom.find(qn("a:avLst"))
    if av is None:
        av = etree.SubElement(geom, qn("a:avLst"))
    for g in list(av):
        av.remove(g)
    etree.SubElement(av, qn("a:gd"), name="adj", fmla=f"val {int(min(50000, radius_px / max(1, min(w, h)) * 100000))}")


def box(ctx, s, x, y, w, h, fill=None, line=None, line_w=1.5, shape="rect", radius=None, shadow=False,
        dash=False, alpha=None, name=None):
    kind = {"rect": MSO_SHAPE.RECTANGLE, "round": MSO_SHAPE.ROUNDED_RECTANGLE, "oval": MSO_SHAPE.OVAL,
            "chevron": MSO_SHAPE.CHEVRON, "pentagon": MSO_SHAPE.PENTAGON, "triangle": MSO_SHAPE.ISOSCELES_TRIANGLE,
            "arrow": MSO_SHAPE.RIGHT_ARROW}[shape]
    sh = s.shapes.add_shape(kind, E(x), E(y), E(w), E(h))
    if name:
        sh.name = name
    if shape == "round":
        r = radius if radius is not None else ctx.theme.get("radius", 16)
        sh.adjustments[0] = min(0.5, r / max(1, min(w, h)))
    if fill:
        sh.fill.solid()
        sh.fill.fore_color.rgb = rgb(fill)
        if alpha is not None:
            set_alpha(sh, alpha)
    else:
        sh.fill.background()
    if line:
        sh.line.color.rgb = rgb(line)
        sh.line.width = Pt(line_w * PT_PER_PX * 1.0)
        if dash:
            sh.line.dash_style = MSO_LINE_DASH_STYLE.DASH
    else:
        sh.line.fill.background()
    sb = getattr(ctx, "deck", None) and ctx.deck.get("ui") == "storybook"
    if sb and fill and fill == ctx.c.get("surface") and line == ctx.c.get("line"):
        sh.line.fill.background()                  # 绘本风：白卡去描边，改柔和投影
        soft_shadow(sh, blur=28, dist=6, alpha=12, color="2B4A7A")
    elif shadow and ctx.theme.get("shadow"):
        soft_shadow(sh)
    else:
        _no_shadow(sh)
    sh.text_frame.text = ""
    return sh


def line(ctx, s, x1, y1, x2, y2, color, width=2, dash=False):
    ln = s.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, E(x1), E(y1), E(x2), E(y2))
    ln.line.color.rgb = rgb(color)
    ln.line.width = Pt(width * PT_PER_PX)
    if dash:
        ln.line.dash_style = MSO_LINE_DASH_STYLE.DASH
    return ln


# ---------------------------------------------------------------- 文字
_MARK = re.compile(r"(\*\*.+?\*\*)")


EA_FONT = None                               # build 时按 deck.font_ea 设置


def _set_font(run, font, size, color, bold, alpha=None, spc=None, italic=False, outline=None, tshadow=None):
    run.font.size = Pt(size * PT_PER_PX)
    run.font.bold = bold
    run.font.italic = italic or None
    run.font.color.rgb = rgb(color)
    run.font.name = font
    rPr = run._r.get_or_add_rPr()
    ea_font = EA_FONT or font                 # 中文字体单独指定，避免西文字体下中文回退成宋体
    rPr.set("lang", "zh-CN")          # 否则 PowerPoint 按英文规则断行，标点可能单独成行
    rPr.set("altLang", "en-US")
    if spc:
        rPr.set("spc", str(int(spc * 100)))
    if alpha is not None:
        clr = rPr.find(qn("a:solidFill"))[0]
        etree.SubElement(clr, qn("a:alpha"), val=str(int(alpha * 1000)))
    if outline:   # (颜色, 像素宽)
        ln = etree.Element(qn("a:ln"), w=str(int(outline[1] * EMU_PER_PX)))
        sf = etree.SubElement(ln, qn("a:solidFill"))
        etree.SubElement(sf, qn("a:srgbClr"), val=outline[0])
        etree.SubElement(ln, qn("a:round"))
        rPr.insert(0, ln)
    if tshadow:   # (颜色, 不透明度, 模糊px, 距离px)
        eff = etree.Element(qn("a:effectLst"))
        sh = etree.SubElement(eff, qn("a:outerShdw"), blurRad=str(int(tshadow[2] * EMU_PER_PX)),
                              dist=str(int(tshadow[3] * EMU_PER_PX)), dir="5400000", algn="tl", rotWithShape="0")
        c = etree.SubElement(sh, qn("a:srgbClr"), val=tshadow[0])
        etree.SubElement(c, qn("a:alpha"), val=str(int(tshadow[1] * 1000)))
        rPr.find(qn("a:solidFill")).addnext(eff)
    for tag in ("a:ea", "a:cs"):
        el = rPr.find(qn(tag))
        if el is None:
            el = etree.SubElement(rPr, qn(tag))
        el.set("typeface", ea_font)


def fill_text(ctx, tf, paras, size, color, bold=False, align="l", spacing=1.25, para_gap=0.35, font=None,
              emph=None, bullet=None, alpha=None, spc=None, italic=False, outline=None, tshadow=None):
    """paras: 字符串列表；支持 **强调** 标记（加粗+强调色）。bullet: 圆点颜色。"""
    font = font or ctx.font_b
    emph = emph or ctx.c["primary"]
    tf.word_wrap = True
    tf.auto_size = MSO_AUTO_SIZE.NONE
    for i, p_text in enumerate(paras):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = {"l": PP_ALIGN.LEFT, "c": PP_ALIGN.CENTER, "r": PP_ALIGN.RIGHT, "j": PP_ALIGN.JUSTIFY}[align]
        p.line_spacing = spacing
        if i > 0:
            p.space_before = Pt(size * PT_PER_PX * para_gap)
        if bullet:
            r = p.add_run()
            r.text = "■  "
            _set_font(r, font, max(14, size * 0.55), bullet, False)
        for seg in _MARK.split(p_text):
            if not seg:
                continue
            r = p.add_run()
            if seg.startswith("**") and seg.endswith("**"):
                r.text = seg[2:-2]
                _set_font(r, font, size, emph, True, alpha, spc, italic, outline, tshadow)
            else:
                r.text = seg
                _set_font(r, font, size, color, bold, alpha, spc, italic, outline, tshadow)


def text(ctx, s, x, y, w, h, content, size=24, color=None, bold=False, align="l", valign="t", min_size=None,
         spacing=1.25, para_gap=0.35, font=None, bullet=None, inset=0, name=None, emph=None, alpha=None, spc=None,
         italic=False, check=True, outline=None, tshadow=None, vertical=False):
    paras = content if isinstance(content, list) else [content]
    paras = [str(p) for p in paras if p is not None and str(p) != ""]
    color = color or ctx.c["text"]
    bullet_w = size * 0.9 if bullet else 0
    if min_size is None:
        min_size = max(14, int(size * 0.7))
    real, over = fit_size(paras, w - 2 * inset - bullet_w - 4, h - 2 * inset, size, min_size, spacing, para_gap)
    if over and check:
        ctx.issue("overflow", f"文字可能放不下（{w}×{h}px，已缩到{real}px）：{strip_markup(paras[0])[:24]}…")
    tb = s.shapes.add_textbox(E(x), E(y), E(w), E(h))
    if name:
        tb.name = name
    tf = tb.text_frame
    if vertical:   # 文字整体旋转 90°（竖排英文水印）
        tf._txBody.bodyPr.set("vert", "vert")
        tf.word_wrap = False
    m = E(inset)
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = m
    tf.vertical_anchor = {"t": MSO_ANCHOR.TOP, "m": MSO_ANCHOR.MIDDLE, "b": MSO_ANCHOR.BOTTOM}[valign]
    fill_text(ctx, tf, paras, real, color, bold, align, spacing, para_gap, font, emph, bullet, alpha, spc, italic,
              outline, tshadow)
    if vertical:
        tf.word_wrap = False
    return tb


def label_box(ctx, s, x, y, w, h, content, fill, color="FFFFFF", size=24, bold=True, shape="round", radius=None,
              align="c", line=None, shadow=False, min_size=None, inset=14, valign="m", alpha=None, spacing=1.2):
    """带文字的形状（文字写在形状内，动画时整体出现）。"""
    sh = box(ctx, s, x, y, w, h, fill=fill, line=line, shape=shape, radius=radius, shadow=shadow, alpha=alpha)
    if shape == "oval":
        inset = 2
    elif h <= 70:
        inset = min(inset, 12)
    paras = content if isinstance(content, list) else [content]
    paras = [str(p) for p in paras if p]
    if min_size is None:
        min_size = max(14, int(size * 0.7))
    vin = max(2, min(inset, (h - size * spacing) / 2))
    real, over = fit_size(paras, w - 2 * inset - 6, h - 2 * vin, size, min_size, spacing)
    if over:
        ctx.issue("overflow", f"框内文字可能放不下（{w}×{h}px）：{strip_markup(paras[0])[:24]}…")
    tf = sh.text_frame
    tf.margin_left = tf.margin_right = E(inset)
    tf.margin_top = tf.margin_bottom = E(vin)
    tf.vertical_anchor = {"t": MSO_ANCHOR.TOP, "m": MSO_ANCHOR.MIDDLE, "b": MSO_ANCHOR.BOTTOM}[valign]
    fill_text(ctx, tf, paras, real, color, bold, align, spacing, 0.3)
    return sh


# ---------------------------------------------------------------- 图片
SOURCE_LABEL = {"ref_ppt": "参考PPT原图", "textbook": "电子课本图", "ai": "AI插画", "full_page": "整页生图",
                "manual": "人工补充", "photo": "实拍照片", "web": "网络图片"}


def placeholder(ctx, s, x, y, w, h, img):
    src = img.get("source", "manual")
    if src == "manual":
        head = "【人工】" + (img.get("note") or "请补充图片")
        ctx.manual.append({"slide": ctx.slide_no, "task": img.get("note") or "补充图片",
                           "where": f"占位框 {w}×{h}px", "hint": img.get("hint", "")})
    else:
        head = f"【{SOURCE_LABEL.get(src, src)}待放入】" + (img.get("note") or img.get("prompt", "")[:40])
        ctx.pending_images.append({"slide": ctx.slide_no, "source": src, "file": img.get("file")})
    sh = box(ctx, s, x, y, w, h, fill=ctx.c["tint"], line=ctx.c["muted"], line_w=2, shape="round", radius=12, dash=True,
             name="占位_" + src)
    tf = sh.text_frame
    tf.margin_left = tf.margin_right = E(16)
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    fill_text(ctx, tf, [head], max(28, min(36, int(w / 14))), ctx.c["muted"], False, "c")
    return sh


def image(ctx, s, x, y, w, h, img, fit="contain", frame=False, radius=None, shadow=False):
    """img: {source,file,...}. contain=完整显示居中；cover=裁切铺满。缺文件→占位框。"""
    if not img:
        return None
    f = img.get("file")
    path = (ctx.base_dir / f) if f else None
    if not path or not path.is_file():
        return placeholder(ctx, s, x, y, w, h, img)
    fit = img.get("fit", fit)
    from PIL import Image as PILImage
    with PILImage.open(path) as im:
        iw, ih = im.size
    if frame:
        box(ctx, s, x, y, w, h, fill=ctx.c["surface"], line=ctx.c["line"], shape="round", radius=radius or 14, shadow=True)
        x, y, w, h = x + 10, y + 10, w - 20, h - 20
    if fit == "cover":
        pic = s.shapes.add_picture(str(path), E(x), E(y), E(w), E(h))
        r_box, r_img = w / h, iw / ih
        if r_img > r_box:
            cut = (1 - r_box / r_img) / 2
            pic.crop_left = pic.crop_right = cut
        else:
            cut = (1 - r_img / r_box) / 2
            pic.crop_top = pic.crop_bottom = cut
    else:
        sc = min(w / iw, h / ih)
        pw, ph = iw * sc, ih * sc
        pic = s.shapes.add_picture(str(path), E(x + (w - pw) / 2), E(y + (h - ph) / 2), E(pw), E(ph))
    if radius and fit == "cover":
        round_picture(pic, radius)
    if shadow:
        soft_shadow(pic, blur=36, dist=12, alpha=16)
    if img.get("source") == "manual" or img.get("check"):
        ctx.manual.append({"slide": ctx.slide_no, "task": img.get("note") or "核对图片", "where": f.split('/')[-1], "hint": ""})
    return pic


# ---------------------------------------------------------------- 表格 / 图表
def table(ctx, s, x, y, w, h, columns, rows, size=20, highlight_col=None):
    nr, nc = len(rows) + 1, len(columns)
    gt = s.shapes.add_table(nr, nc, E(x), E(y), E(w), E(h))
    tbl = gt.table
    # 列宽按内容长度分配
    lens = [max(text_w(str(columns[j]), 1), *(text_w(str(r[j]) if j < len(r) else "", 1) for r in rows)) for j in range(nc)]
    lens = [min(max(l, 3), 30) for l in lens]
    tot = sum(lens)
    for j in range(nc):
        tbl.columns[j].width = E(w * lens[j] / tot)
    row_h = h / nr
    for i in range(nr):
        tbl.rows[i].height = E(row_h)
    tblPr = tbl._tbl.tblPr
    for k in ("bandRow", "firstRow"):
        tblPr.set(k, "0")
    style = tblPr.find(qn("a:tableStyleId"))
    if style is not None:
        style.text = "{5940675A-B579-460E-94D1-54222C63F5DA}"  # No Style, Table Grid
    for i in range(nr):
        for j in range(nc):
            cell = tbl.cell(i, j)
            val = str(columns[j]) if i == 0 else (str(rows[i - 1][j]) if j < len(rows[i - 1]) else "")
            cell.fill.solid()
            if i == 0:
                cell.fill.fore_color.rgb = rgb(ctx.c["primary_dark"] if highlight_col != j else ctx.c["primary"])
            elif highlight_col is not None and j == highlight_col:
                cell.fill.fore_color.rgb = rgb(ctx.c["tint"])
            else:
                cell.fill.fore_color.rgb = rgb(ctx.c["surface"])
            cell.margin_left = cell.margin_right = E(12)
            cell.margin_top = cell.margin_bottom = E(6)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            tf = cell.text_frame
            tf.paragraphs[0].text = ""
            colw = w * lens[j] / tot
            sz, over = fit_size([val], colw - 30, row_h - 12, size, 14, 1.2)
            if over:
                ctx.issue("overflow", f"表格第{i+1}行第{j+1}列文字过长：{val[:16]}…")
            hl = highlight_col is not None and j == highlight_col and i > 0
            fill_text(ctx, tf, [val], sz, "FFFFFF" if i == 0 else (ctx.c["primary_dark"] if hl else ctx.c["text"]),
                      i == 0 or j == 0 or hl, "c" if i == 0 or len(val) < 10 else "l", 1.15)
            _cell_border(cell, ctx.c["line"], last=(i == nr - 1))
    return gt


def _cell_border(cell, color, last=False):
    """只保留行间细线（杂志式表格），左右无竖线。"""
    tcPr = cell._tc.get_or_add_tcPr()
    for tag in ("a:lnL", "a:lnR", "a:lnT", "a:lnB"):
        ln = etree.SubElement(tcPr, qn(tag), w=str(int(1.2 * 12700)))
        if tag == "a:lnB" and not last:
            sf = etree.SubElement(ln, qn("a:solidFill"))
            etree.SubElement(sf, qn("a:srgbClr"), val=color)
        else:
            etree.SubElement(ln, qn("a:noFill"))


CHART_TYPES = {"column": XL_CHART_TYPE.COLUMN_CLUSTERED, "bar": XL_CHART_TYPE.BAR_CLUSTERED,
               "line": XL_CHART_TYPE.LINE_MARKERS, "pie": XL_CHART_TYPE.PIE, "doughnut": XL_CHART_TYPE.DOUGHNUT,
               "stacked": XL_CHART_TYPE.COLUMN_STACKED}


def chart(ctx, s, x, y, w, h, spec):
    cd = CategoryChartData()
    cd.categories = spec["categories"]
    for ser in spec["series"]:
        cd.add_series(ser.get("name", ""), ser["values"])
    kind = spec.get("type", "column")
    gf = s.shapes.add_chart(CHART_TYPES[kind], E(x), E(y), E(w), E(h), cd)
    ch = gf.chart
    palette = [ctx.c["primary"], ctx.c["accent"], ctx.c["primary_dark"], ctx.c["muted"], ctx.c["line"]]
    ch.font.size = Pt(18 * PT_PER_PX)
    ch.font.name = ctx.font_b
    ch.font.color.rgb = rgb(ctx.c["text"])
    multi = len(spec["series"]) > 1
    ch.has_legend = multi or kind in ("pie", "doughnut")
    if ch.has_legend:
        ch.legend.position = XL_LEGEND_POSITION.BOTTOM
        ch.legend.include_in_layout = False
    plot = ch.plots[0]
    plot.has_data_labels = spec.get("labels", True)
    if plot.has_data_labels:
        plot.data_labels.font.size = Pt(16 * PT_PER_PX)
        if spec.get("unit"):
            plot.data_labels.number_format = '0"' + spec["unit"] + '"'
            plot.data_labels.number_format_is_linked = False
    if kind in ("pie", "doughnut"):
        for i, pt in enumerate(plot.series[0].points):
            pt.format.fill.solid()
            pt.format.fill.fore_color.rgb = rgb(palette[i % len(palette)])
    else:
        for i, ser in enumerate(plot.series):
            fmt = ser.format
            if kind == "line":
                fmt.line.color.rgb = rgb(palette[i % len(palette)])
                fmt.line.width = Pt(2.5)
            else:
                fmt.fill.solid()
                fmt.fill.fore_color.rgb = rgb(palette[i % len(palette)])
        try:
            plot.gap_width = 80
            ch.value_axis.has_major_gridlines = True
            ch.value_axis.major_gridlines.format.line.color.rgb = rgb(ctx.c["line"])
            ch.value_axis.format.line.fill.background()
            ch.category_axis.format.line.color.rgb = rgb(ctx.c["line"])
        except Exception:
            pass
    return gf


# ---------------------------------------------------------------- 动画 / 切换 / 备注
P_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"


def add_step(ctx, *shapes):
    """登记一个点击步骤（这些形状在同一次点击时淡入）。"""
    ids = [sh.shape_id for sh in shapes if sh is not None]
    if ids:
        ctx.anim_steps.append(ids)


def apply_animations(slide, steps, dur=400):
    if not steps:
        return
    nid = [2]

    def ctn(**kw):
        nid[0] += 1
        return f'<p:cTn id="{nid[0]}" ' + " ".join(f'{k}="{v}"' for k, v in kw.items())

    pars = []
    for ids in steps:
        effects = []
        for k, spid in enumerate(ids):
            node = "clickEffect" if k == 0 else "withEffect"
            effects.append(
                "<p:par>" + ctn(presetID=10, presetClass="entr", presetSubtype=0, fill="hold", grpId=0, nodeType=node)
                + '><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst>'
                + '<p:set><p:cBhvr>' + ctn(dur=1, fill="hold") + '><p:stCondLst><p:cond delay="0"/></p:stCondLst></p:cTn>'
                + f'<p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl><p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst>'
                + '</p:cBhvr><p:to><p:strVal val="visible"/></p:to></p:set>'
                + '<p:animEffect transition="in" filter="fade"><p:cBhvr>' + ctn(dur=dur) + '/>'
                + f'<p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl></p:cBhvr></p:animEffect>'
                + "</p:childTnLst></p:cTn></p:par>")
        pars.append("<p:par>" + ctn(fill="hold") + '><p:stCondLst><p:cond delay="indefinite"/></p:stCondLst><p:childTnLst>'
                    + "<p:par>" + ctn(fill="hold") + '><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst>'
                    + "".join(effects) + "</p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par>")
    blds = "".join(f'<p:bldP spid="{i}" grpId="0" animBg="1"/>' for ids in steps for i in ids
                   if _is_sp(slide, i))
    xml = (f'<p:timing xmlns:p="{P_NS}"><p:tnLst><p:par><p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot"><p:childTnLst>'
           '<p:seq concurrent="1" nextAc="seek"><p:cTn id="2" dur="indefinite" nodeType="mainSeq"><p:childTnLst>'
           + "".join(pars)
           + '</p:childTnLst></p:cTn><p:prevCondLst><p:cond evt="onPrev" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:prevCondLst>'
           '<p:nextCondLst><p:cond evt="onNext" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:nextCondLst></p:seq>'
           "</p:childTnLst></p:cTn></p:par></p:tnLst>" + (f"<p:bldLst>{blds}</p:bldLst>" if blds else "") + "</p:timing>")
    _insert_before_ext(slide, etree.fromstring(xml))


def _is_sp(slide, spid):
    for sh in slide.shapes:
        if sh.shape_id == spid:
            return sh._element.tag == qn("p:sp")
    return False


def _insert_before_ext(slide, el):
    root = slide._element
    ext = root.find(qn("p:extLst"))
    if ext is not None:
        ext.addprevious(el)
    else:
        root.append(el)


def apply_transition(slide, kind, speed="med"):
    from .transitions import apply_slide_transition
    apply_slide_transition(slide, kind, speed)


def set_notes(slide, notes):
    if notes:
        slide.notes_slide.notes_text_frame.text = notes
