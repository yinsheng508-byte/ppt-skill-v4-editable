"""模板增量模式：拿用户的学校 / 公司 / 医院模板当底稿，改它自己的文字框和图片位，再插入我们排的新页。
成品看起来就是“用他们那份模板做的”。已知的 8 个坑：

1. 删页后新增页可能与已有 slideN.xml 重名 → 保存前重编 partname（先临时名再终名）
2. 删形状后按索引取会错位 → 一律按 shape_id / 名称定位，删除放最后
3. 改 group 宽高会把内部图标整体缩放 → 只改位置
4. 换图要改 r:embed，不 add_picture → 保留位置、尺寸、裁剪
5. 换文字 deepcopy 原 run 的格式 → 字体、字号、颜色不丢
6. 备注占位符可能不存在 → 由 python-pptx 自动补
7. 模板文本框每段对齐不同（结束页常见）→ 整块重排的文字传 {"text", "align"} 统一对齐，或删框重画
8. 单行短文案带字符间距 spc 会被继承 → 传 {"text", "keep_spacing": false} 清掉
"""
from __future__ import annotations

import copy
from pathlib import Path

from lxml import etree
from pptx import Presentation
from pptx.opc.packuri import PackURI
from pptx.oxml.ns import qn
from pptx.util import Emu

from .validation import ValidationError

R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
WIDE = (12192000, 6858000)          # 13.333 × 7.5 in


def _iter(shapes):
    for sh in shapes:
        yield sh
        if sh.shape_type == 6:
            yield from _iter(sh.shapes)


def inspect(pptx):
    """列出模板每页的形状（id / 名称 / 类型 / 文字 / 位置），以及可用版式。"""
    prs = Presentation(pptx)
    slides = []
    for i, s in enumerate(prs.slides, 1):
        items = []
        for sh in _iter(s.shapes):
            t = sh.text_frame.text.strip().replace("\n", " / ")[:40] if sh.has_text_frame else ""
            kind = {13: "picture", 6: "group", 17: "textbox", 1: "shape", 14: "placeholder", 19: "table", 3: "chart"}.get(
                int(sh.shape_type) if sh.shape_type else 0, str(sh.shape_type))
            items.append({"id": sh.shape_id, "name": sh.name, "type": kind, "text": t,
                          "box_in": [round((sh.left or 0) / 914400, 2), round((sh.top or 0) / 914400, 2),
                                     round((sh.width or 0) / 914400, 2), round((sh.height or 0) / 914400, 2)]})
        slides.append({"no": i, "layout": s.slide_layout.name, "shapes": items})
    layouts = [{"index": i, "name": l.name, "placeholders": [p.placeholder_format.type.__str__().split(".")[-1].split(" ")[0]
                                                               for p in l.placeholders]}
               for i, l in enumerate(prs.slide_layouts)]
    size = (prs.slide_width, prs.slide_height)
    return {"size_in": [round(size[0] / 914400, 3), round(size[1] / 914400, 3)], "wide_16x9": size == WIDE,
            "slides": slides, "layouts": layouts}


def open_template(path):
    prs = Presentation(path)
    if (prs.slide_width, prs.slide_height) != WIDE:
        w, h = prs.slide_width / 914400, prs.slide_height / 914400
        raise ValidationError(f"模板尺寸是 {w:.2f}×{h:.2f} in，本工具按 13.333×7.5 in（16:9 宽屏）排版。"
                              "请先在 PowerPoint 里“设计 → 幻灯片大小 → 宽屏”另存一份再用。")
    return prs


def pick_layout(prs, want=None):
    """自绘页用的模板版式：指定 index / 名称；默认找“空白 / Blank / 仅标题”，再退回最后一个。"""
    ls = list(prs.slide_layouts)
    if isinstance(want, int) and 0 <= want < len(ls):
        return ls[want]
    if isinstance(want, str):
        for l in ls:
            if l.name == want:
                return l
    for key in ("空白", "Blank", "blank"):
        for l in ls:
            if key in l.name:
                return l
    return ls[-1]


def find_shape(slide, key):
    """key：形状名称，或 "id:12"。"""
    for sh in _iter(slide.shapes):
        if (str(key).startswith("id:") and sh.shape_id == int(str(key)[3:])) or sh.name == key:
            return sh
    return None


def set_text(shape, value):
    """保留原首个 run 的格式换文字。value：str | [行] | {"text", "align": l/c/r, "keep_spacing": bool, "size": pt}"""
    if not shape.has_text_frame:
        raise ValidationError(f"形状「{shape.name}」不是文本框，不能填文字")
    opts = value if isinstance(value, dict) else {"text": value}
    lines = opts["text"] if isinstance(opts["text"], list) else str(opts["text"]).split("\n")
    tf = shape.text_frame
    p0 = tf.paragraphs[0]._p
    ppr = p0.find(qn("a:pPr"))
    r0 = p0.find(qn("a:r"))
    rpr = r0.find(qn("a:rPr")) if r0 is not None else None
    if rpr is None:
        for p in tf.paragraphs:
            for r in p.runs:
                rpr = r._r.find(qn("a:rPr"))
                if rpr is not None:
                    break
            if rpr is not None:
                break
    body = tf._txBody
    for p in list(body.findall(qn("a:p"))):
        body.remove(p)
    for ln in lines:
        p = etree.SubElement(body, qn("a:p"))
        if ppr is not None:
            np_ = copy.deepcopy(ppr)
            if opts.get("align"):
                np_.set("algn", {"l": "l", "c": "ctr", "r": "r"}[opts["align"]])
            p.append(np_)
        elif opts.get("align"):
            etree.SubElement(p, qn("a:pPr"), algn={"l": "l", "c": "ctr", "r": "r"}[opts["align"]])
        r = etree.SubElement(p, qn("a:r"))
        nr = copy.deepcopy(rpr) if rpr is not None else etree.Element(qn("a:rPr"))
        if not opts.get("keep_spacing", True) and "spc" in nr.attrib:
            del nr.attrib["spc"]
        if opts.get("size"):
            nr.set("sz", str(int(opts["size"] * 100)))
        nr.set("lang", "zh-CN")
        r.append(nr)
        t = etree.SubElement(r, qn("a:t"))
        t.text = ln


def set_picture(slide, shape, path):
    """改 r:embed 换图：位置、尺寸、裁剪全保留。"""
    blip = shape._element.find(".//" + qn("a:blip"))
    if blip is None:
        raise ValidationError(f"形状「{shape.name}」不是图片，不能换图")
    _, rid = slide.part.get_or_add_image_part(str(path))
    blip.set(qn("r:embed"), rid)


def remove_shape(shape):
    el = shape._element
    el.getparent().remove(el)


def duplicate_slide(prs, src):
    """复制一页（同版式 + 形状深拷贝 + 图片关系重挂）。模板里同一页要用两次时用。"""
    new = prs.slides.add_slide(src.slide_layout)
    for el in list(new.shapes._spTree):
        if el.tag.endswith("}sp") or el.tag.endswith("}pic") or el.tag.endswith("}grpSp"):
            new.shapes._spTree.remove(el)
    rid_map = {}
    for rid, rel in src.part.rels.items():
        if rel.is_external:
            rid_map[rid] = new.part.relate_to(rel.target_ref, rel.reltype, is_external=True)
        elif "notesSlide" not in rel.reltype and "slideLayout" not in rel.reltype:
            rid_map[rid] = new.part.relate_to(rel.target_part, rel.reltype)
    for el in src.shapes._spTree:
        if el.tag.endswith(("}sp", "}pic", "}grpSp", "}graphicFrame", "}cxnSp")):
            c = copy.deepcopy(el)
            for node in c.iter():
                for attr in (qn("r:embed"), qn("r:link"), qn("r:id")):
                    v = node.get(attr)
                    if v in rid_map:
                        node.set(attr, rid_map[v])
            new.shapes._spTree.append(c)
    bg = src._element.find(qn("p:cSld")).find(qn("p:bg"))
    if bg is not None:
        new._element.find(qn("p:cSld")).insert(0, copy.deepcopy(bg))
    return new


def fill_slide(slide, page, base_dir):
    """按 page.fill / page.drop 改模板页。fill：{形状名或 id:N: 文字 | {text…} | {source,file} 图片 | null 删除}"""
    problems = []
    victims = []
    for key, val in (page.get("fill") or {}).items():
        sh = find_shape(slide, key)
        if sh is None:
            problems.append(f"找不到形状「{key}」（先 template-inspect 看名称 / id）")
            continue
        if val is None:
            victims.append(sh)
        elif isinstance(val, dict) and val.get("file"):
            path = Path(base_dir) / val["file"]
            if path.is_file():
                set_picture(slide, sh, path)
            else:
                problems.append(f"图片不存在：{val['file']}")
        else:
            set_text(sh, val)
    for key in page.get("drop") or []:
        sh = find_shape(slide, key)
        if sh is not None:
            victims.append(sh)
    for v in victims:            # 删除放最后（坑 2）
        remove_shape(v)
    return problems


def finalize(prs, order):
    """按 order（slide 对象列表）重排；不在 order 里的模板页删除；重编 partname（坑 1）。"""
    sldIdLst = prs.slides._sldIdLst
    by_part = {}
    for sid in list(sldIdLst):
        by_part[prs.part.related_part(sid.rId)] = sid
    keep = [s.part for s in order]
    for part, sid in list(by_part.items()):
        if part not in keep:
            prs.part.drop_rel(sid.rId)
            sldIdLst.remove(sid)
    for sid in list(sldIdLst):
        sldIdLst.remove(sid)
    for part in keep:
        sldIdLst.append(by_part[part])
    parts = [s.part for s in prs.slides]
    for i, p in enumerate(parts):
        p.partname = PackURI(f"/ppt/slides/tmp_{i}.xml")
    for i, p in enumerate(parts, 1):
        p.partname = PackURI(f"/ppt/slides/slide{i}.xml")
