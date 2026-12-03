"""阶段3：逐字稿 / 教案 JSON → Markdown + Word + PDF（同源）；逐字稿可写回 PPT 备注。阶段4：整理交付。"""
from __future__ import annotations

import shutil
import subprocess
from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt, RGBColor, Cm

from .json_io import read_json
from .render import to_pdf
from .validation import ValidationError

FONT = "微软雅黑"


# ---------------------------------------------------------------- 通用文档模型
# doc = {"title":..., "meta":{k:v}, "sections":[{"heading":..., "blocks":[{"type":"para|list|table|quote", ...}]}]}

def speaker_to_doc(js):
    if not js.get("slides"):
        raise ValidationError("speaker_script.json 需要 slides[]")
    secs = []
    for s in js["slides"]:
        blocks = [{"type": "para", "text": t} for t in str(s.get("script", "")).split("\n") if t.strip()]
        if s.get("tips"):
            blocks.append({"type": "quote", "text": "提示：" + s["tips"]})
        secs.append({"heading": f"第 {int(s['no']):02d} 页｜{s.get('title', '')}", "blocks": blocks})
    return {"title": js.get("title", "") + "｜逐字稿", "meta": js.get("meta", {}), "sections": secs}


def to_markdown(doc):
    L = [f"# {doc['title']}", ""]
    for k, v in (doc.get("meta") or {}).items():
        L.append(f"- **{k}**：{v}")
    for sec in doc["sections"]:
        L += ["", f"## {sec['heading']}", ""]
        for b in sec.get("blocks", []):
            t = b.get("type", "para")
            if t == "para":
                L += [b["text"], ""]
            elif t == "list":
                L += [f"{i}. {x}" if b.get("ordered") else f"- {x}" for i, x in enumerate(b["items"], 1)] + [""]
            elif t == "quote":
                L += [f"> {b['text']}", ""]
            elif t == "table":
                L.append("| " + " | ".join(b["columns"]) + " |")
                L.append("|" + "---|" * len(b["columns"]))
                L += ["| " + " | ".join(str(c) for c in r) + " |" for r in b["rows"]]
                L.append("")
            elif t == "subheading":
                L += [f"### {b['text']}", ""]
    return "\n".join(L) + "\n"


def _font(run, size, bold=False, color="222222"):
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = RGBColor.from_string(color)
    run.font.name = FONT
    run._element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), FONT)


def _shade(cell, hex_):
    tcPr = cell._tc.get_or_add_tcPr()
    sh = OxmlElement("w:shd")
    sh.set(qn("w:val"), "clear")
    sh.set(qn("w:fill"), hex_)
    tcPr.append(sh)


def to_docx(doc, path, color="1F5FA8"):
    d = Document()
    for s in d.sections:
        s.left_margin = s.right_margin = Cm(2.4)
        s.top_margin = s.bottom_margin = Cm(2.2)
        hp = s.header.paragraphs[0]
        hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        _font(hp.add_run(doc["title"]), 9, color="888888")
        fp = s.footer.paragraphs[0]
        fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        _page_field(fp)
    st = d.styles["Normal"]
    st.font.name = FONT
    st.element.rPr.rFonts.set(qn("w:eastAsia"), FONT)
    st.font.size = Pt(11)
    p = d.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    _font(p.add_run(doc["title"]), 20, True, color)
    if doc.get("meta"):
        p = d.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        _font(p.add_run("　".join(f"{k}：{v}" for k, v in doc["meta"].items())), 10, color="666666")
    for sec in doc["sections"]:
        h = d.add_paragraph()
        h.paragraph_format.space_before = Pt(14)
        h.paragraph_format.space_after = Pt(6)
        _font(h.add_run("▌" + sec["heading"]), 14, True, color)
        for b in sec.get("blocks", []):
            t = b.get("type", "para")
            if t == "para":
                p = d.add_paragraph()
                p.paragraph_format.first_line_indent = Pt(22)
                p.paragraph_format.line_spacing = 1.5
                _font(p.add_run(b["text"]), 11)
            elif t == "subheading":
                _font(d.add_paragraph().add_run(b["text"]), 12, True)
            elif t == "quote":
                p = d.add_paragraph()
                p.paragraph_format.left_indent = Pt(18)
                _font(p.add_run(b["text"]), 10.5, color="666666")
            elif t == "list":
                for i, x in enumerate(b["items"], 1):
                    p = d.add_paragraph()
                    p.paragraph_format.left_indent = Pt(18)
                    _font(p.add_run((f"{i}. " if b.get("ordered") else "• ") + str(x)), 11)
            elif t == "table":
                tb = d.add_table(rows=1 + len(b["rows"]), cols=len(b["columns"]))
                tb.style = "Table Grid"
                for j, c in enumerate(b["columns"]):
                    cell = tb.cell(0, j)
                    cell.text = ""
                    _font(cell.paragraphs[0].add_run(str(c)), 10.5, True, "FFFFFF")
                    _shade(cell, color)
                for i, r in enumerate(b["rows"], 1):
                    for j, c in enumerate(r):
                        cell = tb.cell(i, j)
                        cell.text = ""
                        _font(cell.paragraphs[0].add_run(str(c)), 10.5)
                d.add_paragraph()
    d.save(path)


def _page_field(p):
    r = p.add_run()
    for tag, txt in (("begin", None), (None, "PAGE"), ("end", None)):
        if tag:
            f = OxmlElement("w:fldChar")
            f.set(qn("w:fldCharType"), tag)
            r._r.append(f)
        else:
            it = OxmlElement("w:instrText")
            it.set(qn("xml:space"), "preserve")
            it.text = txt
            r._r.append(it)


def render_doc(doc, out_dir, stem, color):
    out_dir = Path(out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    md, dx, pdf = out_dir / f"{stem}.md", out_dir / f"{stem}.docx", out_dir / f"{stem}.pdf"
    md.write_text(to_markdown(doc), encoding="utf-8")
    to_docx(doc, dx, color)
    to_pdf(dx, pdf)
    return {"md": str(md), "docx": str(dx), "pdf": str(pdf)}


def write_notes(pptx, js, out=None):
    """把逐字稿写进 PPT 备注（按页码）。"""
    from pptx import Presentation
    prs = Presentation(pptx)
    by_no = {int(s["no"]): s.get("script", "") for s in js["slides"]}
    for i, s in enumerate(prs.slides, 1):
        if by_no.get(i):
            s.notes_slide.notes_text_frame.text = by_no[i]
    prs.save(out or pptx)
    return str(out or pptx)


# ---------------------------------------------------------------- 阶段4 整理交付
def organize(root, title):
    from .project import S1, S2, S3, S4
    dest = root / S4 / title
    dest.mkdir(parents=True, exist_ok=True)
    copied, skipped = [], []
    cands = [root / S2 / f"{title}｜可编辑PPT.pptx", root / S2 / f"{title}｜预览.pdf", root / S2 / "人工待办.md",
             root / S1 / "内容规划.md", root / S1 / "风格规范.md",
             root / S3 / "逐字稿" / f"{title}｜逐字稿.docx", root / S3 / "逐字稿" / f"{title}｜逐字稿.pdf",
             root / S3 / "教案设计" / f"{title}｜教案设计.docx", root / S3 / "教案设计" / f"{title}｜教案设计.pdf"]
    for c in cands:
        if c.is_file():
            shutil.copy2(c, dest / c.name)
            copied.append(c.name)
        else:
            skipped.append(c.name)
    ill = root / S2 / "插图"
    if ill.is_dir() and any(ill.iterdir()):
        shutil.copytree(ill, dest / "插图素材", dirs_exist_ok=True)
        for raw in (dest / "插图素材").glob("*_raw.png"):
            raw.unlink()
        copied.append("插图素材/")
    for kind in ("逐字稿", "教案设计"):
        pdf = dest / f"{title}｜{kind}.pdf"
        if pdf.is_file():
            od = dest / f"{kind}图片"
            od.mkdir(exist_ok=True)
            if shutil.which("pdftoppm"):
                subprocess.run(["pdftoppm", "-png", "-r", "216", "-forcenum", str(pdf), str(od / "page")], capture_output=True)
                for p in od.glob("page-*.png"):
                    p.rename(od / ("page_" + p.stem.split("-")[-1].zfill(3) + ".png"))
            else:
                from .pdftools import require_pymupdf
                pymupdf = require_pymupdf()
                with pymupdf.open(pdf) as doc_pdf:
                    for idx_p, pg in enumerate(doc_pdf, 1):
                        pg.get_pixmap(dpi=180, alpha=False).save(str(od / f"page_{idx_p:03d}.png"))
            copied.append(f"{kind}图片/")
    return {"dir": str(dest), "copied": copied, "skipped": skipped}

