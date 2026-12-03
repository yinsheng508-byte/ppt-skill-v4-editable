"""素材提取：参考PPT原图（优先级①）、电子课本页（优先级②）→ 带编号的缩略图总览，供 AI 挑图；再按编号/框选裁图。"""
from __future__ import annotations

import hashlib
import json
import re
import shutil
import subprocess
import zipfile
from pathlib import Path
from posixpath import normpath, dirname, join

from .render import contact_sheet
from .validation import ValidationError

IMG_EXT = {".png", ".jpg", ".jpeg", ".gif", ".bmp", ".tif", ".tiff"}


def _slide_no(name):
    return int(re.search(r"slide(\d+)\.xml", name).group(1))


def extract_pptx(pptx, out_dir, min_px=120):
    """提取参考 PPT 里每页用到的图片，按 s页码_序号 命名，去重，生成总览。"""
    from PIL import Image
    pptx, out_dir = Path(pptx), Path(out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    index, seen = [], {}
    with zipfile.ZipFile(pptx) as z:
        names = set(z.namelist())
        slides = sorted((n for n in names if re.fullmatch(r"ppt/slides/slide\d+\.xml", n)), key=_slide_no)
        for sname in slides:
            no = _slide_no(sname)
            rels = f"ppt/slides/_rels/slide{no}.xml.rels"
            if rels not in names:
                continue
            xml = z.read(sname).decode("utf8", "ignore")
            used = set(re.findall(r'r:embed="([^"]+)"', xml))
            k = 0
            for rid, target in re.findall(r'Id="([^"]+)"[^>]*Target="([^"]+)"', z.read(rels).decode("utf8", "ignore")):
                if rid not in used:
                    continue
                part = normpath(join(dirname(sname), target))
                ext = Path(part).suffix.lower()
                if part not in names or ext not in IMG_EXT:
                    continue
                data = z.read(part)
                h = hashlib.sha1(data).hexdigest()[:12]
                if h in seen:
                    seen[h]["slides"].append(no)
                    continue
                k += 1
                fname = f"s{no:02d}_{k}{'.jpg' if ext == '.jpeg' else ext}"
                (out_dir / fname).write_bytes(data)
                try:
                    with Image.open(out_dir / fname) as im:
                        w, hgt = im.size
                except Exception:
                    (out_dir / fname).unlink()
                    continue
                if max(w, hgt) < min_px:
                    (out_dir / fname).unlink()
                    continue
                rec = {"id": fname.rsplit(".", 1)[0], "file": fname, "slides": [no], "size": [w, hgt], "sha1": h}
                seen[h] = rec
                index.append(rec)
    (out_dir / "index.json").write_text(json.dumps(index, ensure_ascii=False, indent=2), encoding="utf-8")
    sheets = _sheets([out_dir / r["file"] for r in index], [r["id"] for r in index], out_dir, "图片总览")
    return {"count": len(index), "dir": str(out_dir), "sheets": sheets}


def _sheets(paths, labels, out_dir, stem, per=30, cols=6):
    from PIL import Image
    tmp = out_dir / "_thumbs"
    tmp.mkdir(exist_ok=True)
    thumbs = []
    for p in paths:
        im = Image.open(p).convert("RGBA")
        bg = Image.new("RGB", (480, 320), "white")
        im.thumbnail((480, 320))
        bg.paste(im, ((480 - im.width) // 2, (320 - im.height) // 2), im)
        t = tmp / (p.stem + ".jpg")
        bg.save(t)
        thumbs.append(t)
    sheets = []
    for i in range(0, len(thumbs), per):
        out = out_dir / f"{stem}_{i // per + 1}.jpg"
        contact_sheet(thumbs[i:i + per], out, cols=cols, numbers=labels[i:i + per])
        sheets.append(str(out))
    shutil.rmtree(tmp, ignore_errors=True)
    return sheets


def _render_pdf_range(pdf: Path, out_dir: Path, first=None, last=None, dpi=36, fmt="jpg", prefix="p"):
    """渲染 PDF 页范围，优先使用 pdftoppm，缺失时自动回退 pymupdf。"""
    if shutil.which("pdftoppm"):
        cmd = ["pdftoppm", "-r", str(dpi), "-jpeg" if fmt == "jpg" else "-png"]
        if first:
            cmd += ["-f", str(first)]
        if last:
            cmd += ["-l", str(last)]
        subprocess.run(cmd + [str(pdf), str(out_dir / prefix)], check=True, capture_output=True)
        return sorted(out_dir.glob(f"{prefix}-*.{fmt}"))
    from .pdftools import require_pymupdf
    pymupdf = require_pymupdf()
    out_files = []
    with pymupdf.open(pdf) as doc:
        start = max(1, first or 1)
        end = min(len(doc), last or len(doc))
        digits = max(2, len(str(len(doc))))
        for pno in range(start, end + 1):
            pix = doc[pno - 1].get_pixmap(dpi=dpi, alpha=False)
            fp = out_dir / f"{prefix}-{pno:0{digits}d}.{fmt}"
            pix.save(str(fp))
            out_files.append(fp)
    return out_files


def pdf_pages(pdf, out_dir, first=None, last=None, dpi=36):
    """电子课本/PDF → 页面缩略图总览（标页码），AI 先看总览定位页码。"""
    pdf, out_dir = Path(pdf), Path(out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    pages = _render_pdf_range(pdf, out_dir, first=first, last=last, dpi=dpi, fmt="jpg", prefix="p")
    labels = [str(int(re.search(r"-(\d+)\.jpg", p.name).group(1))) for p in pages]
    sheets = []
    for i in range(0, len(pages), 24):
        out = out_dir / f"页面总览_{labels[i]}-{labels[min(i + 23, len(pages) - 1)]}.jpg"
        contact_sheet(pages[i:i + 24], out, cols=6, numbers=labels[i:i + 24])
        sheets.append(str(out))
    for p in pages:
        p.unlink()
    return {"pages": len(pages), "sheets": sheets}


def pdf_page_image(pdf, page, out, dpi=110):
    """单页中等清晰度图，AI 看这一页决定裁哪块。"""
    out = Path(out)
    stem = out.with_suffix("")
    target = Path(str(stem) + ".png")
    if shutil.which("pdftoppm"):
        subprocess.run(["pdftoppm", "-r", str(dpi), "-png", "-singlefile", "-f", str(page), "-l", str(page), str(pdf), str(stem)],
                       check=True, capture_output=True)
    else:
        from .pdftools import require_pymupdf
        pymupdf = require_pymupdf()
        with pymupdf.open(pdf) as doc:
            doc[page - 1].get_pixmap(dpi=dpi, alpha=False).save(str(target))
    return str(target)


def crop(src, box, out, dpi=220, page=None):
    """box = x0,y0,x1,y1（0–1 的比例）。src 可以是图片，也可以是 PDF（需 page）。"""
    from PIL import Image
    src, out = Path(src), Path(out)
    out.parent.mkdir(parents=True, exist_ok=True)
    x0, y0, x1, y1 = [float(v) for v in str(box).split(",")]
    if not (0 <= x0 < x1 <= 1 and 0 <= y0 < y1 <= 1):
        raise ValidationError("box 需为 0–1 比例：x0,y0,x1,y1")
    if src.suffix.lower() == ".pdf":
        if not page:
            raise ValidationError("裁 PDF 需要 --page")
        full = Path(pdf_page_image(src, page, out.with_name(out.stem + "_full.png"), dpi=dpi))
    else:
        full = src
    with Image.open(full) as im:
        W, H = im.size
        im.crop((int(x0 * W), int(y0 * H), int(x1 * W), int(y1 * H))).save(out)
    if src.suffix.lower() == ".pdf":
        full.unlink()
    return str(out)
