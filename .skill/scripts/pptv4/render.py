"""渲染预览：PPTX → PDF → 每页 PNG → 缩略图总览（给 AI 一次看全套，省 token）。
用 LibreOffice 转 PDF；macOS / Linux 上额外挂载 PowerPoint、WPS 自带字体（如微软雅黑），Windows 直接用系统字体。"""
from __future__ import annotations

import glob
import os
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

from .validation import ValidationError

IS_WINDOWS = sys.platform.startswith("win")
DFONTS = [Path("/Applications/Microsoft PowerPoint.app/Contents/Resources/DFonts"),
          Path("/Applications/Microsoft Word.app/Contents/Resources/DFonts"),
          Path("/Applications/wpsoffice.app/Contents/Resources/office6/fonts"),
          Path("/opt/kingsoft/wps-office/office6/fonts"),
          Path.home() / ".local/share/fonts"]


def _fontconfig(work: Path):
    dirs = [d for d in DFONTS if d.is_dir()]
    base = next((p for p in ("/opt/homebrew/etc/fonts/fonts.conf", "/usr/local/etc/fonts/fonts.conf", "/etc/fonts/fonts.conf") if Path(p).is_file()), None)
    conf = work / "fonts.conf"
    conf.write_text('<?xml version="1.0"?><!DOCTYPE fontconfig SYSTEM "fonts.dtd"><fontconfig>'
                    + (f'<include ignore_missing="yes">{base}</include>' if base else "")
                    + "".join(f"<dir>{d}</dir>" for d in dirs)
                    + f"<cachedir>{work / 'fccache'}</cachedir></fontconfig>", encoding="utf-8")
    return conf


SOFFICE_CANDIDATES = [
    r"C:\Program Files\LibreOffice\program\soffice.exe",
    r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
    "/Applications/LibreOffice.app/Contents/MacOS/soffice",
    "/usr/bin/soffice", "/usr/lib/libreoffice/program/soffice", "/snap/bin/libreoffice",
]


def find_soffice():
    """环境变量 PPT_SOFFICE > PATH > 各平台默认安装位置。"""
    env = os.environ.get("PPT_SOFFICE")
    if env and Path(env).is_file():
        return env
    found = shutil.which("soffice") or shutil.which("libreoffice")
    if found:
        return found
    cands = SOFFICE_CANDIDATES + sorted(glob.glob("/opt/libreoffice*/program/soffice"))
    return next((p for p in cands if Path(p).is_file()), None)



def to_pdf(src, out_pdf):
    """任意 Office 文件（pptx/docx）→ PDF。"""
    soffice = find_soffice()
    if not soffice:
        raise ValidationError("未找到 LibreOffice（soffice），无法渲染预览。macOS：brew install --cask libreoffice；"
                              "Windows：winget install TheDocumentFoundation.LibreOffice（或官网安装）；Linux：apt install libreoffice。"
                              "装在非默认位置时设环境变量 PPT_SOFFICE 指向 soffice 可执行文件")
    src, out_pdf = Path(src).resolve(), Path(out_pdf).resolve()
    work = Path(tempfile.mkdtemp(prefix="pptv4_render_")).resolve()
    env = dict(os.environ) if IS_WINDOWS else dict(os.environ, FONTCONFIG_FILE=str(_fontconfig(work)))
    lo_profile = (work / "lo").as_uri()
    cmd = [soffice, f"-env:UserInstallation={lo_profile}", "--headless", "--convert-to", "pdf", "--outdir", str(work), str(src)]
    subprocess.run(cmd, env=env, capture_output=True, timeout=600)
    produced = work / (src.stem + ".pdf")
    if not produced.is_file():
        raise ValidationError(f"PDF 转换失败：{src.name}")
    out_pdf.parent.mkdir(parents=True, exist_ok=True)
    shutil.move(str(produced), out_pdf)
    shutil.rmtree(work, ignore_errors=True)
    return out_pdf


def pdf_to_pngs(pdf, out_dir, dpi=60, prefix="slide"):
    out_dir = Path(out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    for old in out_dir.glob(f"{prefix}-*.png"):
        old.unlink()
    if shutil.which("pdftoppm"):
        subprocess.run(["pdftoppm", "-r", str(dpi), "-png", str(pdf), str(out_dir / prefix)], check=True, capture_output=True)
    else:
        from .pdftools import require_pymupdf
        pymupdf = require_pymupdf()
        with pymupdf.open(pdf) as doc:
            digits = max(2, len(str(len(doc))))
            for i, pg in enumerate(doc, 1):
                pg.get_pixmap(dpi=dpi, alpha=False).save(str(out_dir / f"{prefix}-{i:0{digits}d}.png"))
    return sorted(out_dir.glob(f"{prefix}-*.png"))


def contact_sheet(pngs, out_png, cols=4, numbers=None):
    from PIL import Image, ImageDraw, ImageFont
    ims = [Image.open(p).convert("RGB") for p in pngs]
    if not ims:
        raise ValidationError("没有可拼接的页面图")
    tw = 480
    th = int(ims[0].height * tw / ims[0].width)
    rows = (len(ims) + cols - 1) // cols
    pad = 10
    sheet = Image.new("RGB", (cols * (tw + pad) + pad, rows * (th + pad + 28) + pad), "white")
    draw = ImageDraw.Draw(sheet)
    font = None
    for fp in (
        "C:/Windows/Fonts/msyh.ttc",
        "C:/Windows/Fonts/msyh.ttf",
        "C:/Windows/Fonts/simhei.ttf",
        "/System/Library/Fonts/PingFang.ttc",
        "/System/Library/Fonts/Hiragino Sans GB.ttc",
        "/System/Library/Fonts/STHeiti Medium.ttc",
        "/System/Library/Fonts/Supplemental/Arial Unicode.ttf",
        "/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc",
        "C:/Windows/Fonts/arial.ttf",
        "/System/Library/Fonts/Supplemental/Arial.ttf",
    ):
        if Path(fp).is_file():
            try:
                font = ImageFont.truetype(fp, 20)
                break
            except OSError:
                pass
    if font is None:
        font = ImageFont.load_default()
    for i, im in enumerate(ims):
        r, c = divmod(i, cols)
        x, y = pad + c * (tw + pad), pad + r * (th + pad + 28)
        sheet.paste(im.resize((tw, th)), (x, y + 28))
        draw.rectangle([x, y + 28, x + tw - 1, y + 28 + th - 1], outline=(200, 200, 200))
        label = str(numbers[i]) if numbers else str(i + 1)
        draw.text((x + 2, y + 2), label, fill=(30, 30, 30), font=font)
    sheet.save(out_png, quality=85)
    return out_png


def render(pptx, out_dir, dpi=60, numbers=None):
    pptx = Path(pptx)
    out_dir = Path(out_dir)
    pdf = to_pdf(pptx, out_dir / (pptx.stem + ".pdf"))
    pngs = pdf_to_pngs(pdf, out_dir / "pages", dpi)
    sheet = contact_sheet(pngs, out_dir / "总览.jpg", numbers=numbers)
    return {"pdf": str(pdf), "pages": [str(p) for p in pngs], "sheet": str(sheet)}
