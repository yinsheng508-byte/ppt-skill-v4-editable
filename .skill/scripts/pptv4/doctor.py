"""环境自检：Python、依赖包、LibreOffice、PDF 工具、中文字体、生图配置、工作区。
每项给出 ok / warn / fail 与当前系统对应的修复命令。不读取、不输出任何密钥内容。"""
from __future__ import annotations

import importlib.util
import platform
import shutil
import subprocess
import sys
from pathlib import Path

from . import paths

OS = "windows" if sys.platform.startswith("win") else "macos" if sys.platform == "darwin" else "linux"
PY = "python" if OS == "windows" else "python3"

FIX = {
    "pip": f"{PY} -m pip install -r \"{paths.SKILL_DIR / 'scripts' / 'requirements.txt'}\"",
    "libreoffice": {"macos": "brew install --cask libreoffice",
                    "windows": "winget install TheDocumentFoundation.LibreOffice",
                    "linux": "sudo apt install libreoffice"}[OS],
    "poppler": {"macos": "brew install poppler（或 pip install pymupdf 兜底）",
                "windows": f"{PY} -m pip install pymupdf",
                "linux": "sudo apt install poppler-utils（或 pip install pymupdf 兜底）"}[OS],
}

REQUIRED = {"pptx": "python-pptx", "docx": "python-docx", "PIL": "Pillow", "lxml": "lxml"}
OPTIONAL = {"pymupdf": "pymupdf（没有 poppler 时处理 PDF）", "rembg": "rembg（更干净的去白底）"}

YAHEI = {"windows": [Path("C:/Windows/Fonts/msyh.ttc"), Path("C:/Windows/Fonts/msyh.ttf")],
         "macos": [Path("/Applications/Microsoft PowerPoint.app/Contents/Resources/DFonts/msyh.ttf"),
                   Path("/Applications/Microsoft PowerPoint.app/Contents/Resources/DFonts/msyh.ttc"),
                   Path("/Library/Fonts/msyh.ttf"), Path.home() / "Library/Fonts/msyh.ttf"],
         "linux": [Path("/usr/share/fonts/msyh.ttf"), Path.home() / ".local/share/fonts/msyh.ttf"]}


def _item(name, status, detail, fix=""):
    return {"name": name, "status": status, "detail": detail, **({"fix": fix} if fix else {})}


def _has(mod):
    return importlib.util.find_spec(mod) is not None


def _yahei_available():
    if any(p.is_file() for p in YAHEI[OS]):
        return True
    if shutil.which("fc-list"):
        try:
            out = subprocess.run(["fc-list", ":", "family"], capture_output=True, timeout=30).stdout.decode("utf-8", "ignore")
            return "Microsoft YaHei" in out or "微软雅黑" in out
        except (OSError, subprocess.TimeoutExpired):
            return False
    return False


def run():
    from .imagegen import status as image_status
    from .render import find_soffice
    checks = []
    v = sys.version_info
    checks.append(_item("Python", "ok" if v >= (3, 9) else "fail", platform.python_version(),
                        "" if v >= (3, 9) else "需要 Python 3.9 及以上"))
    missing = [pkg for mod, pkg in REQUIRED.items() if not _has(mod)]
    checks.append(_item("必需依赖包", "fail" if missing else "ok", "缺少：" + "、".join(missing) if missing else "齐全", FIX["pip"] if missing else ""))
    opt = [desc for mod, desc in OPTIONAL.items() if not _has(mod)]
    checks.append(_item("可选依赖包", "warn" if opt else "ok", "未安装：" + "；".join(opt) if opt else "齐全"))
    so = find_soffice()
    checks.append(_item("LibreOffice（渲染预览/PDF）", "ok" if so else "fail", so or "未找到", "" if so else FIX["libreoffice"]))
    pdf_ok = bool(shutil.which("pdftoppm")) or _has("pymupdf")
    checks.append(_item("PDF 工具（课本页/预览图）", "ok" if pdf_ok else "fail",
                        "poppler" if shutil.which("pdftoppm") else ("pymupdf" if _has("pymupdf") else "poppler 与 pymupdf 都没有"),
                        "" if pdf_ok else FIX["poppler"]))
    yh = _yahei_available()
    checks.append(_item("微软雅黑（默认正文字体）", "ok" if yh else "warn",
                        "可用" if yh else "本机没有：成品在 Windows/Office 上正常，但本机预览会用替代字体，字宽有偏差",
                        "" if yh else "macOS 预览可设 deck.font_ea: \"PingFang SC\"；或安装 Microsoft Office 后自动挂载其字体"))
    img = image_status()
    ok_img = img["base_url_configured"] and img["key"]["configured"]
    checks.append(_item("AI 生图接口（可选）", "ok" if ok_img else "warn",
                        f"接口{'已' if img['base_url_configured'] else '未'}配置，密钥{'已' if img['key']['configured'] else '未'}配置，模型 {img['model']}",
                        "" if ok_img else "ppt.py image-config --base-url <OpenAI 兼容接口地址> --model <模型>；ppt.py image-key --stdin"))
    ws = paths.workspace()
    checks.append(_item("工作区", "ok", f"{ws}（项目建在 {paths.OUTPUT_DIRNAME}/，资料放 {paths.INPUT_DIRNAME}/；可用环境变量 PPT_WORKSPACE 指定）"))
    worst = "fail" if any(c["status"] == "fail" for c in checks) else "warn" if any(c["status"] == "warn" for c in checks) else "ok"
    return {"os": f"{OS} {platform.release()}", "python_cmd": PY, "skill_dir": str(paths.SKILL_DIR), "overall": worst, "checks": checks}
