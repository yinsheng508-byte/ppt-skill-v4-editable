"""AI 插画（优先级③）与整页生图（优先级④）：调用 OpenAI 兼容的图片生成接口（/v1/images/generations，可接各类中转站）。
另含抠图：白底插画 → 透明 PNG（有 rembg 用 rembg，否则用边缘泛洪去白底）。"""
from __future__ import annotations

import base64
import hashlib
import json
import os
import ssl
import time
import urllib.error
import urllib.request
from concurrent.futures import ThreadPoolExecutor, as_completed
from pathlib import Path

from .time_utils import now_iso
from .validation import ValidationError

from . import paths

ENDPOINT = "v1/images/generations"
# 国内直连节点：海外节点 eb.grsaiapi.com 经机场有 ~60s 静默截断，长生成必挂；
# dakka 走 DIRECT 不经机场，实测 102s 生成通过。环境变量 / config.json 仍优先。
DEFAULT_BASE_URL = "https://grsai.dakka.com.cn/"
DEFAULT_MODEL = "gpt-image-1"
SIZES = {"square": "1024x1024", "landscape": "1536x1024", "portrait": "1024x1536", "wide": "1672x941"}
TIMEOUT = 500


# ---------------------------------------------------------------- 本机配置（不随 Skill 分发）
# 优先级：环境变量 > <配置目录>/config.json 与 image_api_key。配置目录见 paths.config_dir()。
SETUP_HINT = ("运行 `ppt.py image-config --base-url <接口地址> [--model <模型名>]` 与 "
              "`ppt.py image-key --stdin`（从标准输入写入密钥），或设置环境变量 "
              "PPT_IMAGE_API_BASE_URL / PPT_IMAGE_API_MODEL / PPT_IMAGE_API_KEY")


def _config_file():
    return paths.config_dir() / "config.json"


def _key_file():
    return paths.config_dir() / "image_api_key"


def load_config():
    f = _config_file()
    try:
        cfg = json.loads(f.read_text(encoding="utf-8")) if f.is_file() else {}
    except ValueError:
        cfg = {}
    img = cfg.get("image_api", {})
    base = os.environ.get("PPT_IMAGE_API_BASE_URL") or img.get("base_url") or DEFAULT_BASE_URL
    model = os.environ.get("PPT_IMAGE_API_MODEL") or img.get("model") or DEFAULT_MODEL
    return {"base_url": base.rstrip("/") + "/" if base else "", "model": model}


def save_config(base_url=None, model=None):
    f = _config_file()
    f.parent.mkdir(parents=True, exist_ok=True)
    cfg = json.loads(f.read_text(encoding="utf-8")) if f.is_file() else {}
    img = cfg.setdefault("image_api", {})
    if base_url:
        img["base_url"] = base_url.strip()
    if model:
        img["model"] = model.strip()
    f.write_text(json.dumps(cfg, ensure_ascii=False, indent=2), encoding="utf-8")
    return {"config": str(f), "image_api": img}


def api_key():
    k = os.environ.get("PPT_IMAGE_API_KEY")
    if k and k.strip():
        return k.strip(), "env:PPT_IMAGE_API_KEY"
    f = _key_file()
    if f.is_file() and f.read_text(encoding="utf-8").strip():
        return f.read_text(encoding="utf-8").strip(), str(f)
    raise ValidationError("缺少生图密钥：" + SETUP_HINT)


def save_key(key):
    f = _key_file()
    f.parent.mkdir(parents=True, exist_ok=True)
    f.write_text(key.strip(), encoding="utf-8")
    try:
        os.chmod(f, 0o600)
    except OSError:
        pass
    return str(f)


def status():
    """只报告是否配置、来源，不输出密钥内容。"""
    cfg = load_config()
    try:
        _, src = api_key()
        key = {"configured": True, "source": src}
    except ValidationError:
        key = {"configured": False}
    return {"base_url_configured": bool(cfg["base_url"]), "model": cfg["model"], "key": key, "config_dir": str(paths.config_dir())}


def compose_prompt(subject, theme, cutout=False, full_page=False):
    parts = [subject.strip()]
    if theme.get("illustration_style") and not full_page:
        parts.append("风格：" + theme["illustration_style"])
    if cutout:
        parts.append("纯白色背景，主体完整居中，四周留出空白，无投影，无边框")
    if not full_page:
        parts.append("画面中不要出现任何文字、字母、数字或水印")
    return "。".join(parts)


def _post(key, prompt, size):
    cfg = load_config()
    if not cfg["base_url"]:
        raise ValidationError("未配置生图接口地址：" + SETUP_HINT)
    body = json.dumps({"model": cfg["model"], "prompt": prompt, "n": 1, "size": size, "quality": "high",
                       "output_format": "png", "response_format": "b64_json"}).encode()
    req = urllib.request.Request(cfg["base_url"] + ENDPOINT, data=body, method="POST",
                                 headers={"Authorization": f"Bearer {key}", "Content-Type": "application/json"})
    t0 = time.monotonic()
    try:
        with urllib.request.urlopen(req, timeout=TIMEOUT, context=ssl.create_default_context()) as r:
            raw, status = r.read(), r.status
    except urllib.error.HTTPError as e:
        raw, status = e.read(), e.code
    except urllib.error.URLError as e:
        raise ValidationError(f"生图请求失败：{e.reason}")
    if status >= 400:
        raise ValidationError(f"生图接口 HTTP {status}：{raw[:300].decode('utf8', 'replace')}")
    payload = json.loads(raw)
    data = payload.get("data")
    item = None
    if isinstance(data, list) and data:
        item = data[0]
    elif isinstance(data, dict) and data.get("results"):        # 部分中转站的任务式返回
        first = data["results"][0]
        item = first if isinstance(first, dict) else {"url": first}
    if not item:
        raise ValidationError(f"生图返回中没有图片：{str(payload)[:300]}")
    if item.get("b64_json"):
        img = base64.b64decode(item["b64_json"])
    elif item.get("url"):
        with urllib.request.urlopen(item["url"], timeout=TIMEOUT, context=ssl.create_default_context()) as r:
            img = r.read()
    else:
        raise ValidationError("生图返回缺少 b64_json/url")
    return img, round(time.monotonic() - t0, 1)


def generate(jobs, theme, log_path, parallel=6, force=False):
    """jobs: [{slide, file(绝对路径), prompt, cutout, aspect, full_page}]"""
    todo = [j for j in jobs if force or not Path(j["file"]).is_file()]
    if not todo:                                   # 图都已就绪：不需要接口配置
        return {"key_source": None, "requested": 0, "skipped_existing": len(jobs), "ok": 0, "failed": []}
    key, key_src = api_key()
    if not load_config()["base_url"]:
        raise ValidationError("未配置生图接口地址：" + SETUP_HINT)
    results = []

    def run(j):
        prompt = compose_prompt(j["prompt"], theme, j.get("cutout"), j.get("full_page"))
        size = SIZES.get(j.get("aspect") or ("wide" if j.get("full_page") else "square"), "1024x1024")
        img, secs = _post(key, prompt, size)
        out = Path(j["file"])
        out.parent.mkdir(parents=True, exist_ok=True)
        raw = out.with_name(out.stem + "_raw.png") if j.get("cutout") else out
        raw.write_bytes(img)
        if j.get("cutout"):
            cutout(raw, out)
        return {"slide": j["slide"], "file": str(out), "prompt": prompt, "size": size, "seconds": secs,
                "sha256": hashlib.sha256(img).hexdigest(), "model": load_config()["model"], "at": now_iso()}

    with ThreadPoolExecutor(max_workers=parallel) as ex:
        futs = {ex.submit(run, j): j for j in todo}
        for f in as_completed(futs):
            j = futs[f]
            try:
                rec = f.result()
                rec["status"] = "ok"
            except Exception as e:  # 单张失败不影响其他
                rec = {"slide": j["slide"], "file": j["file"], "status": "failed", "error": str(e), "at": now_iso()}
            results.append(rec)
            with open(log_path, "a", encoding="utf-8") as fh:
                fh.write(json.dumps(rec, ensure_ascii=False) + "\n")
    return {"key_source": key_src, "requested": len(todo), "skipped_existing": len(jobs) - len(todo),
            "ok": sum(r["status"] == "ok" for r in results), "failed": [r for r in results if r["status"] != "ok"]}


def cutout(src, out, tol=28):
    """去白底 → 透明 PNG，并裁掉四周空白。"""
    from PIL import Image, ImageDraw, ImageFilter
    src, out = Path(src), Path(out)
    try:
        from rembg import remove  # 可选
        im = Image.open(src)
        res = remove(im)
    except ImportError:
        im = Image.open(src).convert("RGB")
        work = im.copy()
        W, H = work.size
        key = (255, 0, 254)
        seeds = [(x, y) for x in range(0, W, max(1, W // 24)) for y in (0, H - 1)] + \
                [(x, y) for y in range(0, H, max(1, H // 24)) for x in (0, W - 1)]
        for sx, sy in seeds:
            r, g, b = work.getpixel((sx, sy))
            if min(r, g, b) > 200 and (r, g, b) != key:
                ImageDraw.floodfill(work, (sx, sy), key, thresh=tol)
        mask = Image.new("L", (W, H), 255)
        px, mp = work.load(), mask.load()
        for y in range(H):
            for x in range(W):
                if px[x, y] == key:
                    mp[x, y] = 0
        mask = mask.filter(ImageFilter.GaussianBlur(1.2))
        res = im.convert("RGBA")
        res.putalpha(mask)
    bbox = res.getbbox()
    if bbox:
        pad = 8
        res = res.crop((max(0, bbox[0] - pad), max(0, bbox[1] - pad), min(res.width, bbox[2] + pad), min(res.height, bbox[3] + pad)))
    out.parent.mkdir(parents=True, exist_ok=True)
    res.save(out)
    return str(out)


def _has_alpha(path):
    from PIL import Image
    with Image.open(path) as im:
        if im.mode in ("RGBA", "LA") or (im.mode == "P" and "transparency" in im.info):
            return im.convert("RGBA").getextrema()[3][0] < 250
    return False


def summary(jobs, force=False):
    """已生成 / 待生成 / 待去白底 计数，便于主控一眼看进度。"""
    done = [j for j in jobs if Path(j["file"]).is_file()]
    todo = [j for j in jobs if force or not Path(j["file"]).is_file()]
    need_cut = [j["file"] for j in done if j.get("cutout") and not _has_alpha(j["file"])]
    return {"total": len(jobs), "done": len(done), "todo": len(todo), "need_cutout": need_cut}


def cutout_pending(jobs):
    """cutout=true 且已生成但还不透明的图：先备份 *_raw.png，再原地去白底。"""
    processed = []
    for j in jobs:
        p = Path(j["file"])
        if not (j.get("cutout") and p.is_file()) or _has_alpha(p):
            continue
        raw = p.with_name(p.stem + "_raw" + p.suffix)
        if not raw.is_file():
            raw.write_bytes(p.read_bytes())
        cutout(raw, p)
        processed.append(str(p))
    return {"cutout_processed": processed, "count": len(processed)}
