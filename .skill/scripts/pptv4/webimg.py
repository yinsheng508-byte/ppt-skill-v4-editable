"""网络图片（source: web）：按 URL 下载候选图 → 校验尺寸 → 统一转 PNG/JPG → 登记出处 → 出候选总览图。

搜图本身由主控 AI 用所在环境的搜索 / 浏览器能力完成（Google 图片、百度图片、官方网站、维基共享资源等），
这里只负责确定性的部分：下载、校验、去重、登记出处、拼总览图供挑选。
"""
from __future__ import annotations

import hashlib
import io
import json
import time
import urllib.request
from pathlib import Path

from .validation import ValidationError

UA = "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0 Safari/537.36"
MIN_SIDE = 400          # 短边小于这个像素，投影会糊


def _download(url, timeout=25):
    req = urllib.request.Request(url, headers={"User-Agent": UA, "Accept": "image/*,*/*;q=0.8"})
    with urllib.request.urlopen(req, timeout=timeout) as r:
        data = r.read(25 * 1024 * 1024)
    return data


def fetch(root, urls, name=None, page_url=None, credit=None, out_dir=None):
    """下载一张或多张网络图片到 _state/阶段0/素材库/网络图片/（候选），返回每张的文件、尺寸与问题。"""
    from PIL import Image
    root = Path(root)
    out_dir = Path(out_dir) if out_dir else root / "_state" / "阶段0" / "素材库" / "网络图片"
    out_dir.mkdir(parents=True, exist_ok=True)
    log = out_dir / "来源.jsonl"
    seen = set()
    if log.is_file():
        for ln in log.read_text(encoding="utf-8").splitlines():
            try:
                seen.add(json.loads(ln)["sha1"])
            except Exception:
                pass
    res = []
    for i, url in enumerate(urls, 1):
        item = {"url": url}
        try:
            data = _download(url)
            sha = hashlib.sha1(data).hexdigest()[:12]
            item["sha1"] = sha
            if sha in seen:
                item["dup"] = True
            im = Image.open(io.BytesIO(data))
            im.load()
            w, h = im.size
            item["size"] = [w, h]
            if min(w, h) < MIN_SIDE:
                item["warn"] = f"分辨率偏低（{w}×{h}），投影可能发糊"
            stem = (name or "web") + (f"_{i}" if len(urls) > 1 else "") + f"_{sha[:6]}"
            if im.mode in ("RGBA", "LA", "P"):
                im = im.convert("RGBA")
                fn = out_dir / f"{stem}.png"
                im.save(fn)
            else:
                im = im.convert("RGB")
                if max(w, h) > 2400:
                    im.thumbnail((2400, 2400))
                fn = out_dir / f"{stem}.jpg"
                im.save(fn, quality=90)
            item["file"] = str(fn.relative_to(root))
            rec = {"sha1": sha, "file": item["file"], "url": url, "page_url": page_url, "credit": credit,
                   "size": [w, h], "time": time.strftime("%Y-%m-%d %H:%M")}
            with log.open("a", encoding="utf-8") as f:
                f.write(json.dumps(rec, ensure_ascii=False) + "\n")
            seen.add(sha)
        except Exception as e:     # 单张失败不影响其他
            item["error"] = f"{type(e).__name__}: {e}"[:160]
        res.append(item)
    ok = [r for r in res if r.get("file")]
    sheet = None
    if len(ok) > 1:
        from .media import _sheets
        paths = [root / r["file"] for r in ok]
        sheets = _sheets(paths, [Path(r["file"]).stem for r in ok], out_dir, (name or "web") + "_候选总览")
        sheet = [str(Path(x).relative_to(root)) for x in sheets]
    _write_credits(root, out_dir)
    return {"items": res, "ok": len(ok), "sheet": sheet}


def _write_credits(root, out_dir):
    log = out_dir / "来源.jsonl"
    if not log.is_file():
        return
    rows = ["# 网络图片来源清单", "", "交付前核对授权：教学/内部汇报使用一般没问题；对外发布、售卖要换成有授权的图片。", "",
            "| 文件 | 来源页面 | 图片地址 | 署名/出处 | 尺寸 |", "|---|---|---|---|---|"]
    for ln in log.read_text(encoding="utf-8").splitlines():
        try:
            r = json.loads(ln)
        except Exception:
            continue
        rows.append(f"| {Path(r['file']).name} | {r.get('page_url') or '—'} | {r['url'][:80]} | {r.get('credit') or '—'} | "
                    f"{r['size'][0]}×{r['size'][1]} |")
    (out_dir / "图片来源清单.md").write_text("\n".join(rows) + "\n", encoding="utf-8")


def credits_for(root):
    """所有已登记的网络图片 {相对路径: 记录}（检查 web 图有没有出处用）。"""
    log = Path(root) / "_state" / "阶段0" / "素材库" / "网络图片" / "来源.jsonl"
    out = {}
    if log.is_file():
        for ln in log.read_text(encoding="utf-8").splitlines():
            try:
                r = json.loads(ln)
                out[r["file"]] = r
            except Exception:
                pass
    return out
