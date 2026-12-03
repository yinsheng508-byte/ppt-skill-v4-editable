"""场景包：K12 / 开题答辩 / 工作汇报 / 医护。每个场景定字号档、页眉风格、密度上限、检查阈值与页型骨架。"""
from __future__ import annotations

import json
from copy import deepcopy
from pathlib import Path

from .paths import ASSETS_DIR

SCENE_DIR = ASSETS_DIR / "scenes"

ALIASES = {
    "k12": ["k12", "课件", "教学", "小学", "初中", "高中", "幼儿园", "班会", "家长会", "培训"],
    "thesis": ["thesis", "答辩", "开题", "中期", "组会", "文献", "论文", "科研", "学术", "大创", "挑战杯"],
    "report": ["report", "汇报", "述职", "总结", "方案", "路演", "复盘", "季度", "年度", "项目"],
    "medical": ["medical", "医", "护", "查房", "病例", "宣教", "健康", "临床"],
}


def scene_id(deck):
    if deck.get("scene_id"):
        return deck["scene_id"]
    name = str(deck.get("scene", "")).lower()
    for sid, words in ALIASES.items():
        if any(w.lower() in name for w in words):
            return sid
    return "k12"


def _merge(a, b):
    for k, v in b.items():
        if isinstance(v, dict) and isinstance(a.get(k), dict):
            _merge(a[k], v)
        else:
            a[k] = v
    return a


def load(deck):
    sid = scene_id(deck)
    path = SCENE_DIR / sid / "tokens.json"
    tok = json.loads(path.read_text(encoding="utf-8"))
    var = deck.get("scene_variant")
    if var and var in tok.get("variants", {}):
        tok = _merge(deepcopy(tok), tok["variants"][var])
    if deck.get("scene_overrides"):
        tok = _merge(deepcopy(tok), deck["scene_overrides"])
    return tok


def page_types(sid):
    p = SCENE_DIR / sid / "page_types.json"
    return json.loads(p.read_text(encoding="utf-8")) if p.is_file() else []


def list_scenes():
    out = []
    for d in sorted(SCENE_DIR.iterdir()):
        t = d / "tokens.json"
        if t.is_file():
            j = json.loads(t.read_text(encoding="utf-8"))
            out.append({"id": j["id"], "name": j["name"], "default_theme": j["default_theme"],
                        "body_pt": j["sizes_pt"]["body"], "page_types": len(page_types(j["id"]))})
    return out
