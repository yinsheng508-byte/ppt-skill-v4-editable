"""中文排版测量：按字宽模拟断行（中文逐字、西文整词、避头尾），给排版和检查共用。

单位：字号与宽度用同一单位即可（本工程用 1600×900 画布像素）。
校准：微软雅黑 / 思源黑体渲染，汉字 1em，西文平均约 0.55em。
"""
from __future__ import annotations

import math
import re

CLOSING = set("，。；：、！？）》」』】〕”’%．,.;:!?)]}…°")      # 不能出现在行首
OPENING = set("（《「『【〔“‘([{")                                # 不能出现在行尾
TOKEN = re.compile(r"[A-Za-z0-9][A-Za-z0-9.\-+/_%°×·]*|\s+|.", re.S)
MARK = re.compile(r"\*\*|==|\[\[|\]\]")


def clean(s):
    """去掉强调标记（**重点** / ==红字== / [[答案]]）。"""
    return MARK.sub("", str(s or ""))


def char_w(ch):
    o = ord(ch)
    if ch == " ":
        return 0.3
    if o < 128:
        if ch in ".,;:!|'`il":
            return 0.3
        if ch.isupper() or ch in "mwMW@%":
            return 0.7
        if ch.isdigit():
            return 0.58
        return 0.55
    if 0x2070 <= o <= 0x209F:
        return 0.4
    if o == 0xB7:
        return 1.0
    if 0x0370 <= o <= 0x03FF or 0x2190 <= o <= 0x22FF or o in (0xB0, 0xB1, 0xD7, 0x2212):
        return 0.62
    return 1.0


def width(s, size=1.0):
    return sum(char_w(c) for c in clean(s)) * size


def wrap(text, size, box_w):
    """返回断行后的行列表（中文逐字、西文整词、避头尾）。"""
    text = clean(text)
    limit = box_w / max(size, 1e-6)
    lines, cur, cw = [], "", 0.0
    for tok in TOKEN.findall(text):
        if tok == "\n":
            lines.append(cur)
            cur, cw = "", 0.0
            continue
        tw = sum(char_w(c) for c in tok)
        if cw + tw <= limit + 1e-6 or not cur:
            if tw > limit and len(tok) > 1 and not tok.isspace():      # 超长西文词硬拆
                for c in tok:
                    w = char_w(c)
                    if cw + w > limit and cur:
                        lines.append(cur)
                        cur, cw = "", 0.0
                    cur += c
                    cw += w
                continue
            cur += tok
            cw += tw
            continue
        if tok.isspace():
            lines.append(cur)
            cur, cw = "", 0.0
            continue
        # 避头：行首不能是闭合标点 → 把它挤进上一行（实际渲染会压缩标点宽度）
        if tok[0] in CLOSING:
            cur += tok
            lines.append(cur)
            cur, cw = "", 0.0
            continue
        # 避尾：上一行末尾是开口标点 → 带到下一行
        carry = ""
        while cur and cur[-1] in OPENING:
            carry = cur[-1] + carry
            cur = cur[:-1]
        lines.append(cur)
        cur = carry + tok
        cw = sum(char_w(c) for c in cur)
    lines.append(cur)
    return lines


def count_lines(paras, size, box_w):
    return sum(len(wrap(p, size, box_w)) for p in paras)


def height(paras, size, box_w, spacing=1.3, para_gap=0.3):
    """段落总高度（行高 = 字号×spacing，段间额外 para_gap×字号）。"""
    paras = [p for p in paras if p is not None]
    if not paras:
        return 0.0
    n = count_lines(paras, size, box_w)
    return n * size * spacing + (len(paras) - 1) * size * para_gap


def orphan(text, size, box_w):
    """最后一行只剩 1–2 个字（且不止一行）→ 返回那一行，否则 None。"""
    ls = [x for x in wrap(text, size, box_w) if x.strip()]
    if len(ls) >= 2 and len(clean(ls[-1]).strip()) <= 2:
        return ls[-1]
    return None


def fit(paras, box_w, box_h, size, min_size, spacing=1.3, para_gap=0.3):
    """在 [min_size, size] 里找能放下的最大字号。返回 (字号, 是否仍溢出)。"""
    s = size
    while s >= min_size:
        if height(paras, s, box_w, spacing, para_gap) <= box_h + 0.5:
            return s, False
        s -= 1
    return min_size, height(paras, min_size, box_w, spacing, para_gap) > box_h + 0.5


def lines_for(text, size, box_w):
    return max(1, math.ceil(width(text, size) / max(box_w, 1)))
