"""原生 PPT 页面切换过渡动画（Slide Transitions）与智能混搭套餐。
支持 ECMA-376 标准切换标签及 Office 现代扩展（Morph 平滑切换、仿真翻书、涟漪、3D 空间等，带 AlternateContent 兼容降级）。
"""
from __future__ import annotations

import json
from lxml import etree
from pptx.oxml.ns import qn

P_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"
MC_NS = "http://schemas.openxmlformats.org/markup-compatibility/2006"
P14_NS = "http://schemas.microsoft.com/office/powerpoint/2010/main"
P159_NS = "http://schemas.microsoft.com/office/powerpoint/2015/09/main"

SPEEDS = {
    "fast": "fast",
    "med": "med",
    "medium": "med",
    "slow": "slow",
    "快": "fast",
    "中": "med",
    "慢": "slow",
}

SPEED_CATALOG = [
    {"id": "fast", "name": "快速（约 0.4s）", "desc": "干脆利落，适合快节奏汇报与高密度答辩"},
    {"id": "med", "name": "中速（约 0.7s，默认）", "desc": "自然舒展，绝大多数课堂与商务汇报首选"},
    {"id": "slow", "name": "慢速（约 1.0s）", "desc": "从容沉浸，适合绘本翻书、封面揭幕与平滑演进"},
]

# 目录清单（4 大类 18 项，供展示给用户选择及 CLI 查询）
TRANSITION_CATALOG = [
    # ① 轻巧百搭类
    {"category": "① 轻巧百搭类（稳重不抢戏）", "id": "none", "variants": ["none"], "name": "无过渡",
     "effect": "直接干脆切页，零延迟", "fit": "严肃高密度答辩、快节奏汇报"},
    {"category": "① 轻巧百搭类（稳重不抢戏）", "id": "fade", "variants": ["fade", "fade_black"], "name": "淡入淡出",
     "effect": "前后页柔和透明度渐变（可选 fade_black 经黑场淡出）", "fit": "通用首选，所有场景内页百搭"},
    {"category": "① 轻巧百搭类（稳重不抢戏）", "id": "push", "variants": ["push_up", "push_left", "push_right", "push_down"], "name": "推入",
     "effect": "下一页像长卷把上一页推走（默认 push_up 上推似长图滚动，push_left 左推似横向时间轴）", "fit": "流程步骤页、时间轴、纵向叙事"},
    {"category": "① 轻巧百搭类（稳重不抢戏）", "id": "wipe", "variants": ["wipe_right", "wipe_left", "wipe_up", "wipe_down"], "name": "擦除",
     "effect": "下一页从一侧线性扫过显现（默认 wipe_right 自左向右）", "fit": "对比展开、因果推导页"},
    {"category": "① 轻巧百搭类（稳重不抢戏）", "id": "cover", "variants": ["cover", "cover_left", "cover_up", "cover_right", "cover_down"], "name": "覆盖",
     "effect": "新页面从侧边滑入盖住旧页面，卡片堆叠感", "fit": "模块切换、并列要点页"},
    {"category": "① 轻巧百搭类（稳重不抢戏）", "id": "pull", "variants": ["pull", "pull_left", "pull_up", "pull_right", "pull_down"], "name": "揭开",
     "effect": "旧页面向侧边抽走，露出底下的新页面", "fit": "答案揭晓、结论揭示页"},
    # ② 现代高阶类
    {"category": "② 现代高阶类（丝滑高级感）", "id": "morph", "variants": ["morph"], "name": "平滑切换（Morph）",
     "effect": "相邻页同名/同类元素自动丝滑位移、缩放、变形过渡（旧版软件自动降级为柔和淡入）", "fit": "局部放大、概念演进、架构拆解"},
    {"category": "② 现代高阶类（丝滑高级感）", "id": "zoom", "variants": ["zoom_in", "zoom_out"], "name": "缩放变焦",
     "effect": "画面向中心放大钻入下一页（zoom_in），或缩小退回全局（zoom_out）", "fit": "目录进入子章节（总—分—总结构）"},
    # ③ 聚焦与几何类
    {"category": "③ 聚焦与几何类（适合章节转场）", "id": "split", "variants": ["split_out", "split_in", "split_h_out", "split_h_in"], "name": "分割揭幕",
     "effect": "画面从正中向左右/上下像幕布一样拉开（split_out）或合拢（split_in）", "fit": "封面进目录、大章节过渡页"},
    {"category": "③ 聚焦与几何类（适合章节转场）", "id": "circle", "variants": ["circle"], "name": "圆形聚焦",
     "effect": "从画面中心呈圆形向外扩张显现", "fit": "K12 显微镜观察、聚焦细节导入"},
    {"category": "③ 聚焦与几何类（适合章节转场）", "id": "diamond", "variants": ["diamond", "plus"], "name": "菱形 / 十字展开",
     "effect": "从中心呈菱形（diamond）或十字（plus）对称展开", "fit": "课件活动环节切换"},
    {"category": "③ 聚焦与几何类（适合章节转场）", "id": "comb", "variants": ["comb_h", "comb_v"], "name": "梳理交错",
     "effect": "页面切成条状水平（comb_h）或垂直（comb_v）交错滑入拼合", "fit": "方案汇报、商务章节页"},
    {"category": "③ 聚焦与几何类（适合章节转场）", "id": "blinds", "variants": ["blinds_h", "blinds_v", "random_bar", "random_bar_v"], "name": "百叶窗 / 随机线条",
     "effect": "条纹翻转（blinds_h/v）或细线渐次浮现（random_bar）", "fit": "传统答辩、科技/数据类汇报"},
    {"category": "③ 聚焦与几何类（适合章节转场）", "id": "wheel", "variants": ["wheel", "wheel_4", "strips", "dissolve"], "name": "轮子扫描 / 阶梯 / 溶解",
     "effect": "顺时针扇形扫过（wheel）、斜向剥离（strips）或像素溶解（dissolve）", "fit": "时间主题、阶段复盘"},
    # ④ 情境与立体类
    {"category": "④ 情境与立体类（强风格化场景）", "id": "page_curl", "variants": ["page_curl"], "name": "仿真翻书 / 卷页",
     "effect": "像真实书页一样掀起翻过", "fit": "K12 课件（尤其绘本/语文/历史故事风）"},
    {"category": "④ 情境与立体类（强风格化场景）", "id": "ripple", "variants": ["ripple"], "name": "水波涟漪",
     "effect": "像水滴落入水面荡开波纹显现下一页", "fit": "封面转场、人文/科普/护理宣教"},
    {"category": "④ 情境与立体类（强风格化场景）", "id": "prism", "variants": ["prism", "gallery"], "name": "3D 立方体 / 画廊",
     "effect": "3D 空间立体翻转（prism）或画廊滑动切换（gallery）", "fit": "创赛路演、产品展示大章节转场"},
    {"category": "④ 情境与立体类（强风格化场景）", "id": "conveyor", "variants": ["conveyor", "doors"], "name": "传送带 / 双门开启",
     "effect": "水平传送滑移（conveyor）或双门向两侧推开（doors）", "fit": "封面开场、展览式多图浏览"},
]

PRESET_CATALOG = [
    {"id": "preset_a", "aliases": ["a", "business", "套餐a"], "name": "套餐 A｜极简商务（通用稳妥）",
     "desc": "全稿统一柔和「淡入淡出（fade）」，干净不眩晕，答辩/汇报/严肃培训通用"},
    {"id": "preset_b", "aliases": ["b", "narrative", "套餐b"], "name": "套餐 B｜层次叙事混搭",
     "desc": "目录页用「缩放变焦（zoom_in）」，章节页用「分割揭幕（split_out）」，流程/步骤/时间轴页用「推入（push_up）」，其余页用「淡入淡出」"},
    {"id": "preset_c", "aliases": ["c", "morph_mix", "套餐c"], "name": "套餐 C｜丝滑演进混搭",
     "desc": "章节页用「推入（push_up）」，核心内容页启用「平滑切换（morph）」，封面与结束页用「淡入淡出」"},
    {"id": "preset_d", "aliases": ["d", "k12_vivid", "套餐d"], "name": "套餐 D｜K12 故事课生动混搭（需用户点名或风格规范约定）",
     "desc": "适合语文/历史/绘本故事课：目录与环节过渡用「仿真翻书（page_curl）」，观察/放大页用「圆形聚焦（circle）」，标注/对比细读页用「平滑切换（morph）」，步骤页用「推入」，其余用「淡入淡出」"},
    {"id": "preset_e", "aliases": ["e", "套餐e"], "name": "套餐 E｜完全无过渡",
     "desc": "全稿「无过渡（none）」，点击即切页，零动画等待"},
]

# 标准 ECMA-376 单标签映射
_STD_XML = {
    "fade": "<p:fade/>",
    "fade_black": '<p:fade thruBlk="1"/>',
    "push": '<p:push dir="u"/>',
    "push_up": '<p:push dir="u"/>',
    "push_down": '<p:push dir="d"/>',
    "push_left": '<p:push dir="l"/>',
    "push_right": '<p:push dir="r"/>',
    "wipe": '<p:wipe dir="r"/>',
    "wipe_right": '<p:wipe dir="r"/>',
    "wipe_left": '<p:wipe dir="l"/>',
    "wipe_up": '<p:wipe dir="u"/>',
    "wipe_down": '<p:wipe dir="d"/>',
    "cover": '<p:cover dir="l"/>',
    "cover_left": '<p:cover dir="l"/>',
    "cover_right": '<p:cover dir="r"/>',
    "cover_up": '<p:cover dir="u"/>',
    "cover_down": '<p:cover dir="d"/>',
    "pull": '<p:pull dir="l"/>',
    "pull_left": '<p:pull dir="l"/>',
    "pull_right": '<p:pull dir="r"/>',
    "pull_up": '<p:pull dir="u"/>',
    "pull_down": '<p:pull dir="d"/>',
    "split": '<p:split orient="vert" dir="out"/>',
    "split_out": '<p:split orient="vert" dir="out"/>',
    "split_in": '<p:split orient="vert" dir="in"/>',
    "split_h_out": '<p:split orient="horz" dir="out"/>',
    "split_h_in": '<p:split orient="horz" dir="in"/>',
    "circle": "<p:circle/>",
    "diamond": "<p:diamond/>",
    "plus": "<p:plus/>",
    "zoom": '<p:zoom dir="in"/>',
    "zoom_in": '<p:zoom dir="in"/>',
    "zoom_out": '<p:zoom dir="out"/>',
    "comb": '<p:comb dir="horz"/>',
    "comb_h": '<p:comb dir="horz"/>',
    "comb_v": '<p:comb dir="vert"/>',
    "blinds": '<p:blinds dir="horz"/>',
    "blinds_h": '<p:blinds dir="horz"/>',
    "blinds_v": '<p:blinds dir="vert"/>',
    "random_bar": '<p:randomBar dir="horz"/>',
    "random_bar_v": '<p:randomBar dir="vert"/>',
    "wheel": '<p:wheel spokes="1"/>',
    "wheel_4": '<p:wheel spokes="4"/>',
    "strips": '<p:strips dir="ld"/>',
    "dissolve": "<p:dissolve/>",
}

# Office 扩展标签映射：(前缀, 命名空间URI, 扩展XML, 降级Fallback标准XML)
_EXT_XML = {
    "morph": ("p159", P159_NS, '<p159:morph option="byObject"/>', "<p:fade/>"),
    "page_curl": ("p14", P14_NS, '<p14:pageCurlDouble dir="l"/>', '<p:pull dir="l"/>'),
    "ripple": ("p14", P14_NS, '<p14:ripple dir="center"/>', "<p:circle/>"),
    "prism": ("p14", P14_NS, '<p14:prism dir="l" isContent="0" isInverted="0"/>', '<p:push dir="l"/>'),
    "gallery": ("p14", P14_NS, '<p14:gallery dir="l"/>', '<p:push dir="l"/>'),
    "conveyor": ("p14", P14_NS, '<p14:conveyor dir="l"/>', '<p:push dir="l"/>'),
    "doors": ("p14", P14_NS, '<p14:doors dir="vert"/>', '<p:split orient="vert" dir="out"/>'),
}

PRESET_ALIASES = {}
for _p in PRESET_CATALOG:
    PRESET_ALIASES[_p["id"]] = _p["id"]
    for _al in _p["aliases"]:
        PRESET_ALIASES[_al] = _p["id"]

VALID_SINGLE_TRANSITIONS = {"none"} | set(_STD_XML) | set(_EXT_XML)
AUTO_PRESETS = {"auto_k12", "auto_thesis"}
VALID_DECK_TRANSITIONS = {"auto"} | VALID_SINGLE_TRANSITIONS | set(PRESET_ALIASES) | AUTO_PRESETS


def normalize_speed(spd) -> str:
    if not spd:
        return "med"
    return SPEEDS.get(str(spd).strip().lower(), "med")


def is_valid_transition(val, allow_preset: bool = True) -> bool:
    if val is None or val == "":
        return True
    key = str(val).strip().lower()
    return key in (VALID_DECK_TRANSITIONS if allow_preset else VALID_SINGLE_TRANSITIONS)


def auto_preset_for_deck(deck: dict) -> str:
    """根据场景与主题自动挑选最合适的过渡动画混搭方案（无需人工询问）。"""
    from . import scene as SC
    sc_id = SC.scene_id(deck or {})
    if sc_id == "k12":
        return "auto_k12"
    if sc_id == "report":
        return "preset_b"
    if sc_id == "thesis":
        return "auto_thesis"
    if sc_id == "medical":
        return "preset_a"
    return "preset_b"


def _page_features(page: dict) -> set[str]:
    """提取页面组件特征，用于混搭套餐按页智能匹配。"""
    feats = set()
    raw = json.dumps(page, ensure_ascii=False)
    if '"magnify"' in raw or '"frame": "circle"' in raw:
        feats.add("focus_zoom")
    if '"labels"' in raw or '"type": "versus"' in raw:
        feats.add("detail_compare")
    for t in ("steps", "timeline", "chain", "photo_steps"):
        if f'"type": "{t}"' in raw or page.get("layout") == t:
            feats.add("flow")
    return feats


def resolve_slide_transition(deck: dict, page: dict, slide_idx: int) -> tuple[str, str]:
    """计算某一页最终使用的 (transition_kind, speed)。单页显式配置优先于 deck 套餐/全局设置。"""
    spd = normalize_speed(page.get("transition_speed") or deck.get("transition_speed") or "med")
    if page.get("transition"):
        kind = str(page["transition"]).strip().lower()
        if kind in PRESET_ALIASES:
            kind = _resolve_preset(PRESET_ALIASES[kind], page, slide_idx)
        elif kind in AUTO_PRESETS:
            kind = _resolve_preset(kind, page, slide_idx)
        return kind, spd

    raw_deck = str(deck.get("transition") or "auto").strip().lower()
    if raw_deck == "auto":
        preset_id = auto_preset_for_deck(deck)
        return _resolve_preset(preset_id, page, slide_idx), spd
    if raw_deck in AUTO_PRESETS:
        return _resolve_preset(raw_deck, page, slide_idx), spd
    if raw_deck in PRESET_ALIASES:
        preset_id = PRESET_ALIASES[raw_deck]
        return _resolve_preset(preset_id, page, slide_idx), spd
    return raw_deck, spd


def _resolve_preset(preset_id: str, page: dict, slide_idx: int) -> str:
    if preset_id == "preset_e":
        return "none"
    if preset_id == "preset_a":
        return "fade"

    layout = page.get("layout", "page")
    kind = page.get("kind", "content") if layout == "page" else layout
    if slide_idx == 1 or kind == "cover":
        return "fade"

    feats = _page_features(page)

    if preset_id == "auto_k12":  # K12 默认：克制为主，章节/目录/流程轻推，其余淡入（翻书等强效果需用户点名或风格规范约定，用 preset_d）
        if kind in ("agenda", "section") or "flow" in feats:
            return "push_up"
        return "fade"

    if preset_id == "auto_thesis":  # 学术答辩稳重混搭：章节轻推，正文柔和淡入
        if kind == "section":
            return "push_up"
        return "fade"

    if preset_id == "preset_b":  # 层次叙事混搭
        if kind == "agenda":
            return "zoom_in"
        if kind == "section":
            return "split_out"
        if "flow" in feats:
            return "push_up"
        return "fade"

    if preset_id == "preset_c":  # 丝滑演进混搭
        if kind == "section":
            return "push_up"
        if kind in ("content", "template") or layout not in ("cover", "agenda", "section", "closing"):
            return "morph"
        return "fade"

    if preset_id == "preset_d":  # K12 课堂生动混搭
        if kind in ("agenda", "section"):
            return "page_curl"
        if "focus_zoom" in feats:
            return "circle"
        if "detail_compare" in feats:
            return "morph"
        if "flow" in feats:
            return "push_up"
        return "fade"

    return "fade"


def _clear_existing_transition(slide_el) -> None:
    """清理幻灯片上原有的 p:transition 或包裹 p:transition 的 mc:AlternateContent（兼容模板模式）。"""
    for el in list(slide_el):
        if el.tag == qn("p:transition"):
            slide_el.remove(el)
        elif el.tag == f"{{{MC_NS}}}AlternateContent":
            if el.find(f".//{{{P_NS}}}transition") is not None:
                slide_el.remove(el)


def build_transition_element(kind: str, speed: str = "med"):
    """构造合规的 OOXML 过渡节点（标准 p:transition 或带降级兜底的 mc:AlternateContent）。"""
    if not kind or kind == "none":
        return None
    spd = normalize_speed(speed)
    k = kind.strip().lower()
    if k in _EXT_XML:
        prefix, uri, ext_inner, fb_inner = _EXT_XML[k]
        xml = (
            f'<mc:AlternateContent xmlns:mc="{MC_NS}">'
            f'<mc:Choice xmlns:{prefix}="{uri}" Requires="{prefix}">'
            f'<p:transition xmlns:p="{P_NS}" spd="{spd}">{ext_inner}</p:transition>'
            f"</mc:Choice>"
            f"<mc:Fallback>"
            f'<p:transition xmlns:p="{P_NS}" spd="{spd}">{fb_inner}</p:transition>'
            f"</mc:Fallback>"
            f"</mc:AlternateContent>"
        )
        return etree.fromstring(xml)

    inner = _STD_XML.get(k, "<p:fade/>")
    return etree.fromstring(f'<p:transition xmlns:p="{P_NS}" spd="{spd}">{inner}</p:transition>')


def apply_slide_transition(slide, kind: str, speed: str = "med") -> None:
    """将切换过渡动画写入幻灯片 XML，严格遵守 CT_Slide 元素顺序（在 timing / extLst 之前）。"""
    root = slide._element
    _clear_existing_transition(root)
    el = build_transition_element(kind, speed)
    if el is None:
        return
    timing = root.find(qn("p:timing"))
    if timing is not None:
        timing.addprevious(el)
        return
    ext = root.find(qn("p:extLst"))
    if ext is not None:
        ext.addprevious(el)
        return
    root.append(el)


def format_customer_menu() -> str:
    """生成完整可发给用户选择的 PPT 过渡动画 Markdown 清单。"""
    lines = [
        "## PPT 页面过渡动画参考清单",
        "",
        "默认 `deck.transition: \"auto\"` 按场景自动匹配，**不询问用户**。仅当用户主动点名某种效果时，用下列套餐或单项覆盖（全稿 `deck.transition` 或单页 `slides[i].transition`）：",
        "",
        "### 一、混搭套餐",
        "",
    ]
    for p in PRESET_CATALOG:
        lines.append(f"- **{p['name']}**（`{p['id']}`）：{p['desc']}")
    lines += [
        "",
        "### 二、全量可选过渡动画清单（4 大类 18 种，支持全稿通铺或指定某页使用）",
        "",
        "| 分类 | 动画名称 | 可选代码标识（方向/变体） | 视觉效果说明 | 适用场景 / 页型 |",
        "|---|---|---|---|---|",
    ]
    for item in TRANSITION_CATALOG:
        vars_str = " / ".join(f"`{v}`" for v in item["variants"])
        lines.append(f"| {item['category']} | **{item['name']}** | {vars_str} | {item['effect']} | {item['fit']} |")
    lines += [
        "",
        "### 三、切换速度档位（可选，默认「中速」）",
        "",
    ]
    for s in SPEED_CATALOG:
        lines.append(f"- **{s['name']}**（`{s['id']}`）：{s['desc']}")
    return "\n".join(lines)
