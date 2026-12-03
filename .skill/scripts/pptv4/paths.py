"""路径约定：Skill 目录、工作区、用户主题库、本机配置目录。

Skill 可以装在任意位置（工作区里的 .skill/、~/.claude/skills/、~/.codex/skills/ 等），
工作区按以下顺序确定：
1. 命令带 --run-dir 时，取项目所在工作区（<工作区>/PPT输出/<项目名>）；
2. 环境变量 PPT_WORKSPACE；
3. 从当前目录向上找含 PPT输出/ 或 输入资料/ 的目录；
4. Skill 目录的上一级（工作区内嵌 .skill/ 的布局）；
5. 当前目录。
"""
from __future__ import annotations

import os
import sys
from pathlib import Path

SKILL_DIR = Path(__file__).resolve().parents[2]
ASSETS_DIR = SKILL_DIR / "assets"
OUTPUT_DIRNAME = "PPT输出"
INPUT_DIRNAME = "输入资料"
THEME_LIB_DIRNAME = "主题库"

_workspace: Path | None = None


def _looks_like_workspace(d: Path) -> bool:
    return (d / OUTPUT_DIRNAME).is_dir() or (d / INPUT_DIRNAME).is_dir()


def set_workspace(path) -> None:
    global _workspace
    _workspace = Path(path).expanduser().resolve()


def workspace() -> Path:
    if _workspace:
        return _workspace
    env = os.environ.get("PPT_WORKSPACE")
    if env:
        return Path(env).expanduser().resolve()
    cwd = Path.cwd().resolve()
    for d in (cwd, *cwd.parents):
        if _looks_like_workspace(d):
            return d
    if _looks_like_workspace(SKILL_DIR.parent):
        return SKILL_DIR.parent
    return cwd


def workspace_of(project_root) -> Path:
    root = Path(project_root).expanduser().resolve()
    return root.parent.parent if root.parent.name == OUTPUT_DIRNAME else workspace()


def input_dir(name) -> Path:
    return workspace() / INPUT_DIRNAME / name


def user_theme_dir() -> Path:
    env = os.environ.get("PPT_THEME_DIR")
    return Path(env).expanduser().resolve() if env else workspace() / THEME_LIB_DIRNAME


def config_dir() -> Path:
    """本机配置（生图接口地址、模型、密钥）：不随 Skill 分发。
    Windows: %APPDATA%\\ppt-skill；macOS / Linux: $XDG_CONFIG_HOME/ppt-skill 或 ~/.config/ppt-skill。"""
    if sys.platform.startswith("win") and os.environ.get("APPDATA"):
        return Path(os.environ["APPDATA"]) / "ppt-skill"
    base = os.environ.get("XDG_CONFIG_HOME")
    return (Path(base) if base else Path.home() / ".config") / "ppt-skill"
