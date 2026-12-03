# 安装与环境配置

> 何时读：首次使用、换电脑、`doctor` 报 fail / warn，或渲染、生图出错时读。

## 1. 一键自检

```bash
python3 <SKILL_DIR>/scripts/ppt.py doctor        # Windows：python <SKILL_DIR>\scripts\ppt.py doctor
```

输出每项检查的 `ok / warn / fail`，`fix` 字段是当前系统可直接执行的修复命令。`fail` 必须先修；`warn` 只影响对应的可选能力。

## 2. 依赖

| 依赖 | 用途 | macOS | Windows | Linux |
|---|---|---|---|---|
| Python ≥ 3.9 | 运行脚本 | 自带或 `brew install python` | python.org 安装包（勾选 Add to PATH） | 系统自带 |
| Python 包 | 排版、文档、图片 | `python3 -m pip install -r <SKILL_DIR>/scripts/requirements.txt` | `python -m pip install -r <SKILL_DIR>\scripts\requirements.txt` | 同 macOS |
| LibreOffice | 渲染预览、导出 PDF | `brew install --cask libreoffice` | `winget install TheDocumentFoundation.LibreOffice` | `sudo apt install libreoffice` |
| poppler 或 pymupdf | 课本 PDF 页图、预览拆页 | `brew install poppler` | `python -m pip install pymupdf`（推荐） | `sudo apt install poppler-utils` |
| rembg（可选） | 更干净的去白底 | `pip install rembg` | 同左 | 同左 |

LibreOffice 装在非默认位置时，设环境变量 `PPT_SOFFICE` 指向 `soffice` 可执行文件。

## 3. 字体

- 成品默认正文字体为“微软雅黑”：Windows 与 Office 用户打开效果一致。
- macOS / Linux 本机预览：装有 Microsoft Office 或 WPS 时，渲染会自动挂载其自带字体；都没有时预览用替代字体，字宽略有偏差。只在 Mac 上播放的稿子可设 `deck.font_ea: "PingFang SC"`。
- 提炼主题（`theme-extract`）时，原 PPT 用了本机没有的字体会在报告里提醒。

## 4. AI 生图接口（可选）

AI 插画走 OpenAI 兼容的 `/v1/images/generations` 接口（官方或中转站均可）。配置只存在本机，不随 Skill 分发：

```bash
python3 <SKILL_DIR>/scripts/ppt.py image-config --base-url https://<接口地址>/ --model <模型名>
python3 <SKILL_DIR>/scripts/ppt.py image-key --stdin      # 粘贴密钥后回车，再按 Ctrl-D（Windows：Ctrl-Z 回车）
python3 <SKILL_DIR>/scripts/ppt.py image-key              # 只查看是否已配置，不回显密钥
```

| 配置项 | 环境变量（优先） | 本机文件 |
|---|---|---|
| 接口地址 | `PPT_IMAGE_API_BASE_URL` | `<配置目录>/config.json` → `image_api.base_url`（都没配时默认 `https://grsai.dakka.com.cn/` 国内直连） |
| 模型 | `PPT_IMAGE_API_MODEL` | `<配置目录>/config.json` → `image_api.model`（默认 `gpt-image-1`） |
| 密钥 | `PPT_IMAGE_API_KEY` | `<配置目录>/image_api_key` |

配置目录：macOS / Linux 为 `~/.config/ppt-skill/`（或 `$XDG_CONFIG_HOME/ppt-skill/`），Windows 为 `%APPDATA%\ppt-skill\`。

未配置时，AI 插画槽位在 PPT 里留占位并写进 `人工待办.md`，其余流程照常。

## 5. 工作区与路径

```
<工作区>/
  输入资料/<PPT名称>/     用户放原始资料
  PPT输出/<PPT名称>/      项目目录（--run-dir 指向这里）
  主题库/                 用户提炼的主题（可选）
```

- Skill 可以放在任意位置（工作区内的 `.skill/`、`~/.claude/skills/`、`~/.codex/skills/` 等），命令里用它的实际路径代替 `<SKILL_DIR>`。
- 工作区确定顺序：命令带 `--run-dir` 时取项目所在工作区 → 环境变量 `PPT_WORKSPACE` → 从当前目录向上找含 `PPT输出/` 或 `输入资料/` 的目录 → 当前目录。
- 用户主题库默认在 `<工作区>/主题库/`，可用 `PPT_THEME_DIR` 指定共享位置（多个工作区共用一套主题）。
- 路径含中文、空格都支持；命令行里给路径加引号。

## 6. 常见问题

| 现象 | 原因与处理 |
|---|---|
| Windows 命令行中文乱码 | 脚本已强制 UTF-8 输出；仍乱码时先执行 `chcp 65001` |
| `PDF 转换失败` | LibreOffice 正被另一个窗口占用或首次启动初始化中：关闭 LibreOffice 后重试 |
| 预览字体和 PowerPoint 里不一样 | 见第 3 节，属预览差异，不影响成品 |
| `未配置生图接口地址` | 按第 4 节配置；或该页改用参考 PPT 原图、课本图、网络图片 |
| 项目名报“不合法” | 不能含 `/ \ : * ? " < > |`，不能以点或空格结尾，不能是 CON、NUL 等 Windows 保留名 |
