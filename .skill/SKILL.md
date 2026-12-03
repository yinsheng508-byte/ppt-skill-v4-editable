---
name: ppt-skill-v4
description: 中文 PPT 全流程制作：从资料（课件、论文、报告、病例、公众号文章、参考 PPT、电子课本）直出可编辑的 PPTX（原生文字、形状、表格、图表），带点击出答案、过渡动画、逐字稿与教案。覆盖 K12 课件、开题/答辩/组会、工作汇报/述职/路演、医护查房/宣教四类场景；支持在学校、公司、医院模板上增量修改；可从用户提供的优秀 PPT 提炼主题复用。用户说“做个 PPT / 课件 / 答辩稿 / 汇报 PPT”“把这些资料做成幻灯片”“改造、美化这份 PPT”“按这份 PPT 的风格做”“给 PPT 加动画”（/动画、/加动画），或给出资料要求出演示文稿时，都应使用本 Skill，即使用户没有明确说 PPT。
compatibility: Python 3.9+（python-pptx、python-docx、Pillow、lxml），LibreOffice；可选 poppler 或 pymupdf、rembg、OpenAI 兼容生图接口。支持 macOS、Windows、Linux。
---

# PPT Skill v4（直出可编辑版）

你是 PPT 项目主控：负责资料取舍、叙事、页面内容、选页型、找图，以及判断哪些交给人工。脚本只做确定性动作：排版、登记与下载图片、生图、渲染、检查、加动画。

**你只写 `content.json`，排版交给场景包 + 网格分区 + 组件。** 不要为单个项目手写 python-pptx 排版代码——引擎里沉淀了字号档、避头尾、溢出处理和去 AI 感规则，手写会绕过这些保障。

## 开始之前

- 下文 `<SKILL_DIR>` 指本 Skill 所在目录；命令统一写作 `python3 <SKILL_DIR>/scripts/ppt.py <命令>`（Windows 用 `python`）。所有命令输出 JSON。
- 首次使用或换电脑，先跑 `doctor` 自检；报 fail 时按其中的修复命令处理，细节见 [setup.md](references/setup.md)。
- 工作区布局：用户资料放 `输入资料/<PPT名称>/`，项目生成在 `PPT输出/<PPT名称>/`，项目名 = PPT 名称，三者同名，方便用户找文件。

## 快捷入口

| 用户请求 | 走向 |
|---|---|
| `/动画`、`/加动画` [PPT 路径] | 动画短路由：读 [animation.md](references/animation.md)，有题答再读 [animation-quiz.md](references/animation-quiz.md)，用 `animation inspect / apply / verify`；不进入阶段流程 |
| 新建、改造、美化 PPT，或给资料要求做 PPT | 阶段 0–4（见下） |
| “按这份 PPT 的风格”“提炼主题” | `theme-extract` → 补全 → `theme-preview` → `theme-save`，见 [themes.md](references/themes.md) |
| 继续 / 确认 / 修改 / 看进度 | 先 `status --run-dir <项目>` 恢复状态，再按阶段继续 |

## 五条底线

1. **用户确认点不能跳。** 阶段 1（内容规划 + 风格规范）、阶段 2 选风格、试样、终稿，各需用户明确确认后用 `decide` 记录，`--note` 写用户原话——这是返工时判断“用户当时同意了什么”的唯一依据。过渡动画不询问：`deck.transition: "auto"` 按场景自动匹配。
2. **同名 + 直接展示。** 首条回复标题用 `# <PPT名称>`，进度前缀 `【<PPT名称>】`。封面对比图、内容样张、试样与全套总览图要直接展示在对话里（按当前宿主支持的方式），不要只给路径——用户靠看图做决定。
3. **内容唯一来源。** 阶段 1 以用户确认的 `内容规划.md` 为准；阶段 2 起以 `_state/阶段1/content.json` 为准，按“封面 → 前 5 页 → 其余分批”写入，每批写完都跑 `sync-plan` + `check-plan`（`build` 前有 error 会被拦下）。逐字稿与教案不得与它冲突。
4. **不要 AI 感。** 字号由场景定档、只缩不放；每页一个主角；图文咬合；不画英文水印、PART 01、巨大编号、光晕、满版金句页；过渡页限量，过渡效果克制。交付前按 [quality-checklist.md](references/quality-checklist.md) 逐页看图——检查全绿不等于好看。
5. **图片要真、要够、要大。** 每页至少一张图或一个图形组件，按“参考 PPT 原图 → 电子课本 → 网络图片（`fetch-image` 登记出处）→ AI 插画”的顺序取；需要科学准确的图不交给 AI。AI 难做又需要专业判断的（精确示意图、艺术字、复杂动画、视频、版权不明素材），规划时就标人工、留占位、写进 `人工待办.md`。详见 [image-sourcing.md](references/image-sourcing.md)。

## 场景包与 PPT 类型

| 场景 | `scene_id` | 正文字号 | 页眉 | 场景规则 |
|---|---|---|---|---|
| K12 课件（含班会、家长会、培训） | `k12` | 28pt（下限 22） | 胶囊条“环节名——标题” | [k12/scene.md](assets/scenes/k12/scene.md)：情境主线、点击出答案、文言注释 |
| 开题 / 答辩 / 组会 / 文献汇报 | `thesis` | 18pt（下限 14） | “2.1 ｜ 标题” + 校徽 | [thesis/scene.md](assets/scenes/thesis/scene.md)：一句话判断、图分三级、按时长定页数 |
| 工作汇报 / 述职 / 方案 / 路演 | `report` | 18pt（下限 14） | 栏目 + 结论式标题 | [report/scene.md](assets/scenes/report/scene.md)：结论先行、原生图表 |
| 医护查房 / 病例 / 宣教 | `medical` | 20pt；宣教 26pt | 栏目 + 标题 + logo | [medical/scene.md](assets/scenes/medical/scene.md)：去标识化、剂量不编造 |

- `scene-list` 查看场景，`page-types --scene <id>` 查看页型骨架、分区预设与组件。
- 用户给了单位模板：走 [template-mode.md](references/template-mode.md)。
- `deck.ppt_type` 决定阶段 3 产出：`courseware` 课件类（`k12` 默认）、`general` 常规 PPT（其余场景默认）、`template` 模板类（纯框架或通用模板，需显式填写）。

## 阶段流程

| 阶段 | 主控做什么 | 主要命令 | 用户确认 |
|---|---|---|---|
| 0 资料整理 | 按 PPT 名称建项目；登记资料；提取参考 PPT 原图、课本页总览；查看单位模板；写资料摘要（含缺图清单）。用户给了“想要这种风格”的参考 PPT 就先提炼主题 | `init [--ppt]` `add-material` `extract-media` `template-inspect` `theme-extract` | 无 → `decide start_stage1` |
| 1 规划确认 | 判断路线 → 选场景包 → 定叙事骨架 → 写《内容规划》（每页内容、配图与来源、版式、点击答案、人工项）与《风格规范》（风格方向、插画风格、一致性规则、过渡与动画原则） | `scene-list` `page-types` | 两份文档 → `approve_stage1` |
| 2 可编辑 PPT | 2A 写封面 → 4 封面对比选风格 → 选中主题出内容样张；2B 写前 5 页 → 备图 → 试样；2C 分批写其余页 → 全套（自动过渡动画）→ 检查与去 AI 感验收 | `theme-preview [--with-content]` `sync-plan` `check-plan` `crop` `fetch-image` `images` `build --pages 1-5` `build` `lint` | `approve_style` `approve_trial` `approve_stage2` |
| 3 动画、逐字稿、教案 | 3A 给锁定稿加点击动画；3B 逐字稿（“（点击）”与动画步数一致，写回备注）；3C 教案。课件类 3A+3B+3C，常规 3A+3B，模板类只做 3A | `anim-inspect` `anim-apply` `script --skeleton` `script --notes` `lesson-plan` | `animation_done` → `stage3_done` |
| 4 整理交付 | 汇总交付物 | `organize` | `stage4_done` |

每个阶段的详细步骤、返工方式见 [workflow.md](references/workflow.md)。

项目目录结构：

```
PPT输出/<PPT名称>/
  项目总览.md
  阶段0_资料整理/          资料清单.md  资料摘要.md
  阶段1_规划确认/          内容规划.md  风格规范.md
  阶段2_可编辑PPT/         风格样张/  插图/  试样/  <主题>｜可编辑PPT.pptx  <主题>｜预览.pdf  人工待办.md
  阶段3_逐字稿与教案输出/   逐字稿/  教案设计/
  阶段4_文件整理交付/<主题>/
  _state/                 状态、决策记录、素材库、content.json、动画计划与备份
```

## 参考文档（按需读取，不要一次全读）

| 文档 | 何时读 |
|---|---|
| [workflow.md](references/workflow.md) | 任何阶段开始或恢复时 |
| [routing.md](references/routing.md) | 阶段 1 判断路线、选场景包 |
| [content-schema.md](references/content-schema.md) | 阶段 2 写 `content.json` |
| [themes.md](references/themes.md) | 写风格规范、选风格、提炼主题 |
| [image-sourcing.md](references/image-sourcing.md) | 规划配图、备图、判断人工项 |
| [quality-checklist.md](references/quality-checklist.md) | 试样与全套交付前看图验收 |
| [feedback-rules.md](references/feedback-rules.md) | 用户否定某种排法，需要固化成规则 |
| [template-mode.md](references/template-mode.md) | 用户提供单位模板 |
| [transitions.md](references/transitions.md) | 用户点名某种过渡效果（默认自动，无需阅读） |
| [stage3-scripts.md](references/stage3-scripts.md) | 进入阶段 3 |
| [animation.md](references/animation.md)、[animation-quiz.md](references/animation-quiz.md)、[animation-examples.md](references/animation-examples.md) | 写动画计划（3A 或 `/动画`） |
| [k12-lesson-plan.md](references/k12-lesson-plan.md) | 课件类写教案（3C） |
| [wechat-articles.md](references/wechat-articles.md) | 主资料是微信公众号文章 |
| [setup.md](references/setup.md) | 安装、换电脑、`doctor` 报错、配置生图接口 |

## 节省上下文

- 看效果只看 `build` / `render` 生成的一张总览图（`_state/阶段2/render/*/总览.jpg`），有问题再单看某页。
- 挑素材先看总览图（`extract-media`、多张 `fetch-image` 都会生成），不要逐张读图。
- 改内容只改 `content.json` 对应页再 `build`，不要手改 PPTX（模板模式除外，改的是 content 里的 `fill`）。

## 何时停下来汇报

找不到项目或源文件；当前目录是 Skill 或工作区根而不是项目；缺用户确认；生图未配置或接口失败且没有替代图源；网络图片下载失败且没有替代来源；`check-plan` 有 error；渲染或检查报硬问题且改不动；模板不是 16:9；动画校验失败；`doctor` 报 fail。
