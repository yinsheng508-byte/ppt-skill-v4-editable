# 阶段流程

> 何时读：任何阶段开始或恢复时读。

阶段切换只来自主控 `decide`，文件存在不代表阶段完成。用户确认时把用户原话写进 `--note`。

```
阶段0 资料整理 → 阶段1 规划确认 → 阶段2 可编辑PPT → 阶段3 动画、逐字稿与教案 → 阶段4 整理交付
```

所有命令：`python3 <SKILL_DIR>/scripts/ppt.py <命令> --run-dir "PPT输出/<项目名>"`（init 除外）。

## 阶段0：资料整理（无需用户确认）

1. 定项目名 = PPT 名称（有原始/参考 PPT 时取其名称；用户给了编号就用 `<编号> <主题>`）：`init --name "<PPT名称>"`，或 `init --ppt <原始.pptx>`（自动推名并登记）。项目名、`输入资料/<名称>/`、`PPT输出/<名称>/` 三者同名；首条回复标题 `# <名称>`，进度前缀 `【<名称>】`。
2. `add-material <文件…>`：复制到 `输入资料/<名称>/`（保留原文件名；只复制，不移动/删除用户文件）和 `_state/阶段0/原始资料/`，提取文字，更新 `资料清单.md`。用户已把资料放进 `输入资料/<名称>/` 时直接 `add-material`（不带文件）扫描登记。按内容去重：同一文件重复登记会跳过，同名但内容变了登记为新版本。
2b. 用户提供“想要这种风格”的优秀 PPT：`theme-extract <文件> --id <小写id> --name <中文名>` 提炼主题草稿（见 [themes.md](themes.md)），入库后会进入 2A 的 4 封面候选。
3. 有参考 PPT：`extract-media <参考.pptx>` → `_state/阶段0/素材库/<名>/`，按 `s页码_序号` 编号的原图 + `图片总览_N.jpg`。
4. 有电子课本 PDF：`extract-media <课本.pdf> [--first --last]` → 页面总览图（标页码），只看本课相关页。
5. 有单位模板（学校 / 公司 / 医院 / 比赛）：`template-inspect <模板.pptx>` + `render <模板.pptx>`，判断哪些页能套（见 [template-mode.md](template-mode.md)）。
6. 你写 `阶段0_资料整理/资料摘要.md`：主资料是什么、关键知识点/数据、可用图片在哪（参考PPT第几页、课本第几页）、**还缺哪些图、准备去网上搜什么**、缺口。
7. `decide start_stage1`。

禁止：阶段0不写页数、逐页标题和最终文字。

## 阶段1：规划确认（两份文档，用户确认）

1. 判断路线（[routing.md](routing.md)）→ 选**场景包**（`scene-list`）→ 读 `<SKILL_DIR>/assets/scenes/<场景>/scene.md` → 定 PPT 类型（课件 / 常规 / 模板）。
2. 先定叙事骨架：K12 先定**情境主线和环节名**；答辩按时长定页数；汇报每页写**结论式标题**；医护先分专业型 / 宣教型。
3. `page-types --scene <场景>` 了解页型，写 **`阶段1_规划确认/内容规划.md`**（管内容）：
   - 总页数、叙事主线 / 环节结构；
   - 逐页：标题、全部可见文字（要点 / 题干 / 选项）、本页目的、**配什么图与来源**（参考PPT → 课本 → 网络图片 → AI → 人工，见 [image-sourcing.md](image-sourcing.md)）、页型与版式、点击出现的答案、人工项、备注。
4. 写 **`阶段1_规划确认/风格规范.md`**（管风格，一致性算在这里），写法见 [themes.md](themes.md)：场景包与字号档、风格方向与候选主题（阶段2 出 4 封面再定）、插画风格、情境主题物、禁用项；一致性规则（标题/页眉、页码、同类页同版式、点击出答案规则、过渡动画方案、阶段3 动画原则、例外页）。
5. 两份文档交用户确认。用户改 → 改文档。
6. 用户确认 → `decide approve_stage1 --note "<原话>"`（脚本会检查两份文档都在）。

阶段1 **不写** content.json，不定最终主题。

## 阶段2：可编辑PPT

**content.json 分批写**（[content-schema.md](content-schema.md)，一律 `layout: "page"`）：按「封面 → 前5页 → 其余页每批约 8 页」写入 `_state/阶段1/content.json`，内容以确认过的 `内容规划.md` 为准。**每批写完**：`sync-plan`（用 content.json 重新生成 `内容规划.md`，阶段1 手写版自动另存 `_state/阶段1/内容规划_阶段1确认版.md`）→ `check-plan` 必须 0 errors；warnings 逐条处理；`layout_issues` 里的 shrink / overflow / underfill 用**删条目、拆页、换版式、补图**处理，不放大字号 → 对照 `风格规范.md` 的一致性规则自查。`build` 前会自动跑 check-plan，有 error 直接拦下。

**2A 选风格**：先写封面页 JSON（`deck` + 第1页）→ `theme-preview`（不带参数：按场景 + 题材自动挑 4 个主题，用户主题库优先命中）→ 产出 `风格样张/4种封面风格对比图.jpg`，**直接展示给用户**选。可 `--themes a,b,c,d` 指定。封面可用 `images_by_theme` 给不同主题配不同主图。用户选定 → 写回 `deck.theme` → `theme-preview --themes <选中> --with-content` 出 封面+内容页 样张确认深浅色、强调色在内容页也成立 → `decide approve_style --note "<原话>"`。

**2B 备图**（按优先级，详见 [image-sourcing.md](image-sourcing.md)）：
- 先定封面主图和 K12 的情境主题物 `deck.motif`（透明 PNG，可 AI 抠图生成）。
- 参考PPT原图：从素材库总览挑编号，`file` 指向 `_state/阶段0/素材库/<名>/s05_1.png`。
- 电子课本：`pdf-page <课本.pdf> --page N` 看单页 → `crop <课本.pdf> --page N --box x0,y0,x1,y1 --out 阶段2_可编辑PPT/插图/p05_tb.png`。框不准/图文混排 → 改人工。
- 网络图片：搜到图片直链后 `fetch-image --url <直链…> --name <对象> --page-url <来源页> --credit <出处>`，多张候选看 `<名>_候选总览.jpg` 挑一张，`file` 指向 `_state/阶段0/素材库/网络图片/…`。
- AI 插画/整页生图：`images --dry-run` 看任务与 已生成/待生成/待去白底 计数 → `images`（OpenAI 兼容生图接口；已有图自动跳过，失败的单张会列出，可重试）。提示词自动拼主题插画风格、白底单主体（cutout 图）与“不要文字”约束。
- `cutout: true` 的图若是手动补的白底图：`images --cutout-pending` 批量去白底（先备份 `_raw.png`）。
- 生成后快速看一眼插图（拼总览或单看），明显不对的改 prompt 重生（`images --pages N --force`）。

**2C 试样**：写前5页 JSON（sync/check）→ `build --pages 1-5`（自动渲染 + 检查），看 `总览.jpg`，按 [quality-checklist.md](quality-checklist.md) 逐页过，修 content.json 直到无硬问题 → 总览图直接展示给用户并附 `试样/…试样预览.pdf` → `decide approve_trial --note "<原话>"`。

**2D 全套**：分批写完其余页（每批 sync/check）→ `build`（**自动加过渡动画**：`deck.transition` 默认 `auto` 按场景匹配，不询问用户；用户点名时按 [transitions.md](transitions.md) 覆盖）→ 看总览图、`lint`（error 必须清零，warn 逐条处理或说明理由）、`人工待办.md`，按 [quality-checklist.md](quality-checklist.md) 过一遍 → 修完把总览图直接展示给用户并交 `<主题>｜可编辑PPT.pptx`、`<主题>｜预览.pdf`、`人工待办.md`。用户确认 → `decide approve_stage2 --note "<原话>"`。

人工项不阻塞交付：占位框和待办清单本身就是交付的一部分，用户手动补。

## 阶段3：动画、逐字稿与教案

锁定稿 = 阶段2确认的可编辑PPT。按 PPT 类型（`deck.ppt_type`）：

| 类型 | 3A 动画 | 3B 逐字稿 | 3C 教案 |
|---|---|---|---|
| 课件类 `courseware`（K12 默认） | ✅ | ✅ | ✅ |
| 常规 `general`（答辩/汇报/医护/路演） | ✅ | ✅ | ❌ |
| 模板类 `template` | ✅ | ❌ | ❌ |

1. **3A 动画**：`anim-inspect`（自动备份 `_state/阶段3/动画前备份.pptx` 并盘点每页对象）→ 按 [animation.md](animation.md)（题答页再读 [animation-quiz.md](animation-quiz.md)）写动画计划 JSON → `anim-apply --plan-file <计划>`（原位加动画并校验，计划存 `_state/阶段3/animation_plan.json`）→ 渲染抽查 → `decide animation_done`。引擎在阶段2已做好“点击出答案”的页默认不放进计划；需要整页重编排才选 `replace_selected` 并把答案步骤写进计划。
2. **3B 逐字稿**：`script --skeleton` 按每页点击次数出骨架 → 写 `speaker_script.json`（「（点击）」数与动画一致）→ `script --notes`（输出 md/docx/pdf 并写回备注，自动核对点击数）。
3. **3C 教案**：`lesson-plan`。
4. `decide stage3_done`（脚本按类型检查 3A/3B/3C 是否齐全）。

细则见 [stage3-scripts.md](stage3-scripts.md)。

## 阶段4：整理交付

`organize` → `阶段4_文件整理交付/<主题>/`：可编辑PPT（含动画与备注）、预览PDF、人工待办、内容规划、风格规范、逐字稿/教案 docx+pdf 及其页面图、插图素材。只复制和派生，不生成新内容。检查后 `decide stage4_done`。

## 返工

- 改文字/版式：改 content.json → `sync-plan` → `check-plan` → `build`。改动影响已确认的规划内容时，先 `decide rework_stage1` 并让用户重新确认。
- 换主题：改 `deck.theme` → `theme-preview`/`build`。
- 阶段3 后重建了锁定稿：动画会丢失，`approve_stage2` 后跑 `anim-reapply` 按原计划加回（对象变了的页会列出，需重写该页计划）；逐字稿跟着 PPT 变化重出。
- **用户直接在交付的 PPTX 上改过**：把他的改动当新基准，只改他点名的页，不整份重建覆盖。
- 用户否定某种排法：按 [feedback-rules.md](feedback-rules.md) 记下并落成规则或检查项。
