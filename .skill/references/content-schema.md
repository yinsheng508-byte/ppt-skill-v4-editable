# content.json 与版式手册

> 何时读：阶段 2 分批写 `content.json` 前读。

`_state/阶段1/content.json` 是整套 PPT 的唯一内容来源。你只写它，`build` 负责排成可编辑 PPTX（画布 1600×900 像素 = 13.333×7.5 in）。
**新稿一律用 `layout: "page"`**（场景字号档 + 24 列网格分区 + 组件）。旧版式（cover / cards / bullets…）只为兼容老项目保留，`check-plan` 会提醒替换。

## 一、写之前：先选场景包，再挑页型

```bash
python3 <SKILL_DIR>/scripts/ppt.py scene-list                      # K12 / 开题答辩 / 工作汇报 / 医护
python3 <SKILL_DIR>/scripts/ppt.py page-types --scene k12          # 该场景的页型清单 + 分区预设 + 组件说明
python3 <SKILL_DIR>/scripts/ppt.py page-types --scene k12 --id k12.observe   # 取一个页型的完整骨架 JSON
```

- 场景包定了字号档（K12 正文 28pt、答辩 18pt、汇报 18pt、医护 20pt / 宣教 26pt）、页眉风格、密度上限和检查阈值。**字号不用你写**。
- 每个场景的规则在 `<SKILL_DIR>/assets/scenes/<场景>/scene.md`，写 content 前读一遍。
- 页型骨架是起点：复制骨架，只换文字和图。版式丰富要靠换**图文关系**，不是只换名字。

## 二、顶层结构

```json
{
  "deck": {
    "title": "植物体的结构层次",
    "scene": "K12课件",                  // 自动识别场景包；也可直接写 "scene_id": "k12|thesis|report|medical"
    "scene_variant": "edu",              // 可选：医护宣教大字版
    "theme": "k12_forest",               // 不写就用场景默认主题
    "logo": {"source": "photo", "file": "输入资料/…/校徽.png"},   // 答辩/汇报/医护页眉右上角
    "motif": {"source": "ai", "file": "…/番茄.png"},              // K12 情境主题物（透明 PNG），页眉圆标与封面角落
    "bg_image": {"source": "photo", "file": "…/浅底纹.png"},     // 可选：很浅的整页底纹
    "template": "输入资料/…/学校模板.pptx",                        // 可选：模板增量模式（见 template-mode.md）
    "transition": "auto",                                          // 默认 auto：按场景自动匹配过渡动画，不询问用户（见 transitions.md）
    "transition_speed": "med",                                     // fast / med / slow
    "ppt_type": "courseware"                                       // courseware 课件 / general 常规 / template 模板（决定阶段3产出；不写按场景推断）
  },
  "slides": [ {...}, ... ]
}
```

## 三、页面（layout: "page"）

| 字段 | 说明 |
|---|---|
| `kind` | `content`（默认）/ `cover` / `section`（过渡页，限量）/ `agenda` / `closing` |
| `title` | 页标题。汇报场景写成**结论句**；K12 ≤ 18 字 |
| `kicker` | 栏目 / 环节名（K12：情境环节名，页眉显示「环节名——标题」；汇报 / 医护：小字栏目） |
| `number` | 答辩页眉编号 `2.1` |
| `lead` | 引导句 / 任务指令：字符串或 `{text, tag, reveal}`，`tag` 如“合作探究”“3min” |
| `preset` | 分区预设（下表），默认 `full` |
| `ratio` | `media_left/right` 的图占比，0.3–0.7；不写则按图片比例自动算，文字放不下时自动让宽 |
| `regions` | `{分区名: {items: [组件…], head, fill, valign, grid}}` 或 `{分区名: [组件…]}` |
| `summary` | 结论条：字符串或 `{text, tag, reveal}`，一句话 |
| `purpose` / `notes` / `manual` / `animate` / `transition` | 同旧版：目的（不上页）、备注、人工待办、`animate:"none"` 关闭动画 |

封面 / 过渡 / 目录 / 结束页字段：`cover {title, subtitle, kicker, meta, info[], image}`；`section {number, title, question, image}`；`agenda {title, items[{title, desc}], image}`；`closing {title, subtitle, points[], meta, image}`。

### 分区预设（24 列 × 12 行，内容区自动扣掉页眉、引导句、结论条）

| preset | 分区 | 用途 |
|---|---|---|
| `full` | main | 一张大图 / 一张表 / 一个流程 |
| `media_left` / `media_right` | media、text | **图文页首选**：宽度按图片比例自动算，图吃掉空白 |
| `split` | left、right | 左右对半（两组对比、两个瓶颈） |
| `hero` / `hero_left` | main(15 列)、side(9 列) | 大图 + 侧栏解读；图表 + 洞察 |
| `three` / `four` | a–c / a–d | 并列三项 / 四项（栏首 + 图 + 2 条要点） |
| `grid4` | a–d | 2×2 |
| `stack` | top、bottom | 上下两块 |
| `mosaic` | left、rt、rb | 左一块 + 右上下 |
| `top_two` / `two_bottom` / `three_bottom` | … | 通栏与分栏组合 |

任何分区可写 `grid: [起始列, 列数, 起始行, 行数]` 覆盖或新增分区。分区选项：`head`（分区标题带）、`fill: card|tint`（白卡 / 浅底）、`valign: middle|top|spread`、`allow_space: true`（明确接受留白）。

### 组件（分区 items 里的 type）

| type | 写法 | 用途 |
|---|---|---|
| `bullets` | `items[str\|{label,text}]`, `marker: dot/check/arrow/num/none`, `reveal` | 要点 |
| `section` | `head`, `items` | 小标题 + 要点（最常用单元） |
| `kv` | `items[[标签,说明]]`, `reveal` | 特点 / 功能、病例信息、资源需求 |
| `note` / `callout` | `title?, text` / `text` | 浅底说明块 / 一句核心观点 |
| `tags` | `items[]` | 关键词胶囊 |
| `figure` | `image, caption, labels[{text,x,y,side,reveal}], magnify{image,at,pos,size,label}, frame: round/circle/none, fit` | **图（弹性，自动吃掉剩余空间）**；引线标注、圆形放大 |
| `gallery` | `images[{图片槽…, caption}], cols` | 多图网格（真实照片举例） |
| `photo_steps` | `steps[{image, caption}]` | 实验 / 操作步骤照片串 |
| `table` | `columns, rows, highlight_col, reveal_cols, reveal_cells, col_widths` | 原生表格；`reveal_*` 格子点击出答案 |
| `chart` | `chart{type,categories,series[{name,values}],unit,source}` | 原生可编辑图表 |
| `steps` | `items[{title,text}]`, `direction: h/v` | 流程（横向）/ SOP（竖向） |
| `timeline` | `events[{time,title,text}]` | 时间轴、病程、里程碑 |
| `tree` | `root, branches[{label, items[]}]`, `reveal` | 大括号分类、知识小结 |
| `chain` | `items[str\|{text, below}]`, `reveal` | 细胞 → 组织 → 器官 |
| `versus` | `left{title,image,points}, right{…}` | 对比 / 正反方 / 实验前后 |
| `blanks` | `lines["①生活环境：{{淡水}}。"]` | 挖空，答案点击出现 |
| `qa` | `q, a, label` | 问答，答案点击出现 |
| `quiz` | `stem, options, answer, explanation` | 选择题，答案字母点击出现在括号里 |
| `metrics` | `items[{value,label,desc,hl}]` | 关键数字 |
| `checklist` | `items[{text, ok}]` | ✓ / ✗ 注意事项 |
| `cards` | `items[{title,text,image?}], cols` | 卡片（项目、问题、结论） |
| `glossed` | `segments[[文字, 编号\|null]], notes[[编号,词,释义]], source` | 文言原文 + 编号注释 |
| `headcards` | `items[{head, rows[[例句, 释义]]}]` | 一词多义 / 通假字字头卡 |
| `timer` | `minutes, text` | 合作学习计时（静态示意） |

文字里 `**重点**` = 加粗 + 场景强调色，每页 ≤ 4 处。不写 HTML，不靠空格、换行排版。

### 排版引擎替你做的事（你不要手动凑）

- **字号由场景定档**；放不下时整页统一收缩，但不低于场景下限，并报“建议删条目或拆页”。**从不放大字号填空**。
- **图是弹性的**：分区剩余高度优先给图；图文页按图片比例自动分栏，文字放不下时先让宽给文字。
- 分区内容不足（没有图又太空）会报 `underfill`：加图、放大图、补内容或换版式，不要放大字号。
- 中文断行按避头尾测量；末行只剩 1–2 个字时自动微调字号消掉孤字。

## 四、图片槽

```json
{"source": "ref_ppt|textbook|web|ai|full_page|photo|manual", "file": "相对项目根的路径", "note": "要什么图 / 出处",
 "prompt": "AI 图画什么", "cutout": true, "fit": "auto|cover|contain", "frame": "round|circle|none", "aspect": "4:3"}
```

来源顺序与规则见 [image-sourcing.md](image-sourcing.md)。网络图片先 `fetch-image` 下载并登记出处，`file` 指向 `_state/阶段0/素材库/网络图片/…`。

## 五、写作要求

- 一页一个任务，先写这页的一句话判断（`lead` 或结论式 `title`），再选版式，最后填组件；和这句无关的内容删掉。
- 每栏要点 ≤ 场景上限（K12 5 条、答辩 6 条），每条一行说完；一句话说不清就拆成要点。
- 题目答案、数据、引用必须来自资料；缺失写进 `manual`，不编造。K12 答案一律放进会“点击出现”的字段（`reveal`、`blanks`、`qa.a`、`quiz.answer`、`reveal_cols`）。
- 成品里不出现：AI 免责、来源追溯口吻（“依据材料 A”）、改稿口吻（“此处插入”“待补”）。
- 不放无信息装饰：英文水印、PART 01、巨大编号、THANK YOU、光晕、卡通 VS。过渡页按场景限额（K12 ≤ 2）。

## 六、示例（片段）

```json
{"layout": "page", "kicker": "探番茄之秘", "title": "果皮——保护组织",
 "lead": {"text": "观察番茄果皮细胞，描述特点，推测功能。", "tag": "合作探究"},
 "preset": "media_right",
 "regions": {
   "text":  {"items": [{"type": "kv", "items": [["特点", "细胞排列紧密"], ["功能", "保护内部结构"]], "reveal": true}]},
   "media": {"items": [{"type": "figure", "image": {"source": "ref_ppt", "file": "_state/阶段0/素材库/参考课件/s11_2.png"},
                        "magnify": {"image": {"source": "web", "file": "_state/阶段0/素材库/网络图片/果皮细胞_a1b2c3.jpg"},
                                    "at": [0.3, 0.4], "label": "果皮细胞"}}]}},
 "summary": "保护组织：细胞排列紧密，起保护作用"}
```

## 补充字段

- 单页 `transition` / `transition_speed`：覆盖全稿设置，可写具体效果（`push_up`、`morph`…）或套餐（`preset_a`…`preset_e`），可用值 `transition-list`。
- 封面页 `images_by_theme`：`{"<主题id>": {图片槽}}`，4 封面对比时按主题换主图，选定主题后仍生效；未命中时用 `image` / `deck.kv`。
