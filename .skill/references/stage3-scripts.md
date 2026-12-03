# 阶段 3：动画、逐字稿与教案

> 何时读：进入阶段 3 时读。

锁定稿 = 阶段2用户确认的 `<主题>｜可编辑PPT.pptx`（`approve_stage2` 之后）。动画、逐字稿和教案都不改 PPT 页面、页数和已确认内容。

## 按 PPT 类型分流（`deck.ppt_type`）

| 类型 | 3A 动画 | 3B 逐字稿（含备注） | 3C 教案 |
|---|---|---|---|
| 课件类 `courseware`（K12 默认） | ✅ | ✅ | ✅ |
| 常规 `general`（答辩 / 汇报 / 医护 / 路演，其余场景默认） | ✅ | ✅ | ❌ |
| 模板类 `template`（纯框架 / 通用模板，无讲授内容） | ✅ | ❌ | ❌ |

`decide stage3_done` 会按类型检查是否齐全。

## 3A 动画（先做，逐字稿按动画写）

1. `anim-inspect`：自动备份锁定稿到 `_state/阶段3/动画前备份.pptx`，输出每页对象清单（id、名称、文字、位置）与是否已有动画。看某页细节加 `--page N`。
2. 按 [animation.md](animation.md) 判断每页任务（阅读 / 比较 / 观察 / 顺序 / 先思考再回答）写计划 JSON（结构与示例见 [animation-examples.md](animation-examples.md)）：`schema_version: "1.0"`、`profile: "linear_fade_b_v1"`、`source` 抄 inspect 返回的 `inventory.source`、每个选中页把**全部顶层对象**分进 units（click 0 = 初始可见）。
3. **与阶段2 题答动画的关系**：引擎已为题答页做好“点击出答案”，这些页默认**不选入**计划（保持原样）；确需整页重编排的，`existing_timing_policy: "replace_selected"` 并把答案步骤按 [animation-quiz.md](animation-quiz.md) 写进计划。
4. `anim-apply --plan-file <计划.json>`：原位写动画并逐页校验（内容、坐标、过渡效果不变），计划另存 `_state/阶段3/animation_plan.json`，每页点击次数存 `animation_steps.json`。
5. 渲染抽查（`render <锁定稿>`），没问题 → `decide animation_done`。用户不要动画：`decide animation_done --note "<原因>"`。
6. 之后若阶段2返工重建了锁定稿：`anim-reapply` 按原计划加回，对象变了的页会列在 `needs_replan`。

## 逐字稿

写 `_state/阶段3/speaker_script.json`：

```json
{"title": "生物的特征", "meta": {"时长": "40分钟", "讲者": "…"},
 "slides": [{"no": 1, "title": "生物的特征", "script": "同学们好……\n（第二段）……", "tips": "停顿，等学生回答"}]}
```

- 每页一条，`no` 对应 PPT 页码；`script` 是能直接念的口语稿，可以比页面更详实，但不引入与 PPT 冲突的事实。
- 先 `script --skeleton` 生成 `_state/阶段3/speaker_script_skeleton.json`：每页 `clicks` 为 PPT 实际点击次数，稿子里已按次数放好「（点击）」。在骨架上写稿，**「（点击）」个数必须等于该页点击次数**；`script` 会自动核对并在 `click_warnings` 列出不一致的页。
- 医学、法律、财务、政策等高准确性内容可查权威来源校准，来源记到 `_state/阶段3/`。

运行 `script --notes`：生成 `阶段3_逐字稿与教案输出/逐字稿/<主题>｜逐字稿.md/.docx/.pdf`，并把每页稿子写进 PPT 备注。

## 3C 教案（仅课件类）

内容要求按 [k12-lesson-plan.md](k12-lesson-plan.md)（教学目标、重难点、教学过程、板书、作业等），但数据格式用 v4 通用结构，写 `_state/阶段3/lesson_plan.json`：

```json
{"title": "生物的特征｜教案设计", "meta": {"学科": "生物", "年级": "七年级", "教材": "人教版", "课时": "1课时"},
 "sections": [
   {"heading": "一、教学目标", "blocks": [{"type": "list", "ordered": true, "items": ["…", "…"]}]},
   {"heading": "二、教学重难点", "blocks": [{"type": "subheading", "text": "重点"}, {"type": "para", "text": "…"}]},
   {"heading": "三、教学过程", "blocks": [{"type": "table", "columns": ["环节", "教师活动", "学生活动", "设计意图", "对应PPT"], "rows": [["情境导入", "…", "…", "…", "第3–5页"]]}]},
   {"heading": "四、板书设计", "blocks": [{"type": "quote", "text": "…"}]}
 ]}
```

block 类型：`para`、`subheading`、`list`(ordered)、`table`、`quote`。运行 `lesson-plan` → `教案设计/<主题>｜教案设计.md/.docx/.pdf`。

## 完成

确认文件可读、页码对应、点击数一致、无冲突后 `decide stage3_done`。
