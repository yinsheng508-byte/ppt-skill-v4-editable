# PPT 工作区

1. 当前目录是工作区，不是 Skill 根目录，也不是具体 PPT 项目。
2. Skill 位于 `.skill/`：执行任何 PPT 任务前先读 `.skill/SKILL.md`。
3. 项目名 = PPT 名称：源资料放 `输入资料/<PPT名称>/`（保留原文件名），项目生成在 `PPT输出/<PPT名称>/`；首条回复标题用 `# <PPT名称>`，进度前缀 `【<PPT名称>】`。用户提炼的主题存 `主题库/`。
4. 命令：`python3 .skill/scripts/ppt.py <命令> --run-dir "PPT输出/<PPT名称>"`（Windows 用 `python`；`-h` 查看全部命令）。
5. `/动画`、`/加动画`：按 `.skill/SKILL.md` 的动画短路由执行，不启动阶段流程。
6. 首次使用或换电脑先运行 `python3 .skill/scripts/ppt.py doctor` 自检；安装与生图接口配置见 `.skill/references/setup.md`。
