---
name: office-craft-orchestrator-build
description: 使用预置 Microsoft Office / WPS Office COM 引擎在后台真实生产 PPT/Excel/Word，并导出 manifest 与 visual timeline。
---

# 02 Build — 真实 Office 生产引擎

输入只接受 01-intake 的 `spec.json`。所有写入必须使用预置引擎，通过桌面版 **Microsoft Office** 或 **WPS Office** 的 PowerPoint/Excel/Word 兼容 COM 接口真实保存到磁盘。**生产必须后台完成**：引擎用隐藏 COM 实例/无窗口模式（`WithWindow=False`）写文件，不弹出 Office/WPS 窗口；结束后关闭本次新建的文档与实例，不影响用户已打开的文档。

## 引擎注册表与可插拔路由

总控采用“1 个总控 + N 个可插拔引擎”。`engines/registry.json` 登记当前 26 个可用引擎/技能；02 只把 `office-com` 当作最终文件生产者，外部 `ppt-master`、`anthropics-*`、`excel-mcp-server`、`office-word-mcp-server`、`harness-anything-wps`，以及新登记的 Gorden、Huashu、Baoyu、MiniMax、CyberPPT、md-slides、html-ppt、academic-pptx、Guizang、Frontend Slides 和 Word/Excel 学术与数据分析技能，以 `advisor` / `reference` / `service` 身份提供内容、版式、模板和只读校验参考，不能绕过 COM 写最终文件。`04-cinematic` 不在这个路由里。

```powershell
python "skills/02-build/engine/office_cli.py" engines --doc-type pptx
python "skills/02-build/engine/office_cli.py" route --spec "<spec.json>"
python "skills/02-build/engine/office_cli.py" hosts --doc-type pptx
```

`route` 只输出引擎计划，不执行外部引擎、不写文件。它的结果应作为 02 的选型和设计参考：先按 `doc_type` 找到对应的 advisor/reference，再仍用下面的唯一 COM 入口完成生产。

## 唯一入口

```powershell
python "E:\deepseek工作区\.dsh\skills\office-craft-orchestrator\skills\02-build\engine\office_cli.py" build --spec "<spec.json>"
```

- 若项目级 Skill 被复制到其他根目录，等价路径为 `<skill-root>/skills/02-build/engine/office_cli.py`。
- 宿主选择：`spec.office_host` 唯一可选值是 `auto`（可省略，默认 `auto`）。自动优先 Microsoft Office，未安装时回落到 WPS；`hosts` 可只读查看当前机器 ProgID 检测结果。
- 引擎会自动引导本机 pywin32/Pillow 路径；不需要另写启动脚本。
- 每次 build 输出 JSON：`status`、`manifest`、`timeline`、文件路径；manifest/timeline 同时生成唯一名和最新别名（`_office_manifest_<stem>.json` / `_office_timeline_<stem>.json` 以及 `_office_manifest.json` / `_office_timeline.json`）。

## 硬性禁止

- 禁止使用 `python-pptx`、`python-docx`、`openpyxl`、`lxml` 或任何库绕过 COM 写最终文件。
- 禁止在生产过程中弹出 Office 窗口或借用户的 Office 会话操作；禁止把后台生成宣传为实时手工制作（04 会明确说明是真实页面的回放演示）。
- 禁止 AI 临时生成 `.py`、`.vba`、`.ps1` 脚本来“补一下”产物；只能调用本 Skill 预置引擎。引擎目录/字段不满足时，报告问题，不偷偷改引擎或改产物。
- 禁止关闭、覆盖、移动用户已经打开的文件；目标同名时使用时间后缀。可以先保存工作版本，但不得动用户原文件。
- 禁止输出占位文字（如 `[LIVE_TOC]`、`TODO`、`[[...]]`、`...` 代替内容）、虚假数据和未填充的表格。数据必须来自 spec 或用户素材。
- 不得伪造 Office 操作：生产与审核都必须发生在真实 COM 文档上。

## 建议流程

1. 读 `spec.json`，确认 `doc_type` 与输出目录。
2. 调用 `build`；等待 JSON 中的 `status: "built"` 与文件路径，不要并发重复跑同一个 spec。
3. 记下 `manifest_path`、`timeline_path`、`file_path`。成功后本次构建的 Office 实例应已关闭；如 build 失败：把错误原样报告并把具体问题修在 spec 内容里，重新 build（不要改引擎）。
4. 立即进入 `skills/03-review/SKILL.md`，审核通过前不要跑 04、不要宣称交付完成。

## 设计与质量

- 底层实现说明：`office_core.py` 通过 `vendor/ppt-engine/pptengine/elements.py` 的 `txt/rect/rrect/pic` 绘制元素，通过 `vendor/cli_anything/wps/utils/wps_backend.py` 的 `create_document/save_as` 连接当前选中的 Microsoft Office 或 WPS Office 宿主；这是对 harness-anything / ppt-engine 上游源码的运行时吸收，不是仅保留副本。
- 默认主题 `corporate_blue`（深海军蓝 + 青绿 + 金）；中文用微软雅黑，标题/正文分级，不堆砌。
- PPT：封面、结论式标题、内容卡片/图表、结尾；至少一页核心图表；禁止文字溢出。
- Word：封面、强制章节、正文段落/要点、表格/图表、页眉页脚；段落左对齐或两端对齐，不出现整页空白。
- Excel：汇总表 + KPI + 表格 + 原生图表；公式不得出现 `#REF!/#VALUE!/#DIV/0!/#NAME?`，要打印友好、无重叠。
- 三件套数据一致：同一 KPI、部门、合计、百分比、年份在所有产物中保持一致。

## 源代码来源

`engine/vendor/` 保留 harness-anything 的 WPS 源码（`cli_anything/wps`）与 `ppt-engine`；本机适配为双宿主 COM：Microsoft Office（`Word.Application` / `Excel.Application` / `PowerPoint.Application`）与 WPS Office（`KWPS.Application` / `KET.Application` / `KWPP.Application`）。保留其项目/命令/样式思路供本引擎参考与扩展。运行时不要走 WPS 专用路径或 PID 清理来绕过 COM 适配层。
