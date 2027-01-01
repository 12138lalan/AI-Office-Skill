---
name: office-craft-orchestrator-review
description: 用独立隐藏 Office/WPS 实例审核 02-build 的真实成品；文件完整、内容/格式/数据通过才视为审核通过。
---

# 03 Review — 对真实成品审核

只审核 02 build 产出并记录的最终文件与 manifest，不审核“内存中的 JSON 状态”。审核入口为预置引擎；不要临时写检查脚本。审阅必须在后台进行：引擎使用独立隐藏实例/只读打开，不依赖 02 的窗口（02 已经关闭），审阅完关闭本次实例，不关闭用户文件。审核宿主跟随 manifest 记录的实际 `office_host`（MS Office 或 WPS Office）；旧 manifest 未记录时按 `auto` 解析。

`route` 计划里的外部 `advisor` / `reference` 只可提供检查项、模板或数据对照参考；审核的最终判定仍以 `office-com` + `review.py` 的真实成品检查为准。04 视频不参与审核判定。

## 唯一入口

```powershell
python "E:\deepseek工作区\.dsh\skills\office-craft-orchestrator\skills\02-build\engine\office_cli.py" review --manifest "<manifest.json>"
```

返回 JSON 的 `passed` 为 true 才算审核通过；退出码非 0 或 `passed=false` 就是未通过。

## 审核清单（引擎已实现 + 必须人工读懂结果）

- **文件/完整性**：文件存在且非空、Office 能重新打开、PPT 至少要求的页数、Word 必需的 `mandatory_sections` 都在、Excel 至少一个 sheet 且有数据；无占位符、无公式错误。
- **视觉**：PPT 标题/正文/图表/卡片无越界或重叠；Word 封面存在、标题层级清楚、段落和图表没有整页异常空白/压缩；Excel KPI、表头、合计、图表在可见区域、无 `###`。
- **内容/数据**：KPI、部门值、合计、百分比互相一致；图表与表格数据一致；图表/表格/章节数量满足计划；没有虚构数字。
- **安全**：文件未被覆盖/未关闭用户文档；审阅使用独立后台实例且结束后已关闭；不依赖 02 的窗口/PID 仍然存活。

发现具体缺陷时，**不要放行**：把缺陷按“元素/页/工作表 + 问题 + 期望”列出来，返回 02 build 做增量修正；若引擎已支持原始快照/修正，可修复后重新保存。所有通过项/失败项都要进入最终报告。

通过后输出：`reviewed_at`、`file_path`、`manifest`、关键指标摘要；然后调用 `04-cinematic` 生成前台演示视频（`cinematic` 会读取成果目录中的 `_office_manifest_*.json`，只读成品、不修改）。
