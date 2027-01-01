---
name: office-craft-orchestrator-intake
description: Office Craft Orchestrator 的需求澄清与规格化入口：最多问 3 个缺失问题，输出唯一输入 spec.json。
---

# 01 Intake — 需求分析与规格化

本阶段只做两件事：补全必要信息 + 写 `spec.json`。不要写 Office 文件，不要写生成脚本。

## 最多问 3 个问题

只问会改变 02 选型或内容结构的缺失字段，优先级：

1. **交付物**：PPT / Word / Excel，或三件套；是否有模板或参照文件。
2. **主题与受众**：给谁看、核心目的是什么、希望的语气与篇幅。
3. **材料与风格**：可用数据/文件；风格（默认 `corporate_blue`）、是否要图表、是否要电影化演示。

能从上下文、文件名、材料推断的字段不要重复问。最多 3 问；用户不答的字段使用默认值并在结果里标注，不要卡死。

## spec.json 字段

写入用户指定输出目录或当前工作目录的 `spec.json`（UTF-8）：

```json
{
  "doc_type": "pptx | docx | xlsx（三件套则各写一份 spec）",
  "title": "报告/演示标题",
  "subtitle": "一句话副标题",
  "company": "编制单位",
  "audience": "汇报对象",
  "date": "2026 年 12 月",
  "output_dir": "绝对路径",
  "file_name": "可选，不带或带扩展名都可",
  "office_host": "auto（可选，唯一值；优先 MS Office，缺失时用 WPS）",
  "theme": "corporate_blue | warm_gold | minimal_gray | tech_dark",
  "visual_gap_ms": 60,
  "kpis": [
    {"label": "营业收入", "value": "6.51", "unit": "亿元"}
  ],
  "mandatory_sections": ["一、整体经营概况", "二、收入结构与增长质量"],
  "slides": [
    {"layout": "cover", "title": "封面标题", "subtitle": "副标题"},
    {"layout": "content", "title": "结论式标题", "kicker": "01 / 经营概览", "bullets": ["结论一", "结论二"], "chart": {"type": "line", "title": "趋势", "categories": ["2022"], "series": [{"name": "营收", "values": [3.25]}]}},
    {"layout": "closing", "title": "谢谢 · 欢迎讨论"}
  ],
  "sections": [
    {"heading": "一、整体经营概况", "level": 1, "paragraphs": ["正文"], "bullets": ["要点"], "table": {"headers": ["指标", "数值"], "rows": [["营业收入", "6.51 亿元"]]}, "chart": {"type": "line", "title": "趋势", "categories": ["2022"], "series": [{"name": "营收", "values": [3.25]}]}}
  ],
  "sheets": [
    {"name": "汇总", "title": "经营数据汇总", "kpis": [], "table": {"headers": ["部门", "营业收入"], "rows": [["智能办公", "13,200"]]}, "chart": {"type": "column", "title": "部门对比", "categories": ["智能办公"], "series": [{"name": "营业收入", "values": [13200]}]}}
  ]
}
```

- PPT：`slides` 越完整越好；未给布局时会自动补执行摘要与 ending。
- Word：`sections` 至少覆盖 `mandatory_sections`；每节可带 paragraphs / bullets / table / chart。
- Excel：`sheets` 至少 1 个；每张可带 kpis / table / chart。
- `office_host` 只影响 02 的自动 COM 宿主检测，不改内容与版式；唯一值是 `auto`，可省略。宿主检测可走 `office_cli.py hosts --doc-type pptx`。
- `visual_gap_ms` 保留为 timeline 的节奏元数据（默认 40–80ms）；02 后台生产不再为它停顿。04 的演示时长由 `--seconds-per-page`/`--fps` 控制，照搬 swarm-office-skill 默认 7 秒/页、30fps、8 光标，默认渲染三份成品的全部页面（约 1.5–3 分钟）。
- 数据必须从用户素材精确抄录；百分比、单位、年份、合计行要能对账；缺失时标注假设，不编造。

## 输出契约

只输出：`spec.json` 路径、关键假设/缺失项清单、下一步走 02-build。不要输出任何成品文件。

01 不直接选择生产引擎：`doc_type` 写出即可，02 可通过 `office_cli.py route --spec <spec.json>` 读取总控的引擎计划；默认生产引擎固定为 `office-com`，其 COM 宿主自动解析，外部源码只做参考/校验。
