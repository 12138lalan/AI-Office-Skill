# 引擎注册表（1 个总控 + N 个可插拔引擎）

本目录只回答一个问题：**某类输入应该由谁写最终文件、参考哪些外部引擎、由谁审核。**

## 当前策略

- 总控：根目录 `SKILL.md` + `skills/01-intake` → `02-build` → `03-review` → `04-cinematic`。
- 最终文件写入：只允许 `office-com`（Microsoft Office 或 WPS Office COM，宿主自动选择）。
- 外部源文件：按角色登记为 `advisor` / `reference` / `service`，默认只读，不写最终文件。
- `04-cinematic`：独立阶段，只读已审核成品生成视频，不参与这里的引擎路由。
- 注册表是声明式的；新增引擎只改 `registry.json` 或替换适配器，不改 01–04 的流水线顺序。

## 已登记的外部源码

来源以 `E:\deepseek工作区\github skill` 为准；路径可通过 `OFFICE_SKILL_SOURCE_ROOT` 覆盖。

| 引擎 | 源码形态 | 文档 | 角色 | 许可 |
|---|---|---|---|---|
| `office-com` | 本 Skill 内置 | PPTX/DOCX/XLSX | 唯一生产者 + 审核（MS Office/WPS 双宿主） | 随 Office/WPS 宿主 |
| `ppt-master` | 完整仓库 | PPTX | 规划/版式/原生 PPTX 参考 | MIT |
| `anthropics-pptx` | 完整 skill | PPTX | PPTX 读取/编辑/QA 参考 | Apache-2.0 |
| `anthropics-docx` | 完整 skill | DOCX | Word 结构/表格/QA 参考 | Apache-2.0 |
| `anthropics-xlsx` | 完整 skill | XLSX | 公式/图表/数据验证参考 | Apache-2.0 |
| `excel-mcp-server` | 完整仓库 | XLSX | MCP 服务候选 | MIT |
| `office-word-mcp-server` | 完整仓库 | DOCX | MCP 服务候选 | MIT |
| `harness-anything-wps` | 完整仓库 | PPTX/DOCX/XLSX | WPS/COM 参考 | MIT |
| `gorden-ppt-skill` | 完整仓库 | PPTX | 中文商务模板/出框检查参考 | MIT |
| `huashu-design` | 完整仓库 | PPTX | 高保真 HTML/可编辑 PPTX 参考 | MIT |
| `baoyu-slide-deck` | 完整 skill | PPTX | 图文幻灯片/叙事参考 | MIT |
| `minimax-pptx` | 完整仓库 | PPTX | PptxGenJS/编辑/版式参考 | MIT |
| `cyber-ppt` | 完整仓库 | PPTX | 咨询风可编辑 PPTX 参考 | MIT |
| `md-slides` | 完整仓库 | PPTX | Markdown 转演示参考 | MIT（README 徽章） |
| `html-ppt-skill` | 完整仓库 | PPTX | HTML 演示/动效参考 | MIT |
| `academic-pptx-skill` | 完整仓库 | PPTX | 学术汇报结构与图表参考 | MIT |
| `guizang-ppt-skill` | 完整仓库 | PPTX | 设计型 PPT 视觉参考 | AGPL-3.0 |
| `frontend-slides` | 完整仓库 | PPTX | 网页幻灯片/动画参考 | MIT |
| `academic-figure-skills` | 完整仓库 | PPTX/DOCX | 学术图表参考 | MIT |
| `aut-sci-write` | 完整仓库 | PPTX/DOCX | 科研写作/图表参考 | AGPL-3.0-or-later |
| `scut-thesis-writing` | 完整仓库 | DOCX | 学位论文 Word 参考 | MIT |
| `docx-paper-formatter` | 完整仓库 | DOCX | 论文样式/编号参考 | 未声明 |
| `zjj-academic-writing` | 完整仓库 | DOCX | python-docx 学术写作参考 | 未声明 |
| `agentskill-data-analysis` | 完整仓库 | XLSX | 数据分析/Excel 分析参考 | MIT |
| `kimmaru-xlsx` | 完整仓库 | XLSX | xlsx/图表增强参考 | MIT |
| `editaplot` | 文本源码包 | PPTX/XLSX | 科研图表参考 | Apache-2.0 |

已核对：上述仓库为源码而非仅 `SKILL.md`；`editaplot` 目前只有 `editaplot_skill_source_bundle.txt`，且依赖本机 Origin，所以标为 `bundle_only`。2026-12-31 已按用户清单补齐 GordenPPTSkill、huashu-design、baoyu-skills、MiniMax-AI-skills、CyberPPT、md-slides、html-ppt-skill、academic-pptx-skill、guizang-ppt-skill、frontend-slides，并补充 academic-figure-skills、Aut_Sci_Write、SCUT-Thesis-Writing-Skills、docx-paper-formatter、zjj-academic-writing、agentskill-data-analysis、KimMaru10-skills。未声明许可的仓库使用前需向作者确认；Aut_Sci_Write 的 sci-figure ONNX 模型本次下载超时，使用该子技能前需补齐。`article-to-ppt-effect-images` 未找到公开源码，未登记。

## 命令

```powershell
python skills/02-build/engine/office_cli.py engines --doc-type pptx
python skills/02-build/engine/office_cli.py route --spec <spec.json>
python skills/02-build/engine/office_cli.py hosts --doc-type pptx
```

`route` 只输出引擎计划，不运行外部引擎、不写成品。02 仍调用 `office-com` 生产；外部的 `advisor`/`reference` 只供规划、模板、内容和只读校验使用。

`office_host` 唯一可选值是 `auto`（可省略）：先找 Microsoft Office，找不到再用 WPS Office。`hosts` 只读检查当前机器已注册的 ProgID。

## 新增引擎

1. 把完整源码放在 `E:\deepseek工作区\github skill\<repo>`（或设置 `OFFICE_SKILL_SOURCE_ROOT`）。
2. 在 `registry.json` 中加一条：`id`、`doc_types`、`roles`、`source.path`、`source.entry`、`license`、`status`。
3. 执行 `office_cli.py engines --doc-type ...` 检查 `available=true`；再执行 `office_cli.py route --spec ...` 验证计划。
4. 先保持 `roles` 为 `advisor`/`reference`/`service`。只有明确修改总控规则后，才允许增加 `producer`。
