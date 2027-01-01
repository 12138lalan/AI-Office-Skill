---
name: office-craft-orchestrator
description: 1 个总控 + N 个可插拔引擎的 Office 三件套工作流：01 需求澄清、02 后台 Microsoft Office 或 WPS Office COM 生产（外部引擎只读参考/校验）、03 后台审核成品、04 独立的 swarm-office-skill 前台 PPT/Excel/Word 多光标演示视频。用于制作/重做高质量 Word、Excel、PPT，并希望看到真实成品内容与多光标演示时。
allowed-tools: office_com_build, office_review_document
---

# Office Craft Orchestrator

遇到“做 PPT / 做 Excel / 做 Word 报告 / 做年度经营分析三件套 / 要真实 Office 演示”时，按下面的四段流水线执行：

1. **先走 `skills/01-intake/SKILL.md`**：只问影响选型的最多 3 个问题，写出 `spec.json`。
2. **再走 `skills/02-build/SKILL.md`**：调用预置 COM 引擎在后台生成真实 `.pptx` / `.xlsx` / `.docx`，留下 manifest 与 visual timeline。生产过程不得显示 Office 窗口。
3. **构建完成必须走 `skills/03-review/SKILL.md`**：用独立隐藏实例审核真实成品；不通过就带具体缺陷回到 02 增量修正。
4. **审核通过后走 `skills/04-cinematic/SKILL.md`**：完全照搬 swarm-office-skill 的 plan/motion/player 引擎，把三份真实成品解析成 PPT、Excel、Word 的逐页前台多光标演示视频。视频是**生成完成后的真实成品内容回放**，03/04 都必须如实说明这一点。

## 架构：1 个总控 + N 个可插拔引擎

- **总控**：本 `SKILL.md` + 四段 stage；阶段顺序固定为 01 思考 → 02 生成 → 03 审核 → 04 视频。
- **引擎注册表**：`engines/registry.json`（当前 26 个引擎/技能：1 个内置 `office-com` + 25 个外部源码副本）。25 个外部源码已随仓库打包在 `engines/sources/`，可用 `OFFICE_SKILL_SOURCE_ROOT` 覆盖；按 `advisor` / `reference` / `service` 角色登记，默认只做参考、规划、模板和只读校验。
- **唯一生产引擎**：`office-com`。最终 `.pptx` / `.docx` / `.xlsx` 只由 02 的 COM 适配器写出，宿主可选 **Microsoft Office** 或 **WPS Office**；外部引擎即使有 Python/Node/MCP 入口，也不得绕过 02。
- **宿主选择**：`spec.office_host` 唯一可选值为 `auto`（也可省略，默认 `auto`）。自动优先 Microsoft Office，未安装时回落到 WPS Office；用户不需要手动指定宿主。
- **04 独立**：`skills/04-cinematic` 只读取已审核的真实成品并生成视频，**不参与**这里的引擎路由，也不被外部生产引擎替换。
- 新增/切换外部引擎只改 `registry.json` 或对应适配器，不改四段流水线；引擎计划可用 `route` 只读查看。

引擎注册与路由命令（只读，不写成品）：

```powershell
python "skills/02-build/engine/office_cli.py" engines --doc-type pptx
python "skills/02-build/engine/office_cli.py" route --spec "<spec.json>"
python "skills/02-build/engine/office_cli.py" hosts --doc-type pptx
```

硬规则：

- 不允许用 `python-pptx` / `python-docx` / `openpyxl` 等库绕过 Office COM 写最终文件；02 的真实生产必须发生在 Microsoft Office 或 WPS Office 上。
- 不允许 AI 临时生成 `.py` / `.vba` / `.ps1` 脚本来完成本流程；只调用本 Skill 已预置的引擎文件。
- 02 与 03 必须后台执行：不显示窗口、结束后关闭本次新建的 Office 实例/文档；不要关闭或覆盖用户已经打开的文件。
- 04 只读真实成品文件，不修改它们；必须如实标注“后台生成 / 前台逐页演示”，不得把视频回放说成实时手工操作。
- 外部引擎默认只读；未修改总控规则前，禁止把外部引擎的 openpyxl/python-pptx/docx-js 等输出当作最终交付物，也不得让外部引擎覆盖 02 的 COM 产物。
- 默认使用 `corporate_blue` 设计系统；中文正文可用微软雅黑；三件套内容数据和结论必须互相一致。

引擎入口（由本 Skill 自带，不改引擎代码）：

```text
02-build:    python skills/02-build/engine/office_cli.py build --spec <spec.json>
03-review:   python skills/02-build/engine/office_cli.py review --manifest <manifest.json>
04-cinematic: python skills/02-build/engine/office_cli.py cinematic --dir <成果目录> [--out-dir <演示目录>] [--out <video.mp4>]
串联构建+审核: python skills/02-build/engine/office_cli.py run --spec <spec.json>
引擎列表:     python skills/02-build/engine/office_cli.py engines --doc-type pptx
引擎路由:     python skills/02-build/engine/office_cli.py route --spec <spec.json>
宿主检测:     python skills/02-build/engine/office_cli.py hosts --doc-type pptx
```

本 Skill 已把上游源码接入运行路径，而不是只做存档：
- `02-build/engine/office_core.py` 实际调用 `vendor/ppt-engine` 的 `pptengine.elements`（`txt` / `rect` / `rrect` / `pic`）与 `vendor/cli_anything/wps` 的 `wps_backend`（`create_document` / `save_as`）；这些 vendor 源码来自 harness-anything 与 ppt-engine，保存接口做了 Microsoft Office / WPS Office 双宿主兼容。
- `02-build/engine/office_host.py` 负责检测和自动解析 `msoffice` / `wps` ProgID、`auto` 优先级以及 `hosts` 只读报告；`build` 与 `review` 共用同一套宿主解析，manifest 会记录实际使用的 `office_host` 和 `office_progid`。
- `04-cinematic/engine/cinematic.py` 直接复用 `光标测试` 中 swarm-office-skill 的完整源码（`plan.py` / `motion.py` / `player.html` / `crew.json` 原样保存在 `04-cinematic/engine/vendor/swarm-office-skill/`，附 LICENSE/THIRD_PARTY_NOTICES），把输入从 brief 换成对真实 PPTX/XLSX/DOCX 的只读解析（zipfile + OOXML）；PPT 复用源 `compile_brief`，Excel/Word 由 `04-cinematic/engine/office_ui.py` 画成前台 Office 窗口并复用同一套 8 光标，三份文档各自输出 `PPT.mp4` / `EXCEL.mp4` / `WORD.mp4`。
- `engines/registry.json` 登记外部源码的角色与可用状态；`skills/02-build/engine/engine_registry.py` 负责解析 `<skill>` / `<external>` 路径、校验入口并生成只读引擎计划，不替代 `office_core.py` 的生产职责。
