---
name: office-craft-orchestrator-cinematic
description: 04 Cinema — 完全照搬 swarm-office-skill 的多光标引擎，把 02 生成、03 审核通过的真实 PPT/Excel/Word 内容解析为逐页前台演示视频（PPT 复用源引擎，Excel/Word 用同款 Office 界面与 8 光标），并自动在前台播放器打开。
---

# 04 Cinema — 后台成品的前台演示

本阶段**不生成也不修改** Office 成品。输入是 02/03 已交付并审核通过的成果目录（递归查找其中的 `_office_manifest_*.json`）或显式 manifest 列表。引擎完整复用 `光标测试` 中 swarm-office-skill 的 `plan.py` / `motion.py` / `player.html` / `crew.json`（原样保存在 `engine/vendor/swarm-office-skill/`）：PPT 继续走源 `compile_brief`；Excel/Word 由 `engine/office_ui.py` 画成前台 Excel/Word 窗口，并使用源 `motion.py` 的同一套 8 个具名光标与点击/打字/选框动画。三份文档各自生成一份 **1600×900 / 30fps / 每页 7 秒** 的前台演示视频。

**独立性**：04 不读取、不修改 `engines/registry.json`，不调用 `engine_registry.py`，也不参与 01→02→03 的引擎路由；无论外部生成引擎如何切换，04 的输入始终只有已审核的最终成品。

## 唯一入口

```powershell
python "E:\deepseek工作区\.dsh\skills\office-craft-orchestrator\skills\02-build\engine\office_cli.py" cinematic --dir "<成果目录>" --out-dir "<演示输出目录>"
```

可选参数：`--manifest <json>`（可重复）、`--out-dir <目录>`、`--out <video.mp4>`（仅单份文档时使用）、`--max-pages N`（每份文档最多 N 页；0=全部，默认 0）、`--fps 30`、`--seconds-per-page 7`、`--no-open`、`--no-video`。

## 三段内容解析（只读成品）

- **PPT**：读取 manifest 的 `page_or_section_map` 与 `_office_timeline_*.json`，把封面（标题/副标题/标签）和每张内容页的标题、`bullet` 条目（最多 4 条）解析成源引擎的 `title/body/points` 页面。
- **EXCEL**：用 zipfile 读取工作簿 OOXML（`workbook.xml` / `worksheets/sheetN.xml` / `sharedStrings.xml` / `styles.xml`），按 sheet 顺序还原真实网格（合并单元格、列宽、行高、字体颜色/加粗/填充、数字格式、隐藏列、内嵌图片）；每个 sheet 一页，有“类别-数值”图表数据时追加图表插入页（按值降序取最多 8 条），并在页内依次点选目标单元格、输入/高亮、选中数据区域、插入柱形图。
- **WORD**：用 zipfile 读取 `word/document.xml` 的段落/表格/图片与关系文件；封面保留 eyebrow/title/subtitle/表格/meta，节标题（`一、` / `1.` 等）之后逐块打字正文、项目符号、表格与图片；每节一页，超长自动续页。
- 三份内容按 PPT → EXCEL → WORD 顺序**各自生成一份视频**（不再合并 deck）；每份文档内部页码 `NN / TT` 由 04 重写；单份文档解析失败时回退为占位页，并把原因写进结果 JSON 的 `errors`。

## 执行规则

- 输入文档只读；不得保存、修复或改写成品文件。不要生成新的 Office 交付物，04 的产出只有演示视频与回放资料。
- 必须如实说明这是“生成完成后按真实成品内容做的多光标演示”，不能冒充实时交互操作。
- 默认渲染全部页面、每页 7 秒、30fps、8 个有角色名牌的彩色指针；每页内在页面上执行移动、点击、高亮、输入/划线等动画，并在页末汇聚，随后切到下一页。
- 生成的 PPT/Excel/Word 视频默认依次用系统播放器在前台打开（`opened_foreground=true`）；可加 `--no-open` 只生成不打开。
- 若目标视频已存在且没有可用的 manifest，可用 `--out <existing.mp4>` 直接前台播放已有视频；不要为此重建文件。

## 产出约定

- 输出目录默认是第一份 manifest 所在目录；也可用 `--out-dir` 指定。根下生成 `PPT.mp4`、`EXCEL.mp4`、`WORD.mp4`（1600×900，30fps，H.264，yuv420p，faststart）；单份文档时 `--out` 可指定该视频路径。
- 每份文档的 `project.json`（最终 model + motion 计划）、`slide-XX.png`（每页末帧）、`replay.html`（内嵌视频 + 章节导航）、`preview.gif`（前 21 秒预览）放在 `<输出目录>/PPT/`、`<输出目录>/EXCEL/`、`<输出目录>/WORD/`。
- 结果 JSON 写入 `<输出目录>/_cinematic_result.json`，字段：`status`、`video_path`、`video_paths`、`video_bytes`、`width`、`height`、`fps`、`seconds_per_page`、`pages`、`documents`、`workers`、`duration_seconds`、`opened_foreground`、`errors`、`manifests`、`output_dir`、`artifacts`；`documents` 每项含 `doc_type/label/title/pages/video_path/artifacts`。
- 依赖：Pillow（源引擎绘图）与 ffmpeg（编码、GIF）；ffmpeg 依次查找 `CINEMATIC_FFMPEG`、PATH、`E:\deepseek插件\.dsh\.dsh-wallpaper-engine\ffmpeg\ffmpeg.exe`、`E:\deepseek工作区\video_work\ffmpeg.exe`，找不到时报告完整错误。

## 与源 skill 的对应关系

| 源 swarm-office-skill | 本阶段 |
| --- | --- |
| `scripts/plan.py` | PPT 原样复用 `compile_brief`：把解析结果编译成标题/内容/图表/要点页面 |
| `scripts/motion.py` | 原样复用：8 角色光标、点击、下拉、高亮、打字、划线、选框、汇聚等动画 |
| `scripts/player.html` | 原样复用：生成内嵌视频的 `replay.html` |
| `scripts/vendor/crew.json` | 原样复用：角色名牌与颜色 |
| `scripts/office.py`（写 PPTX/DOCX/XLSX） | **不调用**：04 只读 02 已生成的成品 |
| `scripts/run.py` | 等价替换为 `cinematic.py` 的 `generate()`：驱动 02 的 manifest → 三份成品解析 → 各自渲染视频 |
| 新增 `engine/office_ui.py` | Excel/Word 前台窗口绘制与逐格/逐段动画，复用源 `font`/`CREW`/`cursor` 与颜色体系 |
