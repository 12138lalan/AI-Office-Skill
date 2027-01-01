# Office Craft Orchestrator

一个「1 个总控 + N 个可插拔引擎」的 Office 三件套工作流 Skill：**需求澄清 → 后台生成 → 审核成品 → 前台多光标演示视频**。

## 特性

- 四段固定流水线：
  - `01-intake`：需求澄清，最多 3 个关键问题，产出 `spec.json`
  - `02-build`：用 Microsoft Office / WPS Office 的 COM 在后台生成真实 `.pptx` / `.xlsx` / `.docx`
  - `03-review`：隐藏实例独立审核，审核结果不通过则回到 02 修正
  - `04-cinematic`：读取已审核的真实成品，生成 PPT / Excel / Word 的逐页前台多光标演示视频
- 唯一最终文件生产者：`office-com`（自动优先 Microsoft Office，未安装时回落到 WPS Office）
- 外部引擎作为只读参考/规划/校验，通过 `engines/registry.json` 注册与路由
- 04 段独立，并内置 `swarm-office-skill` 的 plan / motion / player 引擎
- 支持可爱风 `cute_peach`、商务蓝 `corporate_blue` 等主题
- 视频输出为 `PPT.mp4` / `EXCEL.mp4` / `WORD.mp4`，带 8 个并行光标角色

## 目录结构

```text
.
├─ SKILL.md                      # 总控 Skill 与硬规则
├─ skills
│  ├─ 01-intake                 # 需求澄清
│  ├─ 02-build                  # COM 构建 + 引擎注册/路由
│  ├─ 03-review                 # 成品审核
│  └─ 04-cinematic              # 独立视频演示
├─ engines
│  ├─ registry.json             # 26 个引擎注册表（1 内置 + 25 外部源码）
│  ├─ sources/                  # 25 个外部引擎的完整源码副本
│  └─ README.md                 # 注册表说明
├─ examples                     # 示例 spec
├─ install.ps1                  # Windows 一键安装脚本
├─ requirements.txt
└─ README.md
```

## 环境要求

- Windows
- Microsoft Office 或 WPS Office（需支持 COM 自动化）
- Python 3.10+（可用 `install.ps1` 自动检测并安装）
- 依赖安装：

```powershell
pip install -r requirements.txt
```

## 一键安装（Windows）

在仓库根目录 PowerShell 中执行：

```powershell
powershell -ExecutionPolicy Bypass -File .\install.ps1
```

脚本会自动完成：

1. 检测本机 Python 3.10+；
2. 如果未安装或版本过低，优先用 `winget` 安装 Python 3.12；`winget` 不可用时下载 Python 官方安装包；
3. 安装 `requirements.txt` 中的依赖；权限不足时自动重试当前用户安装；
4. 调用技能自检 Microsoft Office / WPS Office COM 是否可用。

脚本会设置 `PYTHONDONTWRITEBYTECODE=1` 并以 `python -B` 运行自检，避免在技能目录生成 `__pycache__` 或 `.pyc` 缓存。

如果只想安装 Python 和依赖、不检查 Office/WPS，可追加 `-NoHostCheck`：

```powershell
powershell -ExecutionPolicy Bypass -File .\install.ps1 -NoHostCheck
```

`02-build` 与 `03-review` 需要 `pywin32`；`04-cinematic` 还需要 `Pillow`、`imageio-ffmpeg`，并建议保持已安装的 Microsoft Office / WPS Office 在 COM 可用状态。

## 快速开始

在仓库根目录执行：

```powershell
# 查看当前可用的引擎/参考来源
python skills/02-build/engine/office_cli.py engines --doc-type pptx

# 生成成品
python skills/02-build/engine/office_cli.py build --spec examples/pptx_spec.json

# 生成并审核
python skills/02-build/engine/office_cli.py run --spec examples/pptx_spec.json

# 对成果目录生成三份前台演示视频
python skills/02-build/engine/office_cli.py cinematic --dir <成果目录> --out-dir <演示目录>
```

`04-cinematic` 默认会打开前台播放器；批处理/测试可加 `--no-open`。

## 外部引擎说明

`engines/registry.json` 登记了 26 个引擎/技能：1 个内置 `office-com` 生产引擎 + 25 个外部 PPT / Word / Excel 技能源码。25 个外部源码已随仓库打包在 `engines/sources/`，下载后无需另找源码目录；也可用环境变量 `OFFICE_SKILL_SOURCE_ROOT` 覆盖。外部引擎默认只做只读参考、模板、规划与校验，不替代 `office-com` 生产最终文件。未安装的外部引擎会在路由时给出提示，但不影响内置 `04-cinematic` 的视频生产。

## 许可与致谢

- `skills/04-cinematic/engine/vendor/swarm-office-skill/` 保留了上游源码与 `LICENSE` / `THIRD_PARTY_NOTICES`。
- 其他外部引擎的许可信息登记在 `engines/registry.json` 与 `engines/README.md` 中。
