# Swarm Office Skill

把一份提纲变成可编辑的 PPT、Word 报告和多光标制作视频。写下标题、要点和数据，彩色光标就会在同一页上打字、画图、调整版式，最后退场，留下完成的幻灯片。

**[看示例输入](examples/wind.json) · [查看技能说明](SKILL.md) · [查看来源与许可](THIRD_PARTY_NOTICES.md)**

![八个彩色光标制作三页风电报告，依次完成封面、柱状图和行动清单](docs/preview.gif)

上面的示例使用虚构数据。光标按幻灯片元素和时间表进行模拟，不会移动系统鼠标、启动多个模型或接管 WPS。修改源提纲并重新生成即可同步更新各份文件。导出之后手工修改的 PPT 不会自动同步到视频。

## 快速开始

需要 Python 3.11 或更新版本和支持中文的字体。首次安装依赖需要网络，生成时在本机处理，无需 API 密钥或 Office 软件。

**Windows** 可以下载并解压[源码 ZIP](https://github.com/useroneoneone/swarm-office-skill/archive/refs/heads/main.zip)，双击 `demo.cmd`。它会在项目内创建虚拟环境、安装缺少的依赖，然后打开样例输出目录。也可以将一份 Markdown 或 JSON 文件拖到脚本上。

**命令行** 在项目目录中使用 Python 虚拟环境运行以下命令。

```sh
python -m pip install -r requirements.txt
python scripts/run.py examples/wind.json -o out/wind --gif
```

打开 `out/wind/replay.html` 就能按页跳转、调整速度、拖动进度和全屏观看。播放器已内嵌 MP4，单独复制这个 HTML 文件也能播放。

**用作智能体技能** 将整个仓库放在智能体的技能目录下，文件夹名保留为 `swarm-office-skill`。也可用支持 Agent Skills 的安装工具。

```sh
npx skills add https://github.com/useroneoneone/swarm-office-skill --skill swarm-office-skill
```

给智能体的示例请求

> 用 $swarm-office-skill 把我提供的季度运营数据整理成一份报告，保留原始单位，以八个光标演示制作过程。交付可编辑的 PPT、Word、数据表和 1080p 视频。

智能体负责把自然语言整理为提纲。命令行直接读取提纲，不调用在线模型。

## 输出文件

| 文件 | 可以做什么 |
| --- | --- |
| `slides.pptx` | 在 WPS 或 PowerPoint 中修改文字、柱条、标注、分隔线和图片。柱状图由独立形状和文字组成 |
| `report.docx` | 编辑正文、列表和原始数据表格 |
| `data.xlsx` | 修改数值和原生柱状图，只有含图表的提纲才会生成 |
| `swarm.mp4` / `replay.html` | 静音 H.264 视频与离线分章播放器 |
| `slide-*.png` / `project.json` | 检查每页最终画面、文档结构、坐标和动作时间 |
| `preview.gif` | 加 `--gif` 后额外生成，保留开头最多 21 秒 |

## 换成自己的内容

文字用 [Markdown 示例](examples/brief.md)。首个 `#` 是封面标题，接下来可写副标题。每个 `##` 开始一页，支持短段落及最多四条 `- ` 或 `* ` 要点。按 UTF-8 保存。

```sh
python scripts/run.py examples/brief.md -o out/ride --theme forest --cursors 12
```

含数据时使用 [JSON 示例](examples/wind.json)。每份提纲包含封面以及 1–40 个内容页。正文建议控制在每页 80 个汉字内。图表和要点分开放在不同页。数值需要与标签一一对应，支持 2–8 个非负数。

```json
{
  "title": "城市骑行周",
  "subtitle": "活动复盘",
  "label": "演示数据",
  "theme": "forest",
  "art": "landscape",
  "slides": [
    {
      "title": "三个站点共接待 240 人次",
      "body": "码头站的接待量最高。",
      "chart": {"unit": "人次", "labels": ["老桥", "码头", "公园"], "values": [70, 100, 70]}
    },
    {
      "title": "下一次怎么安排",
      "points": ["在码头站增派两名志愿者。", "出发前一天确认天气和补给。"]
    }
  ]
}
```

参数可组合使用。输出路径必须是新目录，防止覆盖以前的文件。

```sh
python scripts/run.py examples/wind.json -o out/hd --cursors 12 --width 1920 --fps 60 --seconds 6
python scripts/run.py examples/brief.md -o out/docs --no-video
```

| 选项 | 默认值 | 可选值 |
| --- | --- | --- |
| `--cursors` | 8 | 4–28。6–10 个更容易看清标签，较高数量会增加视觉密度 |
| `--theme` | 沿用输入，缺省为 ocean | ocean、forest、ember。JSON 中另可设 `art` 为 landscape 或 wind |
| `--seconds` | 7 | 每页 3–30 秒 |
| `--width` | 1600 | 960、1280、1600、1920。比例为 16∶9，基础画布为 1600×900 |
| `--fps` | 30 | 12、24、25、30、60 |
| `--no-video` | 关闭 | 跳过视频、网页和 GIF |
| `--no-html` | 关闭 | 保留视频，跳过内嵌播放器以节省空间 |

Windows 默认查找微软雅黑，macOS 查找苹方，Linux 建议安装 Noto Sans CJK。可设置环境变量 `SWARM_FONT` 和 `SWARM_FONT_BOLD` 指定常规和粗体字体路径。Office 中字体替换可能造成轻微排版差异。视频编码使用 imageio-ffmpeg 提供的 FFmpeg，也可设置 `IMAGEIO_FFMPEG_EXE` 指向带 libx264 的本地版本。

## 实现与测试

1. [Harness Anything](https://github.com/yb2460/harness-anything) 的 Writer、Calc 和 Impress 模块生成文档结构。用 python-docx、openpyxl 和 python-pptx 写出可编辑文件。
2. [Swarm Video Skill](https://github.com/currenttime/swarm-video-skill) 的面板动作调度与光标参数映射到幻灯片元素。回放从同一份元素坐标计算打字位置、选框、柱条和点击反馈。
3. Pillow 在本地绘制插画与动画，FFmpeg 编码并回读帧数。全流程无需启动 WPS、浏览器渲染服务或 Remotion。多光标视觉创意也受到 [Swarm Cursors](https://github.com/DhvanilPatel/swarm-cursors) 启发，绘制和运动代码独立实现。

```sh
python -m unittest discover -s tests -v
```

测试覆盖 Office 文件回读、图表数值、不同光标数量、任意帧重复渲染、输入校验、无覆盖输出和短视频编码。

[MIT](LICENSE) · [第三方署名](THIRD_PARTY_NOTICES.md)
