---
name: swarm-office-skill
description: Create editable PowerPoint slides and a Word report from a brief, Markdown outline or JSON, with an optional Excel data workbook and a synchronized multi-cursor animation. Use for requests such as 蜂群光标做 PPT、多鼠标协作演示、办公制作过程视频 or Swarm Office. This is a simulated replay, not live desktop control.
---

# Swarm Office

Use the folder containing this file as the skill root. The CLI accepts absolute paths and works from any directory. Keep user inputs and exports in the user's working directory.

1. Turn the requested content into a UTF-8 outline. Preserve supplied numbers and their units. For charts, follow [examples/wind.json](examples/wind.json). For a text-only brief use [examples/brief.md](examples/brief.md). If given just a topic, write a useful outline first. Mark invented example numbers clearly or leave them out.
2. Choose a cover and 1–40 content pages. Markdown supports one `#` title, optional subtitle, `##` sections, paragraphs and up to four `- ` bullets per page. In JSON each slide has a title and a body, points, or chart. A chart needs 2–8 short labels paired with finite nonnegative values. Give a chart its own slide, with optional body. Split dense slides when the layout check reports overflow.
3. Use Python 3.11+ with the packages from `requirements.txt`. Prefer an existing suitable interpreter or a project-local virtual environment. Chinese needs a CJK font, e.g. Microsoft YaHei or Noto Sans CJK. Set `SWARM_FONT` and optionally `SWARM_FONT_BOLD` to font paths for other systems.
4. Run `python "<skill-root>/scripts/run.py" "<outline>" -o "<new-output-folder>"`. Default video is silent, 7 seconds per slide, 8 simulated cursors, 1600×900 at 30 fps. Use `--cursors 4` to `--cursors 28`, `--seconds 3` to `--seconds 30`, or `--width 1920 --fps 60` as requested. Use `--no-video` for office-only requests. `--gif` adds a short preview.
5. Review the slide PNGs and check chart values against the input. Verify the requested files exist. Return the editable PPTX and DOCX, the XLSX when charts are present, and the MP4 or self-contained HTML when relevant. Describe the cursors as a visualization of the build. The renderer does not launch agents, edit open desktop windows or call a model.
