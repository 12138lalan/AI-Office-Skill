"""Compile one brief into Harness projects and a shared, pixel-addressable slide layout."""

from functools import lru_cache
import json
import math
import os
from pathlib import Path
import re

from PIL import ImageFont
from vendor import calc, impress, writer

W, H = 1600, 900
PALETTES = {
    "ocean": ("#10294A", "#1761DD", "#82BAFD", "#F2F7FC", "#375576"),
    "forest": ("#103C36", "#06745E", "#8ACCB1", "#F3F8F2", "#3D6158"),
    "ember": ("#3E2D24", "#B5432A", "#FFD9C2", "#FFF8EE", "#6F5B4A"),
    "cute_peach": ("#6B4357", "#D989A2", "#F8DFE9", "#FFFBFD", "#9B7B8A"),
}


@lru_cache(maxsize=256)
def font(size, bold=False):
    win = Path(os.environ.get("WINDIR", "C:/Windows")) / "Fonts"
    choices = [
        os.getenv("SWARM_FONT_BOLD") if bold else None,
        os.getenv("SWARM_FONT"),
        win / ("msyhbd.ttc" if bold else "msyh.ttc"),
        "/System/Library/Fonts/PingFang.ttc",
        "/usr/share/fonts/opentype/noto/NotoSansCJK-" + ("Bold" if bold else "Regular") + ".ttc",
        "/usr/share/fonts/truetype/dejavu/DejaVuSans" + ("-Bold" if bold else "") + ".ttf",
    ]
    for path in choices:
        if path and Path(path).is_file():
            return ImageFont.truetype(str(path), size)
    raise ValueError("Set SWARM_FONT to a local TTF/OTF/TTC file.")


def clean(value, name, limit, required=True):
    if not isinstance(value, str) or re.search(
        r"[\x00-\x08\x0b\x0c\x0e-\x1f\ud800-\udfff\ufffe\uffff]", value
    ):
        raise ValueError(f"{name} 必须为有效文本")
    text = " ".join(value.split())
    if (required and not text) or len(text) > limit:
        raise ValueError(f"{name} 为空或超过 {limit} 个字符，请精简或拆页")
    return text


def markdown(source):
    doc = {"slides": []}
    page = None
    for line in map(str.strip, source.splitlines()):
        if not line:
            continue
        if line.startswith("# "):
            if "title" in doc or page:
                raise ValueError("文档开头只允许一个 # 标题")
            doc["title"] = line[2:]
        elif line.startswith("## "):
            page = {"title": line[3:], "points": []}
            doc["slides"].append(page)
        elif page is None:
            doc["subtitle"] = (doc.get("subtitle", "") + " " + line).strip()
        elif line.startswith(("- ", "* ")):
            page["points"].append(line[2:])
        else:
            page["body"] = (page.get("body", "") + " " + line).strip()
    return doc


def resolve_photo(value, base, name="photo"):
    if value is None or value == "":
        return ""
    if not isinstance(value, str):
        raise ValueError(f"{name} 必须为图片路径文本")
    path = Path(value)
    if not path.is_absolute():
        path = (base / path).resolve()
    if not path.is_file():
        raise ValueError(f"找不到图片文件: {value}")
    return str(path)


def read_brief(path):
    source = path.read_text(encoding="utf-8-sig")
    base = path.resolve().parent
    doc = markdown(source) if path.suffix.lower() in (".md", ".markdown") else json.loads(source)
    if not isinstance(doc, dict):
        raise ValueError("需要 JSON 对象或 Markdown 提纲")
    doc["title"] = clean(doc.get("title"), "title", 52)
    doc["subtitle"] = clean(doc.get("subtitle", ""), "subtitle", 90, False)
    doc["label"] = clean(doc.get("label", "SWARM OFFICE"), "label", 40)
    doc["photo"] = resolve_photo(doc.get("photo"), base, "photo")
    if doc.setdefault("theme", "ocean") not in PALETTES:
        raise ValueError("theme 请选择 ocean / forest / ember")
    if doc.setdefault("art", "landscape") not in ("landscape", "wind"):
        raise ValueError("art 请选择 landscape / wind")
    if not isinstance(doc.get("slides"), list) or not 1 <= len(doc["slides"]) <= 40:
        raise ValueError("请提供 1 到 40 个内容页")
    for i, s in enumerate(doc["slides"], 1):
        if not isinstance(s, dict):
            raise ValueError(f"第 {i} 个内容页必须为对象")
        s["title"] = clean(s.get("title"), f"slides[{i - 1}].title", 52)
        s["photo"] = resolve_photo(s.get("photo"), base, f"slides[{i - 1}].photo")
        s["body"] = clean(s.get("body", ""), "body", 160, False)
        points = s.setdefault("points", [])
        if not isinstance(points, list) or len(points) > 4:
            raise ValueError("每页最多四条要点")
        s["points"] = [clean(p, "point", 75) for p in points]
        if "chart" in s:
            if points:
                raise ValueError("请将图表和要点拆成两页")
            chart = s["chart"]
            if not isinstance(chart, dict):
                raise ValueError("chart 必须为对象")
            labels, values = chart.get("labels"), chart.get("values")
            if (
                not isinstance(labels, list)
                or not isinstance(values, list)
                or not 2 <= len(labels) == len(values) <= 8
            ):
                raise ValueError("图表需要 2–8 对标签和数值")
            chart["labels"] = [clean(v, "chart label", 9) for v in labels]
            chart["unit"] = clean(chart.get("unit", ""), "unit", 16, False)
            if any(
                type(v) not in (int, float)
                or not 0 <= v <= 99999999
                or not math.isfinite(v)
                or len(str(v)) > 10
                for v in values
            ):
                raise ValueError("柱状图要求非负有限数字，最长 10 字符，最大 99999999")
        elif not points and not s["body"]:
            raise ValueError("内容页请填写 body、points 或 chart")
    return doc


def wrap(text, width, height, size, bold, minimum=18):
    """Greedy word/character wrap, failing before export if the slide is too dense."""
    tokens = re.findall(r"[a-zA-Z0-9.,+%:/_-]+|.", text)
    for n in list(range(size, minimum, -2)) + [minimum]:
        face = font(n, bold)
        lines, line = [], ""
        for token in tokens:
            if line and face.getlength(line + token) > width * 0.96:
                lines.append(line.rstrip())
                line = ""
            line += token if line else token.lstrip()
        if line:
            lines.append(line)
        if len(lines) * n * 1.29 <= height and all(face.getlength(v) <= width * 0.98 for v in lines):
            return lines, n
    raise ValueError(f"内容放不下，请精简或拆页（{text[:20]}…）")


def compile_brief(doc):
    deck, report, book = {"type": "impress"}, {"type": "writer"}, {"type": "calc"}
    ink, blue, light, paper, muted = PALETTES[doc["theme"]]
    writer.add_heading(report, doc["title"])
    if doc["subtitle"]:
        writer.add_paragraph(report, doc["subtitle"])
    pages = [dict(title=doc["title"], body=doc["subtitle"])] + doc["slides"]
    for i, page in enumerate(pages):
        slide = impress.add_slide(deck, page["title"], page["body"])
        slide["bg"] = paper if not i else "#FFFFFF"

        def element(kind, rect, name, **opts):
            el = impress.add_slide_element(
                deck, i, kind, opts.get("text", ""), *[f"{v}px" for v in rect]
            )
            el.update(name=name, rect=rect, **opts)
            return el

        def txt(name, value, rect, size, color=ink, bold=False, align="left", minimum=18):
            if value:
                lines, actual = wrap(value, rect[2], rect[3], size, bold, minimum)
                element(
                    "text_box",
                    rect,
                    name,
                    text=value,
                    lines=lines,
                    size=actual,
                    color=color,
                    bold=bold,
                    align=align,
                )

        def rect(name, x, y, w, h, color):
            element("shape", (x, y, w, h), name, color=color)

        rect("mark", 90, 79, 13, 30, blue)
        txt("label", doc["label"], (121, 66, 765, 56), 24, blue, True)
        if not i:
            if doc.get("photo"):
                element("image", (916, 0, 684, H), "art", src=doc["photo"])
            else:
                element("image", (916, 0, 684, H), "art")
            txt("title", page["title"], (84, 217, 806, 272), 111, ink, True, minimum=38)
            txt("body", page["body"], (93, 518, 756, 150), 37, muted, minimum=24)
            rect("rule", 93, 748, 718, 2, light)
            txt("index", f"01   /   {len(pages):02}", (93, 774, 255, 55), 24, blue, True)
            continue

        writer.add_heading(report, page["title"], level=2)
        if page["body"]:
            writer.add_paragraph(report, page["body"])
        txt("index", f"{i + 1:02}   /   {len(pages):02}", (1260, 67, 248, 54), 24, blue, True, "right")
        txt("title", page["title"], (85, 140, 1430, 117), 71, ink, True, minimum=30)
        if "chart" in page:
            ch = page["chart"]
            txt("body", page["body"], (91, 266, 1420, 109), 31, muted, minimum=20)
            txt("unit", ch["unit"], (93, 383, 600, 44), 23, blue, True)
            rect("rule", 92, 758, 1415, 2, light)
            cells = [["项目", ch["unit"] or "数值"]] + [
                list(pair) for pair in zip(ch["labels"], ch["values"])
            ]
            writer.add_table(report, len(cells), 2, cells)
            sheet = calc.add_sheet(book, f"Data {i:02}")
            sheet["title"] = page["title"]
            for row, pair in enumerate(cells, 1):
                for col, val in zip("AB", pair):
                    calc.set_cell(book, col + str(row), val, sheet=len(book["sheets"]) - 1)
            gap = 1415 / len(ch["values"])
            for j, (label, val) in enumerate(cells[1:]):
                x = round(92 + j * gap)
                height = round(val / (max(ch["values"]) or 1) * 274)
                width = round(gap * 0.55)
                if height:
                    rect(
                        f"bar-{j}",
                        round(x + (gap - width) / 2),
                        758 - height,
                        width,
                        height,
                        blue if val == max(ch["values"]) else light,
                    )
                txt(f"value-{j}", str(val), (x, 700 - height, round(gap), 52), 31, ink, True, "center")
                txt(f"tick-{j}", label, (x, 769, round(gap), 78), 25, muted, False, "center")
        elif page["points"]:
            writer.add_list(report, page["points"])
            photo = page.get("photo")
            if photo:
                txt("body", page["body"], (91, 258, 860, 110), 31, muted, minimum=20)
                element("image", (1010, 262, 505, 520), "art", src=photo)
                step = 380 // len(page["points"])
                for j, point in enumerate(page["points"]):
                    y = 400 + step * j
                    rect(f"rule-{j}", 92, y, 880, 2, light)
                    txt(f"no-{j}", f"{j + 1:02}", (93, y + 4, 120, step - 8), 38, blue, True)
                    txt(f"item-{j}", point, (234, y + 4, 720, step - 8), 35, ink, minimum=23)
            else:
                txt("body", page["body"], (91, 263, 1417, 108), 32, muted, minimum=20)
                step = 454 // len(page["points"])
                for j, point in enumerate(page["points"]):
                    y = 381 + step * j
                    rect(f"rule-{j}", 92, y, 1415, 2, light)
                    txt(f"no-{j}", f"{j + 1:02}", (93, y + 4, 120, step - 8), 38, blue, True)
                    txt(f"item-{j}", point, (234, y + 4, 1273, step - 8), 35, ink, minimum=23)
        else:
            txt("body", page["body"], (91, 320, 810, 463), 50, muted, minimum=25)
            if page.get("photo"):
                element("image", (976, 283, 532, 530), "art", src=page["photo"])
            else:
                element("image", (976, 283, 532, 530), "art")
    return {"deck": deck, "report": report, "book": book, "theme": doc["theme"], "art": doc["art"]}
