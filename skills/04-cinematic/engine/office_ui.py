#!/usr/bin/env python
"""Foreground Office-app simulations for stage 04.

The PPT pages keep using the vendored ``plan.py`` / ``motion.py`` engine.
Excel and Word get their own app-like surfaces here:

* Excel: workbook grid, name box + formula bar, sheet tabs, cells typed one by
  one, chart insertion, picture insertion.
* Word : landscape editor window, ribbon, white page with header/footer,
  paragraphs / bullets / tables typed in order and pictures inserted.

The 8 named cursors come from the same vendored ``motion`` module, so the
visual language stays consistent with the source skill.
"""

from __future__ import annotations

import io
import math
import re
import zipfile
from functools import lru_cache

from PIL import Image, ImageDraw

from plan import W, H, font
from motion import CREW, ROLES, COLORS, cursor, home_position, between, ease

# ── shared palette / helpers ────────────────────────────────────────────────

INK = "#1B2A3A"
MUTED = "#6B7A8C"
LINE = "#D7DDE5"
WHITE = "#FFFFFF"
EXCEL_GREEN = "#217346"
EXCEL_LIGHT = "#E8F3EC"
WORD_BLUE = "#2B579A"
WORD_LIGHT = "#E8EEF7"
WORKSPACE = "#E7E9EC"


def _font(size, bold=False):
    return font(max(8, round(size)), bold)


def _wrap(text, face, max_width):
    """Character wrap that keeps Latin words together when possible."""
    text = str(text or "")
    lines = []
    for para in text.split("\n"):
        if not para:
            lines.append("")
            continue
        current = ""
        token = ""

        def flush_token():
            nonlocal current, token
            if not token:
                return
            if face.getlength(current + token) <= max_width:
                current += token
            else:
                if current:
                    lines.append(current)
                current = ""
                while token and face.getlength(token) > max_width:
                    cut = len(token)
                    while cut > 1 and face.getlength(token[:cut]) > max_width:
                        cut -= 1
                    lines.append(token[:cut])
                    token = token[cut:]
                current = token
            token = ""

        for ch in para:
            if ch.isascii() and (ch.isalnum() or ch in "._-/%"):
                token += ch
                continue
            flush_token()
            if face.getlength(current + ch) <= max_width or (
                ch in "，。、；：！？）》】」』%,.!?;:)" and current
            ):
                current += ch
            else:
                if current:
                    lines.append(current)
                current = ch
        flush_token()
        if current:
            lines.append(current)
    return lines or [""]


def _fit(text, face, max_width, ellipsis="…"):
    text = str(text or "")
    if face.getlength(text) <= max_width:
        return text
    cut = len(text)
    while cut > 0 and face.getlength(text[:cut] + ellipsis) > max_width:
        cut -= 1
    return text[:cut] + ellipsis if cut else ""


def _blend_rect(im, box, color, alpha):
    x0, y0, x1, y1 = [int(round(v)) for v in box]
    x0, y0 = max(0, x0), max(0, y0)
    x1, y1 = min(W, x1), min(H, y1)
    if x1 <= x0 or y1 <= y0:
        return
    overlay = Image.new("RGBA", (x1 - x0, y1 - y0), color)
    overlay.putalpha(alpha)
    im.paste(overlay, (x0, y0), overlay)


def _outline_rect(d, rect, color, handles=True, width=2):
    x, y, w, h = [int(round(v)) for v in rect]
    d.rectangle((x, y, x + w, y + h), outline=color, width=width)
    if handles:
        for a in (x, x + w):
            for b in (y, y + h):
                d.rectangle((a - 4, b - 4, a + 4, b + 4), fill=WHITE, outline=color, width=2)


def _bubble(im, d, x, y, text, color):
    face = _font(14, True)
    width = round(face.getlength(text)) + 24
    x = int(max(8, min(W - width - 8, x)))
    y = int(max(8, min(H - 44, y)))
    d.rounded_rectangle((x, y, x + width, y + 28), radius=8, fill=color)
    d.text((x + width / 2, y + 14), text, font=face, fill=WHITE, anchor="mm")


@lru_cache(maxsize=64)
def _image_size(path, member):
    try:
        with zipfile.ZipFile(path) as z:
            img = Image.open(io.BytesIO(z.read(member)))
            return img.size
    except Exception:
        return (4, 3)


@lru_cache(maxsize=24)
def _image_asset(path, member, width, height):
    try:
        with zipfile.ZipFile(path) as z:
            img = Image.open(io.BytesIO(z.read(member))).convert("RGBA")
        img.thumbnail((max(1, int(width)), max(1, int(height))), Image.Resampling.LANCZOS)
        return img
    except Exception:
        fallback = Image.new("RGBA", (max(1, int(width)), max(1, int(height))), (238, 241, 245, 255))
        dd = ImageDraw.Draw(fallback)
        dd.rectangle((0, 0, fallback.width - 1, fallback.height - 1), outline="#C8D0DA")
        dd.text((fallback.width / 2, fallback.height / 2), "图片", font=_font(20), fill=MUTED, anchor="mm")
        return fallback


def _chart_asset(title, labels, values, unit, width, height):
    key = (str(title), tuple(labels), tuple(values), str(unit), int(width), int(height))
    return _chart_image(*key)


@lru_cache(maxsize=16)
def _chart_image(title, labels, values, unit, width, height):
    img = Image.new("RGBA", (width, height), (0, 0, 0, 0))
    d = ImageDraw.Draw(img)
    d.rounded_rectangle((0, 0, width - 1, height - 1), radius=10, fill=WHITE, outline="#C9D2DE")
    title_face = _font(22, True)
    title_lines = _wrap(title or "图表", title_face, width - 48)[:2]
    ty = 18
    for line in title_lines:
        d.text((width / 2, ty), line, font=title_face, fill=INK, anchor="ma")
        ty += 30
    plot_left, plot_right, plot_top, plot_bottom = 74, width - 32, max(88, ty + 12), height - 62
    plot_w, plot_h = plot_right - plot_left, max(40, plot_bottom - plot_top)
    d.line((plot_left, plot_bottom, plot_right, plot_bottom), fill="#A9B4C2", width=2)
    if not values:
        d.text((width / 2, height / 2), "无图表数据", font=_font(20), fill=MUTED, anchor="mm")
        return img
    maximum = max(float(v) for v in values) or 1.0
    ticks = 4
    for k in range(ticks + 1):
        val = maximum * k / ticks
        yy = plot_bottom - plot_h * k / ticks
        d.line((plot_left, yy, plot_right, yy), fill="#E8ECF1", width=1)
        d.text((plot_left - 10, yy), f"{val:,.0f}", font=_font(13), fill=MUTED, anchor="rm")
    if unit:
        d.text((plot_left, plot_top - 22), str(unit), font=_font(14, True), fill=MUTED, anchor="lm")
    count = len(values)
    slot = plot_w / max(1, count)
    bar_w = max(18, min(82, slot * 0.55))
    label_face = _font(15)
    value_face = _font(15, True)
    for i, (label, value) in enumerate(zip(labels, values)):
        v = float(value)
        bh = plot_h * max(0.0, v) / maximum
        x = plot_left + slot * i + (slot - bar_w) / 2
        y = plot_bottom - bh
        color = "#2F5D8C" if i == 0 else "#9BBAD8"
        d.rectangle((x, y, x + bar_w, plot_bottom), fill=color)
        d.text((x + bar_w / 2, y - 8), f"{v:,.0f}", font=value_face, fill=INK, anchor="mb")
        d.text((x + bar_w / 2, plot_bottom + 12), _fit(str(label), label_face, slot - 4), font=label_face, fill=INK, anchor="ma")
    return img


# ── Word ────────────────────────────────────────────────────────────────────

WORD_BASE = {
    "eyebrow": 18,
    "title": 56,
    "subtitle": 26,
    "meta": 17,
    "heading": 32,
    "para": 21,
    "bullet": 21,
}
TEXT_KINDS = set(WORD_BASE)
WORD_PAGE = (240, 168, 1120, 686)


def _word_layout(page, total_pages=1):
    blocks = page.get("blocks") or []
    cover = page.get("mode") == "cover"
    px, py, pw, ph = WORD_PAGE
    content_x = px + 64
    content_y = py + 64
    content_w = pw - 128
    content_h = ph - 64 - 54
    has_image = any(b.get("kind") == "image" for b in blocks)

    best = None
    for scale in (1.0, 0.94, 0.88, 0.82, 0.76, 0.70, 0.64):
        text_w = content_w if cover or not has_image else content_w - 416
        table_w = min(560, content_w) if cover else min(text_w, 980)
        rel = []
        y = 0
        image_no = 0
        for i, b in enumerate(blocks):
            kind = b.get("kind", "para")
            gap_before = 0
            gap_after = 8
            if cover:
                gap_before = {"table": 4, "meta": 2}.get(kind, 0)
                gap_after = {"eyebrow": 8, "title": 8, "subtitle": 18, "table": 14, "meta": 6}.get(kind, 8)
            else:
                gap_before = {"table": 12, "image": 12}.get(kind, 0)
                gap_after = {"heading": 14, "para": 8, "bullet": 4, "table": 8, "image": 8}.get(kind, 8)

            if kind in TEXT_KINDS or kind in ("heading", "para", "bullet", "meta", "eyebrow", "title", "subtitle"):
                size = max(11, round(WORD_BASE.get(kind, 20) * scale))
                bold = kind in ("title", "heading", "eyebrow") or bool(b.get("bold"))
                face = _font(size, bold)
                x_off = 24 if kind == "bullet" else 0
                max_w = (content_w if cover else text_w) - x_off
                lines = _wrap(str(b.get("text") or ""), face, max_w)
                lh = round(size * (1.35 if kind in ("title", "heading") else 1.55))
                h = max(lh, len(lines) * lh)
                rel.append(
                    dict(
                        idx=i,
                        kind=kind,
                        size=size,
                        face=face,
                        lines=lines,
                        lh=lh,
                        gap_before=gap_before,
                        gap_after=gap_after,
                        h=h,
                        x_off=x_off,
                        text=str(b.get("text") or ""),
                        rect=None,
                        word_w=max_w,
                        bold=bold,
                    )
                )
                y += gap_before + h + gap_after
            elif kind == "table":
                rows = b.get("rows") or []
                size = max(11, round((16 if cover else 17) * scale))
                row_h = max(24, round((34 if cover else 40) * scale))
                h = len(rows) * row_h
                rel.append(
                    dict(
                        idx=i,
                        kind=kind,
                        rows=rows,
                        row_h=row_h,
                        table_w=table_w,
                        h=h,
                        gap_before=gap_before,
                        gap_after=gap_after,
                        size=size,
                        rect=None,
                        word_w=table_w,
                    )
                )
                y += gap_before + h + gap_after
            elif kind == "image":
                member = b.get("member") or ""
                doc = b.get("doc") or ""
                iw, ih = _image_size(doc, member) if member else (4, 3)
                box_w = content_w if cover else 380
                box_h = round(box_w * ih / max(1, iw))
                box_h = min(box_h, content_h - 110)
                rel.append(
                    dict(
                        idx=i,
                        kind=kind,
                        member=member,
                        doc=doc,
                        box=(box_w, box_h),
                        image_no=image_no,
                        gap_before=gap_before,
                        gap_after=gap_after,
                        h=0,
                        rect=None,
                    )
                )
                image_no += 1
            else:
                rel.append(dict(idx=i, kind=kind, h=0, gap_before=0, gap_after=0, rect=None))

        if cover:
            total_h = sum(b["h"] + b["gap_before"] + b["gap_after"] for b in rel)
        else:
            total_h = sum(b["h"] + b["gap_before"] + b["gap_after"] for b in rel if b["kind"] != "image")
        if total_h <= content_h or scale == 0.64:
            best = (scale, rel, total_h)
            break

    scale, rel, total_h = best
    cover = page.get("mode") == "cover"
    y = content_y + (max(0, (content_h - total_h) // 2) if cover else 0)
    image_top = content_y + 56
    image_index = 0
    for b in rel:
        kind = b["kind"]
        y += b["gap_before"]
        if kind == "image":
            box_w, box_h = b["box"]
            x = content_x if cover else content_x + content_w - box_w
            b["rect"] = (x, image_top, box_w, box_h)
            image_top += box_h + 28
            image_index += 1
            continue
        if kind == "table":
            w = b["table_w"]
            x = content_x + (content_w - w) // 2 if cover else content_x
            b["rect"] = (x, y, w, b["h"])
        elif kind in TEXT_KINDS or kind in ("heading", "para", "bullet", "meta", "eyebrow", "title", "subtitle"):
            w = b["word_w"] + b["x_off"]
            x = content_x
            if cover:
                w = content_w
                x = content_x
            b["rect"] = (x, y, w, b["h"])
        y += b["h"] + b["gap_after"]

    # Build line positions for text blocks.
    for b in rel:
        kind = b["kind"]
        if kind not in TEXT_KINDS and kind not in ("heading", "para", "bullet", "meta", "eyebrow", "title", "subtitle"):
            continue
        x, top, w, h = b["rect"]
        lines = []
        ly = top
        for line in b["lines"]:
            face = b["face"]
            width = face.getlength(line)
            if cover:
                lx = x + (w - width) / 2
            elif b["kind"] == "bullet":
                lx = x + b["x_off"]
            else:
                lx = x
            lines.append(dict(text=line, x=lx, y=ly, font=face, width=width))
            ly += b["lh"]
        b["lines"] = lines
        b["text_color"] = {
            "title": "#1F2937",
            "heading": "#16324F",
            "subtitle": "#596579",
            "meta": "#75808E",
            "eyebrow": WORD_BLUE,
            "bullet": "#2B3440",
        }.get(kind, "#2B3440")
        if b["kind"] == "title":
            b["text_color"] = "#1F2937"

    word_count = sum(len(str(b.get("text") or "")) for b in blocks)
    return {"blocks": rel, "scale": scale, "content": (content_x, content_y, content_w, content_h), "word_count": word_count}


def _word_text(im, d, b, amount):
    if amount <= 0:
        return
    text = b.get("text") or ""
    chars_total = len(text)
    remaining = int(chars_total * min(1.0, amount) + 0.0001)
    if remaining <= 0:
        return
    if b["kind"] == "bullet":
        bullet_x = b["rect"][0]
        d.text((bullet_x, b["lines"][0]["y"]), "•", font=_font(b["size"], True), fill=b["text_color"], anchor="la")
    for line in b["lines"]:
        if remaining <= 0:
            break
        visible = line["text"][:remaining]
        if visible:
            d.text((line["x"], line["y"]), visible, font=line["font"], fill=b["text_color"], anchor="la")
        remaining -= len(line["text"])


def _button_caret(b, amount):
    lines = b.get("lines") or []
    if not lines:
        return (b["rect"][0], b["rect"][1])
    text = b.get("text") or ""
    remaining = max(0, min(len(text), int(len(text) * min(1.0, amount))))
    for line in lines:
        length = len(line["text"])
        if remaining <= length:
            visible = line["text"][:remaining]
            return (line["x"] + line["font"].getlength(visible), line["y"])
        remaining -= length
    last = lines[-1]
    return (last["x"] + last["width"], last["y"])


def _word_table(im, d, b, amount):
    if amount <= 0:
        return
    rows = b.get("rows") or []
    if not rows:
        return
    x, y, w, h = b["rect"]
    row_h = b["row_h"]
    cols_count = max(len(r) for r in rows)
    if cols_count == 1:
        col_widths = [w]
    elif cols_count == 2:
        col_widths = [round(w * 0.46), w - round(w * 0.46)]
    else:
        first = round(w * 0.32)
        rest = (w - first) / max(1, cols_count - 1)
        col_widths = [first] + [round(rest)] * (cols_count - 1)
    shown = max(1, int(math.ceil(len(rows) * min(1.0, amount))))
    face = _font(b["size"])
    bold_face = _font(b["size"], True)
    for ri in range(shown):
        row = rows[ri]
        yy = y + ri * row_h
        fill = WORD_LIGHT if ri == 0 else (WHITE if ri % 2 else "#F7F9FC")
        d.rectangle((x, yy, x + w, yy + row_h), fill=fill, outline=LINE)
        cx = x
        for ci, width in enumerate(col_widths):
            value = row[ci] if ci < len(row) else ""
            if ci:
                d.line((cx, yy, cx, yy + row_h), fill=LINE)
            face_i = bold_face if ri == 0 else face
            text = _fit(str(value), face_i, width - 16)
            d.text((cx + width / 2, yy + row_h / 2), text, font=face_i, fill=INK, anchor="mm")
            cx += width
    d.rectangle((x, y, x + w, y + shown * row_h), outline="#B9C3D0", width=1)


def _word_image(im, d, b, amount, active=False, color=WORD_BLUE):
    if amount <= 0:
        return
    x, y, w, h = [int(round(v)) for v in b["rect"]]
    asset = _image_asset(b.get("doc") or "", b.get("member") or "", w, h)
    if asset is None:
        return
    cut = max(1, round(asset.height * min(1.0, amount)))
    im.paste(asset.crop((0, 0, asset.width, cut)), (x, y), asset.crop((0, 0, asset.width, cut)))
    d.rectangle((x, y, x + w, y + h), outline="#C9D2DE", width=1)
    if active:
        _outline_rect(d, (x, y, w, h), color)


def _draw_word_ribbon(d, page):
    # tabs
    d.rectangle((0, 44, W, 80), fill="#F3F4F6")
    tabs = ["文件", "开始", "插入", "页面布局", "引用", "邮件", "审阅", "视图"]
    x = 26
    for i, name in enumerate(tabs):
        f = _font(16, i == 1)
        d.text((x, 62), name, font=f, fill=WORD_BLUE if i == 1 else "#3C4654", anchor="lm")
        if i == 1:
            d.rectangle((x - 14, 78, x + f.getlength(name) + 14, 80), fill=WORD_BLUE)
        x += f.getlength(name) + 42
    # ribbon body
    d.rectangle((0, 80, W, 158), fill=WHITE)
    d.line((0, 158, W, 158), fill=LINE)
    # groups
    groups = [("剪贴板", 30), ("字体", 250), ("段落", 620), ("样式", 1000), ("编辑", 1320)]
    for name, gx in groups:
        d.text((gx + 20, 146), name, font=_font(12), fill=MUTED, anchor="la")
        d.line((gx, 88, gx, 140), fill="#E4E8EE")
    # clipboard icon
    d.rounded_rectangle((40, 92, 84, 132), radius=4, fill="#F4F7FB", outline="#C9D2DE")
    d.rectangle((52, 102, 72, 122), outline=WORD_BLUE, width=2)
    d.text((92, 98), "粘贴", font=_font(14), fill=INK, anchor="la")
    # font
    d.rounded_rectangle((270, 90, 420, 116), radius=3, fill=WHITE, outline="#C9D2DE")
    d.text((280, 103), "微软雅黑", font=_font(13), fill=INK, anchor="lm")
    d.rounded_rectangle((426, 90, 476, 116), radius=3, fill=WHITE, outline="#C9D2DE")
    d.text((451, 103), "11", font=_font(13), fill=INK, anchor="mm")
    for i, letter in enumerate("BIU"):
        d.text((286 + i * 38, 130), letter, font=_font(15, True), fill=INK, anchor="lm")
    d.line((400, 90, 400, 130), fill="#E4E8EE")
    # paragraph
    for i in range(4):
        d.line((645, 96 + i * 9, 700 - i * 6, 96 + i * 9), fill="#586273", width=2)
    d.text((720, 104), "≡", font=_font(26, True), fill=INK, anchor="mm")
    d.text((760, 104), "≡", font=_font(26, True), fill=INK, anchor="mm")
    # styles boxes
    for i, label in enumerate(("正文", "标题 1", "标题 2")):
        bx = 1020 + i * 88
        d.rounded_rectangle((bx, 90, bx + 76, 132), radius=4, fill="#F8F9FB", outline="#D5DCE5")
        d.text((bx + 38, 111), label, font=_font(13), fill=INK, anchor="mm")
    # editing
    d.text((1340, 96), "查找", font=_font(13), fill=INK, anchor="la")
    d.text((1340, 118), "替换", font=_font(13), fill=INK, anchor="la")


def _draw_word_chrome(im, d, page, total_pages, page_no, word_count):
    im.paste(Image.new("RGB", (W, H), "#E7E9EC"), (0, 0))
    # title bar
    d.rectangle((0, 0, W, 44), fill=WORD_BLUE)
    d.rounded_rectangle((16, 8, 44, 36), radius=4, fill=WHITE)
    d.text((30, 22), "W", font=_font(19, True), fill=WORD_BLUE, anchor="mm")
    doc_title = page.get("doc_title") or page.get("title") or "Word 文档"
    d.text((58, 22), _fit(f"{doc_title} - Word", _font(17, True), 900), font=_font(17, True), fill=WHITE, anchor="lm")
    d.text((W - 58, 22), "—    □    ×", font=_font(18), fill="#DCE7F7", anchor="rm")
    _draw_word_ribbon(d, page)
    # page shadow + page
    px, py, pw, ph = WORD_PAGE
    d.rounded_rectangle((px + 8, py + 8, px + pw + 8, py + ph + 8), radius=3, fill="#C9CDD2")
    d.rectangle((px, py, px + pw, py + ph), fill=WHITE, outline="#C6CCD4")
    # page header / footer
    d.text((px + 64, py + 28), _fit(doc_title, _font(12), pw - 160), font=_font(12), fill="#8A94A0", anchor="lm")
    d.text((px + pw - 64, py + 28), "Word", font=_font(12), fill="#8A94A0", anchor="rm")
    d.line((px + 64, py + 44, px + pw - 64, py + 44), fill="#E4E8EE")
    d.line((px + 64, py + ph - 44, px + pw - 64, py + ph - 44), fill="#E4E8EE")
    d.text((px + pw / 2, py + ph - 26), f"第 {page_no + 1} 页 / 共 {total_pages} 页", font=_font(12), fill="#8A94A0", anchor="mm")
    # status bar
    d.rectangle((0, 862, W, 900), fill="#F3F4F6")
    d.line((0, 862, W, 862), fill=LINE)
    d.text((22, 880), f"第 {page_no + 1} 页，共 {total_pages} 页    |    字数: {word_count}    |    中文(中国)", font=_font(13), fill="#596579", anchor="lm")
    d.text((W - 220, 880), "−   100%   +", font=_font(14), fill="#596579", anchor="lm")
    d.text((W - 60, 880), "◫", font=_font(17), fill="#596579", anchor="mm")


def _word_frame(model, page_no, schedule, n):
    page = model["deck"]["slides"][page_no]
    total_pages = len(model["deck"]["slides"])
    layout = _word_layout(page, total_pages)
    im = Image.new("RGB", (W, H), "#E7E9EC")
    d = ImageDraw.Draw(im)
    _draw_word_chrome(im, d, page, total_pages, page_no, layout["word_count"])
    ops = {op["block"]: op for op in schedule["ops"] if "block" in op}
    active = next((op for op in schedule["ops"] if op["start"] <= n < op["end"]), None)
    caret_block = None
    caret_amount = 1.0
    for b in layout["blocks"]:
        op = ops.get(b["idx"])
        amount = 1.0
        if op is not None:
            if n < op["start"]:
                continue
            if n < op["end"]:
                amount = (n - op["start"]) / max(1, op["end"] - op["start"])
            else:
                amount = 1.0
        kind = b["kind"]
        if kind in TEXT_KINDS or kind in ("heading", "para", "bullet", "meta", "eyebrow", "title", "subtitle"):
            _word_text(im, d, b, amount)
            if op is not None and op["start"] <= n < op["end"]:
                caret_block = b
                caret_amount = amount
        elif kind == "table":
            _word_table(im, d, b, amount)
        elif kind == "image":
            _word_image(im, d, b, amount, active=op is active, color=(active or {}).get("color", WORD_BLUE))
    if active is not None:
        b = next((x for x in layout["blocks"] if x["idx"] == active.get("block")), None)
        if b is not None and b["kind"] in ("table", "image"):
            _outline_rect(d, b["rect"], active.get("color", WORD_BLUE))
            _bubble(im, d, b["rect"][0], b["rect"][1] - 36, "插入图表" if b["kind"] == "table" else "插入图片", active.get("color", WORD_BLUE))
    if caret_block is not None:
        cx, cy = _button_caret(caret_block, caret_amount)
        size = caret_block.get("size", 20)
        d.line((cx, cy + 2, cx, cy + size + 2), fill=WORD_BLUE, width=2)
    _draw_cursors(im, d, page_no, schedule, n)
    return im


# ── Excel ───────────────────────────────────────────────────────────────────

EXCEL_GRID = (72, 196, 1506, 642)


def _excel_geom(page):
    ui = page.get("ui") or {}
    view_rows = int(ui.get("view_rows") or 1)
    view_cols = int(ui.get("view_cols") or 1)
    col_widths = list(ui.get("col_widths") or [8.43] * view_cols)
    row_heights = list(ui.get("row_heights") or [15.0] * view_rows)
    while len(col_widths) < view_cols:
        col_widths.append(8.43)
    while len(row_heights) < view_rows:
        row_heights.append(15.0)
    grid_x, grid_y, grid_w, grid_h = EXCEL_GRID
    total_chars = sum(max(1.0, float(x)) for x in col_widths[:view_cols]) or 1.0
    col_scale = grid_w / (total_chars * 7.4)
    total_pt = sum(max(1.0, float(x)) for x in row_heights[:view_rows]) or 1.0
    row_scale = grid_h / (total_pt * 96 / 72)
    col_x = {}
    col_px = {}
    x = grid_x
    for c in range(1, view_cols + 1):
        w = max(24, round(float(col_widths[c - 1]) * 7.4 * col_scale))
        col_x[c] = x
        col_px[c] = w
        x += w
    row_y = {}
    row_px = {}
    y = grid_y
    for r in range(1, view_rows + 1):
        h = max(18, round(float(row_heights[r - 1]) * 96 / 72 * row_scale))
        row_y[r] = y
        row_px[r] = h
        y += h
    cells = []
    for cell in ui.get("cells") or []:
        r = int(cell.get("r") or 0)
        c = int(cell.get("c") or 0)
        if r < 1 or c < 1 or r > view_rows or c > view_cols:
            continue
        r2, c2 = r, c
        span = cell.get("span")
        if span:
            r2, c2 = int(span[0]), int(span[1])
        r2 = min(r2, view_rows)
        c2 = min(c2, view_cols)
        x0 = col_x.get(c, grid_x)
        y0 = row_y.get(r, grid_y)
        w = sum(col_px.get(cc, 0) for cc in range(c, c2 + 1))
        h = sum(row_px.get(rr, 0) for rr in range(r, r2 + 1))
        cells.append(dict(cell, rect=(x0, y0, w, h), x=col_x, y=row_y))
    return {
        "ui": ui,
        "view_rows": view_rows,
        "view_cols": view_cols,
        "col_x": col_x,
        "col_px": col_px,
        "row_y": row_y,
        "row_px": row_px,
        "cells": cells,
        "col_scale": col_scale,
        "row_scale": row_scale,
        "grid": EXCEL_GRID,
        "merges": ui.get("merges") or [],
    }


def _excel_range_rect(geo, rng):
    match = re.match(r"([A-Z]+)(\d+)(?::([A-Z]+)(\d+))?", str(rng or "A1").upper())
    if not match:
        return None
    def cn(letters):
        value = 0
        for ch in letters:
            value = value * 26 + ord(ch) - 64
        return value
    c1, r1 = cn(match.group(1)), int(match.group(2))
    c2 = cn(match.group(3)) if match.group(3) else c1
    r2 = int(match.group(4)) if match.group(4) else r1
    c1, c2 = sorted((max(1, min(geo["view_cols"], c1)), max(1, min(geo["view_cols"], c2))))
    r1, r2 = sorted((max(1, min(geo["view_rows"], r1)), max(1, min(geo["view_rows"], r2))))
    x = geo["col_x"].get(c1, EXCEL_GRID[0])
    y = geo["row_y"].get(r1, EXCEL_GRID[1])
    x2 = geo["col_x"].get(c2, EXCEL_GRID[0]) + geo["col_px"].get(c2, 40)
    y2 = geo["row_y"].get(r2, EXCEL_GRID[1]) + geo["row_px"].get(r2, 20)
    return (x, y, x2 - x, y2 - y)


def _draw_excel_chrome(im, d, page, geo):
    ui = geo["ui"]
    im.paste(Image.new("RGB", (W, H), "#F3F4F6"), (0, 0))
    # title bar
    d.rectangle((0, 0, W, 36), fill=EXCEL_GREEN)
    d.rounded_rectangle((14, 5, 46, 31), radius=4, fill=WHITE)
    d.text((30, 18), "X", font=_font(19, True), fill=EXCEL_GREEN, anchor="mm")
    filename = ui.get("filename") or "工作簿.xlsx"
    d.text((58, 18), _fit(f"{filename} - Excel", _font(17, True), 900), font=_font(17, True), fill=WHITE, anchor="lm")
    d.text((W - 58, 18), "—    □    ×", font=_font(18), fill="#D8F0E2", anchor="rm")
    # tabs
    d.rectangle((0, 36, W, 70), fill="#F3F4F6")
    tabs = ["文件", "开始", "插入", "页面布局", "公式", "数据", "审阅", "视图", "帮助"]
    x = 22
    for i, name in enumerate(tabs):
        f = _font(15, i == 1)
        d.text((x, 53), name, font=f, fill=EXCEL_GREEN if i == 1 else "#4A5565", anchor="lm")
        if i == 1:
            d.rectangle((x - 12, 68, x + f.getlength(name) + 12, 70), fill=EXCEL_GREEN)
        x += f.getlength(name) + 38
    # ribbon
    d.rectangle((0, 70, W, 138), fill=WHITE)
    d.line((0, 138, W, 138), fill=LINE)
    groups = [("剪贴板", 24), ("字体", 210), ("对齐方式", 570), ("数字", 910), ("样式", 1170), ("单元格", 1410)]
    for name, gx in groups:
        d.text((gx + 18, 128), name, font=_font(11), fill=MUTED, anchor="la")
        d.line((gx, 78, gx, 122), fill="#E4E8EE")
    d.rounded_rectangle((34, 82, 74, 120), radius=3, fill="#F4F7FB", outline="#C9D2DE")
    d.text((82, 88), "粘贴", font=_font(13), fill=INK, anchor="la")
    d.rounded_rectangle((230, 80, 360, 106), radius=3, fill=WHITE, outline="#C9D2DE")
    d.text((240, 93), "等线", font=_font(13), fill=INK, anchor="lm")
    d.rounded_rectangle((366, 80, 414, 106), radius=3, fill=WHITE, outline="#C9D2DE")
    d.text((390, 93), "11", font=_font(13), fill=INK, anchor="mm")
    for i, letter in enumerate("BIU"):
        d.text((240 + i * 38, 118), letter, font=_font(14, True), fill=INK, anchor="lm")
    for i in range(4):
        d.line((596, 86 + i * 8, 650 - i * 5, 86 + i * 8), fill="#586273", width=2)
    d.text((666, 96), "≡", font=_font(24, True), fill=INK, anchor="mm")
    d.text((940, 94), "¥   %   ,", font=_font(15, True), fill=INK, anchor="lm")
    d.rounded_rectangle((1190, 84, 1270, 116), radius=3, fill="#F8F9FB", outline="#D5DCE5")
    d.text((1230, 100), "常规", font=_font(13), fill=INK, anchor="mm")
    d.text((1430, 94), "插入  删除  格式", font=_font(13), fill=INK, anchor="lm")
    # formula bar background
    d.rectangle((0, 138, W, 170), fill="#F7F8FA")
    d.line((0, 170, W, 170), fill=LINE)
    d.rounded_rectangle((16, 144, 126, 164), radius=3, fill=WHITE, outline="#C9D2DE")
    d.text((132, 154), "fx", font=_font(15, True), fill="#596579", anchor="lm")
    # grid background
    d.rectangle((0, 170, W, 838), fill=WHITE)
    # col headers
    d.rectangle((18, 170, 72, 196), fill="#F3F4F6")
    d.rectangle((72, 170, 1578, 196), fill="#F3F4F6")
    d.line((18, 196, 1578, 196), fill="#C9D2DE")
    for c in range(1, geo["view_cols"] + 1):
        x = geo["col_x"][c]
        w = geo["col_px"][c]
        d.line((x, 170, x, 838), fill="#D5DBE3")
        d.text((x + w / 2, 183), _num_col(c), font=_font(13, True), fill="#536171", anchor="mm")
    d.line((72, 170, 72, 838), fill="#C9D2DE")
    for r in range(1, geo["view_rows"] + 1):
        y = geo["row_y"][r]
        h = geo["row_px"][r]
        d.line((18, y, 1578, y), fill="#D5DBE3")
        d.text((45, y + h / 2), str(r), font=_font(13), fill="#536171", anchor="mm")
    # cell fills + grid lines
    for cell in geo["cells"]:
        x, y, w, h = cell["rect"]
        fill = cell.get("fill") or WHITE
        if fill.lower() not in ("#ffffff", "#fff", "white"):
            d.rectangle((x, y, x + w, y + h), fill=fill)
    # merges clear + borders
    for merge in geo["merges"]:
        r1, c1, r2, c2 = [int(v) for v in merge]
        r1, c1 = max(1, r1), max(1, c1)
        r2, c2 = min(geo["view_rows"], r2), min(geo["view_cols"], c2)
        if r2 < r1 or c2 < c1:
            continue
        x = geo["col_x"].get(c1, EXCEL_GRID[0])
        y = geo["row_y"].get(r1, EXCEL_GRID[1])
        w = sum(geo["col_px"].get(cc, 0) for cc in range(c1, c2 + 1))
        h = sum(geo["row_px"].get(rr, 0) for rr in range(r1, r2 + 1))
        top = next((c for c in geo["cells"] if c.get("r") == r1 and c.get("c") == c1), None)
        fill = (top or {}).get("fill") or WHITE
        d.rectangle((x, y, x + w, y + h), fill=fill, outline="#CCD4DE")
    # sheet tabs + status bar
    d.rectangle((0, 838, W, 870), fill="#F3F4F6")
    d.line((0, 838, W, 838), fill=LINE)
    names = ui.get("sheet_names") or ["Sheet1"]
    active_index = int(ui.get("sheet_index") or 0)
    x = 72
    for i, name in enumerate(names[:8]):
        f = _font(13, i == active_index)
        w = max(86, round(f.getlength(name)) + 44)
        d.rectangle((x, 840, x + w, 870), fill=WHITE if i == active_index else "#EEF1F4")
        d.text((x + w / 2, 855), _fit(name, f, w - 16), font=f, fill=EXCEL_GREEN if i == active_index else "#4A5565", anchor="mm")
        if i == active_index:
            d.rectangle((x, 866, x + w, 870), fill=EXCEL_GREEN)
        d.line((x + w, 840, x + w, 870), fill="#D5DBE3")
        x += w
    d.text((x + 22, 855), "+", font=_font(20), fill="#596579", anchor="mm")
    d.rectangle((0, 870, W, 900), fill="#F7F8FA")
    d.line((0, 870, W, 870), fill=LINE)
    d.text((22, 885), "就绪", font=_font(13), fill="#596579", anchor="lm")
    d.text((W - 250, 885), "普通", font=_font(13), fill="#596579", anchor="lm")
    d.text((W - 170, 885), "显示比例 100%", font=_font(13), fill="#596579", anchor="lm")


def _draw_excel_formula(im, d, geo, page, n, ops, active):
    # wipe formula bar then draw current content
    d.rectangle((18, 141, 1582, 167), fill="#F7F8FA")
    d.rounded_rectangle((16, 144, 126, 164), radius=3, fill=WHITE, outline="#C9D2DE")
    d.text((132, 154), "fx", font=_font(15, True), fill="#596579", anchor="lm")
    ref, text = "", ""
    active_cell_op = next((op for op in ops if op.get("kind") == "cell" and op["start"] <= n < op["end"]), None)
    last_cell_op = None
    for op in ops:
        if op.get("kind") == "cell" and op["start"] <= n:
            last_cell_op = op
    if active_cell_op is not None:
        ref = active_cell_op.get("ref", "")
        amount = (n - active_cell_op["start"]) / max(1, active_cell_op["end"] - active_cell_op["start"])
        text = active_cell_op.get("text", "")[: int(len(active_cell_op.get("text", "")) * amount)]
    elif last_cell_op is not None:
        ref = last_cell_op.get("ref", "")
        text = last_cell_op.get("text", "")
    elif ops:
        first = ops[0]
        if first.get("kind") == "select":
            ref = first.get("range", "")
            text = "插入 → 图表 → 簇状柱形图" if first["start"] <= n else ""
        elif first.get("kind") == "chart":
            ref = "图表 1"
            text = page.get("chart", {}).get("title", "") if first["start"] <= n else ""
        elif first.get("kind") == "image":
            ref = "图片 1"
            text = "插入图片" if first["start"] <= n else ""
    d.text((26, 154), _fit(ref, _font(13), 92), font=_font(13), fill=INK, anchor="lm")
    d.text((144, 154), _fit(text, _font(14), 1380), font=_font(14), fill=INK, anchor="lm")


def _excel_cell_text(cell, amount, active=False):
    text = str(cell.get("text") or "")
    if amount <= 0:
        return ""
    if amount >= 1:
        return text
    return text[: int(len(text) * amount)]


def _draw_excel_cells(im, d, geo, schedule, n):
    ops = {op["ref"]: op for op in schedule["ops"] if op.get("kind") == "cell"}
    active = next((op for op in schedule["ops"] if op.get("kind") == "cell" and op["start"] <= n < op["end"]), None)
    # cells text
    for cell in geo["cells"]:
        op = ops.get(cell.get("ref"))
        amount = 1.0
        if op is not None:
            if n < op["start"]:
                amount = 0.0
            elif n < op["end"]:
                amount = (n - op["start"]) / max(1, op["end"] - op["start"])
            else:
                amount = 1.0
        text = _excel_cell_text(cell, amount, op is active)
        if not text:
            continue
        x, y, w, h = cell["rect"]
        size = float(cell.get("size") or 11)
        size_px = max(13, round(size * 1.333 * min(geo["row_scale"], 1.5)))
        face = _font(size_px, bool(cell.get("bold")))
        fill = cell.get("color") or INK
        align = str(cell.get("align") or "left").lower()
        max_width = w - 12
        shown = text if amount >= 1 else text
        if amount >= 1:
            shown = _fit(shown, face, max_width)
        else:
            shown = shown[: max(1, len(shown) - 0)] if face.getlength(shown) <= max_width else shown
        if align == "center":
            d.text((x + w / 2, y + h / 2), shown, font=face, fill=fill, anchor="mm")
        elif align == "right":
            d.text((x + w - 8, y + h / 2), shown, font=face, fill=fill, anchor="rm")
        else:
            d.text((x + 8, y + h / 2), shown, font=face, fill=fill, anchor="lm")
    # active cell border
    if active is not None:
        cell = next((c for c in geo["cells"] if c.get("ref") == active.get("ref")), None)
        if cell is not None:
            x, y, w, h = cell["rect"]
            d.rectangle((x, y, x + w, y + h), outline=EXCEL_GREEN, width=2)
            d.rectangle((x + w - 4, y + h - 4, x + w, y + h), fill=EXCEL_GREEN)
    return active


def _excel_chart_frame(im, d, page, schedule, n, geo):
    ops = schedule["ops"]
    select_op = next((op for op in ops if op.get("kind") == "select"), None)
    chart_op = next((op for op in ops if op.get("kind") == "chart"), None)
    if select_op is not None and n >= select_op["start"]:
        rect = _excel_range_rect(geo, select_op.get("range"))
        if rect:
            amount = min(1.0, (n - select_op["start"]) / max(1, select_op["end"] - select_op["start"]))
            x, y, w, h = rect
            w = max(1, int(w * amount))
            _blend_rect(im, (x, y, x + w, y + h), "#217346", 42)
            d.rectangle((x, y, x + w, y + h), outline=EXCEL_GREEN, width=2)
            if amount >= 1:
                _bubble(im, d, x, y - 36, "选择数据区域", "#0073B1")
    if chart_op is not None and n >= chart_op["start"]:
        amount = min(1.0, (n - chart_op["start"]) / max(1, chart_op["end"] - chart_op["start"]))
        chart = page.get("chart") or {}
        cx, cy, cw, ch = (760, 268, 760, 450)
        asset = _chart_asset(chart.get("title") or page.get("title") or "图表", chart.get("labels") or [], chart.get("values") or [], chart.get("unit") or "", cw, ch)
        cut = max(1, round(asset.height * ease(amount)))
        # shadow
        d.rounded_rectangle((cx + 8, cy + 10, cx + cw + 8, cy + ch + 10), radius=10, fill="#C5CCD5")
        part = asset.crop((0, 0, asset.width, cut))
        im.paste(part, (cx, cy), part)
        if amount < 1:
            _outline_rect(d, (cx, cy, cw, ch), (chart_op or {}).get("color", "#0073B1"))
            _bubble(im, d, cx + 8, cy - 36, "插入图表", (chart_op or {}).get("color", "#0073B1"))


def _excel_image_frame(im, d, page, schedule, n, geo):
    op = next((op for op in schedule["ops"] if op.get("kind") == "image"), None)
    if op is None or n < op["start"]:
        return
    amount = min(1.0, (n - op["start"]) / max(1, op["end"] - op["start"]))
    image = page.get("image") or {}
    cx, cy, cw, ch = (900, 250, 560, 360)
    asset = _image_asset(image.get("doc") or "", image.get("member") or "", cw, ch)
    # center preserve aspect
    if asset is not None:
        ax = cx + (cw - asset.width) // 2
        ay = cy + (ch - asset.height) // 2
        cut = max(1, round(asset.height * ease(amount)))
        part = asset.crop((0, 0, asset.width, cut))
        d.rectangle((ax + 6, ay + 8, ax + asset.width + 6, ay + asset.height + 8), fill="#C5CCD5")
        im.paste(part, (ax, ay), part)
        _outline_rect(d, (ax, ay, asset.width, max(1, cut)), (op or {}).get("color", "#0073B1"))
        if amount < 1:
            _bubble(im, d, ax + 8, ay - 36, "插入图片", (op or {}).get("color", "#0073B1"))


def _excel_frame(model, page_no, schedule, n):
    page = model["deck"]["slides"][page_no]
    geo = _excel_geom(page)
    im = Image.new("RGB", (W, H), "#F3F4F6")
    d = ImageDraw.Draw(im)
    _draw_excel_chrome(im, d, page, geo)
    active = _draw_excel_cells(im, d, geo, schedule, n)
    mode = page.get("mode")
    if mode == "chart":
        _excel_chart_frame(im, d, page, schedule, n, geo)
    elif mode == "image":
        _excel_image_frame(im, d, page, schedule, n, geo)
    _draw_excel_formula(im, d, geo, page, n, schedule["ops"], active)
    _draw_cursors(im, d, page_no, schedule, n)
    return im


# ── Cursor logic shared by Word / Excel ─────────────────────────────────────

def _workers(count):
    out = []
    for i, spec in enumerate(CREW[:count]):
        role = ROLES[i] if i < len(ROLES) else f"{i + 1:02}"
        color = COLORS[i] if i < len(COLORS) else spec["color"]
        out.append(
            dict(
                label=role,
                color=color,
                phase=spec["phase"],
                size=spec["size"],
                beat=(spec["beats"] or [i])[0] % 17,
                events=[],
                path=[],
            )
        )
    return out


def _target_fn(page, kind, layout=None, geo=None):
    def target(op, at):
        if kind == "word":
            b = next((x for x in (layout or {}).get("blocks", []) if x["idx"] == op.get("block")), None)
            if b is None:
                return (W * 0.5, H * 0.4)
            rect = b.get("rect") or (W * 0.5, H * 0.4, 1, 1)
            if op.get("kind") in TEXT_KINDS or op.get("kind") in ("heading", "para", "bullet", "meta", "eyebrow", "title", "subtitle"):
                amount = 1.0
                if at < op.get("start", 0):
                    amount = 0.0
                elif at < op.get("end", 0):
                    amount = (at - op.get("start", 0)) / max(1, op.get("end", 0) - op.get("start", 0))
                return _button_caret(b, amount)
            if op.get("kind") == "image":
                return (rect[0] + rect[2] * 0.7, rect[1] + 20)
            return (rect[0] + 40, rect[1] + 24)
        # excel
        if op.get("kind") == "cell":
            cell = next((c for c in (geo or {}).get("cells", []) if c.get("ref") == op.get("ref")), None)
            if cell is None:
                return (W * 0.5, H * 0.4)
            x, y, w, h = cell["rect"]
            return (x + w * 0.62, y + h * 0.55)
        if op.get("kind") == "select":
            rect = _excel_range_rect(geo, op.get("range"))
            if rect:
                return (rect[0] + rect[2] * 0.3, rect[1] + rect[3] * 0.35)
            return (W * 0.5, H * 0.4)
        if op.get("kind") == "chart":
            return (760 + 760 * 0.55, 268 + 40)
        if op.get("kind") == "image":
            return (900 + 560 * 0.55, 250 + 40)
        return (W * 0.5, H * 0.4)

    return target


def _draw_cursors(im, d, page_no, schedule, n):
    length = schedule["frames"]
    t = n / length
    if t >= 0.92:
        return
    page = schedule.get("page")
    kind = schedule.get("kind")
    layout = schedule.get("layout")
    geo = schedule.get("geo")
    target = _target_fn(page, kind, layout, geo)
    ops = schedule.get("ops") or []
    positions = []
    for i, worker in enumerate(schedule["workers"]):
        owned = sorted([op for op in ops if op.get("worker") == i], key=lambda op: op["start"])
        phase = worker["phase"]
        start = home_position(i, worker, 0)
        end = home_position(i, worker, 1)
        last = 0
        position = start
        pulse_at = max((op["start"] for op in owned if op["start"] <= n), default=-999)
        for op in owned:
            if n < op["start"]:
                goal = target(op, op["start"])
                z = ease((n - last) / max(1, op["start"] - last))
                position = between(position, goal, z, 50 * math.sin(phase))
                break
            if n < op["end"]:
                position = target(op, n)
                pulse_at = max(pulse_at, op["start"])
                break
            position = target(op, op["end"])
            last = op["end"]
        else:
            position = between(position, end, ease((n - last) / max(1, 0.82 * length - last)), 64 * math.cos(phase))
        if t < 0.08:
            p = 2 * math.pi * i / len(schedule["workers"]) + 0.45 + t * 6
            orbit = (W * 0.5 + math.cos(p) * W * 0.22, H * 0.46 + math.sin(p) * H * 0.28)
            position = between(orbit, position, ease(t / 0.08))
        ox, oy = position
        z = ease((t - 0.82 + worker["beat"] * 0.001) / 0.094)
        if z < 1:
            positions.append((ox, oy, worker, (n - pulse_at) / (0.31 * schedule["fps"]), z))
    used = []
    for x, y, worker, pulse, z in reversed(positions):
        if z > 0:
            x, y = between((x, y), (W * 0.5, H * 0.47), z, 45 * math.sin(worker["phase"]))
            if z > 0.78:
                continue
        cursor(im, d, x, y, worker, pulse, used)


# ── Planning ────────────────────────────────────────────────────────────────

def _assign_times(ops, frames):
    lead = max(2, round(frames * 0.035))
    tail = max(4, round(frames * 0.10))
    available = max(1, frames - lead - tail)
    weights = [max(0.05, float(op.get("weight") or 0.25)) for op in ops]
    total = sum(weights) or 1.0
    at = lead
    for op, w in zip(ops, weights):
        duration = max(1, int(round(available * w / total)))
        op["start"] = at
        op["end"] = at + duration
        at += duration
    if ops and ops[-1]["end"] > frames - tail:
        # compress uniformly if rounding overshot
        last_end = ops[-1]["end"]
        limit = max(1, frames - tail)
        for op in ops:
            op["end"] = max(op["start"] + 1, int(op["end"] * limit / last_end))
            if op["end"] <= op["start"]:
                op["end"] = op["start"] + 1
    return ops


def _word_ops(page, frames, count):
    ops = []
    for i, block in enumerate(page.get("blocks") or []):
        kind = block.get("kind")
        if kind in TEXT_KINDS or kind in ("heading", "para", "bullet", "meta", "eyebrow", "title", "subtitle"):
            text = str(block.get("text") or "")
            weight = 0.28 + len(text) * 0.022
            op = {"kind": kind, "block": i, "text": text, "weight": weight}
            if kind == "table":
                op["weight"] = 0.45
            ops.append(op)
        elif kind == "table":
            rows = block.get("rows") or []
            ops.append({"kind": "table", "block": i, "weight": 0.45 + len(rows) * 0.1})
        elif kind == "image":
            ops.append({"kind": "image", "block": i, "weight": 0.6})
    for i, op in enumerate(ops):
        op["worker"] = 1 if op["kind"] == "image" else (5 if op["kind"] == "table" else i % count)
    return _assign_times(ops, frames)


def _excel_ops(page, frames, count):
    mode = page.get("mode")
    ui = page.get("ui") or {}
    ops = []
    if mode == "sheet":
        for i, ref in enumerate(ui.get("focus_refs") or []):
            cell = next((c for c in ui.get("cells") or [] if c.get("ref") == ref), None)
            if cell is None:
                continue
            text = str(cell.get("text") or "")
            ops.append({"kind": "cell", "ref": ref, "text": text, "weight": 0.24 + len(text) * 0.02, "worker": i % count})
    elif mode == "chart":
        sel = page.get("select_range") or "A1:B2"
        ops = [
            {"kind": "select", "range": sel, "weight": 0.4, "worker": 6},
            {"kind": "chart", "weight": 0.75, "worker": 5},
        ]
    elif mode == "image":
        ops = [{"kind": "image", "weight": 0.65, "worker": 1}]
    return _assign_times(ops, frames)


def plan_page(page, count, seconds, fps):
    frames = round(seconds * fps)
    kind = page.get("kind") or "excel"
    if kind == "word":
        ops = _word_ops(page, frames, count)
        layout = _word_layout(page)
    else:
        ops = _excel_ops(page, frames, count)
        layout = None
    schedule = {
        "frames": frames,
        "fps": fps,
        "jobs": [],
        "relay": [],
        "workers": _workers(count),
        "ops": ops,
        "kind": kind,
        "page": page,
        "layout": layout,
        "geo": _excel_geom(page) if kind == "excel" else None,
    }
    return schedule


def render_frame(model, page_no, schedule, n):
    page = model["deck"]["slides"][page_no]
    if page.get("kind") == "word":
        return _word_frame(model, page_no, schedule, n)
    return _excel_frame(model, page_no, schedule, n)


def _num_col(value: int) -> str:
    out = ""
    while value:
        value, rem = divmod(value - 1, 26)
        out = chr(65 + rem) + out
    return out
