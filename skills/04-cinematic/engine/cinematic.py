#!/usr/bin/env python
"""Stage 04 cinematic foreground demo — based on `光标测试/swarm-office-skill`.

The source skill renders one brief into a multi-cursor ``swarm.mp4``; its video
only animates the deck.  This stage keeps the *same* multi-cursor engine
(``plan.py`` / ``motion.py`` / ``player.html`` copied verbatim under
``vendor/swarm-office-skill``) and drives it from the real PPTX / XLSX / DOCX
deliverables produced by 02/03:

* PPT  : source ``compile_brief`` + ``plan_motion`` (title + content slides)
* EXCEL: ``office_ui.py`` renders a foreground Excel window, types cells, selects
  ranges, inserts charts and pictures
* WORD : ``office_ui.py`` renders a foreground Word window, types cover/sections,
  bullets, tables and pictures

The deliverables are only **read** (OOXML via zipfile, manifest/timeline JSON);
nothing is generated, saved or rewritten.  Each document type gets its own
1600x900 / 30 fps / 7 s-page video (``PPT.mp4`` / ``EXCEL.mp4`` / ``WORD.mp4``)
with 8 named cursors, plus replay.html / project.json / slide PNGs / preview.gif.
"""

from __future__ import annotations

import base64
import html
import json
import math
import os
import re
import shutil
import subprocess
import sys
import time
import zipfile
import xml.etree.ElementTree as ET
import io
import posixpath
from pathlib import Path

# Reuse the sibling stage's python-path bootstrap (Pillow lives in
# E:\deepseek工作区\video_work\pylibs* rather than in the system interpreter).
_ENGINE_ROOT = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(_ENGINE_ROOT / "02-build" / "engine"))
import office_core as _oc  # noqa: E402,F401  (boots paths)

HERE = Path(__file__).resolve().parent
SCRIPTS = HERE / "vendor" / "swarm-office-skill" / "scripts"
if str(SCRIPTS) not in sys.path:
    sys.path.insert(0, str(SCRIPTS))

from plan import compile_brief, W, H  # noqa: E402
from motion import plan_motion, frame  # noqa: E402
from office_ui import plan_page as plan_ui_page, render_frame as render_ui_frame  # noqa: E402

DOC_LABELS = {"pptx": "PPT", "xlsx": "EXCEL", "docx": "WORD"}
DOC_ORDER = {"pptx": 0, "xlsx": 1, "docx": 2}
THEME = "ember"
ART = "landscape"
FPS_DEFAULT = 30
SECONDS_PER_PAGE = 7.0
WORKERS = 8

W_NS = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
X_NS = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
R_NS = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
A_NS = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
XD_NS = "{http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing}"

_FFMPEG_CACHE: str | None = None


# ── Generic helpers ──────────────────────────────────────────────────────────

def _clean(value, limit: int, required: bool = False) -> str:
    text = " ".join(str(value or "").split())
    text = re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f]", "", text)
    if required and not text:
        raise ValueError("文本为空")
    if len(text) > limit:
        text = text[: limit - 1].rstrip() + "…"
    return text


def _clean_label(text) -> str:
    value = _clean(text, 40, True)
    if len(value) > 40:
        value = value[:40]
    return value


def _doc_title(manifest: dict, path: Path, dt: str) -> str:
    title = manifest.get("title")
    if not title:
        pages = manifest.get("page_or_section_map") or []
        title = pages[0].get("title") if pages else None
    return _clean(title or path.stem, 52, True)


def _safe_name(text: str) -> str:
    return "".join(ch if ch.isalnum() or ch in "-_. " else "_" for ch in str(text)).strip() or "document"


def _find_ffmpeg() -> str:
    global _FFMPEG_CACHE
    if _FFMPEG_CACHE:
        return _FFMPEG_CACHE
    candidates = [
        os.environ.get("CINEMATIC_FFMPEG", ""),
        shutil.which("ffmpeg") or "",
        r"E:\deepseek插件\.dsh\.dsh-wallpaper-engine\ffmpeg\ffmpeg.exe",
        r"E:\deepseek工作区\video_work\ffmpeg.exe",
    ]
    for item in candidates:
        if item and Path(item).exists():
            _FFMPEG_CACHE = str(item)
            return _FFMPEG_CACHE
    raise RuntimeError("找不到 ffmpeg；请通过环境变量 CINEMATIC_FFMPEG 指定完整路径。")


def _write_json(path: Path, data: dict) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    tmp = path.with_suffix(path.suffix + ".tmp")
    tmp.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")
    tmp.replace(path)


# ── Manifest discovery (same contract as the previous 04 stage) ──────────────

def _find_manifests(manifest_paths: list[str], directory: str | None) -> list[Path]:
    found: list[Path] = []
    for item in manifest_paths or []:
        p = Path(item)
        if not p.is_absolute():
            p = (Path.cwd() / p).resolve()
        if not p.exists():
            raise FileNotFoundError(f"manifest 不存在: {p}")
        found.append(p)
    if directory:
        d = Path(directory)
        if not d.is_absolute():
            d = (Path.cwd() / d).resolve()
        for p in sorted(d.rglob("_office_manifest_*.json")):
            if p.name == "_office_manifest_.json":
                continue
            found.append(p)
    if not found:
        raise FileNotFoundError("没有找到 manifest；请传入 --manifest 或 --dir（含 _office_manifest_*.json）")

    best: dict[tuple[str, str], tuple[str, Path, dict]] = {}
    for p in found:
        try:
            data = json.loads(p.read_text(encoding="utf-8"))
        except Exception:
            continue
        fp = data.get("file_path")
        dt = str(data.get("doc_type") or "").lower()
        if not fp or dt not in DOC_LABELS:
            continue
        key = (dt, str(Path(fp).resolve()))
        stamp = str(data.get("created_at") or "")
        prev = best.get(key)
        if prev is None or stamp >= prev[0]:
            best[key] = (stamp, p, data)
    if not best:
        raise RuntimeError("manifest 中没有可用的 pptx/xlsx/docx 记录")
    items = sorted(best.values(), key=lambda t: (DOC_ORDER.get(str(t[2].get("doc_type")), 9), str(t[2].get("file_path"))))
    return [t[1] for t in items]


def _timeline_entries(manifest: dict, manifest_path: Path) -> list[dict]:
    candidates: list[Path] = []
    if manifest.get("timeline_path"):
        candidates.append(Path(manifest["timeline_path"]))
    fp = manifest.get("file_path")
    stem = Path(fp).stem if fp else ""
    candidates += [
        manifest_path.parent / f"_office_timeline_{stem}.json",
        manifest_path.parent / "_office_timeline.json",
    ]
    for p in candidates:
        try:
            if p.exists():
                data = json.loads(p.read_text(encoding="utf-8"))
                entries = data.get("entries")
                if isinstance(entries, list):
                    return [e for e in entries if isinstance(e, dict)]
        except Exception:
            continue
    return []


# ── OOXML extraction: PPTX ──────────────────────────────────────────────────

def _pptx_doc(record: dict) -> dict:
    manifest = record["manifest"]
    entries = record["timeline"]
    pages = sorted(manifest.get("page_or_section_map") or [], key=lambda p: int(p.get("index", 0)))
    title = _doc_title(manifest, record["path"], "pptx")
    cover_sub = ""
    slides: list[dict] = []
    for i, item in enumerate(pages):
        page_no = int(item.get("index", i)) + 1
        page_title = _clean(item.get("title") or "", 52, True)
        page_entries = [e for e in entries if int(e.get("page", 0) or 0) == page_no]
        if i == 0:
            title = page_title or title
            cover_sub = next((str(e.get("label") or "") for e in page_entries if e.get("kind") == "cover_sub"), "")
            continue
        bullets = [str(e.get("label") or "") for e in page_entries if e.get("kind") == "bullet"]
        charts = [str(e.get("label") or "") for e in page_entries if e.get("kind") == "chart"]
        points = [_clean(b, 75) for b in bullets if str(b).strip()][:4]
        body = ""
        if not points and charts:
            body = "图表：" + "、".join(c for c in charts if c.strip())
        slides.append({"title": page_title, "body": _clean(body, 160), "points": points})
    return {
        "title": title,
        "subtitle": _clean(cover_sub, 90),
        "label": _clean_label(f"PPT · {title}"),
        "slides": slides,
    }


# ── OOXML extraction: DOCX ──────────────────────────────────────────────────

def _docx_blocks(path: Path) -> list[dict]:
    with zipfile.ZipFile(path) as z:
        xml = ET.fromstring(z.read("word/document.xml"))
        rels: dict[str, str] = {}
        if "word/_rels/document.xml.rels" in z.namelist():
            rel_root = ET.fromstring(z.read("word/_rels/document.xml.rels"))
            for rel in rel_root:
                rid = rel.get("Id")
                target = rel.get("Target") or ""
                if rid:
                    if target.startswith("/"):
                        target = target.lstrip("/")
                    else:
                        target = posixpath.normpath(posixpath.join("word", target))
                    rels[rid] = target
    body = xml.find(W_NS + "body")
    out: list[dict] = []
    if body is None:
        return out

    def para_text(p) -> str:
        return "".join(t.text or "" for t in p.iter(W_NS + "t")).strip()

    for child in list(body):
        if child.tag == W_NS + "p":
            ppr = child.find(W_NS + "pPr")
            style = ""
            if ppr is not None:
                ps = ppr.find(W_NS + "pStyle")
                if ps is not None:
                    style = ps.get(W_NS + "val") or ""
            out.append({"kind": "p", "style": style, "text": para_text(child)})
            for blip in child.iter(A_NS + "blip"):
                rid = blip.get(R_NS + "embed") or ""
                member = rels.get(rid)
                if member:
                    out.append({"kind": "image", "member": member, "rid": rid})
        elif child.tag == W_NS + "tbl":
            rows = []
            for tr in child.findall(W_NS + "tr"):
                rows.append([para_text(tc) for tc in tr.findall(W_NS + "tc")])
            out.append({"kind": "t", "rows": rows})
    return out


_HEADING_RE = re.compile(r"^(?:[一二三四五六七八九十百]+[、.．]|第[一二三四五六七八九十0-9]+[章节]|[0-9]{1,2}(?:\.[0-9]{1,2})*[ 、.．])")
_META_RE = re.compile(r"^(?:呈报|报告日期|日期|编制|审核|批准|提交|汇报|作者|联系方式|机密|版本)")


def _cover_end_without_headings(blocks: list[dict], title: str) -> int:
    """Fallback cover boundary for a Word file that has no heading paragraphs."""
    end = 0
    for i, block in enumerate(blocks):
        if block.get("kind") == "t":
            end = i + 1
            continue
        text = str(block.get("text") or "").strip()
        if not text:
            continue
        if text == title or _META_RE.match(text) or len(text) <= 12:
            end = i + 1
        else:
            break
    return end
_BULLET_PREFIX = ("•", "·", "-", "▪", "●", "◦", "◆", "■")


def _is_heading(block: dict) -> bool:
    if block.get("kind") != "p":
        return False
    text = block.get("text") or ""
    style = str(block.get("style") or "").lower()
    if style.startswith("heading") or "标题" in style or style in ("title", "subtitle"):
        return True
    return bool(_HEADING_RE.match(text)) and len(text) <= 60


def _strip_bullet(text: str) -> str | None:
    value = str(text or "").strip()
    for prefix in _BULLET_PREFIX:
        if value.startswith(prefix):
            return value[len(prefix):].strip()
    return None


def _format_cell(value) -> str:
    if isinstance(value, bool):
        return str(value)
    if isinstance(value, (int, float)):
        number = float(value)
        if number.is_integer():
            return f"{int(number):,}"
        return f"{number:g}"
    return str(value).strip()


def _word_table_points(rows: list[list[str]], limit: int = 4) -> list[str]:
    if not rows or len(rows) < 2:
        return []
    header = [str(x).strip() for x in rows[0]]
    out: list[str] = []
    for row in rows[1:]:
        row = [str(x).strip() for x in row]
        if not any(row):
            continue
        if len(header) >= 2 and header[1] in ("数值", "值", "金额", "数量", "人数"):
            out.append(_clean(f"{row[0]}：{row[1]}" if len(row) > 1 else row[0], 75))
        elif len(header) >= 2 and header[0] in ("指标", "项目", "名称", "部门", "类别", "产品", "客户", "月份"):
            parts = [f"{h} {v}" for h, v in zip(header[1:], row[1:]) if str(v).strip()]
            if len(parts) > 1:
                out.append(_clean(f"{row[0]}：" + "，".join(parts), 75))
            elif parts:
                out.append(_clean(f"{row[0]}：{parts[0]}", 75))
        else:
            parts = [f"{h} {v}" for h, v in zip(header, row) if str(v).strip()]
            if parts:
                out.append(_clean("，".join(parts), 75))
        if len(out) >= limit:
            break
    return out


def _docx_doc(record: dict) -> dict:
    manifest = record["manifest"]
    path = record["path"]
    title = _doc_title(manifest, path, "docx")
    blocks = _docx_blocks(path)
    first_heading = next(
        (
            i
            for i, b in enumerate(blocks)
            if _is_heading(b) and str(b.get("text") or "").strip() != title
        ),
        None,
    )
    if first_heading is None:
        rest_start = _cover_end_without_headings(blocks, title)
    else:
        rest_start = first_heading

    cover = blocks[:rest_start]
    title_idx = next((i for i, b in enumerate(cover) if b.get("kind") == "p" and b.get("text") == title), None)
    if title_idx is None:
        title_idx = next((i for i, b in enumerate(cover) if b.get("kind") == "p" and b.get("text")), 0)
    subtitle = ""
    for b in cover[title_idx + 1:]:
        if b.get("kind") == "p" and b.get("text"):
            subtitle = b["text"]
            break

    cover_points: list[str] = []
    for b in cover:
        if b.get("kind") == "t":
            cover_points += _word_table_points(b.get("rows") or [])
    cover_points = cover_points[:4]

    sections: list[dict] = []
    current: dict | None = None

    def new_section(name: str) -> dict:
        section = {"title": _clean(name, 52, True), "body": [], "points": []}
        sections.append(section)
        return section

    for b in blocks[rest_start:]:
        if b.get("kind") == "p":
            text = str(b.get("text") or "").strip()
            if not text:
                continue
            if _is_heading(b):
                current = new_section(text)
                continue
            if current is None:
                current = new_section("主要内容" if first_heading is None else title)
            bullet = _strip_bullet(text)
            if bullet is not None:
                current["points"].append(bullet)
            else:
                current["body"].append(text)
        elif b.get("kind") == "t":
            if current is None:
                current = new_section("主要内容" if first_heading is None else title)
            current["points"] += _word_table_points(b.get("rows") or [])

    slides: list[dict] = []
    if cover_points:
        slides.append({"title": "核心指标", "body": "关键经营指标一览", "points": cover_points})
    for section in sections:
        body = " ".join(section["body"])
        points = [_clean(p, 75) for p in section["points"] if str(p).strip()][:4]
        slides.append(
            {
                "title": section["title"],
                "body": _clean(body, 160),
                "points": points,
            }
        )
    if not slides:
        slides.append({"title": title, "body": "", "points": []})
    return {
        "title": title,
        "subtitle": _clean(subtitle, 90),
        "label": _clean_label(f"WORD · {title}"),
        "slides": slides,
    }


# ── OOXML extraction: XLSX ──────────────────────────────────────────────────

def _col_num(letters: str) -> int:
    value = 0
    for ch in letters:
        value = value * 26 + (ord(ch.upper()) - 64)
    return value


def _num_col(value: int) -> str:
    out = ""
    while value:
        value, rem = divmod(value - 1, 26)
        out = chr(65 + rem) + out
    return out


def _shared_strings(z: zipfile.ZipFile) -> list[str]:
    if "xl/sharedStrings.xml" not in z.namelist():
        return []
    root = ET.fromstring(z.read("xl/sharedStrings.xml"))
    return ["".join(t.text or "" for t in si.iter(X_NS + "t")) for si in root.findall(X_NS + "si")]


def _cell_value(cell, shared: list[str]):
    ctype = cell.get("t")
    if ctype == "inlineStr":
        return "".join(t.text or "" for t in cell.iter(X_NS + "t"))
    v = cell.find(X_NS + "v")
    if v is None:
        return None
    raw = v.text or ""
    if ctype == "s":
        try:
            return shared[int(raw)]
        except Exception:
            return raw
    if ctype in ("str", "e"):
        return raw
    if ctype == "b":
        return raw == "1"
    try:
        number = float(raw)
        return int(number) if number.is_integer() else number
    except ValueError:
        return raw


def _parse_sheet(data: bytes, shared: list[str]) -> dict[int, dict[int, object]]:
    root = ET.fromstring(data)
    sheet_data = root.find(X_NS + "sheetData")
    rows: dict[int, dict[int, object]] = {}
    if sheet_data is None:
        return rows
    for row in sheet_data.findall(X_NS + "row"):
        rnum = int(row.get("r") or 0)
        cells: dict[int, object] = {}
        for c in row.findall(X_NS + "c"):
            ref = c.get("r") or ""
            match = re.match(r"([A-Z]+)(\d+)", ref)
            if not match:
                continue
            value = _cell_value(c, shared)
            if value is None or (isinstance(value, str) and not value.strip()):
                continue
            cells[_col_num(match.group(1))] = value
        if cells:
            rows[rnum] = cells
    return rows


def _xlsx_sheets(path: Path) -> list[tuple[str, dict[int, dict[int, object]]]]:
    with zipfile.ZipFile(path) as z:
        shared = _shared_strings(z)
        names = set(z.namelist())
        rels: dict[str, str] = {}
        if "xl/_rels/workbook.xml.rels" in names:
            rel_root = ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))
            for rel in rel_root:
                rid = rel.get("Id")
                if rid:
                    rels[rid] = rel.get("Target") or ""
        sheets: list[tuple[str, str]] = []
        if "xl/workbook.xml" in names:
            wb = ET.fromstring(z.read("xl/workbook.xml"))
            holder = wb.find(X_NS + "sheets")
            for item in list(holder) if holder is not None else []:
                rid = item.get(R_NS + "id") or ""
                target = rels.get(rid, "")
                if target.startswith("/"):
                    target = target.lstrip("/")
                elif target and not target.startswith("xl/"):
                    target = "xl/" + target
                name = item.get("name") or ""
                if target in names:
                    sheets.append((name, target))
        if not sheets:
            sheet_names = sorted(
                (n for n in names if re.match(r"xl/worksheets/sheet\d+\.xml$", n)),
                key=lambda n: int(re.search(r"sheet(\d+)", n).group(1)),
            )
            sheets = [(f"Sheet {i + 1}", n) for i, n in enumerate(sheet_names)]
        out: list[tuple[str, dict[int, dict[int, object]]]] = []
        for name, target in sheets:
            try:
                out.append((name, _parse_sheet(z.read(target), shared)))
            except Exception:
                continue
        return out


_CATEGORY_HEADERS = ("类别", "分类", "项目", "月份", "产品", "部门", "名称")


def _contiguous_runs(row: dict[int, object]) -> list[list[int]]:
    cols = sorted(row)
    if not cols:
        return []
    runs: list[list[int]] = []
    current = [cols[0]]
    for col in cols[1:]:
        if col == current[-1] + 1:
            current.append(col)
        else:
            runs.append(current)
            current = [col]
    runs.append(current)
    return runs


def _format_metric(value, header: str, unit: str) -> str:
    if isinstance(value, bool):
        return str(value)
    if isinstance(value, (int, float)):
        number = float(value)
        if "率" in header and 0 <= number <= 1:
            return f"{number * 100:.1f}%"
        text = f"{int(number):,}" if number.is_integer() else f"{number:g}"
        if unit and any(word in header for word in ("收入", "利润", "金额", "营收")):
            text += f" {unit}"
        return text
    return str(value).strip()


def _fit_point(name: str, parts: list[str], limit: int = 75) -> str:
    text = f"{name}："
    for part in parts:
        candidate = text + ("，" if text and not text.endswith("：") else "") + part
        if len(candidate) <= limit:
            text = candidate
        elif text.endswith("："):
            text = _clean(text + part, limit)
            break
        else:
            break
    return _clean(text.rstrip("："), limit)


def _table_candidate(rows: dict[int, dict[int, object]], kpi_cols: set[int]) -> tuple[int, list[int]] | None:
    best: tuple[int, list[int]] | None = None
    for rnum in sorted(rows):
        row = rows[rnum]
        for run in _contiguous_runs(row):
            if len(run) < 2:
                continue
            if all(c in kpi_cols for c in run):
                continue
            values = [row[c] for c in run]
            if not all(isinstance(v, str) for v in values):
                continue
            next_row = rows.get(rnum + 1, {})
            if not all(c in next_row for c in run):
                continue
            if not any(isinstance(next_row[c], (int, float)) for c in run):
                continue
            if best is None or len(run) > len(best[1]):
                best = (rnum, run)
    return best


def _chart_candidate(rows: dict[int, dict[int, object]]):
    for rnum in sorted(rows):
        row = rows[rnum]
        for run in _contiguous_runs(row):
            if len(run) != 2:
                continue
            label_cell = row[run[0]]
            value_header = row[run[1]]
            if not isinstance(label_cell, str) or not isinstance(value_header, str):
                continue
            if label_cell not in _CATEGORY_HEADERS:
                continue
            labels: list[str] = []
            values: list[float] = []
            rr = rnum + 1
            while rr in rows:
                label = rows[rr].get(run[0])
                value = rows[rr].get(run[1])
                if label is None or value is None:
                    break
                if not isinstance(label, str) or not isinstance(value, (int, float)):
                    break
                labels.append(label)
                values.append(value)
                rr += 1
            if len(labels) >= 2:
                return labels, values
    return None


def _unit_from(title: str) -> str:
    match = re.search(r"（([^（）]+)）", title)
    return match.group(1) if match else ""


def _xlsx_doc(record: dict) -> dict:
    manifest = record["manifest"]
    path = record["path"]
    entries = record["timeline"]
    workbook_title = _doc_title(manifest, path, "xlsx")
    sheets = _xlsx_sheets(path)
    slides: list[dict] = []
    cover_subtitle = ""

    for sheet_no, (sheet_name, rows) in enumerate(sheets, 1):
        page_entries = [e for e in entries if int(e.get("page", 0) or 0) == sheet_no]
        sheet_title = next((str(e.get("label") or "") for e in page_entries if e.get("kind") == "excel_title"), "")
        if not sheet_title:
            sheet_title = str(rows.get(1, {}).get(1) or sheet_name)
        sheet_title = _clean(sheet_title, 52, True)
        subtitle = ""
        if rows.get(2, {}).get(1) and str(rows[2][1]).strip() != sheet_title:
            subtitle = str(rows[2][1]).strip()
        if sheet_no == 1:
            cover_subtitle = subtitle

        kpi_entries = [e for e in page_entries if e.get("kind") == "excel_kpi"]
        kpi_parts: list[str] = []
        kpi_cols: set[int] = set()
        for entry in kpi_entries:
            label = str(entry.get("label") or "")
            cell_range = str(entry.get("range") or "")
            match = re.match(r"\$?([A-Z]+)\$?(\d+)", cell_range)
            search_rows = [int(match.group(2))] if match else list(range(1, 11))
            found = False
            for rnum in search_rows:
                row = rows.get(rnum, {})
                for col, value in row.items():
                    if isinstance(value, str) and value.strip() == label:
                        below = rows.get(rnum + 1, {}).get(col)
                        if below is not None:
                            kpi_parts.append(f"{label} {_format_metric(below, label, '')}")
                            kpi_cols.add(_col_num(match.group(1)) if match else col)
                            found = True
                            break
                if found:
                    break
        body = " ｜ ".join(p for p in (subtitle, " · ".join(kpi_parts)) if p)

        chart_entry = next((str(e.get("label") or "") for e in page_entries if e.get("kind") == "excel_chart"), "")
        chart_unit = _unit_from(chart_entry)
        chart_data = _chart_candidate(rows)
        table = _table_candidate(rows, kpi_cols)
        table_points: list[str] = []
        if table:
            header_row, cols = table
            header = [str(rows[header_row][c]) for c in cols]
            data_rows: list[list[object]] = []
            rr = header_row + 1
            while rr in rows:
                row = rows[rr]
                if not all(c in row for c in cols):
                    break
                data_rows.append([row[c] for c in cols])
                rr += 1
            if len(data_rows) > 4:
                picked = data_rows[:3] + [data_rows[-1]]
            else:
                picked = data_rows
            serial_first = str(header[0]).strip() in ("序号", "编号", "No", "No.")
            for values in picked:
                if serial_first and len(values) > 1 and not isinstance(values[1], (int, float)):
                    name = str(values[1]).strip()
                    start = 2
                else:
                    name = str(values[0]).strip()
                    start = 1
                if not name:
                    continue
                parts = [
                    (header[j], _format_metric(values[j], header[j], chart_unit))
                    for j in range(start, len(values))
                    if str(values[j]).strip()
                ]
                if len(parts) == 1:
                    table_points.append(_clean(f"{name}：{parts[0][1]}", 75))
                else:
                    table_points.append(_fit_point(name, [f"{h} {v}" for h, v in parts]))
        if table_points:
            slide_title = "核心经营指标" if sheet_title == workbook_title else sheet_title
            slides.append(
                {
                    "title": _clean(slide_title, 52, True),
                    "body": _clean(body, 160),
                    "points": table_points[:4],
                }
            )
        if chart_data:
            labels, values = chart_data
            pairs = sorted(zip(labels, values), key=lambda t: float(t[1]), reverse=True)[:8]
            labels = [_clean(label, 9, True) for label, _ in pairs]
            values = [value for _, value in pairs]
            chart_title = chart_entry or f"{sheet_name} 图表"
            slides.append(
                {
                    "title": _clean(chart_title, 52, True),
                    "body": _clean(body, 160),
                    "points": [],
                    "chart": {
                        "labels": labels,
                        "values": values,
                        "unit": _clean(chart_unit, 16),
                    },
                }
            )

    if not slides:
        slides.append({"title": workbook_title, "body": "", "points": []})
    return {
        "title": workbook_title,
        "subtitle": _clean(cover_subtitle, 90),
        "label": _clean_label(f"EXCEL · {workbook_title}"),
        "slides": slides,
    }


def _zip_target(base: str, target: str) -> str:
    target = target or ""
    if target.startswith("/"):
        return target.lstrip("/")
    return posixpath.normpath(posixpath.join(base, target))


def _xlsx_styles(z: zipfile.ZipFile) -> dict:
    result = {"fonts": [{"size": 11.0, "bold": False, "color": "#1B2A3A"}], "fills": [None], "xfs": [{"numfmt": 0, "font": 0, "fill": 0, "align": ""}]}
    if "xl/styles.xml" not in z.namelist():
        return result
    root = ET.fromstring(z.read("xl/styles.xml"))
    formats = {
        0: "General",
        1: "0",
        2: "0.00",
        3: "#,##0",
        4: "#,##0.00",
        9: "0%",
        10: "0.00%",
        49: "@",
    }

    def _rgb(node, default):
        if node is None:
            return default
        rgb = node.get("rgb") or ""
        return "#" + rgb[-6:] if len(rgb) >= 6 else default

    fonts = []
    holder = root.find(X_NS + "fonts")
    for font in holder.findall(X_NS + "font") if holder is not None else []:
        size_node = font.find(X_NS + "sz")
        size = float(size_node.get("val") or 11) if size_node is not None else 11.0
        bold = font.find(X_NS + "b") is not None
        color = _rgb(font.find(X_NS + "color"), "#1B2A3A")
        fonts.append({"size": size, "bold": bold, "color": color})
    if fonts:
        result["fonts"] = fonts

    numfmt_holder = root.find(X_NS + "numFmts")
    for item in numfmt_holder.findall(X_NS + "numFmt") if numfmt_holder is not None else []:
        formats[int(item.get("numFmtId") or 0)] = item.get("formatCode") or "General"

    fills = []
    holder = root.find(X_NS + "fills")
    for fill in holder.findall(X_NS + "fill") if holder is not None else []:
        pattern = fill.find(X_NS + "patternFill")
        if pattern is not None and pattern.get("patternType") == "solid":
            fills.append(_rgb(pattern.find(X_NS + "fgColor"), None))
        else:
            fills.append(None)
    if fills:
        result["fills"] = fills

    xfs = []
    holder = root.find(X_NS + "cellXfs")
    for xf in holder.findall(X_NS + "xf") if holder is not None else []:
        alignment = xf.find(X_NS + "alignment")
        numfmt_id = int(xf.get("numFmtId") or 0)
        xfs.append(
            {
                "numfmt": numfmt_id,
                "format": formats.get(numfmt_id, "General"),
                "font": int(xf.get("fontId") or 0),
                "fill": int(xf.get("fillId") or 0),
                "align": (alignment.get("horizontal") if alignment is not None else "") or "",
            }
        )
    if xfs:
        result["xfs"] = xfs
    return result


def _xlsx_format_value(value, numfmt: str) -> str:
    if isinstance(value, bool):
        return str(value)
    if not isinstance(value, (int, float)):
        return str(value).strip()
    fmt = numfmt or "General"
    if "%" in fmt:
        decimals = len(fmt.split(".", 1)[1].rstrip("%")) if "." in fmt else 0
        return f"{float(value) * 100:.{decimals}f}%"
    if "," in fmt or "0.00" in fmt:
        decimals = len(fmt.split(".", 1)[1]) if "." in fmt else 0
        return f"{float(value):,.{decimals}f}"
    if fmt in ("0", "0.00"):
        decimals = len(fmt.split(".", 1)[1]) if "." in fmt else 0
        return f"{float(value):.{decimals}f}"
    return _format_cell(value)


def _xlsx_rich_sheets(path: Path) -> list[dict]:
    with zipfile.ZipFile(path) as z:
        shared = _shared_strings(z)
        styles = _xlsx_styles(z)
        rels: dict[str, str] = {}
        if "xl/_rels/workbook.xml.rels" in z.namelist():
            rel_root = ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))
            for rel in rel_root:
                rid = rel.get("Id")
                if rid:
                    rels[rid] = rel.get("Target") or ""
        sheets: list[tuple[str, str]] = []
        if "xl/workbook.xml" in z.namelist():
            wb = ET.fromstring(z.read("xl/workbook.xml"))
            holder = wb.find(X_NS + "sheets")
            for item in list(holder) if holder is not None else []:
                rid = item.get(R_NS + "id") or ""
                target = rels.get(rid, "")
                if target.startswith("/"):
                    target = target.lstrip("/")
                elif target and not target.startswith("xl/"):
                    target = "xl/" + target
                if target in z.namelist():
                    sheets.append((item.get("name") or "", target))
        out: list[dict] = []
        for sheet_name, target in sheets:
            try:
                root = ET.fromstring(z.read(target))
            except Exception:
                continue
            hidden_cols: set[int] = set()
            widths: dict[int, float] = {}
            cols_holder = root.find(X_NS + "cols")
            for col in cols_holder.findall(X_NS + "col") if cols_holder is not None else []:
                lo, hi = int(col.get("min") or 1), int(col.get("max") or 1)
                width = float(col.get("width") or 8.43)
                if (col.get("hidden") or "") in ("1", "true"):
                    hidden_cols.update(range(lo, hi + 1))
                for c in range(lo, hi + 1):
                    widths[c] = width
            row_heights: dict[int, float] = {}
            cells: list[dict] = []
            sheet_data = root.find(X_NS + "sheetData")
            for row in sheet_data.findall(X_NS + "row") if sheet_data is not None else []:
                rnum = int(row.get("r") or 0)
                if row.get("ht"):
                    row_heights[rnum] = float(row.get("ht"))
                for c in row.findall(X_NS + "c"):
                    ref = c.get("r") or ""
                    match = re.match(r"([A-Z]+)(\d+)", ref)
                    if not match:
                        continue
                    value = _cell_value(c, shared)
                    if value is None or (isinstance(value, str) and not value.strip()):
                        continue
                    sidx = int(c.get("s") or 0)
                    xf = styles["xfs"][sidx] if sidx < len(styles["xfs"]) else styles["xfs"][0]
                    font = styles["fonts"][xf["font"]] if xf["font"] < len(styles["fonts"]) else styles["fonts"][0]
                    fill = styles["fills"][xf["fill"]] if xf["fill"] < len(styles["fills"]) else None
                    cells.append(
                        {
                            "r": rnum,
                            "c": _col_num(match.group(1)),
                            "ref": ref,
                            "text": _xlsx_format_value(value, xf.get("format") or "General"),
                            "value": value,
                            "size": font["size"],
                            "bold": font["bold"],
                            "color": font["color"],
                            "fill": fill,
                            "align": xf["align"],
                        }
                    )
            merges: list[list[int]] = []
            merge_holder = root.find(X_NS + "mergeCells")
            for merge in merge_holder.findall(X_NS + "mergeCell") if merge_holder is not None else []:
                match = re.match(r"([A-Z]+)(\d+):([A-Z]+)(\d+)", merge.get("ref") or "")
                if match:
                    merges.append([int(match.group(2)), _col_num(match.group(1)), int(match.group(4)), _col_num(match.group(3))])
            covered = set()
            span_map = {}
            for r1, c1, r2, c2 in merges:
                span_map[(r1, c1)] = (r2, c2)
                for rr in range(r1, r2 + 1):
                    for cc in range(c1, c2 + 1):
                        if (rr, cc) != (r1, c1):
                            covered.add((rr, cc))
            cells = [c for c in cells if (c["r"], c["c"]) not in covered]
            for cell in cells:
                span = span_map.get((cell["r"], cell["c"]))
                if span:
                    cell["span"] = [span[0], span[1]]

            visible = [c for c in cells if c["c"] not in hidden_cols]
            max_row = max((c["r"] for c in visible), default=1)
            max_col = max((c["c"] for c in visible), default=1)
            view_cols = min(max_col, 8)
            if view_cols < 8:
                view_cols += 1
            view_rows = min(max(max_row + 2, 10), 18)
            col_widths = [max(4.0, min(45.0, float(widths.get(c, 8.43)))) for c in range(1, view_cols + 1)]
            row_heights_list = [max(8.0, min(45.0, float(row_heights.get(r, 15.0)))) for r in range(1, view_rows + 1)]
            view_cells = [
                c
                for c in visible
                if c["r"] <= view_rows and c["c"] <= view_cols and c["c"] not in hidden_cols
            ]
            view_cells.sort(key=lambda c: (c["r"], c["c"]))
            if len(view_cells) > 48:
                priority = sorted(view_cells, key=lambda c: (0 if c["r"] <= 5 else 1, c["r"], c["c"]))
                focus_refs = [c["ref"] for c in priority[:48]]
            else:
                focus_refs = [c["ref"] for c in view_cells]
            ui = {
                "view_rows": view_rows,
                "view_cols": view_cols,
                "col_widths": col_widths,
                "row_heights": row_heights_list,
                "cells": [
                    {k: v for k, v in c.items() if k in ("r", "c", "ref", "text", "size", "bold", "color", "fill", "align", "span")}
                    for c in view_cells
                ],
                "merges": merges,
                "focus_refs": focus_refs,
                "sheet_names": [],
                "sheet_index": 0,
                "filename": path.name,
            }
            images = _xlsx_sheet_images(z, target, path)
            out.append(
                {
                    "name": sheet_name,
                    "ui": ui,
                    "focus_refs": focus_refs,
                    "images": images,
                }
            )
        return out


def _xlsx_sheet_images(z: zipfile.ZipFile, target: str, path: Path) -> list[dict]:
    out: list[dict] = []
    rels_path = posixpath.join(posixpath.dirname(target), "_rels", posixpath.basename(target) + ".rels")
    if rels_path not in z.namelist():
        return out
    try:
        sheet_rels = ET.fromstring(z.read(rels_path))
    except Exception:
        return out
    drawing_target = ""
    for rel in sheet_rels:
        if str(rel.get("Type") or "").endswith("/drawing"):
            drawing_target = _zip_target(posixpath.dirname(target), rel.get("Target") or "")
            break
    if not drawing_target or drawing_target not in z.namelist():
        return out
    try:
        drawing = ET.fromstring(z.read(drawing_target))
    except Exception:
        return out
    drawing_rels_path = posixpath.join(posixpath.dirname(drawing_target), "_rels", posixpath.basename(drawing_target) + ".rels")
    if drawing_rels_path not in z.namelist():
        return out
    try:
        drawing_rels = ET.fromstring(z.read(drawing_rels_path))
    except Exception:
        return out
    rel_map = {rel.get("Id"): rel.get("Target") for rel in drawing_rels}
    for blip in drawing.iter(A_NS + "blip"):
        rid = blip.get(R_NS + "embed") or ""
        member = _zip_target(posixpath.dirname(drawing_target), rel_map.get(rid, ""))
        if member in z.namelist():
            out.append({"member": member, "doc": str(path)})
    return out


def _chart_range(rows: dict[int, dict[int, object]], labels: list[str], values: list[float]) -> str:
    for rnum in sorted(rows):
        row = rows[rnum]
        for run in _contiguous_runs(row):
            if len(run) != 2:
                continue
            if not isinstance(row.get(run[0]), str) or row.get(run[0]) not in _CATEGORY_HEADERS:
                continue
            rr = rnum + 1
            while rr in rows and isinstance(rows[rr].get(run[0]), str) and isinstance(rows[rr].get(run[1]), (int, float)):
                rr += 1
            return f"{_num_col(run[0])}{rnum}:{_num_col(run[1])}{rr - 1}"
    return "A1:B10"


def _visible_table_range(rows: dict[int, dict[int, object]]) -> str:
    table = _table_candidate(rows, set())
    if not table:
        return "A1:B10"
    header_row, cols = table
    rr = header_row + 1
    while all(c in rows.get(rr, {}) for c in cols):
        rr += 1
    return f"{_num_col(cols[0])}{header_row}:{_num_col(cols[-1])}{rr - 1}"


def _xlsx_ui_doc(record: dict) -> dict:
    manifest = record["manifest"]
    path = record["path"]
    entries = record["timeline"]
    workbook_title = _doc_title(manifest, path, "xlsx")
    rich_sheets = _xlsx_rich_sheets(path)
    raw_sheets = _xlsx_sheets(path)
    raw_by_name = {name: rows for name, rows in raw_sheets}
    sheet_names = [item["name"] for item in rich_sheets]
    pages: list[dict] = []
    cover_subtitle = ""
    for idx, sheet in enumerate(rich_sheets, 1):
        sheet_name = sheet["name"]
        rows = raw_by_name.get(sheet_name, {})
        page_entries = [e for e in entries if int(e.get("page", 0) or 0) == idx]
        sheet_title = next((str(e.get("label") or "") for e in page_entries if e.get("kind") == "excel_title"), "")
        if not sheet_title:
            sheet_title = next((str(c.get("text") or "") for c in sheet["ui"]["cells"] if c.get("ref") == "A1"), sheet_name)
        sheet_title = _clean(sheet_title, 52, True)
        subtitle = ""
        for c in sheet["ui"]["cells"]:
            if c.get("r") == 2 and str(c.get("text") or "").strip() != sheet_title:
                subtitle = str(c.get("text") or "").strip()
                break
        if idx == 1:
            cover_subtitle = subtitle
        ui = dict(sheet["ui"])
        ui["sheet_names"] = sheet_names
        ui["sheet_index"] = idx - 1
        ui["filename"] = path.name
        ui["focus_refs"] = sheet["focus_refs"]
        pages.append(
            {
                "kind": "excel",
                "mode": "sheet",
                "title": sheet_title,
                "doc_title": workbook_title,
                "ui": ui,
            }
        )
        chart_entry = next((str(e.get("label") or "") for e in page_entries if e.get("kind") == "excel_chart"), "")
        chart_data = _chart_candidate(rows)
        if chart_data:
            labels, values = chart_data
            pairs = sorted(zip(labels, values), key=lambda t: float(t[1]), reverse=True)[:8]
            labels = [_clean(label, 9, True) for label, _ in pairs]
            values = [value for _, value in pairs]
            chart_ui = dict(ui)
            chart_ui["focus_refs"] = []
            chart_title = _clean(chart_entry or f"{sheet_name} 图表", 52, True)
            pages.append(
                {
                    "kind": "excel",
                    "mode": "chart",
                    "title": chart_title,
                    "doc_title": workbook_title,
                    "ui": chart_ui,
                    "chart": {
                        "title": chart_title,
                        "labels": labels,
                        "values": values,
                        "unit": _clean(_unit_from(chart_entry or sheet_title), 16),
                    },
                    "select_range": _visible_table_range(rows),
                }
            )
        for image in sheet["images"]:
            image_ui = dict(ui)
            image_ui["focus_refs"] = []
            pages.append(
                {
                    "kind": "excel",
                    "mode": "image",
                    "title": _clean(f"{sheet_name} · 图片", 52, True),
                    "doc_title": workbook_title,
                    "ui": image_ui,
                    "image": image,
                }
            )
    if not pages:
        pages.append(
            {
                "kind": "excel",
                "mode": "sheet",
                "title": workbook_title,
                "doc_title": workbook_title,
                "ui": {
                    "view_rows": 10,
                    "view_cols": 8,
                    "col_widths": [12] * 8,
                    "row_heights": [18] * 10,
                    "cells": [{"r": 1, "c": 1, "ref": "A1", "text": workbook_title, "size": 12, "align": "left"}],
                    "merges": [],
                    "focus_refs": ["A1"],
                    "sheet_names": [workbook_title],
                    "sheet_index": 0,
                    "filename": path.name,
                },
            }
        )
    return {
        "title": workbook_title,
        "subtitle": _clean(cover_subtitle, 90),
        "label": _clean_label(f"EXCEL · {workbook_title}"),
        "pages": pages,
    }


def _word_page_blocks(blocks: list[dict], path: Path) -> list[dict]:
    out: list[dict] = []
    for block in blocks:
        kind = block.get("kind")
        if kind == "p":
            text = str(block.get("text") or "").strip()
            if not text:
                continue
            if re.fullmatch(r"PART\s+\d+", text, re.I):
                continue
            bullet = _strip_bullet(text)
            out.append({"kind": "bullet" if bullet is not None else "para", "text": bullet if bullet is not None else text})
        elif kind == "t":
            rows = [[str(c) for c in row] for row in (block.get("rows") or [])]
            if rows:
                out.append({"kind": "table", "rows": rows})
        elif kind == "image":
            out.append({"kind": "image", "doc": str(path), "member": block.get("member") or ""})
    return out


def _docx_ui_doc(record: dict) -> dict:
    manifest = record["manifest"]
    path = record["path"]
    title = _doc_title(manifest, path, "docx")
    blocks = _docx_blocks(path)
    first_heading = next((i for i, b in enumerate(blocks) if _is_heading(b)), None)
    if first_heading is None:
        rest_start = _cover_end_without_headings(blocks, title)
    else:
        rest_start = first_heading
    cover_blocks_raw = blocks[:rest_start]
    cover_blocks: list[dict] = []
    title_added = False
    subtitle_added = False
    cover_texts = {
        str(b.get("text") or "").strip()
        for b in cover_blocks_raw
        if b.get("kind") == "p"
    }
    title_in_cover = title in cover_texts
    if not title_in_cover:
        cover_blocks.append({"kind": "title", "text": title})
        title_added = True
    for block in cover_blocks_raw:
        if block.get("kind") == "p":
            text = str(block.get("text") or "").strip()
            if not text:
                continue
            if re.fullmatch(r"PART\s+\d+", text, re.I):
                continue
            if text == title:
                if not title_added:
                    cover_blocks.append({"kind": "title", "text": text})
                    title_added = True
                continue
            if not title_added:
                cover_blocks.append({"kind": "eyebrow", "text": text})
                continue
            if not subtitle_added and not _META_RE.match(text):
                cover_blocks.append({"kind": "subtitle", "text": text})
                subtitle_added = True
                continue
            cover_blocks.append({"kind": "meta", "text": text})
        elif block.get("kind") == "t":
            rows = [[str(c) for c in row] for row in (block.get("rows") or [])]
            if rows:
                # A Word cover may carry its banner as a 1×1 table and its KPI
                # cards as a single row of cells.  Neither makes sense as a
                # plain table in the foreground editor: the banner duplicates
                # the title/subtitle, and four KPI cards get squeezed into one
                # narrow row.  Convert/skip them instead.
                flat = " ".join(cell for row in rows for cell in row)
                if all(len(row) == 1 for row in rows) and (
                    "ANNUAL REVIEW" in flat.upper() or title in flat
                ):
                    continue
                if len(rows) == 1 and len(rows[0]) >= 2 and any(
                    any(ch.isdigit() for ch in cell) for cell in rows[0]
                ):
                    cover_blocks.append({"kind": "meta", "text": "  ·  ".join(rows[0])})
                    continue
                cover_blocks.append({"kind": "table", "rows": rows})
        elif block.get("kind") == "image":
            cover_blocks.append({"kind": "image", "doc": str(path), "member": block.get("member") or ""})
    if not title_added:
        cover_blocks.insert(0, {"kind": "title", "text": title})
    pages: list[dict] = [
        {
            "kind": "word",
            "mode": "cover",
            "title": title,
            "doc_title": title,
            "blocks": cover_blocks,
        }
    ]
    sections: list[dict] = []
    current: dict | None = None
    for block in blocks[rest_start:]:
        if block.get("kind") == "p":
            text = str(block.get("text") or "").strip()
            if not text:
                continue
            if _is_heading(block):
                current = {"title": _clean(text, 52, True), "blocks": []}
                sections.append(current)
                continue
            if current is None:
                current = {"title": _clean("主要内容" if first_heading is None else title, 52, True), "blocks": []}
                sections.append(current)
            bullet = _strip_bullet(text)
            current["blocks"].append({"kind": "bullet" if bullet is not None else "para", "text": bullet if bullet is not None else text})
        elif block.get("kind") == "t":
            if current is None:
                current = {"title": _clean("主要内容" if first_heading is None else title, 52, True), "blocks": []}
                sections.append(current)
            rows = [[str(c) for c in row] for row in (block.get("rows") or [])]
            if rows:
                current["blocks"].append({"kind": "table", "rows": rows})
        elif block.get("kind") == "image":
            if current is None:
                current = {"title": _clean("主要内容" if first_heading is None else title, 52, True), "blocks": []}
                sections.append(current)
            current["blocks"].append({"kind": "image", "doc": str(path), "member": block.get("member") or ""})

    for section in sections:
        heading = {"kind": "heading", "text": section["title"]}
        page_blocks = [heading]
        text_chars = 0
        for block in section["blocks"]:
            if block["kind"] == "table":
                page_blocks.append(block)
                continue
            text_len = len(str(block.get("text") or ""))
            if len(page_blocks) >= 7 or text_chars + text_len > 420:
                pages.append(
                    {
                        "kind": "word",
                        "mode": "content",
                        "title": section["title"],
                        "doc_title": title,
                        "blocks": page_blocks,
                    }
                )
                page_blocks = [{"kind": "heading", "text": f"{section['title']}（续）"}]
                text_chars = 0
            page_blocks.append(block)
            text_chars += text_len
        if len(page_blocks) > 1:
            pages.append(
                {
                    "kind": "word",
                    "mode": "content",
                    "title": section["title"],
                    "doc_title": title,
                    "blocks": page_blocks,
                }
            )
    if len(pages) == 1:
        pages.append(
            {
                "kind": "word",
                "mode": "content",
                "title": title,
                "doc_title": title,
                "blocks": [{"kind": "para", "text": "（未识别到正文内容）"}],
            }
        )
    return {
        "title": title,
        "subtitle": "",
        "label": _clean_label(f"WORD · {title}"),
        "pages": pages,
    }


# ── Brief assembly: one video per document type ─────────────────────────────

def _read_records(manifests: list[Path]) -> list[dict]:
    records = []
    for p in manifests:
        try:
            manifest = json.loads(p.read_text(encoding="utf-8"))
        except Exception:
            continue
        fp = manifest.get("file_path")
        if not fp:
            continue
        path = Path(fp)
        dt = str(manifest.get("doc_type") or "").lower()
        records.append(
            {
                "manifest_path": p,
                "manifest": manifest,
                "path": path,
                "doc_type": dt,
                "timeline": _timeline_entries(manifest, p),
                "title": _doc_title(manifest, path, dt),
            }
        )
    return records


def _fallback_doc(record: dict) -> dict:
    manifest = record["manifest"]
    title = record["title"]
    pages = sorted(manifest.get("page_or_section_map") or [], key=lambda p: int(p.get("index", 0)))
    slides = []
    for item in pages[1:]:
        slides.append({"title": _clean(item.get("title") or "", 52, True), "body": "", "points": []})
    return {
        "title": title,
        "subtitle": "",
        "label": _clean_label(f"{DOC_LABELS.get(record['doc_type'], 'DOC')} · {title}"),
        "slides": slides,
    }


def _select_indices(total: int, count: int | None) -> list[int]:
    if count is None or count >= total:
        return list(range(total))
    if count <= 0:
        return []
    if count == 1:
        return [0]
    return sorted({round(j * (total - 1) / (count - 1)) for j in range(count)})


def _fallback_pages(record: dict, dt: str, message: str) -> list[dict]:
    title = record["title"]
    if dt == "docx":
        return [
            {
                "kind": "word",
                "mode": "cover",
                "title": title,
                "doc_title": title,
                "blocks": [
                    {"kind": "title", "text": title},
                    {"kind": "para", "text": message},
                ],
            }
        ]
    if dt == "xlsx":
        return [
            {
                "kind": "excel",
                "mode": "sheet",
                "title": title,
                "doc_title": title,
                "ui": {
                    "view_rows": 10,
                    "view_cols": 8,
                    "col_widths": [12] * 8,
                    "row_heights": [18] * 10,
                    "cells": [{"r": 1, "c": 1, "ref": "A1", "text": message, "size": 12}],
                    "merges": [],
                    "focus_refs": ["A1"],
                    "sheet_names": [title],
                    "sheet_index": 0,
                    "filename": record["path"].name,
                },
            }
        ]
    doc = _fallback_doc(record)
    doc["theme"] = THEME
    doc["art"] = ART
    model = compile_brief(doc)
    pages = model["deck"]["slides"]
    for page in pages:
        page["kind"] = "ppt"
    return pages


def _build_documents(records: list[dict], max_pages: int, errors: list[str]) -> list[dict]:
    documents: list[dict] = []
    for record in records:
        dt = record["doc_type"]
        pages: list[dict] = []
        try:
            if dt == "pptx":
                doc = _pptx_doc(record)
                style = str(record["manifest"].get("style_preset") or "")
                doc_theme = {
                    "cute_peach": "cute_peach",
                    "corporate_blue": "ocean",
                    "warm_gold": "ember",
                    "editorial_wood": "ember",
                    "editorial_forest": "forest",
                }.get(style, THEME)
                doc["theme"] = doc_theme
                doc["art"] = ART
                model = compile_brief(doc)
                pages = model["deck"]["slides"]
                for page in pages:
                    page["kind"] = "ppt"
                    page["doc_title"] = doc["title"]
            elif dt == "xlsx":
                pages = _xlsx_ui_doc(record)["pages"]
            elif dt == "docx":
                pages = _docx_ui_doc(record)["pages"]
            else:
                continue
        except Exception as exc:
            errors.append(f"{dt} {record['title']}: {type(exc).__name__}: {exc}")
            pages = _fallback_pages(record, dt, f"内容提取失败：{type(exc).__name__}: {exc}")
        if not pages:
            pages = _fallback_pages(record, dt, "内容为空")
        if max_pages > 0:
            indices = _select_indices(len(pages), max_pages)
            pages = [pages[i] for i in indices]
        if not pages:
            continue
        if dt == "pptx":
            total = len(pages)
            for n_page, slide in enumerate(pages, 1):
                for element in slide.get("elements", []):
                    if element.get("name") == "index":
                        element["text"] = f"{n_page:02}   /   {total:02}"
                        element["lines"] = [element["text"]]
        documents.append(
            {
                "doc_type": dt,
                "label": DOC_LABELS.get(dt, dt.upper()),
                "title": record["title"],
                "file_path": str(record["path"]),
                "model": {"deck": {"slides": pages}, "theme": doc_theme if dt == "pptx" else THEME, "art": ART},
                "pages": len(pages),
            }
        )
    if not documents:
        raise RuntimeError("没有可演示的文档")
    return documents


# ── Video / replay / gif ────────────────────────────────────────────────────

def _render_video(model: dict, schedules: list[dict], out_path: Path, fps: int) -> dict:
    ffmpeg = _find_ffmpeg()
    out_path.parent.mkdir(parents=True, exist_ok=True)
    cmd = [
        ffmpeg,
        "-y",
        "-v",
        "error",
        "-f",
        "rawvideo",
        "-pix_fmt",
        "rgb24",
        "-s",
        f"{W}x{H}",
        "-r",
        str(fps),
        "-i",
        "-",
        "-an",
        "-c:v",
        "libx264",
        "-crf",
        "17",
        "-preset",
        "veryfast",
        "-pix_fmt",
        "yuv420p",
        "-movflags",
        "+faststart",
        str(out_path),
    ]
    proc = subprocess.Popen(cmd, stdin=subprocess.PIPE, stderr=subprocess.PIPE)
    if proc.stdin is None:
        raise RuntimeError("ffmpeg stdin 不可用")
    try:
        for i, schedule in enumerate(schedules):
            print(f"Rendering {i + 1}/{len(schedules)}", flush=True)
            for n in range(schedule["frames"]):
                if schedule.get("kind") in ("excel", "word"):
                    image = render_ui_frame(model, i, schedule, n)
                else:
                    image = frame(model, i, schedule, n)
                proc.stdin.write(image.tobytes())
    finally:
        try:
            proc.stdin.close()
        except Exception:
            pass
    stderr = proc.stderr.read().decode("utf-8", "replace") if proc.stderr is not None else ""
    code = proc.wait()
    if code != 0:
        raise RuntimeError(f"ffmpeg 编码失败（exit {code}）: {stderr.strip()[-800:]}")
    return {"status": "ok", "video_bytes": out_path.stat().st_size if out_path.exists() else 0}


def _replay(model: dict, schedules: list[dict], artifacts: Path, movie: Path) -> Path:
    template = (SCRIPTS / "player.html").read_text(encoding="utf-8")
    seconds = schedules[0]["frames"] / schedules[0]["fps"]
    chapters = []
    for i, page in enumerate(model["deck"]["slides"]):
        title = html.escape(page["title"])
        chapters.append(
            f'<button data-time="{i * seconds:.6f}"><b>{i + 1:02}</b><span>{title}</span></button>'
        )
    before, after = template.split("VIDEO_BASE64")
    before = before.replace("{{count}}", str(len(schedules[0]["workers"])))
    after = after.replace("{{chapters}}", "".join(chapters))
    target_path = artifacts / "replay.html"
    with target_path.open("wb") as target, movie.open("rb") as source:
        target.write(before.encode())
        while chunk := source.read(3 * 256 * 1024):
            target.write(base64.b64encode(chunk))
        target.write(after.encode())
    return target_path


def _make_gif(movie: Path, out_path: Path, seconds: int = 21) -> Path:
    ffmpeg = _find_ffmpeg()
    filters = (
        "fps=10,scale=720:-2:flags=lanczos,split[a][b];"
        "[a]palettegen=max_colors=160:stats_mode=diff[p];"
        "[b][p]paletteuse=dither=bayer:bayer_scale=4:diff_mode=rectangle"
    )
    subprocess.run(
        [
            ffmpeg,
            "-y",
            "-v",
            "error",
            "-t",
            str(seconds),
            "-i",
            str(movie),
            "-filter_complex",
            filters,
            "-loop",
            "0",
            str(out_path),
        ],
        check=True,
    )
    return out_path


# ── Main entry ──────────────────────────────────────────────────────────────

def _open_existing(out_root: Path | None, out: str | None, open_foreground: bool) -> dict:
    paths: list[Path] = []
    if out and out.lower().endswith(".mp4"):
        video_path = Path(out)
        if not video_path.is_absolute():
            video_path = (Path.cwd() / video_path).resolve()
        paths = [video_path]
    else:
        root = Path(out_root) if out_root else Path.cwd()
        paths = [root / name for name in ("PPT.mp4", "EXCEL.mp4", "WORD.mp4") if (root / name).exists()]
        if not paths:
            video_path = root / "swarm.mp4"
            if video_path.exists():
                paths = [video_path]
        if not paths:
            candidates = sorted(
                list(root.glob("swarm*.mp4")) + list(root.glob("foreground_demo*.mp4")),
                key=lambda p: p.stat().st_mtime,
                reverse=True,
            )
            if not candidates:
                raise FileNotFoundError(
                    "没有找到演示视频；请将 --dir/--out-dir 指向包含 _office_manifest_*.json 或 PPT.mp4/EXCEL.mp4/WORD.mp4 的目录，或用 --out 指定视频路径。"
                )
            paths = [candidates[0]]
    opened = False
    open_errors: list[str] = []
    if open_foreground:
        for video_path in paths:
            if video_path.exists():
                try:
                    os.startfile(str(video_path))
                    opened = True
                except OSError as exc:
                    open_errors.append(f"无法前台打开 {video_path}: {exc}")
                time.sleep(0.8)
    return {
        "status": "opened_existing",
        "video_path": str(paths[0]),
        "video_paths": [str(p) for p in paths],
        "opened_foreground": opened,
        "errors": open_errors,
    }


def generate(
    manifest_paths: list[str] | None = None,
    out_dir: str | None = None,
    manifest_dir: str | None = None,
    out: str | None = None,
    max_pages: int = 0,
    fps: int = FPS_DEFAULT,
    seconds_per_page: float = SECONDS_PER_PAGE,
    open_foreground: bool = True,
    video: bool = True,
) -> dict:
    """Stage-04 main entry.

    Either pass manifest paths, a directory containing manifests, or an existing
    output directory that already has manifests.  If no manifests are given and
    ``out`` is an existing mp4 path or a directory containing ``swarm.mp4`` /
    ``foreground_demo.mp4``, the already-rendered video is simply opened in the
    foreground.  Otherwise each document type is rendered to its own video.
    """
    if fps <= 0 or fps > 60:
        raise ValueError("fps 必须在 1–60 之间")
    if not 3 <= seconds_per_page <= 30:
        raise ValueError("seconds_per_page 必须在 3–30 之间")
    if max_pages < 0:
        raise ValueError("max_pages 不能为负数（0 表示全部页面）")

    out_root = Path(out_dir) if out_dir else None
    manifests: list[Path] = []
    if manifest_paths:
        manifests = _find_manifests(manifest_paths, manifest_dir)
    elif manifest_dir:
        try:
            manifests = _find_manifests([], manifest_dir)
        except FileNotFoundError:
            manifests = []
    elif out_root is not None:
        try:
            manifests = _find_manifests([], str(out_root))
        except FileNotFoundError:
            manifests = []

    if not manifests:
        open_root = out_root or (Path(manifest_dir) if manifest_dir else None)
        if out_root is None and manifest_dir:
            out_root = Path(manifest_dir)
        if out and out.lower().endswith(".mp4"):
            return _open_existing(out_root, out, open_foreground)
        if out_root is not None or manifest_dir:
            return _open_existing(open_root, None, open_foreground)
        raise ValueError("需要 --manifest、--dir 或 --out")

    if out_root is None:
        out_root = manifests[0].parent
    out_root = out_root.resolve()

    errors: list[str] = []
    records = _read_records(manifests)
    if not records:
        raise RuntimeError("manifest 指向的文档记录无法读取")
    documents = _build_documents(records, max_pages, errors)
    if out and len(documents) > 1:
        raise ValueError("--out 仅支持单个文档；多文档请使用 --out-dir（将生成 PPT.mp4 / EXCEL.mp4 / WORD.mp4）")
    out_root.mkdir(parents=True, exist_ok=True)
    videos: list[dict] = []
    total_pages = 0
    all_durations = 0.0
    total_video_bytes = 0

    for doc in documents:
        label = doc["label"]
        model = doc["model"]
        pages = model["deck"]["slides"]
        if doc["doc_type"] == "pptx":
            schedules = plan_motion(model, WORKERS, seconds_per_page, fps)
        else:
            schedules = [
                plan_ui_page(page, WORKERS, seconds_per_page, fps)
                for i, page in enumerate(pages)
            ]
        total_pages += len(schedules)
        all_durations += sum(s["frames"] for s in schedules) / fps
        doc_dir = out_root / label
        doc_dir.mkdir(parents=True, exist_ok=True)
        public_schedules = [
            {k: v for k, v in schedule.items() if k not in ("page", "layout", "geo")}
            for schedule in schedules
        ]
        _write_json(doc_dir / "project.json", {"model": model, "motion": public_schedules})

        for i, schedule in enumerate(schedules):
            if schedule.get("kind") in ("excel", "word"):
                final = render_ui_frame(model, i, schedule, schedule["frames"] - 1)
            else:
                final = frame(model, i, schedule, schedule["frames"] - 1)
            final.save(doc_dir / f"slide-{i + 1:02}.png")

        if out and len(documents) == 1:
            doc_video_path = Path(out)
            if not doc_video_path.is_absolute():
                doc_video_path = (Path.cwd() / doc_video_path).resolve()
        else:
            doc_video_path = out_root / f"{label}.mp4"

        render_info = {"video_bytes": 0}
        if video:
            render_info = _render_video(model, schedules, doc_video_path, fps)
            _replay(model, schedules, doc_dir, doc_video_path)
            try:
                _make_gif(doc_video_path, doc_dir / "preview.gif")
            except Exception as exc:
                errors.append(f"{label} preview.gif: {type(exc).__name__}: {exc}")

        bytes_value = render_info.get("video_bytes", 0)
        total_video_bytes += bytes_value
        videos.append(
            {
                "doc_type": doc["doc_type"],
                "label": label,
                "title": doc["title"],
                "file_path": doc["file_path"],
                "pages": len(schedules),
                "video_path": str(doc_video_path),
                "video_bytes": bytes_value,
                "artifacts": {
                    "dir": str(doc_dir),
                    "project": str(doc_dir / "project.json"),
                    "replay": str(doc_dir / "replay.html") if video else None,
                    "preview_gif": str(doc_dir / "preview.gif") if video else None,
                },
            }
        )

    opened = False
    if open_foreground and video:
        for item in videos:
            video_path = Path(item["video_path"])
            if video_path.exists():
                try:
                    os.startfile(str(video_path))
                    opened = True
                except OSError as exc:
                    errors.append(f"无法前台打开 {video_path}: {exc}")
                time.sleep(0.8)

    result = {
        "status": "cinematic_complete",
        "video_path": videos[0]["video_path"] if videos else None,
        "video_paths": [item["video_path"] for item in videos],
        "video_bytes": total_video_bytes,
        "width": W,
        "height": H,
        "fps": fps,
        "seconds_per_page": seconds_per_page,
        "pages": total_pages,
        "documents": videos,
        "workers": WORKERS,
        "duration_seconds": round(all_durations, 2),
        "opened_foreground": opened,
        "errors": errors,
        "manifests": [str(p) for p in manifests],
        "output_dir": str(out_root),
        "artifacts": {
            "dir": str(out_root),
            "documents": [item["artifacts"] for item in videos],
        },
        "completed_at": time.strftime("%Y-%m-%d %H:%M:%S"),
    }
    _write_json(out_root / "_cinematic_result.json", result)
    return result


if __name__ == "__main__":
    import argparse

    ap = argparse.ArgumentParser(description="Stage 04 — PPT/Excel/Word 前台多光标演示")
    ap.add_argument("--manifest", action="append", default=[])
    ap.add_argument("--dir")
    ap.add_argument("--out-dir")
    ap.add_argument("--out")
    ap.add_argument("--max-pages", type=int, default=0)
    ap.add_argument("--fps", type=int, default=FPS_DEFAULT)
    ap.add_argument("--seconds-per-page", type=float, default=SECONDS_PER_PAGE)
    ap.add_argument("--no-open", action="store_true")
    ap.add_argument("--no-video", action="store_true")
    args = ap.parse_args()
    result = generate(
        args.manifest,
        args.out_dir,
        args.dir,
        args.out,
        max_pages=args.max_pages,
        fps=args.fps,
        seconds_per_page=args.seconds_per_page,
        open_foreground=not args.no_open,
        video=not args.no_video,
    )
    print(json.dumps(result, ensure_ascii=False, indent=2))
