"""review.py — 03-review: 重新打开最终文件，做独立、只读的交付前审核。"""
from __future__ import annotations

import json
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[2] / "02-build" / "engine"))
import office_core as oc  # noqa: E402
import office_host as oh  # noqa: E402

import pythoncom  # noqa: E402
import win32com.client  # noqa: E402


def _review_host(manifest: dict, kind: str) -> str:
    """审核沿用成品声明的实际宿主；旧 manifest 没有该字段时自动选择。"""
    declared = manifest.get("office_host") or "auto"
    if str(declared).strip().lower() == "auto":
        return oh.resolve_host("auto", kind)
    return oh.ensure_resolved_host(declared, kind)


def _add(checks: list, defects: list, name: str, ok: bool, detail: str = "", location: str = ""):
    checks.append({"name": name, "status": "pass" if ok else "fail", "detail": str(detail)[:500]})
    if not ok:
        defects.append({"location": location or name, "issue": detail or name,
                        "suggestion": "回到 02-build 修复对应元素/章节后重新审核"})


def _close_quiet(app, kind: str):
    try:
        if kind == "impress":
            for p in list(app.Presentations):
                p.Close()
        elif kind == "writer":
            for d in list(app.Documents):
                d.Close(False)
        elif kind == "calc":
            for wb in list(app.Workbooks):
                wb.Close(False)
    except Exception:
        pass
    try:
        app.Quit()
    except Exception:
        pass


def _review_ppt(path: Path, manifest: dict, checks: list, defects: list):
    # Stage 02 builds in a hidden instance and exits.  Review opens its own
    # independent hidden instance, validates read-only, closes and quits; it
    # must never surface a PowerPoint window (stage 04 renders pages later).
    import win32gui
    import win32process

    def _visible_ppt_windows() -> set[int]:
        found: set[int] = set()
        def cb(h, _):
            try:
                if win32gui.IsWindowVisible(h):
                    cls = win32gui.GetClassName(h)
                    if cls == "PPTFrameClass":
                        found.add(int(h))
            except Exception:
                pass
        win32gui.EnumWindows(cb, None)
        return found

    host = _review_host(manifest, "impress")
    before_wins = _visible_ppt_windows() if host == "msoffice" else set()
    app = oc._dispatch("impress", visible=False, host=host)
    pres = None
    try:
        # Hide any frame window created with this hidden instance as a belt and
        # braces measure (some Office builds still create a blank shell window).
        if host == "msoffice":
            new_wins = _visible_ppt_windows() - before_wins
            for h in new_wins:
                try:
                    win32gui.ShowWindow(h, 0)
                except Exception:
                    pass
        try:
            pres = app.Presentations.Open(str(path), ReadOnly=True, Untitled=False, WithWindow=False)
        except Exception:
            pres = app.Presentations.Open(str(path), ReadOnly=True, Untitled=True, WithWindow=False)
        _add(checks, defects, "file_open", True, f"PowerPoint opened {path.name}")
        slides = pres.Slides
        n = int(slides.Count)
        pc = int(manifest.get("page_count") or 0)
        _add(checks, defects, "page_count", n >= max(pc, 1), f"actual slides={n}, required>={max(pc, 1)}")
        text_all = []
        overflow = []
        text_shapes = []
        for si in range(1, n + 1):
            slide = slides.Item(si)
            for shi in range(1, slide.Shapes.Count + 1):
                shp = slide.Shapes.Item(shi)
                try:
                    if shp.HasTextFrame and shp.TextFrame.HasText:
                        txt = shp.TextFrame.TextRange.Text
                        text_all.append(txt)
                    else:
                        txt = ""
                except Exception:
                    txt = ""
                try:
                    l, t, w, h = float(shp.Left), float(shp.Top), float(shp.Width), float(shp.Height)
                    if l < -2 or t < -2 or l + w > 962 or t + h > 542:
                        overflow.append(f"slide {si}: {shi} ({l:.1f},{t:.1f},{w:.1f},{h:.1f})")
                    if txt:
                        text_shapes.append((si, shi, l, t, w, h, txt[:40]))
                        try:
                            tf = shp.TextFrame2.TextRange
                            bh = float(tf.BoundHeight)
                            bw = float(tf.BoundWidth)
                            if bh > h + 6 or (w < 20 and bw > w + 6):
                                overflow.append(f"slide {si}: {shi} text overflow bound={bw:.1f}x{bh:.1f} box={w:.1f}x{h:.1f}")
                        except Exception:
                            pass
                except Exception:
                    pass
        _add(checks, defects, "ppt_overflow", not overflow, "; ".join(overflow[:8]) or "no overflow detected",
             "PPT 溢出")
        # overlap between text-bearing shapes (not intentional text-over-card)
        overlaps = []
        for i in range(len(text_shapes)):
            for j in range(i + 1, len(text_shapes)):
                a = text_shapes[i]; b = text_shapes[j]
                if a[0] != b[0]:
                    continue
                ix1, iy1 = max(a[2], b[2]), max(a[3], b[3])
                ix2, iy2 = min(a[2] + a[4], b[2] + b[4]), min(a[3] + a[5], b[3] + b[5])
                if ix2 > ix1 and iy2 > iy1:
                    inter = (ix2 - ix1) * (iy2 - iy1)
                    small = max(1.0, min(a[4] * a[5], b[4] * b[5]))
                    if inter / small > 0.72:
                        overlaps.append(f"slide {a[0]}: shape {a[1]}↔{b[1]}")
        _add(checks, defects, "ppt_overlap", not overlaps, "; ".join(overlaps[:8]) or "no text overlap detected", "PPT 重叠")
        all_text = "\n".join(text_all)
        for sec in manifest.get("mandatory_sections") or []:
            _add(checks, defects, f"mandatory:{sec}", str(sec) in all_text,
                 "found" if str(sec) in all_text else "缺少必需章节", f"PPT 缺失章节：{sec}")
    finally:
        try:
            if pres is not None:
                pres.Close()
        except Exception:
            pass
        _close_quiet(app, "impress")


def _review_word(path: Path, manifest: dict, checks: list, defects: list):
    host = _review_host(manifest, "writer")
    app = oc._dispatch("writer", visible=False, host=host)
    doc = None
    try:
        doc = app.Documents.Open(str(path), ConfirmConversions=False, ReadOnly=True, AddToRecentFiles=False)
        _add(checks, defects, "file_open", True, f"Word opened {path.name}; paragraphs={doc.Paragraphs.Count}")
        all_text = doc.Range().Text
        headings = 0
        for p in doc.Paragraphs:
            try:
                lvl = int(p.OutlineLevel)
                if 1 <= lvl <= 3:
                    headings += 1
            except Exception:
                pass
        req = len(manifest.get("mandatory_sections") or [])
        _add(checks, defects, "word_structure", headings >= req,
             f"headings(level1-3)={headings}, mandatory_sections={req}")
        for sec in manifest.get("mandatory_sections") or []:
            _add(checks, defects, f"mandatory:{sec}", str(sec) in all_text,
                 "found" if str(sec) in all_text else "缺少必需章节", f"Word 缺失章节：{sec}")
        _add(checks, defects, "word_integrity", True, f"inline_shapes={doc.InlineShapes.Count}, tables={doc.Tables.Count}")
    finally:
        try:
            if doc is not None:
                doc.Close(False)
        except Exception:
            pass
        _close_quiet(app, "writer")


def _review_excel(path: Path, manifest: dict, checks: list, defects: list):
    host = _review_host(manifest, "calc")
    app = oc._dispatch("calc", visible=False, host=host)
    app.DisplayAlerts = False
    wb = None
    try:
        wb = app.Workbooks.Open(str(path), ReadOnly=True, UpdateLinks=0)
        _add(checks, defects, "file_open", True, f"Excel opened {path.name}; sheets={wb.Worksheets.Count}")
        sheets = [ws.Name for ws in wb.Worksheets]
        check_sheets = [p.get("title") for p in manifest.get("page_or_section_map") or [] if p.get("title")]
        missing = [s for s in check_sheets if s not in sheets]
        _add(checks, defects, "excel_sheets", not missing,
             f"sheets={sheets}; expected={check_sheets}; missing={missing}")
        # non-empty key sheets
        empties = []
        for ws in wb.Worksheets:
            try:
                if ws.UsedRange.Rows.Count <= 1 and ws.UsedRange.Columns.Count <= 1:
                    v = ws.Cells(1, 1).Value
                    if v in (None, ""):
                        empties.append(ws.Name)
            except Exception:
                pass
        _add(checks, defects, "excel_nonempty", not empties, f"empty sheets={empties}")
        # formula errors
        errors = []
        for ws in wb.Worksheets:
            try:
                cells = ws.UsedRange.SpecialCells(2, 16)  # xlCellTypeFormulas, xlErrors
                if cells is not None:
                    for c in cells:
                        errors.append(f"{ws.Name}!{c.Address}")
            except Exception:
                pass
        _add(checks, defects, "excel_no_error_values", not errors, "; ".join(errors[:8]) or "no error values")
        # all mandatory section tokens
        text_parts = []
        for ws in wb.Worksheets:
            text_parts.append(ws.Name)
            try:
                vals = ws.UsedRange.Value
                if isinstance(vals, tuple):
                    for row in vals:
                        if isinstance(row, tuple):
                            text_parts.extend(str(x) for x in row if x is not None)
                        elif row is not None:
                            text_parts.append(str(row))
                elif vals is not None:
                    text_parts.append(str(vals))
            except Exception:
                pass
        all_text = "\n".join(text_parts)
        for sec in manifest.get("mandatory_sections") or []:
            _add(checks, defects, f"mandatory:{sec}", str(sec) in all_text,
                 "found" if str(sec) in all_text else "缺少必需章节", f"Excel 缺失章节：{sec}")
    finally:
        try:
            if wb is not None:
                wb.Close(False)
        except Exception:
            pass
        _close_quiet(app, "calc")


def review_manifest(manifest_path: str | Path) -> dict:
    manifest_path = Path(manifest_path).expanduser().resolve()
    manifest = oc._read_json(manifest_path)
    path = Path(manifest.get("file_path", ""))
    kind = {"pptx": "impress", "ppt": "impress", "docx": "writer", "word": "writer",
            "xlsx": "calc", "excel": "calc"}.get(str(manifest.get("doc_type", "")).lower())
    checks: list[dict] = []
    defects: list[dict] = []
    if not path.exists():
        _add(checks, defects, "file_exists", False, f"文件不存在: {path}", str(path))
    elif kind is None:
        _add(checks, defects, "doc_type", False, f"未知 doc_type: {manifest.get('doc_type')}", "manifest.doc_type")
    else:
        try:
            pythoncom.CoInitialize()
            {"impress": _review_ppt, "writer": _review_word, "calc": _review_excel}[kind](path, manifest, checks, defects)
        except Exception as exc:
            _add(checks, defects, "file_open", False, f"{type(exc).__name__}: {exc}", str(path))
    passed = not defects and bool(checks)
    result = {
        "passed": passed,
        "defects": defects,
        "checks": checks,
        "manifest": str(manifest_path),
        "file_path": str(path),
        "reviewed_at": oc.datetime.now().isoformat(timespec="seconds"),
    }
    for rp in (manifest_path.parent / "_review_result.json",
               manifest_path.parent / f"_review_result_{path.stem}.json"):
        try:
            oc._write_json(rp, result)
        except Exception:
            pass
    return result


if __name__ == "__main__":
    mp = sys.argv[1] if len(sys.argv) > 1 else ""
    print(json.dumps(review_manifest(mp), ensure_ascii=False, indent=2))
    sys.exit(0 if review_manifest(mp).get("passed") else 1)
