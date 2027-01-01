"""office_core.py — 预置 Microsoft Office / WPS Office COM 生产引擎核心。

架构来源（以用户提供的本地源码为参考并做了本机适配）：
- harness-anything/cli_anything/wps：会话式项目模型、COM 后端、WPS→MS Office 映射；
- 本文件只允许被 02-build/engine/office_cli.py 调用，不供 AI 临时改写。

02-build 为纯后台生产：使用独立隐藏的 Word / Excel / PowerPoint（MS Office 或
WPS Office，由 office_host=auto 自动选择）COM 实例，真实保存后关闭文档并退出
应用。
前台光标演示由 04-cinematic 负责，阶段 2/3 不弹出 Office 窗口。
"""
from __future__ import annotations

import json
import math
import os
import re
import sys
import time
import traceback
from datetime import datetime
from pathlib import Path
from typing import Any

# ── 本机运行环境引导（pywin32 / Pillow 位于工作区 video_work/pylibs）──────────


def _bootstrap_python_paths() -> None:
    here = Path(__file__).resolve()
    candidates: list[Path] = []
    for env_name in ("OFFICE_SKILL_PYLIB", "LIVE_OFFICE_PYLIB"):
        val = os.environ.get(env_name)
        if val:
            candidates.append(Path(val))
    for parent in here.parents:
        candidates.append(parent / "video_work" / "pylibs_fix")
        candidates.append(parent / "video_work" / "pylibs")
        candidates.append(parent / "ai-office" / "video_work" / "pylibs_fix")
        candidates.append(parent / "ai-office" / "video_work" / "pylibs")
    candidates.append(Path(r"E:\deepseek工作区\video_work\pylibs_fix"))
    candidates.append(Path(r"E:\deepseek工作区\video_work\pylibs"))
    add_paths: list[str] = []
    dll_dirs: list[Path] = []
    for root in candidates:
        if not root.exists():
            continue
        if not any((root / name).exists() for name in ("win32com", "PIL", "pypdfium2", "win32")):
            continue
        for sub in (root, root / "win32", root / "win32" / "lib", root / "pywin32_system32"):
            if sub.exists() and str(sub) not in add_paths:
                add_paths.append(str(sub))
        dll_dir = root / "pywin32_system32"
        if dll_dir.exists() and dll_dir not in dll_dirs:
            dll_dirs.append(dll_dir)
    # Keep priority order: the first candidate that has pywin32/PIL wins.
    for path in add_paths:
        if path in sys.path:
            sys.path.remove(path)
    sys.path[:0] = add_paths
    for dll_dir in dll_dirs:
        os.environ["PATH"] = str(dll_dir) + os.pathsep + os.environ.get("PATH", "")
        try:
            os.add_dll_directory(str(dll_dir))
        except Exception:
            pass


_bootstrap_python_paths()

import win32com.client  # noqa: E402
import pythoncom  # noqa: E402
from PIL import Image, ImageDraw, ImageFont  # noqa: E402

import office_host as oh  # noqa: E402

# Absorb the vendored source packages into the live build path.  These are
# local copies of harness-anything's WPS CLI backend and the ppt-engine element
# library.  The live build path selects Microsoft Office or WPS Office through
# office_host.py, while these vendored document/save helpers stay host-neutral.
# Keeping the import here makes the build path depend on the actual upstream
# code rather than merely shipping it beside our engine.
_VENDOR = Path(__file__).resolve().parent / "vendor"
for _vendor_sub in (_VENDOR / "ppt-engine", _VENDOR / "cli_anything"):
    if _vendor_sub.exists() and str(_vendor_sub) not in sys.path:
        sys.path.insert(0, str(_vendor_sub))
try:  # noqa: E402
    from pptengine import elements as pe  # type: ignore
    from cli_anything.wps.utils import wps_backend as wpsbe  # type: ignore
except Exception as _vendor_import_error:  # pragma: no cover - reports clearly if vendor missing
    pe = None
    wpsbe = None
    _VENDOR_IMPORT_ERROR = _vendor_import_error
else:
    _VENDOR_IMPORT_ERROR = None


# ── Theme / helpers ──────────────────────────────────────────────────────────

THEMES: dict[str, dict[str, str]] = {
    "corporate_blue": {
        "navy": "#0E2238", "primary": "#1D4E72", "accent": "#2C7A76",
        "gold": "#C5A35B", "light": "#F5F3EE", "paper": "#FFFFFF",
        "ink": "#17202A", "muted": "#6D7884", "border": "#E1E5E8",
        "panel": "#17344C", "sand": "#E9E2D6",
    },
    "warm_gold": {
        "navy": "#3B2F2A", "primary": "#8A5A3B", "accent": "#B7791F",
        "gold": "#C9A227", "light": "#FAF7F2", "paper": "#FFFFFF",
        "ink": "#2B2320", "muted": "#7A6A60", "border": "#E6DBD0",
        "panel": "#4A3A31", "sand": "#EADDCB",
    },
    "minimal_gray": {
        "navy": "#1F2933", "primary": "#3E4C59", "accent": "#52606D",
        "gold": "#A08C5B", "light": "#F5F7FA", "paper": "#FFFFFF",
        "ink": "#1F2933", "muted": "#616E7C", "border": "#D9E2EC",
        "panel": "#2E3A45", "sand": "#E5E8EC",
    },
    "tech_dark": {
        "navy": "#0B1F33", "primary": "#1F6FEB", "accent": "#2DD4BF",
        "gold": "#F2C94C", "light": "#F5F8FC", "paper": "#FFFFFF",
        "ink": "#0F172A", "muted": "#64748B", "border": "#D8E2EF",
        "panel": "#10263D", "sand": "#DCE4EE",
    },
    "editorial_wood": {
        "navy": "#1F2A2E", "primary": "#3F5A5E", "accent": "#7A8F6B",
        "gold": "#C4A15A", "light": "#F5F2EA", "paper": "#FFFDF8",
        "ink": "#1C2427", "muted": "#6E7678", "border": "#E2DDD2",
        "panel": "#2B393D", "sand": "#E7E1D4",
    },
    "jade_consulting": {
        "navy": "#0E2A24", "primary": "#1F5C50", "accent": "#4D8A78",
        "gold": "#C2A05A", "light": "#F2F5F1", "paper": "#FFFFFF",
        "ink": "#172320", "muted": "#68776F", "border": "#DCE5DF",
        "panel": "#14443A", "sand": "#E3E9E1",
    },
    "wine_editorial": {
        "navy": "#2C181B", "primary": "#6E2B33", "accent": "#9B6B45",
        "gold": "#C7A56A", "light": "#F7F2ED", "paper": "#FFFCF8",
        "ink": "#25181A", "muted": "#7D6B66", "border": "#E5D9D1",
        "panel": "#3B2226", "sand": "#E9DDD0",
    },
    "cute_peach": {
        "navy": "#6B4357", "primary": "#D989A2", "accent": "#8FC6B8",
        "gold": "#F2B56B", "light": "#FFF1F6", "paper": "#FFFBFD",
        "ink": "#4A3340", "muted": "#9B7B8A", "border": "#F3DCE5",
        "panel": "#824F64", "sand": "#F8DFE9",
    },
}
SUPPORTED_DOC_TYPES = {"pptx": "impress", "ppt": "impress", "excel": "calc", "xlsx": "calc",
                       "word": "writer", "docx": "writer"}
FONT_CN = "微软雅黑"
FONT_EN = "Segoe UI"


def theme_for(name: str | None) -> dict[str, str]:
    return THEMES.get(str(name or "corporate_blue"), THEMES["corporate_blue"])


def rgb(hex_color: str) -> int:
    """#RRGGBB -> Office COM RGB integer (BGR layout)."""
    h = str(hex_color or "#000000").strip().lstrip("#")
    if len(h) == 3:
        h = "".join(ch * 2 for ch in h)
    h = (h + "000000")[:6]
    return int(h[4:6] + h[2:4] + h[0:2], 16)


def _safe_float(v: Any, default: float = 0.0) -> float:
    try:
        return float(v)
    except (TypeError, ValueError):
        return default


def _safe_int(v: Any, default: int = 0) -> int:
    try:
        return int(v)
    except (TypeError, ValueError):
        return default


def _read_json(path: str | Path) -> dict:
    with open(path, "r", encoding="utf-8-sig") as f:
        return json.load(f)


def _write_json(path: str | Path, data: Any) -> None:
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    tmp = path.with_name(path.name + ".tmp")
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)
    os.replace(tmp, path)


def _sanitize_name(name: str) -> str:
    bad = '<>:"/\\|?*'
    s = "".join("_" if ch in bad else ch for ch in (name or "未命名文档")).strip().strip(".")
    return s or "未命名文档"


def _ext_for(doc_type: str) -> str:
    return {"impress": ".pptx", "calc": ".xlsx", "writer": ".docx"}.get(doc_type, ".pptx")


def _resolve_output(spec: dict) -> tuple[Path, bool]:
    out_dir = Path(spec.get("output_dir") or Path.cwd()).expanduser().resolve()
    out_dir.mkdir(parents=True, exist_ok=True)
    doc_type = SUPPORTED_DOC_TYPES.get(str(spec.get("doc_type", "pptx")).lower(), "impress")
    ext = _ext_for(doc_type)
    title = spec.get("file_name") or spec.get("title") or "office_report"
    stem = _sanitize_name(str(title))
    if stem.lower().endswith(ext):
        stem = stem[: -len(ext)]
    target = out_dir / f"{stem}{ext}"
    suffixed = False
    if target.exists():
        stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        target = out_dir / f"{stem}_{stamp}{ext}"
        suffixed = True
    return target, suffixed


# ── COM session helpers ──────────────────────────────────────────────────────


def _ppt_frame_pids() -> set[int]:
    """Return process ids owning PowerPoint frame windows."""
    import win32gui
    import win32process
    pids: set[int] = set()
    def cb(h, _):
        try:
            if win32gui.GetClassName(h) == "PPTFrameClass":
                pids.add(int(win32process.GetWindowThreadProcessId(h)[1]))
        except Exception:
            pass
    win32gui.EnumWindows(cb, None)
    return pids


def _visible_window_pids() -> set[int]:
    """所有可见顶层窗口的进程（用于隐藏任意 Office/WPS 新窗口）。"""
    import win32gui
    import win32process

    pids: set[int] = set()

    def cb(h, _):
        try:
            if win32gui.IsWindowVisible(h):
                pids.add(int(win32process.GetWindowThreadProcessId(h)[1]))
        except Exception:
            pass

    win32gui.EnumWindows(cb, None)
    return pids


def _hide_windows_for_pids(pids: set[int]) -> None:
    if not pids:
        return
    import win32gui
    import win32process
    def cb(h, _):
        try:
            if int(win32process.GetWindowThreadProcessId(h)[1]) in pids:
                win32gui.ShowWindow(h, 0)
        except Exception:
            pass
    win32gui.EnumWindows(cb, None)


def _dispatch(kind: str, visible: bool = False, host: str = "msoffice"):
    """Create an isolated COM application (MS Office or WPS).

    Stage 02 never shows a window by default.  ``kind`` is the engine's
    internal writer/calc/impress name; ``host`` is the resolved office host.
    """
    pythoncom.CoInitialize()
    if str(host or "auto").strip().lower() == "auto":
        host = oh.resolve_host("auto", kind)
    else:
        host = oh.ensure_resolved_host(host, kind)
    progid = oh.progid_for(host, kind)
    need_hide = bool(not visible and (kind == "impress" or host == "wps"))
    before = _visible_window_pids() if need_hide else set()
    # DispatchEx gives an independent process so a hidden build never touches
    # a user's already-open Office documents/processes.
    try:
        app = win32com.client.DispatchEx(progid)
    except Exception:
        # Some WPS builds do not implement DispatchEx for every ProgID.
        app = win32com.client.Dispatch(progid)
    try:
        app.DisplayAlerts = False
    except Exception:
        pass
    if host == "msoffice" and kind in ("writer", "calc"):
        try:
            app.Visible = bool(visible)
        except Exception:
            pass
    else:
        # WPS often accepts Visible=False for all three apps; MS PowerPoint has
        # no usable Visible=False, so fall back to hiding its new frame windows.
        try:
            app.Visible = bool(visible)
        except Exception:
            pass
        if need_hide:
            new_pids = _visible_window_pids() - before
            _hide_windows_for_pids(new_pids)
    return app


def _close_own_document(app, kind: str, target: Path) -> None:
    """Close only the document we created, then quit an empty app instance."""
    target_l = str(target).lower()
    try:
        if kind == "writer":
            for i in range(int(app.Documents.Count), 0, -1):
                d = app.Documents.Item(i)
                try:
                    if str(d.FullName).lower() == target_l:
                        d.Close(False)
                        break
                except Exception:
                    pass
            # Isolated hidden instance: always quit so no automation process
            # lingers after the background build.
            app.Quit(False)
        elif kind == "calc":
            for i in range(int(app.Workbooks.Count), 0, -1):
                wb = app.Workbooks.Item(i)
                try:
                    if str(wb.FullName).lower() == target_l:
                        wb.Close(False)
                        break
                except Exception:
                    pass
            # Isolated hidden instance: always quit (Workbooks.Count can lag
            # behind Close() for a moment and would otherwise leak EXCEL.EXE).
            app.Quit()
        elif kind == "impress":
            for i in range(int(app.Presentations.Count), 0, -1):
                p = app.Presentations.Item(i)
                try:
                    if str(p.FullName).lower() == target_l:
                        p.Close()
                        break
                except Exception:
                    pass
            app.Quit()
    except Exception:
        pass


def _window_rect(hwnd: int) -> tuple[int, int, int, int]:
    import win32gui
    return tuple(int(x) for x in win32gui.GetWindowRect(int(hwnd)))  # type: ignore[return-value]


def _find_ppt_hwnd() -> int:
    import win32gui
    found: list[int] = []
    def cb(h, _):
        try:
            if win32gui.GetClassName(h) == "PPTFrameClass" and win32gui.IsWindowVisible(h):
                found.append(int(h))
        except Exception:
            pass
    win32gui.EnumWindows(cb, None)
    return found[-1] if found else 0


def _office_hwnd(app, kind: str) -> int:
    try:
        if kind == "calc":
            return int(app.Hwnd)
        if kind == "writer":
            return int(app.ActiveWindow.Hwnd)
        if kind == "impress":
            try:
                return int(app.HWND)
            except Exception:
                return _find_ppt_hwnd()
    except Exception:
        pass
    return _find_ppt_hwnd() if kind == "impress" else 0


def _office_pid(app, kind: str, hwnd: int) -> int:
    try:
        import win32process
        return int(win32process.GetWindowThreadProcessId(int(hwnd))[1])
    except Exception:
        try:
            if kind == "calc":
                return int(app.Hwnd)
        except Exception:
            pass
    return 0


def _activate_window(hwnd: int) -> None:
    if not hwnd:
        return
    try:
        import win32gui, win32con
        if win32gui.IsIconic(int(hwnd)):
            win32gui.ShowWindow(int(hwnd), win32con.SW_RESTORE)
        win32gui.SetForegroundWindow(int(hwnd))
    except Exception:
        pass


class Timeline:
    def __init__(self, gap_ms: int = 60):
        self.gap = max(0, int(gap_ms))
        self.entries: list[dict] = []

    def add(self, *, page: int, kind: str, label: str, bbox: dict | None = None,
            deps: list[str] | None = None, **extra: Any) -> str:
        tid = f"t{len(self.entries) + 1:04d}"
        entry = {
            "id": tid, "page": int(page), "kind": kind, "label": str(label or "")[:120],
            "bbox": bbox or {}, "deps": list(deps or []),
            "start_ms": int((time.monotonic() - self.t0) * 1000),
        }
        entry.update(extra)
        self.entries.append(entry)
        if self.gap:
            time.sleep(self.gap / 1000.0)
        entry["end_ms"] = int((time.monotonic() - self.t0) * 1000)
        return tid

    def begin(self) -> None:
        self.t0 = time.monotonic()


# ── Chart rendering (Pillow, no document write-back) ─────────────────────────


def _font(size: int):
    for name in ("msyh.ttc", "msyhbd.ttc", "simhei.ttf"):
        try:
            return ImageFont.truetype(name, size)
        except Exception:
            continue
    return ImageFont.load_default()


def _hex_rgb(c: str) -> tuple[int, int, int]:
    h = str(c).lstrip("#")
    return int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16)


def _mix_hex(a: str, b: str, t: float) -> str:
    """Blend two #RRGGBB colors; t=0 returns a, t=1 returns b."""
    ar, ag, ab = _hex_rgb(a)
    br, bg, bb = _hex_rgb(b)
    t = max(0.0, min(1.0, float(t)))
    return "#%02X%02X%02X" % (
        int(ar + (br - ar) * t),
        int(ag + (bg - ag) * t),
        int(ab + (bb - ab) * t),
    )


def _make_chart_image_legacy(chart: dict, out_dir: Path, idx: int, theme: dict[str, str]) -> Path:
    out_dir.mkdir(parents=True, exist_ok=True)
    path = out_dir / f"chart_{idx}.png"
    w, h = 1400, 800
    img = Image.new("RGB", (w, h), theme["paper"])
    d = ImageDraw.Draw(img)
    d.rounded_rectangle((16, 16, w - 16, h - 16), radius=18, fill="#FFFFFF", outline=theme["border"], width=2)
    title = str(chart.get("title") or "数据图表")
    d.text((54, 44), title, font=_font(34), fill=theme["ink"])
    cats = [str(x) for x in chart.get("categories") or []]
    series = chart.get("series") or []
    if not isinstance(series, list):
        series = [{"name": "数值", "values": series}]
    if series and not isinstance(series[0], dict):
        series = [{"name": "数值", "values": series}]
    colors = [theme["primary"], theme["accent"], theme["gold"], theme["navy"], "#8B5CF6"]
    ctype = str(chart.get("type") or "bar").lower()
    box = (130, 160, w - 170, h - 110)
    x0, y0, x1, y1 = box
    vals: list[float] = []
    for s in series:
        vals += [_safe_float(v) for v in (s.get("values") or [])]
    if not cats:
        n = max((len(s.get("values") or []) for s in series), default=0)
        cats = [str(i + 1) for i in range(n)]
    if ctype in ("donut", "doughnut", "pie"):
        values = [_safe_float(v) for v in ((series[0].get("values") if series else []) or [])]
        total = sum(max(0.0, v) for v in values) or 1.0
        cx, cy, rad = 430, 450, 230
        start = -90
        for i, v in enumerate(values):
            sweep = 360.0 * max(0.0, v) / total
            d.pieslice((cx - rad, cy - rad, cx + rad, cy + rad), start, start + sweep,
                       fill=colors[i % len(colors)], outline="#FFFFFF", width=3)
            start += sweep
        d.ellipse((cx - 110, cy - 110, cx + 110, cy + 110), fill="#FFFFFF")
        d.text((cx - 62, cy - 22), f"{total:,.0f}", font=_font(36), fill=theme["ink"])
        ly = 220
        for i, (c, v) in enumerate(zip(cats, values)):
            d.rectangle((800, ly, 826, ly + 26), fill=colors[i % len(colors)])
            d.text((845, ly - 2), f"{c}  {v / total * 100:.1f}%", font=_font(24), fill=theme["ink"])
            ly += 64
    elif ctype in ("line", "area"):
        vmax = max(vals + [1.0]); vmin = min(vals + [0.0])
        if vmin < 0:
            pass
        else:
            vmin = 0
        span = vmax - vmin or 1
        d.line((x0, y1, x1, y1), fill=theme["border"], width=2)
        for i in range(5):
            yy = y1 - (y1 - y0) * i / 4
            d.line((x0, yy, x1, yy), fill=theme["border"], width=1)
            d.text((54, yy - 12), f"{vmin + span * i / 4:,.0f}", font=_font(20), fill=theme["muted"])
        n = max(len(cats), 1)
        for si, s in enumerate(series):
            sv = [_safe_float(v) for v in (s.get("values") or [])]
            pts = []
            for i, v in enumerate(sv[:n]):
                xx = x0 + (x1 - x0) * (i / max(1, n - 1))
                yy = y1 - (v - vmin) / span * (y1 - y0)
                pts.append((xx, yy))
            if len(pts) > 1:
                d.line(pts, fill=colors[si % len(colors)], width=5)
            for xx, yy in pts:
                d.ellipse((xx - 7, yy - 7, xx + 7, yy + 7), fill="#FFFFFF", outline=colors[si % len(colors)], width=4)
    elif ctype in ("barh", "horizontal"):
        names = cats or [s.get("name", "") for s in series]
        values = [_safe_float(v) for v in ((series[0].get("values") if series else []) or [])]
        vmax = max(values + [1.0])
        top = y0
        rowh = max(36, (y1 - y0) / max(1, len(values)))
        for i, (name, v) in enumerate(zip(names, values)):
            yy = top + i * rowh
            d.text((40, yy + 10), name, font=_font(22), fill=theme["ink"])
            bw = (x1 - x0) * v / vmax
            d.rounded_rectangle((x0, yy + 8, x0 + bw, yy + rowh - 14), radius=8,
                                fill=colors[i % len(colors)])
            d.text((x0 + bw + 12, yy + 8), f"{v:,.1f}", font=_font(20), fill=theme["ink"])
    else:  # vertical bars
        n = max(len(cats), 1)
        ns = max(len(series), 1)
        vmax = max(vals + [1.0]); vmin = min(vals + [0.0])
        if vmin >= 0:
            vmin = 0
        span = vmax - vmin or 1
        d.line((x0, y1, x1, y1), fill=theme["border"], width=2)
        for i in range(5):
            yy = y1 - (y1 - y0) * i / 4
            d.line((x0, yy, x1, yy), fill=theme["border"], width=1)
            d.text((54, yy - 12), f"{vmin + span * i / 4:,.0f}", font=_font(20), fill=theme["muted"])
        group_w = (x1 - x0) / n
        bar_w = group_w * 0.72 / ns
        for si, s in enumerate(series):
            sv = [_safe_float(v) for v in (s.get("values") or [])]
            for i, v in enumerate(sv[:n]):
                cx = x0 + group_w * (i + 0.5) - (bar_w * ns / 2) + bar_w * (si + 0.5)
                yy = y1 - (v - vmin) / span * (y1 - y0)
                d.rounded_rectangle((cx - bar_w * 0.42, yy, cx + bar_w * 0.42, y1), radius=5,
                                    fill=colors[si % len(colors)])
        for i, c in enumerate(cats[:n]):
            cx = x0 + group_w * (i + 0.5)
            d.text((cx - len(c) * 10, y1 + 18), c, font=_font(20), fill=theme["ink"])
    # legend
    lx = 130
    for si, s in enumerate(series[:4]):
        if ctype in ("donut", "doughnut", "pie"):
            break
        d.rectangle((lx, h - 62, lx + 20, h - 44), fill=colors[si % len(colors)])
        d.text((lx + 28, h - 64), str(s.get("name", "系列")), font=_font(20), fill=theme["muted"])
        lx += 190
    img.save(path, "PNG")
    return path


def _chart_number(v: float, unit: str = "") -> str:
    if unit == "%":
        return f"{v:.1f}%"
    if abs(v) >= 1000:
        return f"{v:,.0f}{unit}"
    if abs(v) >= 10:
        return f"{v:.1f}".rstrip("0").rstrip(".") + unit
    return f"{v:.2f}".rstrip("0").rstrip(".") + unit


def _nice_ceiling(v: float) -> float:
    if v <= 0:
        return 1.0
    mag = 10 ** math.floor(math.log10(v))
    for m in (1.0, 1.2, 1.5, 2.0, 2.5, 3.0, 4.0, 5.0, 6.0, 8.0, 10.0):
        if v <= m * mag:
            return m * mag
    return 10.0 * mag


def _chart_series(chart: dict) -> tuple[list[str], list[dict], list[str]]:
    cats = [str(x) for x in (chart.get("categories") or [])]
    series = chart.get("series") or []
    if not isinstance(series, list):
        series = [{"name": "数值", "values": series}]
    if series and not isinstance(series[0], dict):
        series = [{"name": "数值", "values": series}]
    if not cats:
        n = max((len(s.get("values") or []) for s in series), default=0)
        cats = [str(i + 1) for i in range(n)]
    return cats, series, []


def make_chart_image(chart: dict, out_dir: Path, idx: int, theme: dict[str, str]) -> Path:
    """Render a high-contrast editorial chart image used by PPT/Word.

    The upstream chart helpers in Pillow were deliberately expanded here:
    value labels, category labels, clean grid lines, a top legend and a
    subtler card all make the exported Office pages read like a consulting
    report rather than a bare demo chart.
    """
    out_dir.mkdir(parents=True, exist_ok=True)
    path = out_dir / f"chart_{idx}.png"
    w, h = 1400, 800
    img = Image.new("RGB", (w, h), theme["paper"])
    d = ImageDraw.Draw(img)
    d.rounded_rectangle((16, 16, w - 16, h - 16), radius=22, fill=theme["paper"],
                        outline=theme["border"], width=1)
    title = str(chart.get("title") or "数据图表")
    d.rectangle((42, 42, 48, 74), fill=theme["accent"])
    d.text((64, 38), title, font=_font(31), fill=theme["ink"])
    subtitle = str(chart.get("subtitle") or "")
    if subtitle:
        sw = d.textlength(subtitle, font=_font(16))
        d.text((w - 56 - sw, 28), subtitle, font=_font(16), fill=theme["muted"])
    cats, series, _ = _chart_series(chart)
    colors = [theme["primary"], theme["accent"], theme["gold"], theme["navy"], "#7C8FA6", "#B05A5A"]
    ctype = str(chart.get("type") or "bar").lower()
    unit = str(chart.get("unit") or "")
    if not cats:
        n = max((len(s.get("values") or []) for s in series), default=0)
        cats = [str(i + 1) for i in range(n)]
    x0, y0, x1, y1 = 132, 168, w - 64, h - 138
    # legend (top-left, under the title)
    if ctype not in ("donut", "doughnut", "pie") and len(series) > 1:
        lx = 132
        for si, s in enumerate(series[:4]):
            d.ellipse((lx, 102, lx + 14, 116), fill=colors[si % len(colors)])
            d.text((lx + 22, 94), str(s.get("name", "系列")), font=_font(17), fill=theme["muted"])
            lx += 190
    if ctype in ("donut", "doughnut", "pie"):
        raw = [_safe_float(v) for v in ((series[0].get("values") if series else []) or [])]
        values = [max(0.0, v) for v in raw]
        total = sum(values) or 1.0
        cx, cy, rad = 410, 445, 218
        start = -90
        for i, v in enumerate(values):
            sweep = 360.0 * v / total
            d.pieslice((cx - rad, cy - rad, cx + rad, cy + rad), start, start + sweep,
                       fill=colors[i % len(colors)], outline="#FFFFFF", width=3)
            start += sweep
        d.ellipse((cx - 112, cy - 112, cx + 112, cy + 112), fill="#FFFFFF")
        d.text((cx - 52, cy - 40), _chart_number(total, unit), font=_font(35), fill=theme["ink"])
        d.text((cx - 32, cy + 6), "合计", font=_font(17), fill=theme["muted"])
        ly = 200
        step = 52 if len(cats) > 7 else 63
        for i, (c, v) in enumerate(zip(cats, values)):
            d.rounded_rectangle((800, ly, 824, ly + 22), radius=4, fill=colors[i % len(colors)])
            d.text((842, ly - 4), str(c), font=_font(20), fill=theme["ink"])
            pct = v / total * 100
            d.text((1110, ly - 4), f"{_chart_number(v, unit)}  ·  {pct:.1f}%", font=_font(19), fill=theme["muted"])
            ly += step
    elif ctype in ("barh", "horizontal"):
        values = [_safe_float(v) for v in ((series[0].get("values") if series else []) or [])]
        vmax = _nice_ceiling(max(values + [1.0]))
        rows = len(values)
        top = 172
        row_h = min(72, max(42, (h - 230) / max(1, rows)))
        lx0, lx1 = 300, w - 230
        for i in range(5):
            xx = lx0 + (lx1 - lx0) * i / 4
            d.line((xx, top - 8, xx, top + row_h * rows), fill=theme["border"], width=1)
        for i, (name, v) in enumerate(zip(cats, values)):
            yy = top + i * row_h
            d.text((62, yy + row_h * 0.18), name, font=_font(20), fill=theme["ink"])
            bw = (lx1 - lx0) * max(0.0, v) / vmax
            d.rounded_rectangle((lx0, yy + row_h * 0.2, lx0 + max(6, bw), yy + row_h * 0.72),
                                radius=7, fill=colors[i % len(colors)])
            d.text((min(lx0 + bw + 14, w - 170), yy + row_h * 0.2), _chart_number(v, unit),
                   font=_font(18), fill=theme["ink"])
        for i in range(5):
            xx = lx0 + (lx1 - lx0) * i / 4
            d.text((xx - 26, top + row_h * rows + 16), _chart_number(vmax * i / 4, unit),
                   font=_font(15), fill=theme["muted"])
    elif ctype in ("line", "area"):
        vals = [_safe_float(v) for s in series for v in (s.get("values") or [])]
        vmax = _nice_ceiling(max(vals + [1.0]))
        vmin = min(vals + [0.0])
        if vmin >= 0:
            vmin = 0.0
        span = vmax - vmin or 1.0
        for i in range(5):
            yy = y1 - (y1 - y0) * i / 4
            d.line((x0, yy, x1, yy), fill=theme["border"], width=1)
            d.text((54, yy - 12), _chart_number(vmin + span * i / 4, unit), font=_font(17), fill=theme["muted"])
        n = max(len(cats), 1)
        for si, s in enumerate(series):
            sv = [_safe_float(v) for v in (s.get("values") or [])]
            pts = []
            for i, v in enumerate(sv[:n]):
                xx = x0 + (x1 - x0) * (i / max(1, n - 1))
                yy = y1 - (v - vmin) / span * (y1 - y0)
                pts.append((xx, yy))
            if ctype == "area" or si == 0:
                poly = pts + [(x1, y1), (x0, y1)]
                d.polygon(poly, fill=_mix_hex(theme["primary"], "#FFFFFF", 0.88))
            if len(pts) > 1:
                d.line(pts, fill=colors[si % len(colors)], width=5)
            for i, (xx, yy) in enumerate(pts):
                d.ellipse((xx - 7, yy - 7, xx + 7, yy + 7), fill="#FFFFFF",
                          outline=colors[si % len(colors)], width=4)
                if chart.get("data_labels", True) and (n * max(len(series), 1) <= 10 or i in (0, len(pts) - 1)):
                    d.text((xx - 24, yy - 30 - (si * 22)), _chart_number(sv[i], unit),
                           font=_font(14), fill=colors[si % len(colors)])
        for i, c in enumerate(cats[:n]):
            xx = x0 + (x1 - x0) * (i / max(1, n - 1))
            d.text((xx - len(c) * 9, y1 + 20), c, font=_font(17), fill=theme["muted"])
    else:  # vertical bars
        n = max(len(cats), 1)
        ns = max(len(series), 1)
        vals = [_safe_float(v) for s in series for v in (s.get("values") or [])]
        vmax = _nice_ceiling(max(vals + [1.0]))
        for i in range(5):
            yy = y1 - (y1 - y0) * i / 4
            d.line((x0, yy, x1, yy), fill=theme["border"], width=1)
            d.text((54, yy - 12), _chart_number(vmax * i / 4, unit), font=_font(17), fill=theme["muted"])
        group_w = (x1 - x0) / n
        bar_w = group_w * 0.64 / ns
        for si, s in enumerate(series):
            sv = [_safe_float(v) for v in (s.get("values") or [])]
            for i, v in enumerate(sv[:n]):
                cx = x0 + group_w * (i + 0.5) - (bar_w * ns / 2) + bar_w * (si + 0.5)
                yy = y1 - max(0.0, v) / vmax * (y1 - y0)
                d.rounded_rectangle((cx - bar_w * 0.42, yy, cx + bar_w * 0.42, y1), radius=5,
                                    fill=colors[si % len(colors)])
                if chart.get("data_labels", True) and (ns == 1 or (ns == 2 and n <= 6)):
                    label = _chart_number(v, unit)
                    d.text((cx - len(label) * 4, yy - 24), label, font=_font(15), fill=theme["ink"])
        for i, c in enumerate(cats[:n]):
            cx = x0 + group_w * (i + 0.5)
            d.text((cx - len(c) * 9, y1 + 16), c, font=_font(16), fill=theme["muted"])
    note = str(chart.get("note") or "")
    if note:
        d.text((56, h - 44), note, font=_font(15), fill=theme["muted"])
    img.save(path, "PNG")
    return path


# ── PPT builder ──────────────────────────────────────────────────────────────


def _ppt_bg(slide, color: str) -> None:
    try:
        slide.FollowMasterBackground = False
    except Exception:
        pass
    bg = slide.Background.Fill
    bg.Solid()
    bg.ForeColor.RGB = rgb(color)


def _ppt_text(slide, text: str, left: float, top: float, width: float, height: float,
              size: float = 16, color: str = "#1B2A3A", bold: bool = False,
              align: int = 1, font: str = FONT_CN, anchor: int = 1, line_spacing: float | None = None):
    if pe is not None:
        # Use ppt-engine's text primitive (upstream WPS -> Microsoft Office port).
        # ppt-engine uses 0=left, 1=center, 2=right; this engine historically
        # passed PowerPoint constants 1=left, 2=center, 3=right.
        pe_align = {1: 0, 2: 1, 3: 2}.get(int(align), 0)
        shp = pe.txt(slide, left, top, width, height, str(text), fs=size,
                     color=_hex_rgb(color), bold=bold, align=pe_align,
                     anchor=anchor, font=font)
        try:
            if line_spacing:
                shp.TextFrame.TextRange.ParagraphFormat.SpaceWithin = float(line_spacing)
        except Exception:
            pass
        return shp
    shp = slide.Shapes.AddTextbox(1, left, top, width, height)
    tf = shp.TextFrame
    tf.WordWrap = -1
    tf.MarginLeft = 0; tf.MarginRight = 0; tf.MarginTop = 0; tf.MarginBottom = 0
    try:
        tf.VerticalAnchor = anchor
    except Exception:
        pass
    tr = tf.TextRange
    tr.Text = str(text)
    tr.Font.Name = font
    tr.Font.Size = size
    tr.Font.Bold = -1 if bold else 0
    tr.Font.Color.RGB = rgb(color)
    try:
        tr.ParagraphFormat.Alignment = align
        if line_spacing:
            tr.ParagraphFormat.SpaceWithin = float(line_spacing)
    except Exception:
        pass
    return shp


def _ppt_rect(slide, left: float, top: float, width: float, height: float,
              fill: str, line: str | None = None, shape_type: int = 1, radius: float = 0.04):
    if pe is not None:
        fill_rgb = _hex_rgb(fill) if fill else None
        line_rgb = _hex_rgb(line) if line else None
        if int(shape_type) == 5:
            return pe.rrect(slide, left, top, width, height, fill=fill_rgb, line=line_rgb, lw=1.0)
        return pe.rect(slide, left, top, width, height, fill=fill_rgb, line=line_rgb, lw=1.0)
    shp = slide.Shapes.AddShape(shape_type, left, top, width, height)
    shp.Fill.Solid()
    shp.Fill.ForeColor.RGB = rgb(fill)
    if line:
        shp.Line.Visible = -1
        shp.Line.ForeColor.RGB = rgb(line)
        shp.Line.Weight = 1.0
    else:
        shp.Line.Visible = 0
    return shp


def _ppt_oval(slide, left: float, top: float, width: float, height: float,
              fill: str | None = None, line: str | None = None, line_width: float = 1.0):
    """Native oval (used only for quiet editorial geometry, never as decoration noise)."""
    if pe is not None:
        try:
            return pe.oval(
                slide, left, top, width, height,
                fill=_hex_rgb(fill) if fill else None,
                line=_hex_rgb(line) if line else None,
                lw=line_width,
            )
        except Exception:
            pass
    shp = slide.Shapes.AddShape(9, left, top, width, height)
    try:
        if fill:
            shp.Fill.Solid()
            shp.Fill.ForeColor.RGB = rgb(fill)
        else:
            shp.Fill.Visible = 0
        if line:
            shp.Line.Visible = -1
            shp.Line.ForeColor.RGB = rgb(line)
            shp.Line.Weight = line_width
        else:
            shp.Line.Visible = 0
    except Exception:
        pass
    return shp


def _ppt_fit_pic(slide, path: Path, left: float, top: float, width: float, height: float):
    if pe is not None:
        shp = pe.pic(slide, path.name, left, top, width, height, fit=True, assets_dir=path.parent)
        if shp is not None:
            return shp
    try:
        with Image.open(path) as im:
            iw, ih = im.size
        ratio = iw / max(1, ih)
        w = min(width, height * ratio)
        h = w / ratio
        nx = left + (width - w) / 2
        ny = top + (height - h) / 2
        return slide.Shapes.AddPicture(str(path), 0, -1, nx, ny, w, h)
    except Exception:
        return slide.Shapes.AddPicture(str(path), 0, -1, left, top, width, height)


def _ppt_heading(slide, spec: dict, page_idx: int, theme: dict):
    kicker = spec.get("kicker") or f"{page_idx:02d} / 分析"
    _ppt_rect(slide, 54, 42, 26, 5, theme["accent"])
    _ppt_text(slide, kicker, 90, 30, 500, 24, 11, theme["accent"], bold=True)
    _ppt_text(slide, str(spec.get("title") or ""), 54, 64, 852, 64, 30, theme["ink"], bold=True)
    _ppt_rect(slide, 54, 140, 852, 1.5, theme["border"])


def _ppt_footer(slide, spec: dict, page_idx: int, total: int, theme: dict):
    _ppt_text(slide, str(spec.get("source") or "数据来源：用户提供资料"), 54, 510, 600, 18, 9, theme["muted"])
    _ppt_text(slide, f"{page_idx:02d} / {total:02d}", 850, 510, 60, 18, 9, theme["muted"], align=3)


def _ppt_cover(slide, spec: dict, theme: dict, tl: Timeline, page: int, spec_root: dict):
    """Editorial split cover: quiet cream field, deep navy story panel.

    The page intentionally uses one dominant panel, one accent line and a
    restrained right-hand index instead of a stack of decorative cards.  This
    follows the consulting principle: strong hierarchy, one visual idea,
    generous whitespace, and every element tied to the report identity.
    """
    _ppt_bg(slide, theme["light"])
    _ppt_rect(slide, 0, 0, 616, 540, theme["navy"])
    _ppt_rect(slide, 612, 0, 4, 540, theme["gold"])
    # Right-hand editorial field: quiet rings + oversized year.
    _ppt_oval(slide, 654, 58, 236, 236, None, theme["sand"], 1.1)
    _ppt_oval(slide, 676, 80, 192, 192, None, theme["sand"], 0.9)
    title = str(spec.get("title") or spec_root.get("title") or "年度经营分析报告")
    ym = re.search(r"(20\d{2})", f"{title} {spec_root.get('period') or ''}")
    year = str(spec.get("cover_year") or (ym.group(1) if ym else datetime.now().strftime("%Y")))
    _ppt_text(slide, str(spec.get("side_kicker") or spec.get("kicker") or "ANNUAL REVIEW"), 654, 34, 236, 20, 10, theme["accent"], bold=True, align=3)
    _ppt_text(slide, year, 640, 82, 258, 102, 68, theme["sand"], bold=True, align=3)
    _ppt_text(slide, str(spec.get("side_title") or "经营分析 · 决策简报"), 654, 178, 236, 24, 11, theme["ink"], bold=True, align=3)
    _ppt_rect(slide, 654, 214, 236, 1, theme["border"])
    index_items = spec.get("cover_index") or [
        ("01", "经营概览", "PERFORMANCE"),
        ("02", "增长与结构", "GROWTH"),
        ("03", "风险与行动", "ACTION"),
    ]
    index_items = [tuple(str(x) for x in item)[:3] for item in index_items if item]
    index_items = [item + ("",) * (3 - len(item)) for item in index_items][:3]
    for i, (num, cn, en) in enumerate(index_items):
        yy = 238 + i * 62
        _ppt_text(slide, num, 654, yy, 34, 22, 12, theme["accent"], bold=True)
        _ppt_text(slide, cn, 698, yy - 1, 150, 22, 12, theme["ink"], bold=True)
        _ppt_text(slide, en, 698, yy + 21, 150, 16, 8, theme["muted"])
        _ppt_rect(slide, 654, yy + 43, 236, 1, theme["border"])
    _ppt_text(slide, str(spec.get("side_footer") or "INSIGHT TO ACTION"), 654, 494, 236, 18, 8, theme["muted"], align=3)
    # Left-hand story panel.
    _ppt_text(slide, str(spec.get("eyebrow") or "星澜科技 · 年度经营分析"), 64, 48, 490, 24, 10.5, "#C5A35B", bold=True)
    _ppt_text(slide, title, 60, 98, 524, 136, 30, "#FFFFFF", bold=True)
    sub = str(spec.get("subtitle") or spec_root.get("subtitle") or "数据驱动决策 · 智能协同办公")
    _ppt_text(slide, sub, 64, 250, 480, 42, 15, "#D6E1EB")
    _ppt_rect(slide, 64, 304, 84, 3, theme["gold"])
    kpis = spec.get("kpis") or spec_root.get("kpis") or []
    n = min(max(len(kpis), 1), 4)
    if kpis:
        gap = 10
        cw = (520 - gap * (n - 1)) / n
        for i, k in enumerate(kpis[:n]):
            x = 64 + i * (cw + gap)
            _ppt_rect(slide, x, 338, cw, 84, theme["panel"], _mix_hex(theme["panel"], "#FFFFFF", 0.16), 5, 0.08)
            _ppt_rect(slide, x, 338, cw, 2.5, [theme["accent"], theme["gold"], theme["primary"], theme["accent"]][i % 4], None)
            _ppt_text(slide, str(k.get("label", "")), x + 12, 348, cw - 22, 18, 9, "#B9CADA")
            _ppt_text(slide, str(k.get("value", "")), x + 12, 368, cw - 22, 34, 20, "#FFFFFF", bold=True)
            _ppt_text(slide, str(k.get("unit", "")), x + 12, 402, cw - 22, 14, 8, "#9FB4C8")
    _ppt_rect(slide, 64, 458, 520, 1, _mix_hex(theme["navy"], "#FFFFFF", 0.20))
    _ppt_text(slide, str(spec.get("meta") or "星澜科技 · 2026 年度"), 64, 478, 400, 20, 9.5, "#9FB4C8")
    _ppt_text(slide, "CONFIDENTIAL", 420, 478, 164, 20, 8, "#7F98AE", align=3)
    tl.add(page=page, kind="cover_title", label=title, bbox={"l": 64, "t": 98, "w": 500, "h": 136})
    tl.add(page=page, kind="cover_sub", label=sub, bbox={"l": 64, "t": 250, "w": 480, "h": 42})
    for i, k in enumerate(kpis[:4]):
        tl.add(page=page, kind="cover_card", label=str(k.get("label", "")),
               bbox={"l": 64 + i * 132, "t": 338, "w": 122, "h": 84})


def _ppt_content(slide, spec: dict, theme: dict, tl: Timeline, page: int, total: int, out_dir: Path, idx: int):
    _ppt_bg(slide, theme["paper"])
    _ppt_heading(slide, spec, page, theme)
    bullets = [str(b) for b in (spec.get("bullets") or []) if str(b).strip()]
    chart = spec.get("chart")
    table = spec.get("table")
    image = spec.get("image")
    kpis = spec.get("kpis") or []
    # KPI strip
    y = 158
    if kpis:
        n = min(len(kpis), 4); gap = 12; cw = (852 - gap * (n - 1)) / n
        for i, k in enumerate(kpis[:n]):
            x = 54 + i * (cw + gap)
            _ppt_rect(slide, x, y, cw, 66, theme["light"], theme["border"], 5, 0.08)
            _ppt_rect(slide, x, y, cw, 2.5, [theme["accent"], theme["gold"], theme["primary"], theme["accent"]][i % 4], None)
            _ppt_text(slide, str(k.get("label", "")), x + 12, y + 8, cw - 20, 16, 9, theme["muted"])
            _ppt_text(slide, str(k.get("value", "")), x + 12, y + 26, cw - 20, 30, 18, theme["ink"], bold=True)
            tl.add(page=page, kind="kpi", label=str(k.get("label", "")), bbox={"l": x, "t": y, "w": cw, "h": 66})
        y += 82
    if table:
        headers = [str(h) for h in (table.get("headers") or [])]
        rows = table.get("rows") or []
        if headers:
            ncols = max(len(headers), max((len(r) for r in rows), default=0), 1)
            nrows = len(rows) + 1
            tw = 852; th = max(150, min(300, 42 * nrows))
            shape = slide.Shapes.AddTable(nrows, ncols, 54, y, tw, th)
            tbl = shape.Table
            for ci, h in enumerate(headers + [""] * (ncols - len(headers))):
                cell = tbl.Cell(1, ci + 1)
                cell.Shape.Fill.Solid(); cell.Shape.Fill.ForeColor.RGB = rgb(theme["navy"])
                tr = cell.Shape.TextFrame.TextRange; tr.Text = str(h); tr.Font.Size = 11; tr.Font.Bold = -1
                tr.Font.Color.RGB = rgb("#FFFFFF"); tr.Font.Name = FONT_CN
            for ri, row in enumerate(rows):
                for ci in range(ncols):
                    val = str(row[ci]) if ci < len(row) else ""
                    cell = tbl.Cell(ri + 2, ci + 1)
                    cell.Shape.Fill.Solid(); cell.Shape.Fill.ForeColor.RGB = rgb("#FFFFFF" if ri % 2 == 0 else theme["light"])
                    tr = cell.Shape.TextFrame.TextRange; tr.Text = val; tr.Font.Size = 10; tr.Font.Color.RGB = rgb(theme["ink"])
                    tr.Font.Name = FONT_CN
            tl.add(page=page, kind="table", label="表格", bbox={"l": 54, "t": y, "w": tw, "h": th})
            y += th + 16
            if spec.get("takeaway") and not bullets:
                ty = y
                _ppt_rect(slide, 54, ty, 852, 56, theme["panel"], None, 5, 0.06)
                _ppt_rect(slide, 54, ty, 4, 56, theme["gold"], None)
                _ppt_text(slide, str(spec["takeaway"]), 78, ty + 16, 804, 28, 13, "#FFFFFF", bold=True)
                tl.add(page=page, kind="callout", label="takeaway",
                       bbox={"l": 78, "t": ty + 16, "w": 804, "h": 28})
                y += 70
    if image:
        img_path = Path(str(image)).expanduser().resolve()
        if not img_path.exists():
            raise FileNotFoundError(f"PPT 图片不存在: {img_path}")
        if bullets:
            bx = 54; by = y; bw = 310; bh = 496 - y
            _ppt_rect(slide, bx, by, bw, bh, theme["light"], theme["border"], 5, 0.06)
            _ppt_text(slide, str(spec.get("panel_title") or "核心观察"), bx + 22, by + 20, 180, 24, 12, theme["accent"], bold=True)
            _ppt_rect(slide, bx + 22, by + 50, 52, 3, theme["accent"])
            yy = by + 72
            for i, b in enumerate(bullets[:4]):
                _ppt_text(slide, f"{i + 1:02d}", bx + 22, yy, 34, 24, 13, theme["accent"], bold=True)
                _ppt_text(slide, b, bx + 60, yy - 2, bw - 82, 62, 12, theme["ink"])
                tl.add(page=page, kind="bullet", label=b, bbox={"l": bx + 60, "t": yy, "w": bw - 82, "h": 40})
                yy += 76
            _ppt_fit_pic(slide, img_path, 386, by, 520, bh)
            tl.add(page=page, kind="image", label=str(spec.get("image_caption") or img_path.name),
                   bbox={"l": 386, "t": by, "w": 520, "h": bh})
        else:
            ih = min(360, 496 - y)
            _ppt_fit_pic(slide, img_path, 54, y, 852, ih)
            tl.add(page=page, kind="image", label=str(spec.get("image_caption") or img_path.name),
                   bbox={"l": 54, "t": y, "w": 852, "h": ih})
    elif chart:
        chart_path = make_chart_image(chart, out_dir / ".assets", idx, theme)
        # left bullets, right chart
        bx = 54; by = y; bw = 310; bh = 496 - y
        _ppt_rect(slide, bx, by, bw, bh, theme["light"], theme["border"], 5, 0.06)
        _ppt_text(slide, "核心洞察", bx + 22, by + 20, 160, 24, 12, theme["accent"], bold=True)
        _ppt_rect(slide, bx + 22, by + 50, 52, 3, theme["accent"])
        yy = by + 72
        for i, b in enumerate(bullets[:4]):
            _ppt_text(slide, f"{i + 1:02d}", bx + 22, yy, 34, 24, 13, theme["accent"], bold=True)
            _ppt_text(slide, b, bx + 60, yy - 2, bw - 82, 62, 12, theme["ink"])
            tl.add(page=page, kind="bullet", label=b, bbox={"l": bx + 60, "t": yy, "w": bw - 82, "h": 40})
            yy += 76
        _ppt_fit_pic(slide, chart_path, 386, by, 520, bh)
        tl.add(page=page, kind="chart", label=str(chart.get("title") or "图表"), bbox={"l": 386, "t": by, "w": 520, "h": bh})
    elif bullets:
        # 3 cards if ≤3 bullets, else left panel + right summary
        if len(bullets) <= 3 and bullets:
            n = max(len(bullets), 1); gap = 16; cw = (852 - gap * (n - 1)) / n
            bh = 214 if (spec.get("takeaway") or kpis) else max(150, 496 - y)
            for i, b in enumerate(bullets):
                x = 54 + i * (cw + gap)
                _ppt_rect(slide, x, y, cw, bh, theme["light"], theme["border"], 5, 0.06)
                _ppt_rect(slide, x + 22, y + 18, 38, 4, [theme["primary"], theme["accent"], theme["gold"]][i % 3])
                _ppt_text(slide, f"0{i + 1}", x + 22, y + 34, 80, 38, 22, [theme["primary"], theme["accent"], theme["gold"]][i % 3], bold=True)
                _ppt_text(slide, b, x + 22, y + 82, cw - 44, bh - 96, 13, theme["ink"])
                tl.add(page=page, kind="bullet", label=b, bbox={"l": x + 22, "t": y + 82, "w": cw - 44, "h": bh - 96})
            if spec.get("takeaway"):
                ty = y + bh + 14
                _ppt_rect(slide, 54, ty, 852, 56, theme["panel"], None, 5, 0.06)
                _ppt_rect(slide, 54, ty, 4, 56, theme["gold"], None)
                _ppt_text(slide, str(spec["takeaway"]), 78, ty + 16, 804, 28, 13, "#FFFFFF", bold=True)
                tl.add(page=page, kind="callout", label="takeaway",
                       bbox={"l": 78, "t": ty + 16, "w": 804, "h": 28})
        else:
            _ppt_rect(slide, 54, y, 430, 496 - y, theme["light"], theme["border"], 5, 0.05)
            _ppt_text(slide, "核心洞察", 78, y + 20, 200, 26, 13, theme["accent"], bold=True)
            _ppt_rect(slide, 78, y + 52, 56, 3, theme["accent"])
            yy = y + 74
            for i, b in enumerate(bullets[:5]):
                _ppt_text(slide, f"{i + 1:02d}", 78, yy, 34, 24, 13, theme["accent"], bold=True)
                _ppt_text(slide, b, 116, yy - 2, 340, 68, 12, theme["ink"])
                tl.add(page=page, kind="bullet", label=b, bbox={"l": 116, "t": yy, "w": 340, "h": 50})
                yy += 74
            _ppt_rect(slide, 510, y, 396, 496 - y, theme["light"], theme["border"], 5, 0.05)
            _ppt_text(slide, str(spec.get("takeaway") or "以数据为基础，把洞察转化为行动。"), 538, y + 60, 340, 260, 17, theme["ink"], bold=True)
            tl.add(page=page, kind="callout", label="takeaway", bbox={"l": 538, "t": y + 60, "w": 340, "h": 200})
    _ppt_footer(slide, spec, page, total, theme)


def _ppt_closing(slide, spec: dict, theme: dict, tl: Timeline, page: int, root: dict):
    _ppt_bg(slide, theme["navy"])
    _ppt_rect(slide, 0, 0, 14, 540, theme["accent"])
    _ppt_oval(slide, 662, 72, 240, 240, None, _mix_hex(theme["navy"], "#FFFFFF", 0.18), 1.1)
    _ppt_oval(slide, 704, 114, 156, 156, None, _mix_hex(theme["navy"], "#FFFFFF", 0.12), 0.9)
    _ppt_text(slide, "Q&A", 704, 164, 156, 52, 22, _mix_hex(theme["navy"], "#FFFFFF", 0.30), bold=True, align=2)
    _ppt_text(slide, "THANK YOU", 72, 142, 300, 26, 13, theme["gold"], bold=True)
    _ppt_text(slide, str(spec.get("title") or "谢谢 · 欢迎讨论"), 72, 190, 560, 120, 38, "#FFFFFF", bold=True)
    _ppt_rect(slide, 72, 324, 140, 4, theme["gold"])
    _ppt_text(slide, str(spec.get("subtitle") or root.get("subtitle") or "数据驱动决策 · 智能协同办公"), 72, 360, 520, 40, 17, "#D8E4F0")
    _ppt_rect(slide, 72, 462, 500, 1, _mix_hex(theme["navy"], "#FFFFFF", 0.20))
    _ppt_text(slide, str(spec.get("closing_note") or "AI OFFICE · 多智能体协同"), 72, 482, 500, 20, 9.5, "#8FA8C0")
    tl.add(page=page, kind="closing_title", label=str(spec.get("title") or "谢谢"), bbox={"l": 72, "t": 190, "w": 560, "h": 120})


def _default_slides(spec: dict) -> list[dict]:
    slides: list[dict] = []
    sections = [str(x) for x in (spec.get("mandatory_sections") or [])]
    slides.append({"layout": "cover", "title": spec.get("title") or "年度经营分析报告",
                   "subtitle": spec.get("subtitle") or "数据驱动决策 · 智能协同办公",
                   "kpis": spec.get("kpis") or []})
    if spec.get("executive_summary") or spec.get("bullets"):
        slides.append({"layout": "content", "title": spec.get("executive_summary_title") or "执行摘要",
                       "bullets": spec.get("bullets") or [str(x) for x in (spec.get("executive_summary") or [])]})
    for sec in sections:
        slides.append({"layout": "content", "title": sec, "bullets": [f"{sec}：围绕核心目标推进，形成可衡量的阶段成果。"]})
    slides.append({"layout": "closing", "title": "谢谢 · 欢迎讨论"})
    return slides


def build_ppt(spec: dict, app, target: Path, tl: Timeline, out_dir: Path, theme: dict) -> dict:
    pres = wpsbe.create_document(app, "impress", with_window=False) if wpsbe is not None else app.Presentations.Add(WithWindow=False)
    try:
        pres.PageSetup.SlideWidth = 960
        pres.PageSetup.SlideHeight = 540
    except Exception:
        pass
    specs = spec.get("slides") if isinstance(spec.get("slides"), list) and spec.get("slides") else _default_slides(spec)
    specs = [s for s in specs if isinstance(s, dict)]
    pc = spec.get("page_count")
    if pc and len(specs) < _safe_int(pc):
        need = _safe_int(pc) - len(specs)
        sections = [str(x) for x in (spec.get("mandatory_sections") or [])] or ["补充分析"]
        for i in range(need):
            sec = sections[i % len(sections)]
            specs.append({"layout": "content", "title": f"{sec} · 补充分析", "kicker": "补充分析",
                          "bullets": [str(x) for x in (spec.get("bullets") or [])][:3] or [f"围绕{sec}补充关键事实与行动建议。"]})
    total = len(specs)
    page_map: list[dict] = []
    for idx, ss in enumerate(specs, start=1):
        ss = dict(ss)
        if not ss.get("source") and spec.get("source"):
            ss["source"] = spec.get("source")
        layout = str(ss.get("layout") or "").lower()
        if idx == 1 and layout in ("", "content", "cover"):
            layout = "cover"
        if idx == total and layout in ("", "content", "closing"):
            layout = "closing"
        if layout in ("closing", "thanks", "end"):
            slide = pres.Slides.Add(idx, 12)
            _ppt_closing(slide, ss, theme, tl, idx, spec)
        elif layout in ("cover", "title"):
            slide = pres.Slides.Add(idx, 12)
            _ppt_cover(slide, ss, theme, tl, idx, spec)
        else:
            slide = pres.Slides.Add(idx, 12)
            _ppt_content(slide, ss, theme, tl, idx, total, out_dir, idx)
        try:
            app.ActiveWindow.View.GotoSlide(idx)
        except Exception:
            pass
        title = str(ss.get("title") or ("封面" if idx == 1 else ""))
        page_map.append({"index": idx - 1, "title": title[:80], "element_count": 0})
    # element_count from timeline
    for pm in page_map:
        pm["element_count"] = sum(1 for e in tl.entries if e.get("page") == pm["index"] + 1)
    try:
        app.ActiveWindow.View.GotoSlide(1)
    except Exception:
        pass
    if wpsbe is not None:
        wpsbe.save_as(pres, str(target), "impress", "pptx")
    else:
        pres.SaveAs(str(target))
    return {"page_or_section_map": page_map, "total_pages": total}


# ── Word builder ─────────────────────────────────────────────────────────────


def _word_set_east_asia(font, name: str = FONT_CN):
    try:
        font.Name = name
    except Exception:
        pass
    try:
        font.NameFarEast = name
    except Exception:
        pass


def _word_append_paragraph(doc, text: str, *, size: float = 11, color: str = "#1B2A3A",
                           bold: bool = False, align: int = 0, before: float = 0,
                           after: float = 6, line: float = 18, outline: int | None = None,
                           style: str | None = None, indent: float = 0):
    # Insert into the trailing paragraph, style it, then create the next
    # paragraph break.  (Paragraphs.Add() can replace the whole body in Word COM)
    r = doc.Content
    r.Collapse(0)
    r.InsertAfter(str(text))
    p = doc.Paragraphs.Last
    pf = p.Format
    pf.Alignment = align
    pf.SpaceBefore = float(before)
    pf.SpaceAfter = float(after)
    if indent:
        try:
            pf.CharacterUnitFirstLineIndent = float(indent)
        except Exception:
            try:
                pf.FirstLineIndent = float(indent) * 10.5
            except Exception:
                pass
    try:
        pf.LineSpacingRule = 1
        pf.LineSpacing = float(line)
    except Exception:
        pass
    if outline:
        try:
            p.OutlineLevel = int(outline)
        except Exception:
            pass
    if style:
        try:
            p.Style = doc.Styles(style)
        except Exception:
            pass
    f = p.Range.Font
    f.Size = float(size)
    f.Bold = -1 if bold else 0
    f.Color = rgb(color)
    _word_set_east_asia(f)
    r = doc.Content
    r.Collapse(0)
    r.InsertAfter("\r")
    return p


def _word_cover_banner(doc, spec: dict, theme: dict) -> None:
    """A composed Word cover band: navy panel + thin gold rule, fully native."""
    company = str(spec.get("company") or "星澜科技")
    title = str(spec.get("title") or "年度经营分析报告")
    subtitle = str(spec.get("subtitle") or "数据驱动决策 · 智能协同办公")
    ym = re.search(r"(20\d{2})", f"{title} {spec.get('period') or ''}")
    year = ym.group(1) if ym else datetime.now().strftime("%Y")
    r = doc.Content
    r.Collapse(0)
    tbl = doc.Tables.Add(r, 2, 1)
    try:
        tbl.Borders.Enable = False
        tbl.PreferredWidthType = 2
        tbl.PreferredWidth = 100
    except Exception:
        pass
    try:
        tbl.Rows(1).Height = 176
        tbl.Rows(2).Height = 4
        tbl.Rows(2).HeightRule = 2
    except Exception:
        pass
    cell = tbl.Cell(1, 1)
    try:
        cell.TopPadding = 26
        cell.BottomPadding = 24
        cell.LeftPadding = 28
        cell.RightPadding = 28
    except Exception:
        pass
    cell.Shading.BackgroundPatternColor = rgb(theme["navy"])
    cell.Range.Text = f"ANNUAL REVIEW {year}   ·   {company}\r{title}\r{subtitle}"
    paras = cell.Range.Paragraphs
    specs = [
        (9.5, theme["gold"], True, 12, 20),
        (24, "#FFFFFF", True, 6, 30),
        (12, "#D8E4F0", False, 0, 22),
    ]
    for pi in range(1, min(3, paras.Count) + 1):
        p = paras.Item(pi)
        sz, col, bold, aft, line = specs[pi - 1]
        try:
            p.Alignment = 0
            p.SpaceBefore = 0
            p.SpaceAfter = aft
            p.LineSpacingRule = 4
            p.LineSpacing = line
            p.Range.Font.Size = sz
            p.Range.Font.Bold = -1 if bold else 0
            p.Range.Font.Color = rgb(col)
            _word_set_east_asia(p.Range.Font)
        except Exception:
            pass
    g = tbl.Cell(2, 1)
    g.Range.Text = ""
    g.Shading.BackgroundPatternColor = rgb(theme["gold"])
    for pi in range(1, g.Range.Paragraphs.Count + 1):
        try:
            g.Range.Paragraphs.Item(pi).Range.Font.Size = 1
        except Exception:
            pass


def _word_cover_kpis(doc, kpis: list[dict], theme: dict) -> None:
    n = min(max(len(kpis), 1), 4)
    r = doc.Content
    r.Collapse(0)
    tbl = doc.Tables.Add(r, 1, n)
    try:
        tbl.Borders.Enable = False
        tbl.PreferredWidthType = 2
        tbl.PreferredWidth = 100
    except Exception:
        pass
    try:
        tbl.Rows(1).Height = 74
    except Exception:
        pass
    colors = [theme["ink"], theme["accent"], theme["gold"], theme["primary"]]
    for i, k in enumerate(kpis[:n]):
        cell = tbl.Cell(1, i + 1)
        try:
            cell.TopPadding = 10
            cell.BottomPadding = 10
            cell.LeftPadding = 12
            cell.RightPadding = 12
            cell.VerticalAlignment = 1
        except Exception:
            pass
        cell.Shading.BackgroundPatternColor = rgb(theme["light"])
        cell.Range.Text = f"{k.get('label', '')}\r{k.get('value', '')}{k.get('unit', '')}"
        try:
            cell.Range.Paragraphs.Item(1).Alignment = 1
            cell.Range.Paragraphs.Item(1).Range.Font.Size = 9
            cell.Range.Paragraphs.Item(1).Range.Font.Color = rgb(theme["muted"])
            cell.Range.Paragraphs.Item(2).Alignment = 1
            cell.Range.Paragraphs.Item(2).Range.Font.Size = 19
            cell.Range.Paragraphs.Item(2).Range.Font.Bold = -1
            cell.Range.Paragraphs.Item(2).Range.Font.Color = rgb(colors[i % 4])
        except Exception:
            pass


def _word_append_table(doc, table: dict, tl: Timeline, page: int, theme: dict | None = None):
    headers = [str(x) for x in (table.get("headers") or [])]
    rows = table.get("rows") or []
    if not headers:
        return
    ncols = max(len(headers), max((len(r) for r in rows), default=0), 1)
    nrows = len(rows) + 1
    r = doc.Content
    r.Collapse(0)
    tbl = doc.Tables.Add(r, nrows, ncols)
    try:
        tbl.Style = doc.Styles("Table Grid")
    except Exception:
        pass
    try:
        tbl.Borders.Enable = True
        if theme:
            tbl.Borders.InsideColor = rgb(theme["border"])
            tbl.Borders.OutsideColor = rgb(theme["border"])
            tbl.Borders.InsideLineStyle = 1
            tbl.Borders.OutsideLineStyle = 1
    except Exception:
        pass
    for ci, h in enumerate(headers + [""] * (ncols - len(headers))):
        cell = tbl.Cell(1, ci + 1)
        cell.Range.Text = h
        cell.Range.Font.Bold = True
        cell.Range.Font.Size = 10
        cell.Range.Shading.BackgroundPatternColor = rgb(theme["navy"] if theme else "#16324F")
        cell.Range.Font.Color = rgb("#FFFFFF")
        cell.Range.Font.Bold = True
        cell.Range.Font.Size = 10
        cell.Range.Font.Name = FONT_CN
    for ri, row in enumerate(rows):
        for ci in range(ncols):
            cell = tbl.Cell(ri + 2, ci + 1)
            val = str(row[ci]) if ci < len(row) else ""
            cell.Range.Text = val
            cell.Range.Font.Size = 9.5
            cell.Range.Font.Color = rgb(theme["ink"] if theme else "#1B2A3A")
            if theme:
                cell.Range.Shading.BackgroundPatternColor = rgb(
                    theme["light"] if ri % 2 == 0 else theme["paper"]
                )
            try:
                numeric = ci > 0 and re.fullmatch(r"[-+¥￥$%,.\d ]+", val.strip()) is not None
                cell.Range.ParagraphFormat.Alignment = 2 if numeric else (0 if ci == 0 else 1)
            except Exception:
                pass
    doc.Content.InsertParagraphAfter()
    tl.add(page=page, kind="table", label="表格")


def build_word(spec: dict, app, target: Path, tl: Timeline, out_dir: Path, theme: dict) -> dict:
    doc = wpsbe.create_document(app, "writer") if wpsbe is not None else app.Documents.Add()
    try:
        doc.PageSetup.TopMargin = 54; doc.PageSetup.BottomMargin = 54
        doc.PageSetup.LeftMargin = 64; doc.PageSetup.RightMargin = 64
    except Exception:
        pass
    try:
        normal = doc.Styles("Normal")
        normal.Font.Size = 11
        _word_set_east_asia(normal.Font)
    except Exception:
        pass
    sections = [s for s in (spec.get("sections") or []) if isinstance(s, dict)]
    if not sections:
        for name in spec.get("mandatory_sections") or []:
            sections.append({"heading": str(name), "paragraphs": [f"{name}部分围绕核心业务目标展开分析与行动建议。"], "bullets": []})
    # cover
    _word_cover_banner(doc, spec, theme)
    _word_append_paragraph(doc, "", size=6, after=6, align=0)
    kpis = [k for k in (spec.get("kpis") or []) if isinstance(k, dict)]
    if kpis:
        _word_cover_kpis(doc, kpis[:4], theme)
        _word_append_paragraph(doc, "", size=6, after=6, align=0)
    audience = str(spec.get("audience") and f"呈报对象：{spec.get('audience')}" or "呈报：管理层")
    date_text = f"报告日期：{spec.get('date') or datetime.now().strftime('%Y 年 %m 月')}"
    _word_append_paragraph(doc, f"{audience}   |   {date_text}", size=9.5, color=theme["muted"], align=0, before=22, after=4)
    _word_append_paragraph(doc, str(spec.get("cover_tagline") or "数据驱动决策 · 智能协同办公"), size=10, color=theme["accent"], bold=True, align=0, before=8, after=2)
    _word_append_paragraph(doc, str(spec.get("cover_slogan") or "让数据成为决策的语言，让增长更有质量。"), size=9.5, color=theme["muted"], align=0, before=6, after=4)
    try:
        # InsertBreak on the full document range replaces/clears the body in
        # Word COM.  Collapse to the end first, then insert the page break.
        r = doc.Content
        r.Collapse(0)
        r.InsertBreak(7)
    except Exception:
        pass
    tl.add(page=1, kind="cover_title", label=str(spec.get("title") or ""))
    page_map: list[dict] = [{"index": 0, "title": "封面", "element_count": 1}]
    if spec.get("toc") and sections:
        _word_append_paragraph(doc, "目录", size=18, color=theme["navy"], bold=True, align=1, before=8, after=12)
        for ti, sec in enumerate(sections, start=1):
            _word_append_paragraph(doc, f"{ti:02d}   {sec.get('heading') or f'第 {ti} 部分'}", size=11,
                                   color=theme["ink"], before=1, after=4)
        r = doc.Content; r.Collapse(0); r.InsertBreak(7)
        page_map.append({"index": 1, "title": "目录", "element_count": len(sections)})
        page_no = 3
    else:
        page_no = 2
    chart_no = 0
    for si, sec in enumerate(sections, start=1):
        if si > 1 and sec.get("page_break") and not spec.get("compact"):
            try:
                r = doc.Content; r.Collapse(0); r.InsertBreak(7)
            except Exception:
                pass
        heading = str(sec.get("heading") or f"第 {si} 部分")
        level = _safe_int(sec.get("level"), 1)
        if level == 1:
            _word_append_paragraph(doc, f"PART {si:02d}", size=9, color=theme["accent"], bold=True,
                                   before=16 if si > 1 else 8, after=2)
        _word_append_paragraph(doc, heading, size={1: 20, 2: 13.5, 3: 12}.get(level, 13),
                               color=theme["navy"], bold=True, before=2 if level == 1 else 12, after=8,
                               outline=min(max(level, 1), 3),
                               style=f"Heading {min(max(level, 1), 3)}")
        tl.add(page=page_no, kind="heading", label=heading, section=si)
        for para in sec.get("paragraphs") or []:
            _word_append_paragraph(doc, str(para), size=10.5, color=theme["ink"], before=0, after=7, indent=2 if len(str(para)) > 36 else 0)
            tl.add(page=page_no, kind="paragraph", label=str(para)[:100], section=si)
        for b in sec.get("bullets") or []:
            _word_append_paragraph(doc, "• " + str(b), size=10, color=theme["ink"], before=0, after=2)
            tl.add(page=page_no, kind="bullet", label=str(b)[:100], section=si)
        if sec.get("table") and isinstance(sec.get("table"), dict):
            _word_append_table(doc, sec["table"], tl, page_no, theme)
        chart = sec.get("chart")
        if chart:
            chart_no += 1
            cp = make_chart_image(chart, out_dir / ".assets", 100 + si, theme)
            r = doc.Content; r.Collapse(0)
            try:
                shp = doc.InlineShapes.AddPicture(str(cp), False, True, r)
                shp.Width = 400
                shp.Height = 400 * 800 / 1400
            except Exception:
                pass
            doc.Content.InsertParagraphAfter()
            _word_append_paragraph(doc, f"图 {chart_no}   {str(chart.get('title') or '数据图表')}",
                                   size=9, color=theme["muted"], align=1, before=1, after=4)
            tl.add(page=page_no, kind="chart", label=str(chart.get("title") or "图表"), section=si)
        page_map.append({"index": si, "title": heading[:80], "element_count": sum(1 for e in tl.entries if e.get("section") == si)
                         if tl.entries else 0})
        try:
            app.ActiveWindow.ScrollIntoView(doc.Paragraphs.Last.Range)
        except Exception:
            pass
        page_no += 1
    # footer/header + page numbers (best-effort)
    try:
        sec = doc.Sections(1)
        sec.Headers(1).Range.Text = str(spec.get("title") or "")
        sec.Footers(1).Range.Text = str(spec.get("footer") or "星澜科技 · AI Office 生成")
        sec.Footers(1).PageNumbers.Add(2, True)
    except Exception:
        pass
    if wpsbe is not None:
        wpsbe.save_as(doc, str(target), "writer", "docx")
    else:
        doc.SaveAs(str(target), FileFormat=16)
    try:
        app.ActiveWindow.ScrollIntoView(doc.Paragraphs(1).Range)
    except Exception:
        pass
    return {"page_or_section_map": page_map, "total_pages": len(sections) + 1}


# ── Excel builder ────────────────────────────────────────────────────────────


def _xl_border(rng, color: str, weight: int = 1):
    for idx in (7, 8, 9, 10):
        try:
            b = rng.Borders(idx)
            b.LineStyle = 1; b.Weight = weight; b.Color = rgb(color)
        except Exception:
            pass


def _xl_set_cell(cell, value, attempts: int = 6):
    """Write one cell, tolerating Excel's transient busy state during CBusy."""
    last = None
    for attempt in range(attempts):
        try:
            cell.Value = value
            return
        except Exception as exc:  # pragma: no cover - COM busy is environmental
            last = exc
            time.sleep(0.15 * (attempt + 1))
    raise last


def _xl_autosize(ws, ncols: int, nrows: int):
    try:
        for c in range(1, ncols + 1):
            mx = 8
            for r in range(1, min(nrows, 80) + 1):
                v = ws.Cells(r, c).Value
                if v is not None:
                    mx = max(mx, min(38, int(len(str(v)) * 1.4) + 3))
            ws.Columns(c).ColumnWidth = mx
    except Exception:
        pass


def build_excel(spec: dict, app, target: Path, tl: Timeline, out_dir: Path, theme: dict) -> dict:
    wb = wpsbe.create_document(app, "calc") if wpsbe is not None else app.Workbooks.Add()
    try:
        wb.DisplayAlerts = False
    except Exception:
        pass
    sheets = [s for s in (spec.get("sheets") or []) if isinstance(s, dict)]
    if not sheets:
        sheets = [{"name": "汇总", "title": spec.get("title") or "数据分析", "kpis": spec.get("kpis") or [],
                   "table": {"headers": ["项目", "数值"], "rows": []}}]
    page_map: list[dict] = []
    page_map_by_index: dict[int, dict] = {}
    chart_idx = 0
    # Worksheets.Add() inserts before the active sheet. Build in reverse
    # order so the final workbook reads 01, 02, ... from left to right.
    for si, sheet_spec in reversed(list(enumerate(sheets, start=1))):
        ws = wb.Worksheets.Add()
        try:
            ws.Activate()
        except Exception:
            pass
        name = _sanitize_name(str(sheet_spec.get("name") or f"工作表{si}"))[:31]
        ws.Name = name
        title = str(sheet_spec.get("title") or spec.get("title") or name)
        kpis = [k for k in (sheet_spec.get("kpis") or spec.get("kpis") or []) if isinstance(k, dict)]
        table = sheet_spec.get("table") or {}
        headers = [str(h) for h in (table.get("headers") or [])]
        rows = table.get("rows") or []
        ncols_data = max(len(headers), max((len(r) for r in rows), default=0), 4)
        ncols = max(ncols_data, len(kpis) * 2, 6)
        # title
        ws.Range(ws.Cells(1, 1), ws.Cells(1, ncols)).Merge()
        ws.Range(ws.Cells(1, 1), ws.Cells(1, ncols)).Value = title
        ws.Range(ws.Cells(1, 1), ws.Cells(1, ncols)).Font.Size = 18
        ws.Range(ws.Cells(1, 1), ws.Cells(1, ncols)).Font.Bold = True
        ws.Range(ws.Cells(1, 1), ws.Cells(1, ncols)).Font.Color = rgb("#FFFFFF")
        ws.Range(ws.Cells(1, 1), ws.Cells(1, ncols)).Interior.Color = rgb(theme["navy"])
        ws.Range(ws.Cells(1, 1), ws.Cells(1, ncols)).HorizontalAlignment = -4131
        ws.Range(ws.Cells(1, 1), ws.Cells(1, ncols)).IndentLevel = 1
        ws.Rows(1).RowHeight = 30
        tl.add(page=si, kind="excel_title", label=title, sheet=name, range="A1",
               bbox={"range": f"A1:{ws.Cells(1, ncols).Address.split('$')[-1]}"})
        if spec.get("subtitle") or sheet_spec.get("subtitle"):
            ws.Range(ws.Cells(2, 1), ws.Cells(2, ncols)).Merge()
            ws.Range(ws.Cells(2, 1), ws.Cells(2, ncols)).Value = sheet_spec.get("subtitle") or spec.get("subtitle")
            ws.Range(ws.Cells(2, 1), ws.Cells(2, ncols)).Font.Size = 9
            ws.Range(ws.Cells(2, 1), ws.Cells(2, ncols)).Font.Color = rgb(theme["muted"])
        if not (spec.get("subtitle") or sheet_spec.get("subtitle")):
            ws.Range(ws.Cells(2, 1), ws.Cells(2, ncols)).Merge()
        ws.Rows(2).RowHeight = 18
        # thin gold rule under the report header
        ws.Range(ws.Cells(3, 1), ws.Cells(3, ncols)).Merge()
        ws.Range(ws.Cells(3, 1), ws.Cells(3, ncols)).Interior.Color = rgb(theme["gold"])
        ws.Rows(3).RowHeight = 3
        row = 5
        if kpis:
            n = min(len(kpis), 4); span = max(1, ncols // n)
            for i, k in enumerate(kpis[:n]):
                c1 = 1 + i * span; c2 = min(ncols, c1 + span - 1)
                if c2 > c1:
                    ws.Range(ws.Cells(row, c1), ws.Cells(row, c2)).Merge()
                ws.Range(ws.Cells(row, c1), ws.Cells(row, c2)).Value = str(k.get("label", ""))
                ws.Range(ws.Cells(row, c1), ws.Cells(row, c2)).Font.Size = 9
                ws.Range(ws.Cells(row, c1), ws.Cells(row, c2)).Font.Color = rgb(theme["muted"])
                if c2 > c1:
                    ws.Range(ws.Cells(row + 1, c1), ws.Cells(row + 1, c2)).Merge()
                ws.Range(ws.Cells(row + 1, c1), ws.Cells(row + 1, c2)).Value = f"{k.get('value', '')}{k.get('unit', '')}"
                ws.Range(ws.Cells(row + 1, c1), ws.Cells(row + 1, c2)).Font.Size = 18
                ws.Range(ws.Cells(row + 1, c1), ws.Cells(row + 1, c2)).Font.Bold = True
                ws.Range(ws.Cells(row + 1, c1), ws.Cells(row + 1, c2)).Font.Color = rgb([theme["ink"], theme["accent"], theme["gold"], theme["primary"]][i % 4])
                if c2 > c1:
                    ws.Range(ws.Cells(row + 2, c1), ws.Cells(row + 2, c2)).Merge()
                note = str(k.get("delta") or k.get("caption") or "")
                ws.Range(ws.Cells(row + 2, c1), ws.Cells(row + 2, c2)).Value = note
                ws.Range(ws.Cells(row + 2, c1), ws.Cells(row + 2, c2)).Font.Size = 8.5
                ws.Range(ws.Cells(row + 2, c1), ws.Cells(row + 2, c2)).Font.Color = rgb(
                    theme["accent"] if note.startswith("+") else theme["muted"]
                )
                ws.Range(ws.Cells(row, c1), ws.Cells(row + 2, c2)).Interior.Color = rgb(theme["light"])
                _xl_border(ws.Range(ws.Cells(row, c1), ws.Cells(row + 2, c2)), theme["border"])
                try:
                    top_border = ws.Range(ws.Cells(row, c1), ws.Cells(row, c2)).Borders(8)
                    top_border.LineStyle = 1
                    top_border.Weight = 2
                    top_border.Color = rgb([theme["ink"], theme["accent"], theme["gold"], theme["primary"]][i % 4])
                except Exception:
                    pass
                ws.Rows(row).RowHeight = 18; ws.Rows(row + 1).RowHeight = 30; ws.Rows(row + 2).RowHeight = 16
                tl.add(page=si, kind="excel_kpi", label=str(k.get("label", "")), sheet=name,
                       range=f"{ws.Cells(row, c1).Address}")
            row += 4
        table_header_row = row
        if headers:
            ncols_t = max(len(headers), max((len(r) for r in rows), default=0), 1)
            hdr = ws.Range(ws.Cells(row, 1), ws.Cells(row, ncols_t))
            hdr.Value = headers + [""] * (ncols_t - len(headers))
            hdr.Font.Bold = True; hdr.Font.Color = rgb("#FFFFFF"); hdr.Font.Size = 10
            hdr.Interior.Color = rgb(theme["navy"]); hdr.HorizontalAlignment = -4108
            ws.Rows(row).RowHeight = 22
            for ci in range(1, ncols_t + 1):
                ws.Cells(row, ci).Value = headers[ci - 1] if ci - 1 < len(headers) else ""
            tl.add(page=si, kind="excel_table_header", label="表头", sheet=name, range=f"A{row}")
            row += 1
            for ri, data in enumerate(rows):
                for ci in range(ncols_t):
                    val = data[ci] if ci < len(data) else ""
                    cell = ws.Cells(row, ci + 1)
                    _xl_set_cell(cell, val)
                    cell.Font.Size = 9.5
                    cell.Font.Color = rgb(theme["ink"])
                    if ri % 2 == 0:
                        cell.Interior.Color = rgb(theme["light"])
                    cell.HorizontalAlignment = -4108 if ci > 0 else 1
                _xl_border(ws.Range(ws.Cells(row, 1), ws.Cells(row, ncols_t)), theme["border"])
                if str(data[0]).strip() in {"合计", "总计", "Total", "TOTAL"}:
                    total_range = ws.Range(ws.Cells(row, 1), ws.Cells(row, ncols_t))
                    total_range.Interior.Color = rgb(theme["panel"])
                    total_range.Font.Bold = True
                tl.add(page=si, kind="excel_table_row", label=f"第{ri + 1}行", sheet=name, range=f"A{row}")
                row += 1
        if sheet_spec.get("note") or spec.get("source"):
            note_text = str(sheet_spec.get("note") or spec.get("source") or "")
            try:
                ws.Cells(row + 1, 1).Value = note_text
            except Exception:
                # Excel can briefly refuse cell writes while the chart engine
                # from the previous worksheet is still settling.
                time.sleep(0.35)
                ws.Cells(row + 1, 1).Value = note_text
            ws.Cells(row + 1, 1).Font.Size = 8.5
            ws.Cells(row + 1, 1).Font.Italic = True
            ws.Cells(row + 1, 1).Font.Color = rgb(theme["muted"])
            row += 2
        charts = []
        if isinstance(sheet_spec.get("charts"), list):
            charts = [c for c in sheet_spec["charts"] if isinstance(c, dict)]
        elif sheet_spec.get("chart"):
            charts = [sheet_spec["chart"]]
        elif spec.get("chart"):
            charts = [spec["chart"]]
        if charts:
            chart_anchor_col = max(ncols_t if headers else ncols, 6) + 2
            for ci_chart, chart in enumerate(charts):
                chart_idx += 1
                img_path = make_chart_image(chart, out_dir / ".assets", 300 + chart_idx, theme)
                anchor_row = 4 + ci_chart * 19
                left = ws.Cells(anchor_row, chart_anchor_col).Left
                top = ws.Cells(anchor_row, chart_anchor_col).Top
                ws.Shapes.AddPicture(str(img_path), False, True, left, top, 500, 286)
                tl.add(page=si, kind="excel_chart", label=str(chart.get("title") or "图表"),
                       sheet=name, range=f"{ws.Cells(anchor_row, chart_anchor_col).Address}")
        try:
            last_row = max(row, 4 + len(charts) * 19 + 16) if charts else max(row, 1)
            last_col = (chart_anchor_col + 12) if charts else max(ncols, 1)
            ws.PageSetup.PrintArea = ws.Range(ws.Cells(1, 1), ws.Cells(last_row, last_col)).Address
            ws.PageSetup.Orientation = 2
            ws.PageSetup.Zoom = False
            ws.PageSetup.FitToPagesWide = 1
            ws.PageSetup.FitToPagesTall = False
        except Exception:
            pass
        _xl_autosize(ws, ncols, row)
        try:
            ws.Rows(1).RowHeight = 28
            ws.Tab.Color = rgb([theme["navy"], theme["accent"], theme["gold"], theme["primary"]][(si - 1) % 4])
        except Exception:
            pass
        page_map_by_index[si] = {"index": si - 1, "title": name, "element_count": sum(1 for e in tl.entries if e.get("page") == si)}
        try:
            ws.Activate()
            app.ActiveWindow.DisplayGridlines = False
            app.ActiveWindow.Zoom = 80
            app.ActiveWindow.ScrollRow = 1
        except Exception:
            pass
    built_names = {str(s.get("name") or f"工作表{i}")[:31] for i, s in enumerate(sheets, start=1)}
    for k in range(wb.Worksheets.Count, 0, -1):
        try:
            if wb.Worksheets(k).Name not in built_names:
                wb.Worksheets(k).Delete()
        except Exception:
            pass
    page_map = [page_map_by_index[i] for i in sorted(page_map_by_index)]
    wb.Worksheets(1).Activate()
    if wpsbe is not None:
        wpsbe.save_as(wb, str(target), "calc", "xlsx")
    else:
        wb.SaveAs(str(target), FileFormat=51)
    try:
        app.ActiveWindow.DisplayGridlines = False
        app.ActiveWindow.Zoom = 85
    except Exception:
        pass
    return {"page_or_section_map": page_map, "total_pages": len(sheets)}


# ── Build entrypoint ─────────────────────────────────────────────────────────


def build_document(spec: dict) -> dict:
    doc_type = SUPPORTED_DOC_TYPES.get(str(spec.get("doc_type", "pptx")).lower())
    if not doc_type:
        raise ValueError("spec.doc_type 必须是 pptx / excel / word (xlsx/docx 也接受)")
    if not spec.get("output_dir"):
        raise ValueError("spec.output_dir 必填，必须是绝对路径")
    requested_host = oh.spec_host(spec)
    host = oh.resolve_host(requested_host, doc_type)
    target, suffixed = _resolve_output(spec)
    out_dir = target.parent
    theme = theme_for(spec.get("theme") or spec.get("style_preset"))
    gap = _safe_int(spec.get("visual_gap_ms"), 60)
    tl = Timeline(gap_ms=gap)
    tl.begin()
    app = _dispatch(doc_type, visible=False, host=host)
    builders = {"impress": build_ppt, "calc": build_excel, "writer": build_word}
    try:
        info = builders[doc_type](spec, app, target, tl, out_dir, theme)
        hwnd = _office_hwnd(app, doc_type)
        pid = _office_pid(app, doc_type, hwnd)
    except Exception:
        _close_own_document(app, doc_type, target)
        raise
    finally:
        pass
    _close_own_document(app, doc_type, target)
    # Unique per-document manifest/timeline (so several docs can be built in
    # one output folder without overwriting each other's replay metadata),
    # plus the conventional latest aliases documented in the Skill.
    safe_stem = target.stem
    doc_key = {"impress": "pptx", "calc": "xlsx", "writer": "docx"}[doc_type]
    timeline_path = out_dir / f"_office_timeline_{doc_key}_{safe_stem}.json"
    manifest_path = out_dir / f"_office_manifest_{doc_key}_{safe_stem}.json"
    manifest = {
        "doc_type": doc_key,
        "file_path": str(target),
        "office_pid": pid,
        "window_handle": hwnd,
        "build_mode": "background",
        "app_closed_after_build": True,
        "office_host": host,
        "office_host_requested": requested_host,
        "office_progid": oh.progid_for(host, doc_type),
        "page_or_section_map": info.get("page_or_section_map", []),
        "timeline_path": str(timeline_path),
        "manifest_path": str(manifest_path),
        "latest_manifest_path": str(out_dir / "_office_manifest.json"),
        "latest_timeline_path": str(out_dir / "_office_timeline.json"),
        "visual_gap_ms": gap,
        "style_preset": spec.get("theme") or spec.get("style_preset") or "corporate_blue",
        "title": spec.get("title") or target.stem,
        "audience": spec.get("audience") or "",
        "page_count": _safe_int(spec.get("page_count"), 0),
        "mandatory_sections": [str(x) for x in (spec.get("mandatory_sections") or [])],
        "actual_name_suffixed": bool(suffixed),
        "created_at": datetime.now().isoformat(timespec="seconds"),
    }
    _write_json(timeline_path, {"doc_type": manifest["doc_type"], "visual_gap_ms": gap, "entries": tl.entries})
    _write_json(manifest_path, manifest)
    _write_json(manifest["latest_timeline_path"], {"doc_type": manifest["doc_type"], "visual_gap_ms": gap, "entries": tl.entries})
    _write_json(manifest["latest_manifest_path"], manifest)
    return {"status": "built", "manifest": manifest}


# ── Spec validation (for CLI) ────────────────────────────────────────────────


def validate_spec(spec: dict) -> list[str]:
    problems: list[str] = []
    if str(spec.get("doc_type", "")).lower() not in SUPPORTED_DOC_TYPES:
        problems.append("doc_type 必须是 pptx/excel/word")
    if not spec.get("output_dir"):
        problems.append("output_dir 必填")
    try:
        requested = oh.spec_host(spec)
        kind = SUPPORTED_DOC_TYPES.get(str(spec.get("doc_type", "pptx")).lower())
        if requested in ("msoffice", "wps") and kind and not oh.host_available(requested, kind):
            problems.append(
                f"office_host={requested} 未安装或 COM ProgID 未注册（{oh.progid_for(requested, kind)}）"
            )
    except ValueError as exc:
        problems.append(str(exc))
    return problems
