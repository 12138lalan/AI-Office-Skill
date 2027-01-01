"""office_host.py — Microsoft Office / WPS Office 宿主自动检测。

02-build 的文档内容、版式和保存逻辑不变，只切换承载 COM 的宿主：

    msoffice  Word.Application / Excel.Application / PowerPoint.Application
    wps       KWPS.Application / KET.Application / KWPP.Application

对外唯一可选值是 `auto`（可省略）：优先 Microsoft Office，未安装时自动改用
WPS Office。msoffice / wps 只是解析后的内部目标，不再作为用户选项。

本模块只用标准库，不导入 pywin32/Pillow，因此可以在 `office_cli hosts`
和 route/validate 阶段独立运行。真正 Dispatch 仍由 office_core 完成。
"""
from __future__ import annotations

import os
import winreg
from typing import Any

KINDS = ("writer", "calc", "impress")
KIND_LABELS = {"writer": "Word", "calc": "Excel", "impress": "PPT"}

HOST_PROGIDS: dict[str, dict[str, str]] = {
    "msoffice": {
        "writer": "Word.Application",
        "calc": "Excel.Application",
        "impress": "PowerPoint.Application",
    },
    "wps": {
        "writer": "KWPS.Application",
        "calc": "KET.Application",
        "impress": "KWPP.Application",
    },
}
HOST_LABELS = {
    "msoffice": "Microsoft Office",
    "wps": "WPS Office",
}
_TARGET_ALIASES = {
    "msoffice": "msoffice",
    "ms": "msoffice",
    "microsoft": "msoffice",
    "microsoftoffice": "msoffice",
    "office": "msoffice",
    "word": "msoffice",
    "excel": "msoffice",
    "powerpoint": "msoffice",
    "wps": "wps",
    "wps写": "wps",
    "wps文字": "wps",
    "wps表格": "wps",
    "wps演示": "wps",
    "kingsoft": "wps",
}


def normalize_host(value: Any) -> str:
    """office_host 的唯一合法值是 auto（空值等价 auto）。"""
    if value is None:
        return "auto"
    key = str(value).strip().lower().replace("-", "").replace("_", "").replace(" ", "")
    if key in ("", "auto"):
        return "auto"
    raise ValueError("office_host 仅支持 auto（自动选择 Microsoft Office 或 WPS Office）")


def spec_host(spec: dict) -> str:
    """读取 spec.office_host（兼容旧字段 office_app）；只允许 auto。"""
    return normalize_host(spec.get("office_host") or spec.get("office_app") or "auto")


def _target(value: Any) -> str:
    """内部目标：msoffice / wps（只供解析结果使用，不是用户选项）。"""
    key = str(value or "").strip().lower().replace("-", "").replace("_", "").replace(" ", "")
    host = _TARGET_ALIASES.get(key)
    if not host:
        raise ValueError("内部宿主必须是 msoffice 或 wps")
    return host


def progid_available(progid: str) -> bool:
    """检查 ProgID 是否已注册（不启动 Office/WPS）。"""
    try:
        with winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, progid + r"\CLSID"):
            return True
    except OSError:
        return False


def progid_for(host: str, kind: str) -> str:
    host = _target(host)
    if kind not in KINDS:
        raise ValueError(f"不支持的 kind: {kind}")
    progids = HOST_PROGIDS[host]
    canonical = progids[kind]
    # WPS 某些版本会注册不同大小写或带版本后缀；注册表本身大小写不敏感，
    # 这里仍按 canonical 优先，找不到时保持 canonical 让 Dispatch 给出原始错误。
    return canonical


def host_available(host: str, kind: str | None = None) -> bool:
    if str(host or "").strip().lower() == "auto":
        return any(host_available(h, kind) for h in HOST_PROGIDS)
    try:
        host = _target(host)
    except ValueError:
        return False
    if kind is not None and kind not in KINDS:
        raise ValueError(f"不支持的 kind: {kind}")
    kinds = (kind,) if kind else KINDS
    return any(progid_available(progid_for(host, k)) for k in kinds)


def available_hosts(kind: str | None = None) -> list[str]:
    return [h for h in ("msoffice", "wps") if host_available(h, kind)]


def resolve_host(requested: Any = "auto", kind: str | None = None) -> str:
    """auto：优先 Microsoft Office，未安装时才回落到 WPS Office。"""
    normalize_host(requested)
    for candidate in ("msoffice", "wps"):
        if host_available(candidate, kind):
            return candidate
    names = f" {KIND_LABELS[kind]}" if kind in KIND_LABELS else ""
    raise RuntimeError(f"未检测到可用的 Microsoft Office 或 WPS Office{names} COM 宿主")


def ensure_resolved_host(host: Any, kind: str | None = None) -> str:
    """校验一个已经解析出的内部目标（msoffice / wps）。"""
    target = _target(host)
    if not host_available(target, kind):
        names = f" {KIND_LABELS[kind]}" if kind in KIND_LABELS else ""
        raise RuntimeError(
            f"{HOST_LABELS.get(target, target)}{names} COM 未安装或 ProgID 未注册"
        )
    return target


def host_status() -> dict:
    """给 CLI 和 manifest 用的可序列化状态。"""
    hosts: dict[str, dict] = {}
    for host in ("msoffice", "wps"):
        kinds = {}
        for kind in KINDS:
            progid = HOST_PROGIDS[host][kind]
            kinds[kind] = {
                "label": KIND_LABELS[kind],
                "progid": progid,
                "available": progid_available(progid),
            }
        hosts[host] = {
            "label": HOST_LABELS[host],
            "available": any(v["available"] for v in kinds.values()),
            "kinds": kinds,
        }
    return {
        "default": "auto",
        "allowed": ["auto"],
        "preference": ["msoffice", "wps"],
        "hosts": hosts,
        "resolved": {
            "pptx": _try_resolve("impress"),
            "docx": _try_resolve("writer"),
            "xlsx": _try_resolve("calc"),
        },
    }


def _try_resolve(kind: str) -> str | None:
    try:
        return resolve_host("auto", kind)
    except Exception:
        return None


def describe_env_host() -> str:
    """当前进程环境下的默认宿主（用于日志）。"""
    return "/".join(available_hosts()) or "none"
