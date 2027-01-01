#!/usr/bin/env python
"""office_cli.py — 02-build 的唯一生产入口（以及串联 03 的统一工具）。

用法：
  python office_cli.py engines [--doc-type pptx|docx|xlsx]
  python office_cli.py hosts [--doc-type pptx|docx|xlsx]
  python office_cli.py route --spec spec.json
  python office_cli.py build --spec spec.json
  python office_cli.py review --manifest output/_office_manifest.json
  python office_cli.py run --spec spec.json
"""
from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
import engine_registry as er  # noqa: E402
import office_host as oh  # noqa: E402


def _office_core():
    """Import the COM production core only when a build/run needs it.

    Registry-only commands (engines) must remain usable on machines where
    pywin32/Pillow have not been bootstrapped yet.
    """
    import office_core  # noqa: E402

    return office_core


def cmd_build(args) -> int:
    oc = _office_core()
    spec = oc._read_json(args.spec)
    problems = oc.validate_spec(spec)
    if problems:
        print(json.dumps({"status": "invalid_spec", "problems": problems}, ensure_ascii=False, indent=2))
        return 2
    result = oc.build_document(spec)
    try:
        result["engine_plan"] = er.route_spec(spec)
    except ValueError as exc:
        result["engine_plan_error"] = str(exc)
    print(json.dumps(result, ensure_ascii=False, indent=2))
    return 0


def cmd_engines(args) -> int:
    items = er.list_engines(doc_type=args.doc_type, role=args.role)
    problems = er.validate_registry()
    payload = {
        "registry": str(er.REGISTRY_PATH),
        "doc_type": args.doc_type,
        "role": args.role,
        "engines": items,
        "problems": problems,
    }
    print(json.dumps(payload, ensure_ascii=False, indent=2))
    return 1 if problems else 0


def cmd_hosts(args) -> int:
    payload = oh.host_status()
    if args.doc_type:
        kind = {"pptx": "impress", "docx": "writer", "xlsx": "calc"}.get(args.doc_type)
        try:
            payload["resolved_for_doc_type"] = oh.resolve_host("auto", kind) if kind else None
        except Exception as exc:
            payload["resolved_for_doc_type"] = None
            payload["error"] = str(exc)
    print(json.dumps(payload, ensure_ascii=False, indent=2))
    return 0


def cmd_route(args) -> int:
    spec = json.loads(Path(args.spec).read_text(encoding="utf-8-sig"))
    problems: list[str] = []
    try:
        er.spec_doc_types(spec)
    except ValueError:
        problems.append("doc_type 必须是 pptx/docx/xlsx（也接受 ppt/word/excel）")
    if not spec.get("output_dir"):
        problems.append("output_dir 必填")
    if problems:
        print(json.dumps({"status": "invalid_spec", "problems": problems}, ensure_ascii=False, indent=2))
        return 2
    try:
        plan = er.route_spec(spec)
    except ValueError as exc:
        print(json.dumps({"status": "engine_plan_failed", "error": str(exc)}, ensure_ascii=False, indent=2))
        return 2
    print(json.dumps(plan, ensure_ascii=False, indent=2))
    return 0


def _review_module():
    sys.path.insert(0, str(HERE.parents[1] / "03-review" / "engine"))
    import review  # noqa: E402
    return review


def _cinematic_module():
    sys.path.insert(0, str(HERE.parents[1] / "04-cinematic" / "engine"))
    import cinematic  # noqa: E402
    return cinematic


def cmd_review(args) -> int:
    result = _review_module().review_manifest(args.manifest)
    print(json.dumps(result, ensure_ascii=False, indent=2))
    return 0 if result.get("passed") else 1


def cmd_run(args) -> int:
    oc = _office_core()
    spec = oc._read_json(args.spec)
    problems = oc.validate_spec(spec)
    if problems:
        print(json.dumps({"status": "invalid_spec", "problems": problems}, ensure_ascii=False, indent=2))
        return 2
    plan = er.route_spec(spec)
    built = oc.build_document(spec)
    manifest_path = built["manifest"]["manifest_path"]
    review = _review_module().review_manifest(manifest_path)
    if not review.get("passed"):
        print(json.dumps({"status": "review_failed", "engine_plan": plan, "build": built, "review": review}, ensure_ascii=False, indent=2))
        return 1
    print(json.dumps({"status": "complete", "engine_plan": plan, "build": built, "review": review}, ensure_ascii=False, indent=2))
    return 0


def cmd_cinematic(args) -> int:
    result = _cinematic_module().generate(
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
    return 0 if not result.get("errors") else 1


def main(argv: list[str] | None = None) -> int:
    ap = argparse.ArgumentParser(description="office-craft-orchestrator 02-build 入口")
    sub = ap.add_subparsers(dest="cmd", required=True)
    b = sub.add_parser("build")
    b.add_argument("--spec", required=True)
    b.set_defaults(func=cmd_build)
    en = sub.add_parser("engines", help="列出引擎注册表（只读）")
    en.add_argument("--doc-type", choices=["pptx", "docx", "xlsx", "ppt", "word", "excel"])
    en.add_argument("--role", choices=["producer", "advisor", "reference", "validator", "service"])
    en.add_argument("--json", action="store_true", help="保留 JSON 输出（默认就是 JSON）")
    en.set_defaults(func=cmd_engines)
    rt = sub.add_parser("route", help="为 spec 生成插拔引擎计划（只读）")
    rt.add_argument("--spec", required=True)
    rt.set_defaults(func=cmd_route)
    ho = sub.add_parser("hosts", help="查看 Microsoft Office / WPS 宿主可用性（只读）")
    ho.add_argument("--doc-type", choices=["pptx", "docx", "xlsx"])
    ho.set_defaults(func=cmd_hosts)
    r = sub.add_parser("review")
    r.add_argument("--manifest", required=True)
    r.set_defaults(func=cmd_review)
    rr = sub.add_parser("run")
    rr.add_argument("--spec", required=True)
    rr.set_defaults(func=cmd_run)
    c = sub.add_parser("cinematic")
    c.add_argument("--manifest", action="append", default=[], help="manifest 路径；可重复")
    c.add_argument("--dir", help="成果目录（递归查找 _office_manifest_*.json）")
    c.add_argument("--out-dir", help="演示产物输出目录（默认第一份 manifest 所在目录）")
    c.add_argument("--out", help="视频输出路径（默认 输出目录/swarm.mp4）")
    c.add_argument("--max-pages", type=int, default=0, help="每份文档最多展示的页数；0=全部（默认 0）")
    c.add_argument("--fps", type=int, default=30, help="视频帧率，默认 30")
    c.add_argument("--seconds-per-page", type=float, default=7.0, help="每页动画时长（秒），默认 7")
    c.add_argument("--no-open", action="store_true", help="不要把生成的视频在前台播放器打开")
    c.add_argument("--no-video", action="store_true", help="处理并生成页面/项目，但不重新编码视频")
    c.set_defaults(func=cmd_cinematic)
    args = ap.parse_args(argv)
    return args.func(args)


if __name__ == "__main__":
    sys.exit(main())
