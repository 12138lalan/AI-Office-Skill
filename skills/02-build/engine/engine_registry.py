"""Engine registry/router for office-craft-orchestrator.

The orchestrator keeps one production channel (Microsoft Office or WPS Office
COM via office-com) and exposes external skill/source trees as read-only
advisors, references or services.  This module makes that boundary
machine-readable without changing the existing build/review/cinematic entry
points.
"""
from __future__ import annotations

import json
import os
from pathlib import Path
from typing import Any

SCHEMA = 1
SKILL_ROOT = Path(__file__).resolve().parents[3]
REGISTRY_PATH = SKILL_ROOT / "engines" / "registry.json"

_DOC_TYPE_ALIASES = {
    "pptx": "pptx",
    "ppt": "pptx",
    "powerpoint": "pptx",
    "docx": "docx",
    "doc": "docx",
    "word": "docx",
    "xlsx": "xlsx",
    "xls": "xlsx",
    "excel": "xlsx",
}
_ALL_DOC_TYPES = ["pptx", "docx", "xlsx"]


def _read_json(path: Path) -> dict[str, Any]:
    return json.loads(Path(path).read_text(encoding="utf-8-sig"))


def load_registry(path: str | Path | None = None) -> dict[str, Any]:
    p = Path(path) if path else REGISTRY_PATH
    data = _read_json(p)
    if data.get("schema") != SCHEMA:
        raise ValueError(f"unsupported engine registry schema: {data.get('schema')!r}")
    if not isinstance(data.get("engines"), list):
        raise ValueError("engine registry must contain an engines list")
    return data


def _roots(registry: dict[str, Any]) -> dict[str, str]:
    external = os.environ.get("OFFICE_SKILL_SOURCE_ROOT") or (
        (registry.get("source_roots") or {}).get("external")
    )
    roots = {"skill": str(SKILL_ROOT)}
    if external:
        external_text = str(external)
        for token, root in roots.items():
            external_text = external_text.replace(f"<{token}>", root)
        roots["external"] = str(Path(external_text))
    return roots


def _expand(value: str, roots: dict[str, str]) -> Path:
    text = str(value)
    for token, root in roots.items():
        text = text.replace(f"<{token}>", root)
    return Path(text)


def _source_probe(engine: dict[str, Any], registry: dict[str, Any]) -> dict[str, Any]:
    roots = _roots(registry)
    source = engine.get("source") or {}
    raw_path = str(source.get("path") or "")
    path = _expand(raw_path, roots) if raw_path else Path("")
    entry_rel = str(source.get("entry") or "")
    entry = path / entry_rel if entry_rel else path
    return {
        "source_path": str(path),
        "entry_path": str(entry),
        "source_exists": bool(raw_path) and path.exists(),
        "entry_exists": bool(raw_path) and entry.exists(),
    }


def describe_engine(engine: dict[str, Any], registry: dict[str, Any]) -> dict[str, Any]:
    probe = _source_probe(engine, registry)
    return {
        "id": engine.get("id", ""),
        "name": engine.get("name", ""),
        "kind": engine.get("kind", ""),
        "roles": list(engine.get("roles") or []),
        "doc_types": list(engine.get("doc_types") or []),
        "status": engine.get("status", ""),
        "priority": int(engine.get("priority") or 0),
        "license": engine.get("license", ""),
        "capabilities": list(engine.get("capabilities") or []),
        "available": bool(
            engine.get("status") in ("active", "bundle_only")
            and probe["source_exists"]
            and probe["entry_exists"]
        ),
        **probe,
    }


def list_engines(
    *,
    doc_type: str | None = None,
    role: str | None = None,
    include_inactive: bool = True,
) -> list[dict[str, Any]]:
    registry = load_registry()
    wanted = _DOC_TYPE_ALIASES.get((doc_type or "").lower(), (doc_type or "").lower())
    result: list[dict[str, Any]] = []
    for engine in registry["engines"]:
        if not include_inactive and engine.get("status") != "active":
            continue
        described = describe_engine(engine, registry)
        if wanted and wanted not in described["doc_types"]:
            continue
        if role and role not in described["roles"]:
            continue
        result.append(described)
    return sorted(result, key=lambda item: (-item["priority"], item["id"]))


def spec_doc_types(spec: dict[str, Any]) -> list[str]:
    raw = str(spec.get("doc_type", "pptx")).strip().lower()
    if raw in {"three", "suite", "all", "bundle", "三件套"}:
        return list(_ALL_DOC_TYPES)
    mapped = _DOC_TYPE_ALIASES.get(raw)
    if not mapped:
        raise ValueError("spec.doc_type 必须是 pptx / docx / xlsx（或 word/excel/ppt）")
    return [mapped]


def route_spec(spec: dict[str, Any], *, registry_path: str | Path | None = None) -> dict[str, Any]:
    """Return the producer/advisory engine plan for a spec.

    This is deliberately a *read-only* selection: it does not invoke external
    engines and does not write final Office files.
    """
    registry = load_registry(registry_path)
    policy = dict(registry.get("policy") or {})
    producer_id = str(policy.get("producer_id") or "office-com")
    engines = registry["engines"]
    doc_types = spec_doc_types(spec)
    warnings: list[str] = []

    described = {e.get("id"): describe_engine(e, registry) for e in engines}
    producer = described.get(producer_id)
    if producer is None:
        raise ValueError(f"policy.producer_id not found in registry: {producer_id}")
    if not producer["available"]:
        raise ValueError(f"producer engine is not available: {producer_id}")
    if policy.get("allow_external_producers"):
        warnings.append("policy.allow_external_producers=true，但当前适配器仍只实现 office-com 写入。")
    unavailable = [
        engine_id
        for engine_id, item in described.items()
        if item["status"] == "active" and not item["available"]
    ]
    if unavailable:
        warnings.append("active 但源文件/入口不可用，已跳过: " + ", ".join(unavailable))

    documents: list[dict[str, Any]] = []
    for doc_type in doc_types:
        advisors: list[str] = []
        references: list[str] = []
        services: list[str] = []
        validators: list[str] = []
        for engine_id, item in described.items():
            if engine_id == producer_id or not item["available"]:
                continue
            if doc_type not in item["doc_types"]:
                continue
            if "advisor" in item["roles"]:
                advisors.append(engine_id)
            if "reference" in item["roles"]:
                references.append(engine_id)
            if "service" in item["roles"]:
                services.append(engine_id)
            if "validator" in item["roles"]:
                validators.append(engine_id)
        # office-com is the authoritative validator; external validators are
        # only listed when explicitly active and available.
        validators = [producer_id] + sorted(
            validators, key=lambda engine_id: (-described[engine_id]["priority"], engine_id)
        )
        documents.append(
            {
                "doc_type": doc_type,
                "producer": producer_id,
                "advisors": sorted(advisors, key=lambda e: (-described[e]["priority"], e)),
                "references": sorted(references, key=lambda e: (-described[e]["priority"], e)),
                "services": sorted(services, key=lambda e: (-described[e]["priority"], e)),
                "validators": validators,
            }
        )

    bundle_only = [
        engine_id
        for engine_id, item in described.items()
        if item["status"] == "bundle_only" and item["available"]
    ]
    if bundle_only:
        warnings.append("bundle_only 源文件仅作参考，未接入自动调用: " + ", ".join(bundle_only))

    return {
        "schema": SCHEMA,
        "status": "engine_plan",
        "doc_types": doc_types,
        "producer": {
            "id": producer_id,
            "name": producer["name"],
            "available": producer["available"],
        },
        "documents": documents,
        "policy": policy,
        "warnings": warnings,
        "registry": str(Path(registry_path) if registry_path else REGISTRY_PATH),
    }


def validate_registry(*, registry_path: str | Path | None = None) -> list[str]:
    registry = load_registry(registry_path)
    problems: list[str] = []
    seen: set[str] = set()
    for engine in registry["engines"]:
        engine_id = str(engine.get("id") or "")
        if not engine_id:
            problems.append("engine missing id")
        elif engine_id in seen:
            problems.append(f"duplicate engine id: {engine_id}")
        seen.add(engine_id)
        if not engine.get("doc_types"):
            problems.append(f"{engine_id}: doc_types 为空")
        if not engine.get("roles"):
            problems.append(f"{engine_id}: roles 为空")
        probe = describe_engine(engine, registry)
        if engine.get("status") == "active" and not probe["available"]:
            problems.append(f"{engine_id}: active 但源文件/入口不存在 ({probe['source_path']})")
    producers = [
        e.get("id")
        for e in registry["engines"]
        if e.get("status") == "active" and "producer" in (e.get("roles") or [])
    ]
    if producers != [registry.get("policy", {}).get("producer_id")]:
        problems.append(f"active producer 必须且只能有一个: {producers}")
    return problems
