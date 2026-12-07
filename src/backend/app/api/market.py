"""Sanbao Official Skill Market API (v1/v2 compatible).

Serves compiled production skills to:
1. `zjgulai/Sanbao` (`generic-skill-catalog-v1` HTTPS directory + two-phase SKILL.md fetch)
2. Local bundle zip installation (`<= 16` UTF-8 files, `<= 262,144` chars)
3. Sage Store Workflow Web Storefront (`/market`)
"""

from __future__ import annotations

import json
import os
import sys
from datetime import datetime, timezone
from functools import lru_cache
from pathlib import Path
from typing import Any

from fastapi import APIRouter, Depends, HTTPException, Query, Request, Response
from sqlalchemy.orm import Session

from app.core.config import get_settings
from app.core.database import get_db
from app.services.market_compiler import (
    SKILL_ID_RE,
    build_market_catalog,
    build_sanbao_bundle_zip,
    compile_self_contained_skill_md,
)
from app.services.refinery_service import record_market_telemetry

router = APIRouter(prefix="/api/market", tags=["Market"])

_PRIVATE_HOSTS = ("localhost", "127.0.0.1", "0.0.0.0", "[::1]", "backend", "testserver")


def _ensure_repo_on_path() -> Path:
    root = get_settings().repository_root
    if str(root) not in sys.path:
        sys.path.insert(0, str(root))
    return root


@lru_cache(maxsize=1)
def _load_compiled_catalog() -> dict[str, Any]:
    root = _ensure_repo_on_path()
    catalog_path = root / "src" / "backend" / "app" / "data" / "market_catalog.json"
    if catalog_path.is_file():
        try:
            return json.loads(catalog_path.read_text(encoding="utf-8"))
        except (OSError, json.JSONDecodeError):
            pass
    compiled, _errors = build_market_catalog(root)
    return compiled


@lru_cache(maxsize=1)
def _market_bm25_scorer():
    root = _ensure_repo_on_path()
    from skills._shared.bm25_search import ExpertRoutingContext, LexicalScorer, load_catalog

    taxonomy_path = root / "src" / "backend" / "app" / "data" / "org_taxonomy.json"
    expert_context = ExpertRoutingContext.from_file(taxonomy_path) if taxonomy_path.is_file() else None
    return LexicalScorer(load_catalog(root / "skills"), expert_context=expert_context)


def _resolve_public_origin(request: Request) -> str:
    configured = os.environ.get("PUBLIC_MARKET_BASE_URL", "").strip().rstrip("/")
    if configured:
        return configured

    fwd_host = (request.headers.get("x-forwarded-host") or request.headers.get("host") or "").split(",")[0].strip()
    fwd_proto = (request.headers.get("x-forwarded-proto") or "").split(",")[0].strip().lower()
    if fwd_host:
        bare = fwd_host.split(":")[0].lower()
        is_local = bare in _PRIVATE_HOSTS or bare.endswith((".local", ".localhost", ".internal"))
        scheme = fwd_proto if fwd_proto in ("http", "https") else ("http" if is_local else "https")
        if not is_local:
            scheme = "https"
        return f"{scheme}://{fwd_host}"

    base = str(request.base_url).rstrip("/")
    return base


def _decorate_item(raw: dict[str, Any], origin: str) -> dict[str, Any]:
    sid = raw["id"]
    skill_md_url = f"{origin}/api/market/v1/skills/{sid}/SKILL.md"
    bundle_url = f"{origin}/api/market/v1/skills/{sid}/bundle.zip"
    homepage = f"{origin}/zh/catalog/{sid}"
    return {
        **raw,
        "skillMdUrl": skill_md_url,
        "url": skill_md_url,
        "bundleUrl": bundle_url,
        "homepage": homepage,
    }


def _query_items(
    items: list[dict[str, Any]],
    *,
    search: str | None = None,
    domain: str | None = None,
    category: str | None = None,
    trust: str | None = None,
    expert_id: str | None = None,
    sort: str = "relevance",
) -> list[dict[str, Any]]:
    filtered = list(items)
    if domain:
        dl = domain.casefold()
        filtered = [s for s in filtered if str(s.get("business_domain", "")).casefold() == dl]
    if category and category != "全部":
        cl = category.casefold()
        filtered = [
            s
            for s in filtered
            if str(s.get("category", "")).casefold() == cl
            or str(s.get("business_domain", "")).casefold() == cl
        ]
    if trust:
        tl = trust.casefold()
        filtered = [s for s in filtered if str(s.get("trust", "")).casefold() == tl]
    has_search = bool(search and search.strip())
    if expert_id and not has_search:
        eu = expert_id.upper()
        filtered = [
            s for s in filtered if any(e.get("id") == eu for e in (s.get("experts") or []))
        ]

    bm25_scores: dict[str, float] = {}
    if has_search:
        q = search.strip()
        ql = q.casefold()
        scorer = _market_bm25_scorer()
        bm25_scores = dict(
            scorer.rank(
                q,
                top_k=len(items) + 10,
                expert_id=expert_id,
                expert_mode="filter" if expert_id else "prior",
            )
        )
        matched: list[dict[str, Any]] = []
        for s in filtered:
            hay = " ".join(
                [
                    str(s.get("id", "")),
                    str(s.get("displayName", "")),
                    str(s.get("summary", "")),
                    str(s.get("description", "")),
                    str(s.get("category", "")),
                    str(s.get("sanbao_alias", "")),
                ]
            ).casefold()
            scope_ok = True
            if expert_id and scorer.expert_context:
                scope_ok = scorer.expert_context.in_expert_scope(s["id"], expert_id)
            if scope_ok and (s["id"] in bm25_scores or ql in hay):
                matched.append(s)
        filtered = matched

    if sort == "name":
        filtered.sort(key=lambda s: s["id"])
    elif sort == "routing":
        filtered.sort(key=lambda s: (-(s.get("routing_hit1") or 0.0), s["id"]))
    elif sort == "bundle_size":
        filtered.sort(key=lambda s: (s.get("compiled_md_chars") or 0, s["id"]))
    else:
        if bm25_scores:
            filtered.sort(key=lambda s: (-bm25_scores.get(s["id"], 0.0), s["id"]))
        else:
            filtered.sort(
                key=lambda s: (
                    0 if s.get("trust") == "official" else 1,
                    -len(s.get("experts") or []),
                    s["id"],
                )
            )
    return filtered


def _load_active_canary_overlay() -> dict[str, dict[str, Any]]:
    root = _ensure_repo_on_path()
    ov_path = root / "data" / "market_overlay" / "active.json"
    if not ov_path.is_file():
        return {}
    try:
        raw = json.loads(ov_path.read_text(encoding="utf-8"))
    except (OSError, json.JSONDecodeError):
        return {}
    now_iso = datetime.now(timezone.utc).isoformat()
    active: dict[str, dict[str, Any]] = {}
    for sid, entry in (raw.get("skills") or {}).items():
        exp = str(entry.get("expires_at") or "")
        if not exp or exp > now_iso:
            bdir = Path(str(entry.get("bundle_dir") or ""))
            if (bdir / "SKILL.md").is_file():
                active[sid] = entry
    return active


def _merged_catalog_skills() -> tuple[dict[str, Any], list[dict[str, Any]]]:
    catalog = _load_compiled_catalog()
    by_id = {s["id"]: s for s in catalog.get("skills", [])}
    for sid, ov in _load_active_canary_overlay().items():
        by_id[sid] = ov
    return catalog, list(by_id.values())


def _skill_dir_or_404(skill_id: str) -> tuple[Path, dict[str, Any]]:
    if not SKILL_ID_RE.match(skill_id) or skill_id.endswith("-"):
        raise HTTPException(status_code=400, detail=f"Invalid skill id: {skill_id}")
    canary = _load_active_canary_overlay().get(skill_id)
    if canary:
        bdir = Path(str(canary["bundle_dir"]))
        if (bdir / "SKILL.md").is_file():
            return bdir, canary
    catalog = _load_compiled_catalog()
    entry = next((s for s in catalog.get("skills", []) if s["id"] == skill_id), None)
    root = get_settings().repository_root
    skill_dir = (root / "skills" / skill_id).resolve()
    skills_root = (root / "skills").resolve()
    if not skill_dir.is_relative_to(skills_root) or not (skill_dir / "SKILL.md").is_file() or entry is None:
        raise HTTPException(status_code=404, detail=f"Skill not found in market: {skill_id}")
    return skill_dir, entry


@router.get("/v1/skills.json")
def get_sanbao_market_index(
    request: Request,
    search: str | None = Query(default=None),
    category: str | None = Query(default=None),
    domain: str | None = Query(default=None),
    trust: str | None = Query(default=None),
    expert_id: str | None = Query(default=None),
    sort: str = Query(default="relevance"),
) -> dict[str, Any]:
    """Sanbao `generic-skill-catalog-v1` full HTTPS feed."""
    catalog, all_skills = _merged_catalog_skills()
    origin = _resolve_public_origin(request)
    filtered = _query_items(
        all_skills,
        search=search,
        domain=domain,
        category=category,
        trust=trust,
        expert_id=expert_id,
        sort=sort,
    )
    decorated = [_decorate_item(item, origin) for item in filtered]
    return {
        "success": True,
        "$schema": catalog.get("$schema", "sanbao-market-catalog.v1"),
        "adapter": "generic-skill-catalog-v1",
        "catalog_sha256": catalog.get("catalog_sha256", ""),
        "source_url": f"{origin}/api/market/v1/skills.json",
        "total": len(decorated),
        "categories": catalog.get("categories", []),
        "bounds": catalog.get("bounds", {}),
        "skills": decorated,
        "items": decorated,
        "data": decorated,
    }


@router.get("/skills")
def list_market_skills(
    request: Request,
    search: str | None = Query(default=None),
    domain: str | None = Query(default=None),
    category: str | None = Query(default=None),
    trust: str | None = Query(default=None),
    expert_id: str | None = Query(default=None),
    sort: str = Query(default="relevance"),
    page: int = Query(default=1, ge=1),
    page_size: int = Query(default=100, ge=1, le=500),
) -> dict[str, Any]:
    """Browse compiled production skills in the market."""
    catalog, all_skills = _merged_catalog_skills()
    origin = _resolve_public_origin(request)
    filtered = _query_items(
        all_skills,
        search=search,
        domain=domain,
        category=category,
        trust=trust,
        expert_id=expert_id,
        sort=sort,
    )
    start = (page - 1) * page_size
    sliced = [_decorate_item(item, origin) for item in filtered[start : start + page_size]]
    return {
        "success": True,
        "source_url": f"{origin}/api/market/v1/skills.json",
        "catalog_sha256": catalog.get("catalog_sha256", ""),
        "categories": catalog.get("categories", []),
        "bounds": catalog.get("bounds", {}),
        "skills": sliced,
        "items": sliced,
        "data": sliced,
        "meta": {"total": len(filtered), "page": page, "page_size": page_size},
    }


@router.get("/v1/skills/{skill_id}/SKILL.md")
def get_compiled_skill_markdown(skill_id: str, db: Session = Depends(get_db)) -> Response:
    """Serve Sanbao-compliant self-contained `SKILL.md` (`<= 60,000` chars, UTF-8)."""
    skill_dir, entry = _skill_dir_or_404(skill_id)
    compiled = compile_self_contained_skill_md(skill_dir)
    try:
        record_market_telemetry(db, skill_id, str(entry.get("version") or "1.0.0"), "preview")
    except Exception:
        pass
    etag = f'"{entry.get("compiled_md_sha256", "")}"'
    return Response(
        content=compiled,
        media_type="text/markdown; charset=utf-8",
        headers={
            "ETag": etag,
            "Cache-Control": "public, max-age=300",
            "X-Sanbao-Skill-Id": skill_id,
            "X-Sanbao-Skill-Version": str(entry.get("version") or "1.0.0"),
        },
    )


@router.get("/v1/skills/{skill_id}/bundle.zip")
def get_compiled_skill_bundle_zip(skill_id: str, db: Session = Depends(get_db)) -> Response:
    """Serve clean UTF-8 bundle zip (`<= 16` files, `<= 262,144` chars) for Sanbao local import."""
    skill_dir, entry = _skill_dir_or_404(skill_id)
    zip_bytes = build_sanbao_bundle_zip(skill_dir)
    try:
        record_market_telemetry(db, skill_id, str(entry.get("version") or "1.0.0"), "download")
    except Exception:
        pass
    return Response(
        content=zip_bytes,
        media_type="application/zip",
        headers={
            "Content-Disposition": f'attachment; filename="{skill_id}.zip"',
            "Cache-Control": "public, max-age=300",
        },
    )


@router.get("/v1/skills/{skill_id}")
def get_market_skill_detail(skill_id: str, request: Request) -> dict[str, Any]:
    """Full market item detail including compiled SKILL.md preview and bundle manifest."""
    skill_dir, entry = _skill_dir_or_404(skill_id)
    origin = _resolve_public_origin(request)
    compiled = compile_self_contained_skill_md(skill_dir)
    return {
        "success": True,
        "data": {
            **_decorate_item(entry, origin),
            "compiled_skill_md": compiled,
        },
    }


@router.get("/v1/presets.json")
def get_sanbao_presets_feed() -> dict[str, Any]:
    """Serve Sanbao 53 expert presets + 8 scenario workflows feed."""
    presets_dir = get_settings().repository_root / "presets"
    wf_path = presets_dir / "workflows.json"
    ps_path = presets_dir / "preset-skills.json"
    workflows = json.loads(wf_path.read_text(encoding="utf-8")).get("workflows", []) if wf_path.is_file() else []
    presets = json.loads(ps_path.read_text(encoding="utf-8")).get("presets", []) if ps_path.is_file() else []
    return {
        "success": True,
        "$schema": "sanbao-market-presets.v1",
        "total_presets": len(presets),
        "total_workflows": len(workflows),
        "presets": presets,
        "workflows": workflows,
    }


def _semver_tuple(version: str) -> tuple[int, ...]:
    parts: list[int] = []
    for chunk in str(version or "0").split("."):
        digits = "".join(ch for ch in chunk if ch.isdigit())
        parts.append(int(digits) if digits else 0)
    return tuple(parts)


@router.get("/v1/experts/{expert_id}/bundle.json")
def get_expert_skill_bundle(expert_id: str, request: Request) -> dict[str, Any]:
    """Sanbao Market V2+: one-shot expert equipment manifest.

    Aggregates every installable skill assigned to the given digital employee
    so the Sanbao client can arm a full expert in a single operation.
    """
    catalog, skills = _merged_catalog_skills()
    origin = _resolve_public_origin(request)
    matched = [
        s for s in skills
        if any(e.get("id") == expert_id for e in (s.get("experts") or []))
    ]
    expert_meta: dict[str, Any] = {"id": expert_id}
    for s in matched:
        for e in (s.get("experts") or []):
            if e.get("id") == expert_id:
                expert_meta = dict(e)
                break
        if expert_meta.get("alias"):
            break

    items = []
    connectors: set[str] = set()
    for s in sorted(matched, key=lambda x: x["id"]):
        for c in (s.get("required_connectors") or []):
            connectors.add(c)
        items.append({
            "id": s["id"],
            "version": s.get("version", "1.0.0"),
            "skillMdUrl": f"{origin}/api/market/v1/skills/{s['id']}/SKILL.md",
            "bundleUrl": f"{origin}/api/market/v1/skills/{s['id']}/bundle.zip",
            "required_connectors": s.get("required_connectors") or [],
            "eval_badge": s.get("eval_badge"),
        })
    return {
        "success": True,
        "$schema": "sanbao-market-expert-bundle.v1",
        "expert": expert_meta,
        "total_skills": len(items),
        "required_connectors": sorted(connectors),
        "skills": items,
    }


@router.post("/v1/check-updates")
def check_market_updates(payload: dict[str, Any]) -> dict[str, Any]:
    """Sanbao Market V2+: hot-update check.

    Body: {"installed": [{"id": ..., "version": ...}, ...]}
    Returns the subset whose market version is strictly newer, with changelog.
    """
    catalog, skills = _merged_catalog_skills()
    by_id = {s["id"]: s for s in skills}
    installed = payload.get("installed") or []
    updates: list[dict[str, Any]] = []
    unknown: list[str] = []
    for row in installed:
        if not isinstance(row, dict):
            continue
        sid = str(row.get("id") or "")
        cur = str(row.get("version") or "0.0.0")
        entry = by_id.get(sid)
        if entry is None:
            unknown.append(sid)
            continue
        remote = str(entry.get("version") or "1.0.0")
        if _semver_tuple(remote) > _semver_tuple(cur):
            updates.append({
                "id": sid,
                "from_version": cur,
                "to_version": remote,
                "changelog": entry.get("changelog") or [],
                "compiled_md_sha256": entry.get("compiled_md_sha256"),
            })
    return {
        "success": True,
        "$schema": "sanbao-market-update-check.v1",
        "updates_available": len(updates),
        "updates": updates,
        "unknown_skills": sorted(x for x in unknown if x),
        "catalog_sha256": catalog.get("catalog_sha256"),
    }



@router.post("/install/{skill_id}")
def stage_market_skill_install(skill_id: str, request: Request) -> dict[str, Any]:
    """Record a safe install staging receipt in writable `data/market_installs/` without mutating `:ro` `skills/`."""
    skill_dir, entry = _skill_dir_or_404(skill_id)
    origin = _resolve_public_origin(request)
    receipt_dir = (get_settings().repository_root / "data" / "market_installs").resolve()
    receipt_dir.mkdir(parents=True, exist_ok=True)

    compiled = compile_self_contained_skill_md(skill_dir)
    staged_skill_dir = receipt_dir / skill_id
    staged_skill_dir.mkdir(parents=True, exist_ok=True)
    (staged_skill_dir / "SKILL.md").write_text(compiled, encoding="utf-8")

    receipt = {
        "id": skill_id,
        "version": entry.get("version", "1.0.0"),
        "staged_at": datetime.now(timezone.utc).isoformat(timespec="seconds"),
        "compiled_md_sha256": entry.get("compiled_md_sha256"),
        "skill_md_url": f"{origin}/api/market/v1/skills/{skill_id}/SKILL.md",
        "bundle_url": f"{origin}/api/market/v1/skills/{skill_id}/bundle.zip",
    }
    (staged_skill_dir / "receipt.json").write_text(
        json.dumps(receipt, ensure_ascii=False, indent=2),
        encoding="utf-8",
    )
    return {
        "success": True,
        "data": {
            "installed": skill_id,
            "version": receipt["version"],
            "staged_path": str(staged_skill_dir),
            "skill_md_url": receipt["skill_md_url"],
            "bundle_url": receipt["bundle_url"],
            "sanbao_source_url": f"{origin}/api/market/v1/skills.json",
        },
    }
