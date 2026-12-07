from __future__ import annotations

import json
from collections import Counter
from functools import lru_cache
from typing import Any

import yaml
from fastapi import APIRouter, Depends

from app.api.lifecycle import _latest_routing_run, get_lifecycle
from app.core.config import Settings, get_settings
from app.schemas.models import DomainInfo, HomeStats
from app.services.routing import RoutingService
from app.services.skill_index import SkillIndexService

router = APIRouter()


@lru_cache(maxsize=1)
def get_skill_service() -> SkillIndexService:
    return SkillIndexService(get_settings())


@router.get("/home/stats", response_model=HomeStats)
async def home_stats(
    service: SkillIndexService = Depends(get_skill_service),
) -> HomeStats:
    return service.get_stats()


@router.get("/home/domains", response_model=list[DomainInfo])
async def home_domains(
    service: SkillIndexService = Depends(get_skill_service),
) -> list[DomainInfo]:
    return service.get_domains()


@router.get("/health")
def health_check():
    """Health check endpoint that also verifies data files."""
    s = get_settings()
    files = {
        "skills_csv": s.skills_structure_path.exists(),
        "routing_yaml": s.routing_rules_path.exists(),
        "master_index": s.master_index_path.exists(),
        "graph_nodes": s.graph_node_map_path.exists(),
        "graph_edges": s.graph_edge_map_path.exists(),
    }
    all_ok = all(files.values())
    skill_service = SkillIndexService(s)
    return {
        "status": "healthy" if all_ok else "degraded",
        "version": "1.0.0",
        "phase": "4",
        "files": files,
        "skills_count": len(skill_service.list_skills()) if all_ok else 0,
    }


@router.get("/home/diagnostics")
async def home_diagnostics(
    settings: Settings = Depends(get_settings),
    service: SkillIndexService = Depends(get_skill_service),
) -> dict[str, Any]:
    """Real repository-backed telemetry for `/diagnostic`, `/roadmap`, and `/ecosystem-report`."""
    root = settings.repository_root
    all_skills = service.list_skills(page=1, page_size=500)
    total = max(len(all_skills), 1)

    reg_data: dict[str, Any] = {}
    if settings.skill_runtime_registry_path.is_file():
        loaded = yaml.safe_load(settings.skill_runtime_registry_path.read_text(encoding="utf-8")) or {}
        if isinstance(loaded, dict) and isinstance(loaded.get("skills"), dict):
            reg_data = loaded["skills"]

    market_items: dict[str, dict[str, Any]] = {}
    market_path = root / "src" / "backend" / "app" / "data" / "market_catalog.json"
    if market_path.is_file():
        try:
            mc = json.loads(market_path.read_text(encoding="utf-8"))
            market_items = {s["id"]: s for s in mc.get("skills", []) if s.get("id")}
        except (OSError, json.JSONDecodeError):
            market_items = {}

    routing_run = _latest_routing_run(root) or {"available": False}
    skill_hit_map: dict[str, dict[str, Any]] = routing_run.get("skill_scores", {}) if routing_run.get("available") else {}

    io_complete = sum(1 for s in all_skills if s.input.strip() and s.output.strip())
    executable_cnt = 0
    manifest_cnt = 0
    tested_cnt = 0
    typed_cnt = 0
    policy_cnt = 0
    executable_typed_cnt = 0
    executable_policy_cnt = 0
    executable_eval_badge_cnt = 0

    skill_audits: list[dict[str, Any]] = []
    for s in all_skills:
        reg = reg_data.get(s.name, {}) if isinstance(reg_data.get(s.name), dict) else {}
        rt = reg.get("runtime", {}) if isinstance(reg.get("runtime"), dict) else {}
        ct = reg.get("contract", {}) if isinstance(reg.get("contract"), dict) else {}
        ql = reg.get("quality", {}) if isinstance(reg.get("quality"), dict) else {}
        mk = market_items.get(s.name, {})

        has_exec = bool(rt.get("executable"))
        has_manifest = (root / "skills" / s.name / ".skill-meta" / "manifest.yaml").is_file()
        has_readme = (root / "skills" / s.name / "README.md").is_file()
        has_tests = int(ql.get("automated_test_files") or 0) > 0
        is_typed = ct.get("status") == "typed"
        declaration_sources = rt.get("declaration_sources", {}) if isinstance(rt.get("declaration_sources"), dict) else {}
        required_policy_fields = ("allowed_tools", "risk_level", "side_effects", "approval_required", "network_access")
        is_policy = all(
            declaration_sources.get(field) not in (None, "default_fail_closed")
            for field in required_policy_fields
        )
        badge = mk.get("eval_badge", {}) if isinstance(mk.get("eval_badge"), dict) else {}
        has_positive_eval_badge = int(badge.get("level") or 0) >= 1
        has_io = bool(s.input.strip() and s.output.strip())
        has_experts = len(mk.get("experts") or []) > 0
        hit_info = skill_hit_map.get(s.name)
        hit_rate = float(hit_info["rate"]) if isinstance(hit_info, dict) and "rate" in hit_info else 1.0

        executable_cnt += int(has_exec)
        manifest_cnt += int(has_manifest)
        tested_cnt += int(has_tests)
        typed_cnt += int(is_typed)
        policy_cnt += int(is_policy)
        executable_typed_cnt += int(has_exec and is_typed)
        executable_policy_cnt += int(has_exec and is_policy)
        executable_eval_badge_cnt += int(has_exec and has_positive_eval_badge)

        # Deterministic 100-point engineering readiness score from observed facts
        score = 60
        issues: list[str] = []
        if has_readme and has_manifest:
            score += 10
        else:
            issues.append("missing_readme_or_manifest")
        if has_io:
            score += 10
        else:
            issues.append("incomplete_io_summary")
        if hit_rate >= 0.99:
            score += 10
        elif hit_rate >= 0.66:
            score += 6
            issues.append(f"routing_hit1={hit_rate:.0%}")
        else:
            issues.append(f"routing_miss={hit_rate:.0%}")
        if has_exec:
            score += 5
        if has_experts:
            score += 5
        else:
            issues.append("unmapped_expert")

        skill_audits.append(
            {
                "name": s.name,
                "displayName": mk.get("displayName") or s.name,
                "business_domain": s.business_domain,
                "tech_type": s.tech_type,
                "complexity": s.complexity,
                "score": min(score, 100),
                "issues_count": len(issues),
                "issues": issues,
                "routing_hit1": round(hit_rate, 3),
                "has_executable_script": has_exec,
                "typed_contract": is_typed,
                "policy_classified": is_policy,
                "bundle_file_count": mk.get("bundle_file_count", 1),
            }
        )

    skill_audits.sort(key=lambda item: (item["score"], -item["issues_count"], item["name"]))
    pass_cnt = sum(1 for x in skill_audits if x["score"] >= 85)
    warn_cnt = sum(1 for x in skill_audits if 70 <= x["score"] < 85)
    fail_cnt = sum(1 for x in skill_audits if x["score"] < 70)
    mean_score = round(sum(x["score"] for x in skill_audits) / total, 1)

    hit1_pct = round(float(routing_run.get("hit_at_1") or 0.0) * 100, 1)
    bridged_cnt = sum(1 for s in market_items.values() if s.get("experts"))
    sanbao_ready_cnt = len(market_items)

    radar = [
        {"dimension": "Sanbao合规打包", "score": round(sanbao_ready_cnt / total * 100), "weight": f"{sanbao_ready_cnt}/{len(all_skills)}"},
        {"dimension": "词法路由Hit@1", "score": round(hit1_pct), "weight": f"{hit1_pct}%"},
        {"dimension": "I/O契约覆盖", "score": round(io_complete / total * 100), "weight": f"{io_complete}/{len(all_skills)}"},
        {"dimension": "专家归位覆盖", "score": round(bridged_cnt / total * 100), "weight": f"{bridged_cnt}/{len(all_skills)}"},
        {"dimension": "脚本入口覆盖", "score": round(executable_cnt / total * 100), "weight": f"{executable_cnt}/{len(all_skills)}"},
        {"dimension": "Manifest完整度", "score": round(manifest_cnt / total * 100), "weight": f"{manifest_cnt}/{len(all_skills)}"},
    ]

    # Real Domain x TechType heatmap matrix
    matrix_types = [t for t, _ in Counter(s.tech_type for s in all_skills).most_common(6)]
    domains_ordered = [d.name for d in service.get_domains()]
    coverage_matrix: dict[str, dict[str, int]] = {d: {t: 0 for t in matrix_types} for d in domains_ordered}
    for s in all_skills:
        if s.business_domain in coverage_matrix and s.tech_type in coverage_matrix[s.business_domain]:
            coverage_matrix[s.business_domain][s.tech_type] += 1

    # Real workflow stats
    rs = RoutingService(settings)
    workflows_real = [
        {
            "id": wf["id"],
            "name": wf["name"],
            "description": wf["description"],
            "domain": wf["domain"],
            "skill_count": len(wf.get("skills", [])),
            "route_count": len(wf.get("route_rule_ids", [])),
        }
        for wf in rs.get_workflows()
    ]

    # Alignment & lifecycle summary
    alignment_counts: dict[str, int] = {}
    align_path = root / "assets" / "sanbao-alignment.json"
    if align_path.is_file():
        try:
            alignment_counts = json.loads(align_path.read_text(encoding="utf-8")).get("meta", {}).get("counts", {})
        except (OSError, json.JSONDecodeError):
            alignment_counts = {}

    lc = await get_lifecycle(settings)

    return {
        "total_skills": len(all_skills),
        "mean_score": mean_score,
        "tier_counts": {"pass": pass_cnt, "warn": warn_cnt, "fail": fail_cnt},
        "governance": {
            "sanbao_market_ready": sanbao_ready_cnt,
            "io_contract_complete": io_complete,
            "expert_bridged": bridged_cnt,
            "executable_entrypoints": executable_cnt,
            "automated_test_skills": tested_cnt,
            "typed_contracts": typed_cnt,
            "policy_classified": policy_cnt,
            "executable_typed_contracts": executable_typed_cnt,
            "executable_policy_classified": executable_policy_cnt,
            "executable_eval_badges": executable_eval_badge_cnt,
        },
        "routing": {
            "available": bool(routing_run.get("available")),
            "n_cases": routing_run.get("n_cases", 0),
            "hit_at_1": routing_run.get("hit_at_1"),
            "hit_at_3": routing_run.get("hit_at_3"),
            "hit_at_5": routing_run.get("hit_at_5"),
            "mrr": routing_run.get("mrr"),
            "avoid_leak_rate": routing_run.get("avoid_leak_rate"),
            "n_misses": routing_run.get("n_misses", 0),
            "misses": (routing_run.get("misses") or [])[:12],
        },
        "radar": radar,
        "attention_skills": skill_audits[:12],
        "top_skills": list(reversed(skill_audits[-8:])),
        "heatmap": {
            "domains": domains_ordered,
            "tech_types": matrix_types,
            "matrix": coverage_matrix,
        },
        "workflows": workflows_real,
        "lifecycle_counts": lc.get("counts", {}),
        "sanbao_alignment": alignment_counts,
    }
