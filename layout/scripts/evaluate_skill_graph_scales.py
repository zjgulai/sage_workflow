#!/usr/bin/env python3
"""Assess the repository and selected pilot against the internal S0-S6 model.

This command is intentionally read-only. It reports evidence and blockers; it
does not activate Skills, call providers, or manufacture business thresholds.
"""

from __future__ import annotations

import argparse
import csv
import hashlib
import json
import sys
from collections import Counter
from datetime import date
from pathlib import Path
from typing import Any

try:
    import yaml  # type: ignore
except ImportError:
    sys.stderr.write("PyYAML is required to assess Skill graph scales.\n")
    raise SystemExit(1)

import evaluate_skill_discovery as discovery_eval
import evaluate_voc_execution_quality as execution_eval
import validate_voc_execution_review as execution_review


STATUS_VALUES = {"meets_local_gate", "partial", "blocked", "not_evaluated"}
EVIDENCE_GRADES = {"L0", "L1", "L2"}


class ScaleAssessmentError(ValueError):
    """Raised when an assessment source is missing or malformed."""


from _common import load_yaml_dict, sha256_file


def load_yaml(path: Path) -> dict[str, Any]:
    return load_yaml_dict(path, ScaleAssessmentError)


def load_csv(path: Path) -> list[dict[str, str]]:
    with path.open(newline="", encoding="utf-8") as handle:
        return [dict(row) for row in csv.DictReader(handle)]


def object_field(mapping: dict[str, Any], key: str) -> dict[str, Any]:
    value = mapping.get(key)
    return value if isinstance(value, dict) else {}


def string_list(value: Any) -> list[str]:
    if not isinstance(value, list):
        return []
    return [item for item in value if isinstance(item, str) and item]


def source_digest_mismatches(
    repo_root: Path,
    digests: dict[str, Any],
) -> list[dict[str, str]]:
    mismatches: list[dict[str, str]] = []
    for relative_path, expected_value in sorted(digests.items()):
        expected = str(expected_value)
        source = repo_root / relative_path
        if not source.is_file():
            mismatches.append(
                {"path": relative_path, "expected": expected, "actual": "missing"}
            )
            continue
        actual = sha256_file(source)
        if actual != expected:
            mismatches.append(
                {"path": relative_path, "expected": expected, "actual": actual}
            )
    return mismatches


def blocker(code: str, message: str) -> dict[str, str]:
    return {"code": code, "message": message}


def scale_result(
    name: str,
    status: str,
    evidence_grade: str,
    facts: dict[str, Any],
    blockers: list[dict[str, str]],
    next_gate: str,
) -> dict[str, Any]:
    if status not in STATUS_VALUES:
        raise ScaleAssessmentError(f"unknown scale status: {status}")
    if evidence_grade not in EVIDENCE_GRADES:
        raise ScaleAssessmentError(f"unknown evidence grade: {evidence_grade}")
    return {
        "name": name,
        "status": status,
        "evidence_grade": evidence_grade,
        "facts": facts,
        "blockers": blockers,
        "next_gate": next_gate,
    }


def validate_registry_skills(registry: dict[str, Any]) -> dict[str, dict[str, Any]]:
    value = registry.get("skills")
    if not isinstance(value, dict):
        raise ScaleAssessmentError("Runtime Registry skills must be an object")
    skills: dict[str, dict[str, Any]] = {}
    for name, entry in value.items():
        if not isinstance(name, str) or not isinstance(entry, dict):
            raise ScaleAssessmentError("Runtime Registry entries must be named objects")
        skills[name] = entry
    return skills


def assess_s0(
    repo_root: Path,
    registry: dict[str, Any],
    registry_skills: dict[str, dict[str, Any]],
    catalog_rows: list[dict[str, str]],
    node_rows: list[dict[str, str]],
    edge_rows: list[dict[str, str]],
    route_rows: list[dict[str, str]],
) -> dict[str, Any]:
    catalog_names = {row.get("name", "") for row in catalog_rows if row.get("name")}
    registry_names = set(registry_skills)
    node_names = {row.get("skill", "") for row in node_rows if row.get("skill")}
    memberships = [
        (row.get("graph", ""), row.get("skill", "")) for row in node_rows
    ]
    membership_set = set(memberships)
    duplicate_memberships = sorted(
        f"{graph}:{skill}"
        for (graph, skill), count in Counter(memberships).items()
        if count > 1
    )

    invalid_edge_memberships: list[str] = []
    for row in edge_rows:
        graph = row.get("graph", "")
        for endpoint_field in ("from_resolved", "to_resolved"):
            endpoint = row.get(endpoint_field, "")
            if not endpoint or (graph, endpoint) not in membership_set:
                invalid_edge_memberships.append(
                    f"{graph}:{endpoint_field}:{endpoint or '<empty>'}"
                )

    invalid_route_references = sorted(
        {
            skill
            for row in route_rows
            for skill in (row.get("entry_skill", ""), row.get("next_skill", ""))
            if skill and skill not in catalog_names
        }
    )
    unresolved = sorted(
        f"{name}:{value}"
        for name, entry in registry_skills.items()
        for value in string_list(object_field(entry, "relationships").get("unresolved"))
    )
    registry_stats = object_field(registry, "stats")
    stats_mismatch = (
        registry_stats.get("total_skills") != len(registry_skills)
        or registry_stats.get("with_unresolved_relationships") != len(unresolved)
    )
    sources = object_field(registry, "sources")
    digest_mismatches = source_digest_mismatches(
        repo_root,
        object_field(sources, "digests"),
    )

    blockers: list[dict[str, str]] = []
    if registry_names != catalog_names:
        blockers.append(
            blocker("registry_catalog_mismatch", "Registry and catalog names differ.")
        )
    if node_names != catalog_names:
        blockers.append(
            blocker("graph_catalog_mismatch", "Graph coverage and catalog names differ.")
        )
    if duplicate_memberships:
        blockers.append(
            blocker("duplicate_graph_memberships", "Duplicate graph-skill memberships exist.")
        )
    if invalid_edge_memberships:
        blockers.append(
            blocker("invalid_edge_memberships", "An edge endpoint lacks graph membership.")
        )
    if invalid_route_references:
        blockers.append(
            blocker("invalid_route_references", "A route references an unknown Skill.")
        )
    if unresolved:
        blockers.append(
            blocker("unresolved_relationships", "Registry relationships remain unresolved.")
        )
    if digest_mismatches:
        blockers.append(
            blocker("stale_registry_sources", "Registry source digests do not match.")
        )
    if stats_mismatch:
        blockers.append(
            blocker("registry_stats_mismatch", "Registry stats do not match its entries.")
        )

    unassigned = sorted(
        row.get("skill", "")
        for row in node_rows
        if row.get("graph") == "CATALOG_UNASSIGNED" and row.get("skill")
    )
    unique_routes = {
        (row.get("graph", ""), row.get("route", ""))
        for row in route_rows
        if row.get("route")
    }
    return scale_result(
        "Catalog Integrity",
        "blocked" if blockers else "meets_local_gate",
        "L2",
        {
            "catalog_skills": len(catalog_names),
            "registry_skills": len(registry_names),
            "unique_graph_skills": len(node_names),
            "graph_scoped_nodes": len(node_rows),
            "normalized_edges": len(edge_rows),
            "route_rows": len(route_rows),
            "named_routes": len(unique_routes),
            "unassigned_skills": unassigned,
            "unresolved_relationships": unresolved,
            "duplicate_memberships": duplicate_memberships,
            "invalid_edge_memberships": sorted(invalid_edge_memberships),
            "invalid_route_references": invalid_route_references,
            "source_digest_mismatches": digest_mismatches,
        },
        blockers,
        "Keep generated Registry/graph checks green; manually assign quarantined nodes without inferring graph membership.",
    )


def assess_s1(
    registry_skills: dict[str, dict[str, Any]],
    benchmark: dict[str, Any],
    cases: list[dict[str, Any]],
    top_k: int,
    context_policy: dict[str, Any],
) -> dict[str, Any]:
    structured_triggers = 0
    negative_triggers = 0
    for entry in registry_skills.values():
        discovery = object_field(entry, "discovery")
        triggers = object_field(discovery, "triggers")
        if any(string_list(triggers.get(key)) for key in ("keywords", "phrases", "contexts")):
            structured_triggers += 1
        if string_list(discovery.get("negative_triggers")):
            negative_triggers += 1

    case_counts = Counter(str(case["scale"]) for case in cases)
    evidence_summary = discovery_eval.summarize_case_evidence(cases)
    real_case_count = int(evidence_summary["reviewed_real_cases"])
    lexical_baseline: dict[str, Any] | None = None
    contextual_policy: dict[str, Any] | None = None
    if cases:
        raw_result = discovery_eval.evaluate_cases(
            cases,
            registry_skills,
            top_k,
            context_policy,
            apply_context_policy=False,
        )
        context_result = discovery_eval.evaluate_cases(
            cases,
            registry_skills,
            top_k,
            context_policy,
        )
        lexical_baseline = {
            "aggregate": raw_result["aggregate"],
            "by_scale": raw_result["by_scale"],
            "route_order_evaluated": raw_result["route_order_evaluated"],
        }
        contextual_policy = {
            "aggregate": context_result["aggregate"],
            "by_scale": context_result["by_scale"],
            "route_order_evaluated": context_result["route_order_evaluated"],
        }

    thresholds = object_field(benchmark, "decision_thresholds")
    blockers: list[dict[str, str]] = []
    if real_case_count == 0:
        blockers.append(
            blocker("no_reviewed_cases", "No reviewed real-request discovery cases exist.")
        )
    if structured_triggers == 0:
        blockers.append(
            blocker("no_structured_triggers", "No Skill has structured positive triggers.")
        )
    if negative_triggers == 0:
        blockers.append(
            blocker("no_negative_triggers", "No Skill has structured negative triggers.")
        )
    if thresholds.get("status") != "approved":
        blockers.append(
            blocker("thresholds_unset", "Business-reviewed discovery thresholds are unset.")
        )

    status = "not_evaluated" if real_case_count == 0 else "partial"
    return scale_result(
        "Trigger & Search",
        status,
        "L0" if real_case_count == 0 else "L1",
        {
            "benchmark_status": benchmark.get("status"),
            "case_count": len(cases),
            "reviewed_real_case_count": real_case_count,
            "fixture_case_count": evidence_summary["fixture_cases"],
            "synthetic_case_count": evidence_summary["synthetic_cases"],
            "cases_by_scale": dict(sorted(case_counts.items())),
            "top_k": top_k,
            "structured_trigger_skills": structured_triggers,
            "negative_trigger_skills": negative_triggers,
            "threshold_status": thresholds.get("status"),
            "raw_lexical_baseline": lexical_baseline,
            "context_policy_evaluation": contextual_policy,
        },
        blockers,
        "Expand reviewed positive, negative and ambiguity cases, then approve cost-based thresholds and revise trigger boundaries.",
    )


def eval_report_issues(path: Path, expected_skill: str) -> list[str]:
    issues: list[str] = []
    try:
        report = load_yaml(path)
    except (OSError, ScaleAssessmentError) as exc:
        return [str(exc)]
    eval_info = object_field(report, "eval_info")
    if eval_info.get("skill_name") != expected_skill:
        issues.append("skill_name_mismatch")
    declared_path = eval_info.get("skill_path")
    if not isinstance(declared_path, str) or not declared_path:
        issues.append("missing_skill_path")
    elif Path(declared_path).is_absolute():
        issues.append("absolute_skill_path")
        if not Path(declared_path).exists():
            issues.append("stale_absolute_skill_path")
    elif Path(declared_path).as_posix() != f"skills/{expected_skill}":
        issues.append("skill_path_mismatch")

    if report.get("report_kind") == "execution_quality_fixture":
        if eval_info.get("evidence_grade") != "L2-fixture-or-dry-run":
            issues.append("execution_evidence_grade_mismatch")
        if eval_info.get("source_type") != "repository_fixture":
            issues.append("execution_source_type_mismatch")
        safety = object_field(report, "safety")
        if safety.get("network_calls") != 0 or safety.get("provider_calls") != 0:
            issues.append("external_call_evidence_present")
        comparison = object_field(report, "comparison")
        single_skill = object_field(comparison, "single_skill")
        if comparison.get("input_schema_valid") is not True:
            issues.append("input_schema_not_validated")
        if single_skill.get("schema_valid") is not True:
            issues.append("output_schema_not_validated")
        if single_skill.get("task_success") is not True:
            issues.append("fixture_task_failed")
        if report.get("status") != "fixture_pass":
            issues.append("execution_report_not_passed")
    scores = object_field(report, "scores")
    threshold = object_field(scores, "threshold_check")
    overall = scores.get("overall")
    target = threshold.get("target")
    passed = threshold.get("passed")
    numeric = (int, float)
    if (
        isinstance(overall, numeric)
        and not isinstance(overall, bool)
        and isinstance(target, numeric)
        and not isinstance(target, bool)
        and isinstance(passed, bool)
        and passed != (float(overall) >= float(target))
    ):
        issues.append("threshold_result_contradiction")
    return issues


def assess_s2(
    repo_root: Path,
    registry_skills: dict[str, dict[str, Any]],
    pilot_skills: list[str],
) -> dict[str, Any]:
    entrypoints: list[str] = []
    typed_contracts: list[str] = []
    tested_skills: list[str] = []
    contract_test_skills: list[str] = []
    evaluated_skills: list[str] = []
    invalid_eval_reports: list[dict[str, Any]] = []

    execution_result: dict[str, Any] = {}
    execution_report_mismatches: list[str] = []
    valid_execution_report_skills: list[str] = []
    field_validated_skills: list[str] = []
    execution_error: str | None = None
    review_result: dict[str, Any] = {}
    review_error: str | None = None
    try:
        execution_result = execution_eval.evaluate_repository(repo_root)
        field_validated_skills = sorted(
            name
            for name in string_list(execution_result.get("field_validated_skills"))
            if name in pilot_skills
        )
        (
            valid_execution_report_skills,
            execution_report_mismatches,
        ) = execution_eval.report_status(repo_root, execution_result)
    except (OSError, execution_eval.ExecutionEvaluationError) as exc:
        execution_error = str(exc)
    try:
        review_result = execution_review.evaluate_review_readiness(repo_root)
    except (OSError, execution_review.ReviewValidationError) as exc:
        review_error = str(exc)

    for name in pilot_skills:
        entry = registry_skills[name]
        runtime = object_field(entry, "runtime")
        contract = object_field(entry, "contract")
        quality = object_field(entry, "quality")
        if runtime.get("executable") is True and runtime.get("entrypoint"):
            entrypoints.append(name)
        if contract.get("status") == "typed":
            typed_contracts.append(name)
        if isinstance(quality.get("automated_test_files"), int) and quality.get(
            "automated_test_files", 0
        ) > 0:
            tested_skills.append(name)
        if (repo_root / "skills" / name / "tests" / "test_contract.py").is_file():
            contract_test_skills.append(name)
        if isinstance(quality.get("eval_report_files"), int) and quality.get(
            "eval_report_files", 0
        ) > 0:
            evaluated_skills.append(name)
        report_dir = repo_root / "skills" / name / "eval-reports"
        report_paths = sorted(report_dir.glob("*.yaml")) + sorted(
            report_dir.glob("*.yml")
        )
        for report_path in report_paths:
            issues = eval_report_issues(report_path, name)
            if issues:
                invalid_eval_reports.append(
                    {
                        "skill": name,
                        "path": str(report_path.relative_to(repo_root)),
                        "issues": issues,
                    }
                )

    if execution_error:
        invalid_eval_reports.append(
            {
                "skill": "voc-comment-analysis",
                "path": str(execution_eval.BENCHMARK_RELATIVE_PATH),
                "issues": [execution_error],
            }
        )
    for mismatch in execution_report_mismatches:
        mismatch_path = mismatch.split(":", 1)[-1]
        mismatch_parts = Path(mismatch_path).parts
        mismatch_skill = (
            mismatch_parts[1]
            if len(mismatch_parts) > 2 and mismatch_parts[0] == "skills"
            else "unknown"
        )
        invalid_eval_reports.append(
            {
                "skill": mismatch_skill,
                "path": mismatch_path,
                "issues": ["execution_report_not_current"],
            }
        )

    pilot_set = set(pilot_skills)
    blockers: list[dict[str, str]] = []
    if set(entrypoints) != pilot_set:
        blockers.append(
            blocker("missing_entrypoints", "One or more pilot Skills lack a canonical entrypoint.")
        )
    if set(typed_contracts) != pilot_set:
        blockers.append(
            blocker("missing_typed_contracts", "Pilot Skills do not all have typed contracts.")
        )
    if set(tested_skills) != pilot_set:
        blockers.append(
            blocker("missing_automated_tests", "Pilot Skills do not all have automated tests.")
        )
    if set(contract_test_skills) != pilot_set:
        blockers.append(
            blocker(
                "missing_contract_tests",
                "Pilot Skills do not all have deterministic contract tests.",
            )
        )
    if set(field_validated_skills) != pilot_set:
        blockers.append(
            blocker(
                "missing_field_level_validators",
                "Pilot Skills do not all pass deterministic field-level schema validation.",
            )
        )
    if set(valid_execution_report_skills) != pilot_set:
        blockers.append(
            blocker(
                "missing_eval_reports",
                "Pilot Skills do not all have current deterministic execution reports.",
            )
        )
    if invalid_eval_reports:
        blockers.append(
            blocker("invalid_eval_reports", "One or more pilot eval reports are stale or contradictory.")
        )
    no_skill = object_field(execution_result, "no_skill")
    single_skill = object_field(execution_result, "single_skill")
    fixture_comparison_ready = (
        execution_result.get("case_count") == len(pilot_skills)
        and execution_result.get("network_calls") == 0
        and execution_result.get("provider_calls") == 0
        and single_skill.get("schema_valid_rate") == 1.0
        and single_skill.get("task_success_rate") == 1.0
    )
    if not fixture_comparison_ready:
        blockers.append(
            blocker(
                "no_execution_quality_benchmark",
                "No complete deterministic no-Skill/single-Skill fixture comparison exists for this pilot.",
            )
        )
    if review_error:
        blockers.append(
            blocker(
                "invalid_execution_review_manifest",
                "The reviewed real-task execution manifest is missing, stale, or malformed.",
            )
        )
    elif review_result.get("ready_for_gate") is not True:
        for review_blocker in review_result.get("blockers", []):
            if isinstance(review_blocker, dict):
                code = review_blocker.get("code")
                message = review_blocker.get("message")
                if isinstance(code, str) and isinstance(message, str):
                    blockers.append(blocker(code, message))
    review_ready = review_result.get("ready_for_gate") is True
    return scale_result(
        "Execution Quality",
        "meets_local_gate" if not blockers and review_ready else "blocked",
        "L1" if review_ready else "L2",
        {
            "pilot_skill_count": len(pilot_skills),
            "entrypoint_skills": sorted(entrypoints),
            "typed_contract_skills": sorted(typed_contracts),
            "automated_test_skills": sorted(tested_skills),
            "contract_test_skills": sorted(contract_test_skills),
            "field_validated_skills": sorted(field_validated_skills),
            "eval_report_skills": sorted(evaluated_skills),
            "valid_execution_report_skills": sorted(
                valid_execution_report_skills
            ),
            "invalid_eval_reports": invalid_eval_reports,
            "execution_fixture_comparison": {
                "evidence_grade": execution_result.get("evidence_grade"),
                "case_count": execution_result.get("case_count", 0),
                "network_calls": execution_result.get("network_calls"),
                "provider_calls": execution_result.get("provider_calls"),
                "no_skill": no_skill,
                "single_skill": single_skill,
            },
            "execution_review_gate": {
                "evidence_grade": review_result.get("evidence_grade"),
                "status": review_result.get("status"),
                "reviewed_real_input_cases": review_result.get(
                    "reviewed_real_input_cases", 0
                ),
                "covered_skills": review_result.get("covered_skills", []),
                "uncovered_skills": review_result.get("uncovered_skills", []),
                "planned_case_intakes": review_result.get(
                    "planned_case_intakes", []
                ),
                "required_arms": review_result.get("required_arms", 0),
                "completed_arms": review_result.get("completed_arms", 0),
                "completed_human_reviews": review_result.get(
                    "completed_human_reviews", 0
                ),
                "platform_source_allowlists_ready": review_result.get(
                    "platform_source_allowlists_ready", False
                ),
                "platform_policy_boundaries_ready": review_result.get(
                    "platform_policy_boundaries_ready", False
                ),
                "acquisition_route_decisions_ready": review_result.get(
                    "acquisition_route_decisions_ready", False
                ),
                "authorization_packet_preparations_ready": review_result.get(
                    "authorization_packet_preparations_ready", False
                ),
                "authorization_packet_content_approvals_ready": review_result.get(
                    "authorization_packet_content_approvals_ready", False
                ),
                "youtube_applicant_entity_type_confirmations_ready": review_result.get(
                    "youtube_applicant_entity_type_confirmations_ready", False
                ),
                "youtube_applicant_country_or_region_confirmations_ready": review_result.get(
                    "youtube_applicant_country_or_region_confirmations_ready", False
                ),
                "ready_for_execution": review_result.get(
                    "ready_for_execution", False
                ),
                "ready_for_gate": review_ready,
                "controls": review_result.get("controls", {}),
                "validation_error": review_error,
            },
        },
        blockers,
        "Confirm the YouTube applicant organization's legal name and record only that one prerequisite locally. This next gate does not record a contact and does not authorize submission, account or API project creation, credential use, connector implementation, or collection; formal business/legal approval, platform permission, sampling, reviewed-input, prompt/rubric and bounded Provider gates remain separate.",
    )


def assess_s3(repo_root: Path) -> dict[str, Any]:
    sources = {
        "duration_ms": repo_root / "src/backend/app/services/skill_runner.py",
        "tokens_used": repo_root / "skills/_shared/llm_pipeline.py",
        "latency_ms": repo_root / "skills/_shared/llm_pipeline.py",
    }
    detected = sorted(
        metric
        for metric, path in sources.items()
        if path.is_file() and metric in path.read_text(encoding="utf-8")
    )
    measurement_files = sorted(
        str(path.relative_to(repo_root))
        for pattern in ("*efficiency*.yaml", "*efficiency*.json", "*efficiency*.csv")
        for path in (repo_root / "layout" / "benchmarks").glob(pattern)
    )
    blockers = [
        blocker(
            "no_aggregate_efficiency_evidence",
            "No pilot p50/p95, cost-per-success, cache-hit, or quality-preserving efficiency evidence exists.",
        )
    ]
    if set(detected) != set(sources):
        blockers.insert(
            0,
            blocker("missing_metric_primitives", "Expected local metric primitives are incomplete."),
        )
    return scale_result(
        "Efficiency",
        "partial" if detected else "blocked",
        "L1",
        {
            "detected_metric_primitives": detected,
            "efficiency_measurement_files": measurement_files,
        },
        blockers,
        "Record candidate count, loaded context, latency, tokens, cost and success together; optimize only when S2 quality does not regress.",
    )


def assess_s4(
    pilot_workflow: str,
    pilot_skills: list[str],
    node_rows: list[dict[str, str]],
    edge_rows: list[dict[str, str]],
    route_rows: list[dict[str, str]],
) -> dict[str, Any]:
    pilot_set = set(pilot_skills)
    memberships = {
        name: sorted(
            {
                row.get("graph", "")
                for row in node_rows
                if row.get("skill") == name and row.get("graph")
            }
        )
        for name in pilot_skills
    }
    unassigned = sorted(
        name for name, graphs in memberships.items() if "CATALOG_UNASSIGNED" in graphs
    )
    curated_graphs = sorted(
        {
            graph
            for graphs in memberships.values()
            for graph in graphs
            if graph != "CATALOG_UNASSIGNED"
        }
    )
    intra_edges = sorted(
        {
            (
                row.get("graph", ""),
                row.get("from_resolved", ""),
                row.get("to_resolved", ""),
                row.get("dep_type", ""),
            )
            for row in edge_rows
            if row.get("from_resolved") in pilot_set
            and row.get("to_resolved") in pilot_set
        }
    )
    pilot_route_rows = [row for row in route_rows if row.get("route") == pilot_workflow]
    route_skill_names = sorted(
        {
            skill
            for row in pilot_route_rows
            for skill in (row.get("entry_skill", ""), row.get("next_skill", ""))
            if skill
        }
    )

    blockers: list[dict[str, str]] = []
    if unassigned:
        blockers.append(
            blocker("unassigned_pilot_skills", "A pilot Skill is quarantined outside curated graphs.")
        )
    if not pilot_route_rows:
        blockers.append(
            blocker("missing_pilot_route", "No explicit route exists for the selected pilot workflow.")
        )
    elif set(route_skill_names) != pilot_set:
        blockers.append(
            blocker("incomplete_pilot_route", "The pilot route does not cover every primary Skill.")
        )
    if len(curated_graphs) > 1 and not pilot_route_rows:
        blockers.append(
            blocker(
                "cross_graph_route_undefined",
                "The pilot spans curated graphs without an explicit cross-graph route.",
            )
        )
    return scale_result(
        "Composition",
        "blocked" if blockers else "partial",
        "L2",
        {
            "pilot_memberships": memberships,
            "curated_graphs": curated_graphs,
            "unassigned_pilot_skills": unassigned,
            "intra_pilot_edges": [list(edge) for edge in intra_edges],
            "pilot_route_row_count": len(pilot_route_rows),
            "pilot_route_skills": route_skill_names,
        },
        blockers,
        "Obtain manual graph assignment, define one evidence-backed route, then compare the composition against a single-Agent baseline.",
    )


def find_registry_consumers(repo_root: Path) -> list[str]:
    app_root = repo_root / "src" / "backend" / "app"
    if not app_root.is_dir():
        return []
    consumers: list[str] = []
    for path in sorted(app_root.rglob("*.py")):
        if path == app_root / "core" / "config.py":
            continue
        text = path.read_text(encoding="utf-8")
        if "skill_runtime_registry" in text:
            consumers.append(str(path.relative_to(repo_root)))
    return consumers


def find_registry_execution_enforcers(repo_root: Path) -> list[str]:
    """Find execution paths enforcing registry policy via import + canonical predicate.

    shortcut: 仅证明调用点存在且控制流含拒绝分支，不证明逐字段语义完备；升级见 soul GATE-RUN-7D consumer test（WP-03）。
    """
    execution_paths = (
        repo_root / "src" / "backend" / "app" / "services" / "skill_runner.py",
        repo_root / "src" / "backend" / "app" / "api" / "workspaces.py",
    )
    enforcers: list[str] = []
    for path in execution_paths:
        if not path.is_file():
            continue
        source = path.read_text(encoding="utf-8")
        imports_registry = "skill_runtime_registry" in source or "runtime_registry" in source
        has_policy_check = any(
            token in source
            for token in ("allowed_tools", "risk_level", "side_effects", "approval_required", "network_access")
        )
        has_deny_path = "raise " in source or "return None" in source or "reject" in source
        if imports_registry and has_policy_check and has_deny_path:
            enforcers.append(str(path.relative_to(repo_root)))
    return enforcers


def assess_s5(
    repo_root: Path,
    registry_skills: dict[str, dict[str, Any]],
    pilot_skills: list[str],
) -> dict[str, Any]:
    """Evaluate governance on every canonical executable entrypoint (WP-03).

    shortcut: 负向授权测试只按文件名存在性计，未断言内容强度；升级见 soul GATE-RUN-7D consumer test。
    """
    assessed_skills = [
        name
        for name, entry in registry_skills.items()
        if object_field(entry, "runtime").get("executable") is True
    ] or pilot_skills
    complete_risk: list[str] = []
    complete_side_effects: list[str] = []
    complete_approval: list[str] = []
    complete_network: list[str] = []
    nonempty_tool_allowlists: list[str] = []
    policy_provenance: list[str] = []
    complete_policy_declarations: list[str] = []
    policy_fields = {
        "allowed_tools",
        "risk_level",
        "side_effects",
        "approval_required",
        "network_access",
    }
    for name in assessed_skills:
        runtime = object_field(registry_skills[name], "runtime")
        if runtime.get("risk_level") != "unclassified":
            complete_risk.append(name)
        if string_list(runtime.get("side_effects")) not in ([], ["unknown"]):
            complete_side_effects.append(name)
        if isinstance(runtime.get("approval_required"), bool):
            complete_approval.append(name)
        if runtime.get("network_access") not in (None, "unknown"):
            complete_network.append(name)
        if string_list(runtime.get("allowed_tools")):
            nonempty_tool_allowlists.append(name)
        declaration_sources = object_field(runtime, "declaration_sources")
        if set(declaration_sources) == policy_fields:
            policy_provenance.append(name)
            if all(
                declaration_sources.get(field) != "default_fail_closed"
                for field in policy_fields
            ):
                complete_policy_declarations.append(name)

    consumers = find_registry_consumers(repo_root)
    execution_enforcers = find_registry_execution_enforcers(repo_root)
    assessed_count = len(assessed_skills)
    blockers: list[dict[str, str]] = []
    for code, names, label in (
        ("risk_unclassified", complete_risk, "risk classification"),
        ("side_effects_unknown", complete_side_effects, "side-effect policy"),
        ("approval_unknown", complete_approval, "approval policy"),
        ("network_unknown", complete_network, "network policy"),
    ):
        if len(names) != assessed_count:
            blockers.append(blocker(code, f"Pilot {label} coverage is incomplete."))
    if len(policy_provenance) != assessed_count:
        blockers.append(
            blocker(
                "policy_provenance_missing",
                "Registry does not distinguish explicit policy declarations from defaults for every executable Skill.",
            )
        )
    if not execution_enforcers:
        blockers.append(
            blocker(
                "registry_not_enforced_at_runtime",
                "No execution path enforces every Runtime Registry contract/policy gate before dispatch.",
            )
        )
    return scale_result(
        "Governance",
        "blocked" if blockers else "partial",
        "L1",
        {
            "pilot_skill_count": assessed_count,
            "classified_risk_skills": sorted(complete_risk),
            "explicit_side_effect_policy_skills": sorted(complete_side_effects),
            "explicit_approval_policy_skills": sorted(complete_approval),
            "explicit_network_policy_skills": sorted(complete_network),
            "nonempty_tool_allowlist_skills": sorted(nonempty_tool_allowlists),
            "policy_provenance_skills": sorted(policy_provenance),
            "complete_policy_declaration_skills": sorted(
                complete_policy_declarations
            ),
            "runtime_registry_consumers": consumers,
            "runtime_registry_execution_enforcers": execution_enforcers,
        },
        blockers,
        "Declare reviewable policies with provenance, then enforce Registry contract/policy checks before import or dispatch and add negative authorization tests.",
    )


def assess_s6(
    repo_root: Path,
    cases: list[dict[str, Any]],
) -> dict[str, Any]:
    business_labeled_cases = sum(
        case.get("business_value") in {"high", "medium", "low"} for case in cases
    )
    benchmark_dir = repo_root / "layout" / "benchmarks"
    outcome_files = sorted(
        str(path.relative_to(repo_root))
        for pattern in ("*business-outcome*.yaml", "*business-outcome*.json", "*business-outcome*.csv")
        for path in benchmark_dir.glob(pattern)
    )
    status = "partial" if outcome_files else "not_evaluated"
    blockers = [
        blocker(
            "no_business_outcome_evidence",
            "No attributable pilot business-outcome measurement artifact exists.",
        )
    ]
    return scale_result(
        "Business Reuse",
        status,
        "L0" if not outcome_files else "L1",
        {
            "business_labeled_discovery_cases": business_labeled_cases,
            "business_outcome_files": outcome_files,
        },
        blockers,
        "Define one owner, baseline and time window for review time, cycle time, reuse and failure-to-eval conversion before shadow measurement.",
    )


def build_assessment(repo_root: Path) -> dict[str, Any]:
    repo_root = repo_root.resolve()
    layout_dir = repo_root / "layout"
    graph_dir = layout_dir / "graph-testing"
    registry = load_yaml(layout_dir / "skill_runtime_registry.yaml")
    registry_skills = validate_registry_skills(registry)
    benchmark = load_yaml(layout_dir / "benchmarks" / "skill-discovery-benchmark.yaml")
    try:
        context_policy = discovery_eval.validate_context_policy(
            load_yaml(layout_dir / "discovery_contexts.yaml"),
            set(registry_skills),
        )
        cases, top_k = discovery_eval.validate_benchmark(
            benchmark,
            registry_skills,
            repo_root,
            context_policy,
        )
        pilot = discovery_eval.validate_pilot_scope(benchmark, registry_skills)
    except discovery_eval.BenchmarkError as exc:
        raise ScaleAssessmentError(str(exc)) from exc
    pilot_skills = string_list(pilot.get("primary_skills"))
    if not pilot_skills:
        raise ScaleAssessmentError("pilot.primary_skills must not be empty")

    catalog_rows = load_csv(layout_dir / "skills_structure.csv")
    node_rows = load_csv(graph_dir / "graph-node-map.csv")
    edge_rows = load_csv(graph_dir / "graph-edge-map-normalized.csv")
    route_rows = load_csv(graph_dir / "graph-route-map.csv")
    scales = {
        "S0": assess_s0(
            repo_root,
            registry,
            registry_skills,
            catalog_rows,
            node_rows,
            edge_rows,
            route_rows,
        ),
        "S1": assess_s1(
            registry_skills,
            benchmark,
            cases,
            top_k,
            context_policy,
        ),
        "S2": assess_s2(repo_root, registry_skills, pilot_skills),
        "S3": assess_s3(repo_root),
        "S4": assess_s4(
            str(pilot["workflow"]),
            pilot_skills,
            node_rows,
            edge_rows,
            route_rows,
        ),
        "S5": assess_s5(repo_root, registry_skills, pilot_skills),
        "S6": assess_s6(repo_root, cases),
    }
    status_counts = Counter(str(scale["status"]) for scale in scales.values())
    return {
        "schema_version": "1.0.0",
        "assessment_date": date.today().isoformat(),
        "framework": {
            "name": "internal-skill-graph-s0-s6",
            "industry_standard": False,
            "note": "S0-S6 is a project evaluation model synthesized from industry practice, not a formal external standard.",
        },
        "scope": {
            "repository": str(repo_root),
            "pilot_workflow": pilot["workflow"],
            "pilot_runtime_stage": pilot["runtime_stage"],
            "pilot_skills": pilot_skills,
        },
        "summary": dict(sorted(status_counts.items())),
        "scales": scales,
    }


def main() -> int:
    parser = argparse.ArgumentParser(description="Assess the internal Skill graph S0-S6 scales.")
    parser.add_argument(
        "--repo-root",
        type=Path,
        default=Path(__file__).resolve().parents[2],
        help="Repository root (default: inferred from script path)",
    )
    parser.add_argument(
        "--require-s0",
        action="store_true",
        help="Exit non-zero unless S0 meets its local integrity gate.",
    )
    args = parser.parse_args()
    try:
        assessment = build_assessment(args.repo_root)
    except (OSError, ScaleAssessmentError) as exc:
        sys.stderr.write(f"scale_assessment_error={exc}\n")
        return 1
    print(json.dumps(assessment, ensure_ascii=False, indent=2))
    if args.require_s0 and assessment["scales"]["S0"]["status"] != "meets_local_gate":
        return 1
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
