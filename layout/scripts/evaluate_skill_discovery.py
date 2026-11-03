#!/usr/bin/env python3
"""Evaluate Skill discovery against a reviewed real-task benchmark corpus.

The built-in ranker is an intentionally transparent lexical baseline. It is a
diagnostic reference for trigger/search work, not a production Agent router.
"""

from __future__ import annotations

import argparse
import hashlib
import json
import re
import sys
from datetime import date
from pathlib import Path
from typing import Any

try:
    import yaml  # type: ignore
except ImportError:
    sys.stderr.write("PyYAML is required to evaluate Skill discovery.\n")
    raise SystemExit(1)


ALLOWED_SCALES = {"single_skill", "multi_skill", "agent_workflow"}
REAL_SOURCE_TYPES = {
    "user_provided_deidentified",
    "production_readonly_deidentified",
}
FIXTURE_SOURCE_TYPES = {"repository_fixture", "synthetic"}
ALLOWED_SOURCE_TYPES = REAL_SOURCE_TYPES | FIXTURE_SOURCE_TYPES
ALLOWED_REDACTION_STATUSES = {"not_needed", "pending", "reviewed"}
ALLOWED_LABEL_STATUSES = {"draft", "reviewed"}
ALLOWED_CONTEXT_ACTIONS = {"clarify", "route_default"}
ALLOWED_CONTEXT_STAGES = {"catalog", "candidate", "activated"}
DEFAULT_INTERACTION_CONTEXT = "general"
LATIN_TOKEN_RE = re.compile(r"[a-z0-9]{2,}")
HAN_SEQUENCE_RE = re.compile(r"[\u4e00-\u9fff]+")
WORKFLOW_ID_RE = re.compile(r"[a-z0-9]+(?:-[a-z0-9]+)*")
SHA256_RE = re.compile(r"[0-9a-f]{64}")


class BenchmarkError(ValueError):
    """Raised when benchmark inputs are incomplete or internally inconsistent."""


def load_yaml(path: Path) -> dict[str, Any]:
    try:
        value = yaml.safe_load(path.read_text(encoding="utf-8")) or {}
    except yaml.YAMLError as exc:
        raise BenchmarkError(f"{path}: invalid YAML: {exc}") from exc
    if not isinstance(value, dict):
        raise BenchmarkError(f"{path}: top level must be an object")
    return value


def normalize_text(value: Any) -> str:
    return re.sub(r"\s+", " ", str(value or "").lower()).strip()


def marker_matches(normalized_text: str, marker: str) -> bool:
    """Match Latin intent markers as words and CJK markers as phrases."""
    normalized_marker = normalize_text(marker)
    if re.fullmatch(r"[a-z0-9 ]+", normalized_marker):
        return bool(
            re.search(rf"\b{re.escape(normalized_marker)}\b", normalized_text)
        )
    return normalized_marker in normalized_text


def object_field(mapping: dict[str, Any], key: str) -> dict[str, Any]:
    value = mapping.get(key)
    return value if isinstance(value, dict) else {}


def sha256_file(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as handle:
        for chunk in iter(lambda: handle.read(65536), b""):
            digest.update(chunk)
    return digest.hexdigest()


def valid_iso_date(value: Any) -> bool:
    if not isinstance(value, str):
        return False
    try:
        date.fromisoformat(value)
    except ValueError:
        return False
    return True


def nonempty_string_list(value: Any, location: str) -> list[str]:
    if (
        not isinstance(value, list)
        or not value
        or any(not isinstance(item, str) or not item.strip() for item in value)
    ):
        raise BenchmarkError(f"{location} must be a non-empty list of strings")
    normalized = [item.strip() for item in value]
    if len(set(normalized)) != len(normalized):
        raise BenchmarkError(f"{location} contains duplicate values")
    return normalized


def validate_context_policy(
    policy: dict[str, Any],
    known_names: set[str],
) -> dict[str, Any]:
    markers = nonempty_string_list(policy.get("intent_markers"), "intent_markers")
    contexts_value = policy.get("contexts")
    if not isinstance(contexts_value, dict) or DEFAULT_INTERACTION_CONTEXT not in contexts_value:
        raise BenchmarkError("discovery contexts must define general")

    contexts: dict[str, dict[str, Any]] = {}
    for context_name, raw_context in contexts_value.items():
        location = f"contexts.{context_name}"
        if (
            not isinstance(context_name, str)
            or not WORKFLOW_ID_RE.fullmatch(context_name)
            or not isinstance(raw_context, dict)
        ):
            raise BenchmarkError(f"{location} must be a kebab-case object")
        runtime_stage = raw_context.get("runtime_stage")
        if runtime_stage not in ALLOWED_CONTEXT_STAGES:
            raise BenchmarkError(
                f"{location}.runtime_stage must be one of {sorted(ALLOWED_CONTEXT_STAGES)}"
            )
        action = raw_context.get("content_only_action")
        if action not in ALLOWED_CONTEXT_ACTIONS:
            raise BenchmarkError(
                f"{location}.content_only_action must be one of "
                f"{sorted(ALLOWED_CONTEXT_ACTIONS)}"
            )

        normalized_context: dict[str, Any] = {
            "runtime_stage": runtime_stage,
            "content_only_action": action,
        }
        if action == "clarify":
            question = raw_context.get("clarification_question")
            if not isinstance(question, str) or not question.strip():
                raise BenchmarkError(
                    f"{location}.clarification_question is required for clarify"
                )
            normalized_context["clarification_question"] = question.strip()
        else:
            primary_skills = nonempty_string_list(
                raw_context.get("primary_skills"),
                f"{location}.primary_skills",
            )
            unknown = set(primary_skills) - known_names
            if unknown:
                raise BenchmarkError(
                    f"{location}.primary_skills references unknown Skills: {sorted(unknown)}"
                )
            default_skill = raw_context.get("default_skill")
            if not isinstance(default_skill, str) or default_skill not in primary_skills:
                raise BenchmarkError(
                    f"{location}.default_skill must be one of primary_skills"
                )
            raw_signals = raw_context.get("skill_signals")
            if not isinstance(raw_signals, dict):
                raise BenchmarkError(f"{location}.skill_signals must be an object")
            if set(raw_signals) != set(primary_skills):
                raise BenchmarkError(
                    f"{location}.skill_signals must cover exactly primary_skills"
                )
            signals = {
                skill: nonempty_string_list(
                    raw_signals[skill],
                    f"{location}.skill_signals.{skill}",
                )
                for skill in primary_skills
            }
            normalized_context.update(
                {
                    "default_skill": default_skill,
                    "primary_skills": primary_skills,
                    "skill_signals": signals,
                }
            )
        contexts[context_name] = normalized_context

    if contexts[DEFAULT_INTERACTION_CONTEXT]["content_only_action"] != "clarify":
        raise BenchmarkError("general context must fail closed with clarify")
    return {
        "version": str(policy.get("version", "")),
        "intent_markers": markers,
        "contexts": contexts,
    }


def has_explicit_intent(query: str, markers: list[str]) -> bool:
    normalized = normalize_text(query)
    return normalized.endswith(("?", "？")) or any(
        marker_matches(normalized, marker) for marker in markers
    )


def signal_matches(query: str, signals: list[str]) -> list[str]:
    normalized = normalize_text(query)
    return [signal for signal in signals if normalize_text(signal) in normalized]


def resolve_context_decision(
    query: str,
    interaction_context: str,
    policy: dict[str, Any],
) -> dict[str, Any]:
    contexts = object_field(policy, "contexts")
    context = object_field(contexts, interaction_context)
    if not context:
        raise BenchmarkError(f"unknown interaction_context: {interaction_context}")
    explicit_intent = has_explicit_intent(query, list(policy["intent_markers"]))

    candidate_contexts: list[tuple[str, dict[str, Any]]] = []
    if interaction_context != DEFAULT_INTERACTION_CONTEXT:
        candidate_contexts.append((interaction_context, context))
    elif explicit_intent:
        candidate_contexts.extend(
            (name, value)
            for name, value in contexts.items()
            if name != DEFAULT_INTERACTION_CONTEXT
            and isinstance(value, dict)
            and value.get("content_only_action") == "route_default"
        )

    scored: list[tuple[int, int, str, str, list[str], list[str]]] = []
    for context_index, (context_name, candidate_context) in enumerate(candidate_contexts):
        primary_skills = list(candidate_context.get("primary_skills", []))
        skill_signals = object_field(candidate_context, "skill_signals")
        for skill_index, skill in enumerate(primary_skills):
            matches = signal_matches(query, list(skill_signals.get(skill, [])))
            if matches:
                scored.append(
                    (
                        len(matches),
                        -(context_index * 100 + skill_index),
                        context_name,
                        skill,
                        matches,
                        primary_skills,
                    )
                )
    if scored:
        highest_score = max(item[0] for item in scored)
        highest = [item for item in scored if item[0] == highest_score]
        if len(highest) > 1:
            general = object_field(contexts, DEFAULT_INTERACTION_CONTEXT)
            return {
                "action": "clarify",
                "preferred_skill": None,
                "matched_signals": sorted(
                    {signal for item in highest for signal in item[4]}
                ),
                "candidate_scope": [],
                "source_context": interaction_context,
                "reason": "ambiguous_context_signals",
                "clarification_question": general["clarification_question"],
            }
        _score, _priority, context_name, skill, matches, scope = highest[0]
        return {
            "action": "route",
            "preferred_skill": skill,
            "matched_signals": matches,
            "candidate_scope": scope,
            "source_context": context_name,
            "reason": "explicit_context_signal",
        }

    if interaction_context != DEFAULT_INTERACTION_CONTEXT:
        return {
            "action": "route",
            "preferred_skill": context["default_skill"],
            "matched_signals": [],
            "candidate_scope": list(context["primary_skills"]),
            "source_context": interaction_context,
            "reason": "selected_context_default",
        }
    if not explicit_intent:
        return {
            "action": "clarify",
            "preferred_skill": None,
            "matched_signals": [],
            "candidate_scope": [],
            "source_context": DEFAULT_INTERACTION_CONTEXT,
            "reason": "content_only_requires_intent",
            "clarification_question": context["clarification_question"],
        }
    return {
        "action": "continue",
        "preferred_skill": None,
        "matched_signals": [],
        "candidate_scope": [],
        "source_context": DEFAULT_INTERACTION_CONTEXT,
        "reason": "explicit_intent_without_context_signal",
    }


def is_reviewed_real_case(case: dict[str, Any]) -> bool:
    return bool(
        case.get("source_type") in REAL_SOURCE_TYPES
        and case.get("redaction_status") == "reviewed"
        and case.get("label_status") == "reviewed"
        and isinstance(case.get("reviewed_by"), str)
        and str(case.get("reviewed_by")).strip()
        and valid_iso_date(case.get("reviewed_on"))
    )


def summarize_case_evidence(cases: list[dict[str, Any]]) -> dict[str, Any]:
    by_source_type = {
        source_type: sum(case.get("source_type") == source_type for case in cases)
        for source_type in sorted(ALLOWED_SOURCE_TYPES)
    }
    return {
        "total_cases": len(cases),
        "reviewed_real_cases": sum(is_reviewed_real_case(case) for case in cases),
        "fixture_cases": sum(
            case.get("source_type") == "repository_fixture" for case in cases
        ),
        "synthetic_cases": sum(case.get("source_type") == "synthetic" for case in cases),
        "draft_label_cases": sum(case.get("label_status") == "draft" for case in cases),
        "by_source_type": by_source_type,
    }


def han_bigrams(text: str) -> set[str]:
    return {
        sequence[index : index + 2]
        for sequence in HAN_SEQUENCE_RE.findall(text)
        for index in range(max(0, len(sequence) - 1))
    }


def candidate_score(query: str, name: str, entry: dict[str, Any]) -> float:
    query_text = normalize_text(query)
    score = 0.0
    discovery = object_field(entry, "discovery")
    negative_triggers = discovery.get("negative_triggers", [])
    if isinstance(negative_triggers, list) and any(
        normalize_text(value) and normalize_text(value) in query_text
        for value in negative_triggers
    ):
        return 0.0
    triggers = object_field(discovery, "triggers")
    weights = {"keywords": 8.0, "phrases": 10.0, "contexts": 6.0}
    for trigger_type, weight in weights.items():
        values = triggers.get(trigger_type, [])
        if not isinstance(values, list):
            continue
        for value in values:
            trigger = normalize_text(value)
            if trigger and trigger in query_text:
                score += weight

    normalized_name = name.replace("-", " ").lower()
    if name.lower() in query_text or normalized_name in query_text:
        score += 12.0
    for token in LATIN_TOKEN_RE.findall(normalized_name):
        if token in query_text:
            score += 2.0

    classification = object_field(entry, "classification")
    searchable_text = " ".join(
        normalize_text(value)
        for value in (
            entry.get("description"),
            discovery.get("use_cases"),
            discovery.get("business_scenarios"),
            classification.get("domain"),
            classification.get("tech_type"),
            normalized_name,
        )
    )
    query_latin = set(LATIN_TOKEN_RE.findall(query_text))
    candidate_latin = set(LATIN_TOKEN_RE.findall(searchable_text))
    score += min(5.0, float(len(query_latin & candidate_latin)))

    query_han = han_bigrams(query_text)
    candidate_han = han_bigrams(searchable_text)
    score += min(5.0, 0.25 * len(query_han & candidate_han))
    return score


def rank_skills(
    query: str,
    registry_skills: dict[str, dict[str, Any]],
    preferred_skill: str | None = None,
    candidate_scope: list[str] | None = None,
) -> list[tuple[str, float]]:
    allowed = set(candidate_scope) if candidate_scope else set(registry_skills)
    scored = [
        (
            name,
            candidate_score(query, name, entry)
            + (100.0 if name == preferred_skill else 0.0),
        )
        for name, entry in registry_skills.items()
        if name in allowed
    ]
    return sorted(
        ((name, score) for name, score in scored if score > 0),
        key=lambda item: (-item[1], item[0]),
    )


def validate_benchmark(
    benchmark: dict[str, Any],
    registry_skills: dict[str, dict[str, Any]],
    repo_root: Path | None = None,
    context_policy: dict[str, Any] | None = None,
) -> tuple[list[dict[str, Any]], int]:
    status = benchmark.get("status")
    if status not in {"awaiting_real_cases", "draft", "active"}:
        raise BenchmarkError("benchmark.status must be awaiting_real_cases, draft, or active")
    cases = benchmark.get("cases")
    if not isinstance(cases, list):
        raise BenchmarkError("benchmark.cases must be a list")
    top_k = benchmark.get("default_top_k", 5)
    if not isinstance(top_k, int) or top_k < 1:
        raise BenchmarkError("benchmark.default_top_k must be a positive integer")

    known_names = set(registry_skills)
    known_contexts = (
        set(object_field(context_policy, "contexts"))
        if context_policy is not None
        else {DEFAULT_INTERACTION_CONTEXT}
    )
    seen_ids: set[str] = set()
    validated: list[dict[str, Any]] = []
    required = {
        "id",
        "query",
        "scale",
        "expected_skills",
        "forbidden_skills",
        "source",
        "source_type",
        "interaction_context",
        "redaction_status",
        "label_status",
    }
    for index, case in enumerate(cases):
        location = f"benchmark.cases[{index}]"
        if not isinstance(case, dict):
            raise BenchmarkError(f"{location} must be an object")
        missing = sorted(required - set(case))
        if missing:
            raise BenchmarkError(f"{location} missing fields: {missing}")
        case_id = str(case.get("id", "")).strip()
        if not case_id or case_id in seen_ids:
            raise BenchmarkError(f"{location}.id must be non-empty and unique")
        seen_ids.add(case_id)
        if not isinstance(case.get("query"), str) or not case["query"].strip():
            raise BenchmarkError(f"{location}.query must be a non-empty string")
        interaction_context = case.get(
            "interaction_context", DEFAULT_INTERACTION_CONTEXT
        )
        if interaction_context not in known_contexts:
            raise BenchmarkError(
                f"{location}.interaction_context must be one of {sorted(known_contexts)}"
            )
        case["interaction_context"] = interaction_context
        if case.get("scale") not in ALLOWED_SCALES:
            raise BenchmarkError(f"{location}.scale must be one of {sorted(ALLOWED_SCALES)}")
        expected = case.get("expected_skills")
        forbidden = case.get("forbidden_skills")
        if not isinstance(expected, list) or not expected:
            raise BenchmarkError(f"{location}.expected_skills must be a non-empty list")
        if not isinstance(forbidden, list):
            raise BenchmarkError(f"{location}.forbidden_skills must be a list")
        if any(not isinstance(name, str) or not name for name in expected + forbidden):
            raise BenchmarkError(
                f"{location}.expected_skills/forbidden_skills must contain non-empty strings"
            )
        if len(set(expected)) != len(expected) or len(set(forbidden)) != len(forbidden):
            raise BenchmarkError(f"{location} contains duplicate expected/forbidden Skills")
        if not isinstance(case.get("source"), str) or not case["source"].strip():
            raise BenchmarkError(f"{location}.source must be a non-empty string")
        source_type = case.get("source_type")
        if source_type not in ALLOWED_SOURCE_TYPES:
            raise BenchmarkError(
                f"{location}.source_type must be one of {sorted(ALLOWED_SOURCE_TYPES)}"
            )
        redaction_status = case.get("redaction_status")
        if redaction_status not in ALLOWED_REDACTION_STATUSES:
            raise BenchmarkError(
                f"{location}.redaction_status must be one of "
                f"{sorted(ALLOWED_REDACTION_STATUSES)}"
            )
        label_status = case.get("label_status")
        if label_status not in ALLOWED_LABEL_STATUSES:
            raise BenchmarkError(
                f"{location}.label_status must be one of {sorted(ALLOWED_LABEL_STATUSES)}"
            )
        if label_status == "reviewed":
            if not isinstance(case.get("reviewed_by"), str) or not case[
                "reviewed_by"
            ].strip():
                raise BenchmarkError(
                    f"{location}.reviewed_by is required for reviewed labels"
                )
            if not valid_iso_date(case.get("reviewed_on")):
                raise BenchmarkError(
                    f"{location}.reviewed_on must be a valid ISO date for reviewed labels"
                )
        if source_type == "repository_fixture":
            source_digest = case.get("source_sha256")
            if not isinstance(source_digest, str) or not SHA256_RE.fullmatch(
                source_digest
            ):
                raise BenchmarkError(
                    f"{location}.source_sha256 is required for repository fixtures"
                )
            if repo_root is not None:
                source_ref = case["source"].split("#", 1)[0]
                source_path = Path(source_ref)
                if source_path.is_absolute() or ".." in source_path.parts:
                    raise BenchmarkError(
                        f"{location}.source must be a repository-relative path"
                    )
                resolved_source = repo_root / source_path
                if not resolved_source.is_file():
                    raise BenchmarkError(
                        f"{location}.source repository fixture does not exist"
                    )
                if sha256_file(resolved_source) != source_digest:
                    raise BenchmarkError(
                        f"{location}.source_sha256 does not match repository fixture"
                    )
        unknown = (set(expected) | set(forbidden)) - known_names
        if unknown:
            raise BenchmarkError(f"{location} references unknown Skills: {sorted(unknown)}")
        overlap = set(expected) & set(forbidden)
        if overlap:
            raise BenchmarkError(f"{location} expected/forbidden overlap: {sorted(overlap)}")
        expected_route = case.get("expected_route")
        if expected_route is not None:
            if (
                not isinstance(expected_route, list)
                or any(not isinstance(name, str) or not name for name in expected_route)
                or set(expected_route) - known_names
            ):
                raise BenchmarkError(f"{location}.expected_route must contain known Skills")
            if len(set(expected_route)) != len(expected_route):
                raise BenchmarkError(f"{location}.expected_route contains duplicate Skills")
        scale = case["scale"]
        if scale == "single_skill":
            if len(expected) != 1 or expected_route is not None:
                raise BenchmarkError(
                    f"{location} single_skill requires exactly one expected Skill and no route"
                )
        elif scale == "multi_skill":
            if len(expected) < 2 or expected_route is not None:
                raise BenchmarkError(
                    f"{location} multi_skill requires at least two unordered Skills and no route"
                )
        elif scale == "agent_workflow":
            if (
                not isinstance(expected_route, list)
                or len(expected_route) < 2
                or set(expected_route) != set(expected)
            ):
                raise BenchmarkError(
                    f"{location} agent_workflow requires an ordered route matching expected_skills"
                )
        business_value = case.get("business_value")
        if business_value is not None and business_value not in {"high", "medium", "low"}:
            raise BenchmarkError(f"{location}.business_value must be high/medium/low")
        validated.append(case)
    if not validated and status != "awaiting_real_cases":
        raise BenchmarkError("an empty benchmark must use status=awaiting_real_cases")
    if validated and status == "awaiting_real_cases":
        raise BenchmarkError("a populated benchmark cannot use status=awaiting_real_cases")
    if status == "active":
        non_real_cases = [
            str(case["id"]) for case in validated if not is_reviewed_real_case(case)
        ]
        if non_real_cases:
            raise BenchmarkError(
                "an active benchmark may contain only reviewed, de-identified real cases: "
                f"{non_real_cases}"
            )
    return validated, top_k


def validate_pilot_scope(
    benchmark: dict[str, Any],
    registry_skills: dict[str, dict[str, Any]],
) -> dict[str, Any]:
    """Validate the user-confirmed pilot without implying runtime activation."""
    pilot = benchmark.get("pilot")
    if not isinstance(pilot, dict):
        raise BenchmarkError("benchmark.pilot must be an object")

    workflow = pilot.get("workflow")
    if not isinstance(workflow, str) or not WORKFLOW_ID_RE.fullmatch(workflow):
        raise BenchmarkError("benchmark.pilot.workflow must be a kebab-case identifier")
    if pilot.get("selection_status") != "user_confirmed":
        raise BenchmarkError(
            "benchmark.pilot.selection_status must be user_confirmed"
        )
    selected_on = pilot.get("selected_on")
    if not isinstance(selected_on, str):
        raise BenchmarkError("benchmark.pilot.selected_on must be an ISO date string")
    try:
        date.fromisoformat(selected_on)
    except ValueError as exc:
        raise BenchmarkError(
            "benchmark.pilot.selected_on must be a valid ISO date"
        ) from exc
    if pilot.get("runtime_stage") != "candidate":
        raise BenchmarkError(
            "benchmark.pilot.runtime_stage must remain candidate before activation gates"
        )

    primary_skills = pilot.get("primary_skills")
    if (
        not isinstance(primary_skills, list)
        or not primary_skills
        or any(not isinstance(name, str) or not name for name in primary_skills)
    ):
        raise BenchmarkError(
            "benchmark.pilot.primary_skills must be a non-empty list of Skill names"
        )
    if len(set(primary_skills)) != len(primary_skills):
        raise BenchmarkError("benchmark.pilot.primary_skills contains duplicates")
    unknown = set(primary_skills) - set(registry_skills)
    if unknown:
        raise BenchmarkError(
            f"benchmark.pilot.primary_skills contains unknown Skills: {sorted(unknown)}"
        )
    return pilot


def evaluate_cases(
    cases: list[dict[str, Any]],
    registry_skills: dict[str, dict[str, Any]],
    top_k: int,
    context_policy: dict[str, Any] | None = None,
    apply_context_policy: bool = True,
) -> dict[str, Any]:
    per_case: list[dict[str, Any]] = []
    for case in cases:
        interaction_context = str(
            case.get("interaction_context", DEFAULT_INTERACTION_CONTEXT)
        )
        decision: dict[str, Any] = {
            "action": "continue",
            "preferred_skill": None,
            "matched_signals": [],
            "candidate_scope": [],
            "source_context": interaction_context,
            "reason": "raw_lexical_baseline",
        }
        if apply_context_policy and context_policy is not None:
            decision = resolve_context_decision(
                case["query"], interaction_context, context_policy
            )
        if decision["action"] == "clarify":
            ranked: list[tuple[str, float]] = []
        elif decision["action"] == "route" and decision.get("preferred_skill"):
            ranked = [(str(decision["preferred_skill"]), 100.0)]
        else:
            ranked = rank_skills(
                case["query"],
                registry_skills,
            )
        top = [name for name, _score in ranked[:top_k]]
        expected = set(case["expected_skills"])
        forbidden = set(case["forbidden_skills"])
        hits = expected & set(top)
        forbidden_hits = forbidden & set(top)
        expected_route = case.get("expected_route")
        route_skill_recall = (
            len(set(expected_route) & set(top)) / len(expected_route)
            if isinstance(expected_route, list) and expected_route
            else None
        )
        per_case.append(
            {
                "id": case["id"],
                "scale": case["scale"],
                "source_type": case["source_type"],
                "interaction_context": interaction_context,
                "context_decision": decision["action"],
                "context_reason": decision["reason"],
                "matched_context_signals": decision["matched_signals"],
                "top_k": top,
                "recall_at_k": len(hits) / len(expected),
                "precision_at_k": len(hits) / top_k,
                "forbidden_any_hit_at_k": float(bool(forbidden_hits)),
                "forbidden_recall_at_k": (
                    len(forbidden_hits) / len(forbidden) if forbidden else 0.0
                ),
                "route_skill_recall_at_k": route_skill_recall,
                "route_order_evaluated": False,
                "zero_result": not top,
            }
        )

    def aggregate_rows(rows: list[dict[str, Any]]) -> dict[str, float]:
        count = len(rows)
        aggregate = {
            metric: sum(float(row[metric]) for row in rows) / count
            for metric in (
                "recall_at_k",
                "precision_at_k",
                "forbidden_any_hit_at_k",
                "forbidden_recall_at_k",
            )
        }
        aggregate["zero_result_rate"] = sum(bool(row["zero_result"]) for row in rows) / count
        aggregate["clarification_rate"] = (
            sum(row["context_decision"] == "clarify" for row in rows) / count
        )
        route_values = [
            float(row["route_skill_recall_at_k"])
            for row in rows
            if row["route_skill_recall_at_k"] is not None
        ]
        if route_values:
            aggregate["route_skill_recall_at_k"] = sum(route_values) / len(route_values)
        return aggregate

    by_scale: dict[str, dict[str, Any]] = {}
    for scale in sorted({str(row["scale"]) for row in per_case}):
        scale_rows = [row for row in per_case if row["scale"] == scale]
        by_scale[scale] = {
            "case_count": len(scale_rows),
            "aggregate": aggregate_rows(scale_rows),
        }
    return {
        "case_count": len(per_case),
        "top_k": top_k,
        "aggregate": aggregate_rows(per_case),
        "by_scale": by_scale,
        "route_order_evaluated": False,
        "cases": per_case,
    }


def main() -> int:
    parser = argparse.ArgumentParser(description="Evaluate Skill trigger/search discovery.")
    parser.add_argument(
        "--repo-root",
        type=Path,
        default=Path(__file__).resolve().parents[2],
        help="Repository root (default: inferred from script path)",
    )
    parser.add_argument(
        "--benchmark",
        type=Path,
        default=Path("layout/benchmarks/skill-discovery-benchmark.yaml"),
    )
    parser.add_argument("--top-k", type=int, help="Override benchmark default_top_k.")
    parser.add_argument(
        "--validate",
        action="store_true",
        help="Validate benchmark structure; an empty awaiting-real-cases corpus is allowed.",
    )
    args = parser.parse_args()

    repo_root = args.repo_root.resolve()
    benchmark_path = args.benchmark
    if not benchmark_path.is_absolute():
        benchmark_path = repo_root / benchmark_path
    registry_path = repo_root / "layout" / "skill_runtime_registry.yaml"
    context_policy_path = repo_root / "layout" / "discovery_contexts.yaml"

    try:
        benchmark = load_yaml(benchmark_path)
        registry = load_yaml(registry_path)
        registry_skills = registry.get("skills")
        if not isinstance(registry_skills, dict):
            raise BenchmarkError(f"{registry_path}: skills must be an object")
        context_policy = validate_context_policy(
            load_yaml(context_policy_path), set(registry_skills)
        )
        cases, default_top_k = validate_benchmark(
            benchmark,
            registry_skills,
            repo_root,
            context_policy,
        )
        pilot = validate_pilot_scope(benchmark, registry_skills)
        top_k = args.top_k if args.top_k is not None else default_top_k
        if top_k < 1:
            raise BenchmarkError("top_k must be a positive integer")
    except (OSError, BenchmarkError) as exc:
        sys.stderr.write(f"benchmark_error={exc}\n")
        return 1

    if not cases:
        result = {
            "status": "awaiting_real_cases",
            "evidence_grade": "L0-unverified",
            "case_count": 0,
            "case_evidence": summarize_case_evidence([]),
            "registry_skills": len(registry_skills),
            "pilot_workflow": pilot["workflow"],
            "pilot_skill_count": len(pilot["primary_skills"]),
            "runtime_stage": pilot["runtime_stage"],
            "message": "Schema is valid; business effectiveness is not evaluated.",
        }
        print(json.dumps(result, ensure_ascii=False, indent=2))
        return 0 if args.validate else 2

    if benchmark.get("status") != "active" and not args.validate:
        sys.stderr.write("benchmark_error=only status=active may produce measured results\n")
        return 2

    result = evaluate_cases(cases, registry_skills, top_k, context_policy)
    raw_lexical = evaluate_cases(
        cases,
        registry_skills,
        top_k,
        context_policy,
        apply_context_policy=False,
    )
    result["raw_lexical_baseline"] = {
        "aggregate": raw_lexical["aggregate"],
        "by_scale": raw_lexical["by_scale"],
    }
    evidence_summary = summarize_case_evidence(cases)
    if benchmark.get("status") == "active":
        result["status"] = "measured_real_no_gate"
        result["evidence_grade"] = (
            "L3-production-read-only"
            if evidence_summary["by_source_type"]["production_readonly_deidentified"]
            == len(cases)
            else "L1-user-provided-or-readonly"
        )
    else:
        result["status"] = "fixture_diagnostic"
        result["evidence_grade"] = (
            "LO-S-synthetic"
            if evidence_summary["synthetic_cases"]
            else "L2-fixture-or-dry-run"
        )
    result["case_evidence"] = evidence_summary
    result["pilot_workflow"] = pilot["workflow"]
    result["runtime_stage"] = pilot["runtime_stage"]
    result["note"] = "Decision thresholds remain a human-reviewed business choice."
    print(json.dumps(result, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
