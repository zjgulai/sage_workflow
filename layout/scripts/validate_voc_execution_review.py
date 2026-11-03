#!/usr/bin/env python3
"""Validate the fail-closed review manifest for real-task VOC execution evidence.

This module never calls a Provider. It verifies that reviewed real inputs,
approval scope, paired execution artifacts, human review, and the final gate
decision cannot be silently promoted by changing a status label. It also
validates metadata-only platform source inventories and official-policy
boundary artifacts without authorizing sample body collection, API use, or
access-control bypass.
"""

from __future__ import annotations

import argparse
import hashlib
import json
import sys
from datetime import date
from pathlib import Path
from typing import Any
from urllib.parse import urlsplit

try:
    import yaml  # type: ignore
except ImportError:
    sys.stderr.write("PyYAML is required to validate VOC execution review evidence.\n")
    raise SystemExit(1)


DEFAULT_REPO_ROOT = Path(__file__).resolve().parents[2]
REVIEW_BENCHMARK_RELATIVE_PATH = Path(
    "layout/benchmarks/voc-execution-quality-review.yaml"
)
DISCOVERY_BENCHMARK_RELATIVE_PATH = Path(
    "layout/benchmarks/skill-discovery-benchmark.yaml"
)
REVIEWED_SOURCE_TYPES = {
    "user_provided_deidentified",
    "production_readonly_deidentified",
}
MANIFEST_STATUSES = {
    "awaiting_authorization",
    "awaiting_execution",
    "awaiting_human_review",
    "complete",
}
ARM_MODES = {
    "no_skill": "task_only_without_skill_instructions",
    "single_skill": "exact_skill_instructions",
}
ARM_STATUSES = {"not_run", "completed", "failed"}
EXPECTED_DIMENSIONS = {
    "schema_conformance",
    "source_faithfulness",
    "insight_depth",
    "inference_calibration",
    "decision_usefulness",
    "critical_error_count",
    "paired_preference",
}
REVIEW_TYPES = {
    "automatic_binary",
    "human_1_to_5",
    "human_count",
    "human_choice",
}
APPROVED_PUBLIC_SOURCE_CHANNELS = {
    "ecommerce_reviews_and_qa",
    "community_comparison_discussions",
    "video_and_social_comments",
}
REQUIRED_SOURCE_PROVENANCE_FIELDS = {
    "source_url",
    "collected_on",
    "brand",
    "model",
}
APPROVED_SOURCE_CONTENT_POLICY = {
    "deidentified_text_only": True,
    "collect_account_identifiers": False,
    "collect_pii": False,
    "authenticated_or_private_content_allowed": False,
}
APPROVED_QUALITATIVE_PROHIBITED_INFERENCES = {
    "market_share",
    "issue_prevalence",
}
PLATFORM_SOURCE_ROLES = {"primary", "backup"}
PLATFORM_SOURCE_VISIBILITY = {
    "confirmed_public",
    "indexed_public_challenge_on_direct_access",
}
PLATFORM_SOURCE_ACCESS_CLASSES = {
    "anonymous_browser",
    "public_search",
    "manual_browser_only",
}
PLATFORM_SOURCE_PROPOSED_USES = {
    "public_readonly_candidate",
    "manual_only_candidate",
    "reference_only",
}
PLATFORM_SOURCE_METRIC_EVIDENCE = {
    "exact_page_label",
    "exact_platform_metadata",
    "high_confidence_page_metadata_inference",
    "lower_bound_observation",
    "range_across_snapshots",
    "unknown",
}
PLATFORM_POLICY_SCOPES = {
    "source_inventory_platform",
    "replaced_inventory_reference",
}
PLATFORM_POLICY_MANUAL_ACCESS = {
    "manual_reference_only",
    "manual_challenge_reference_only",
}
PLATFORM_POLICY_WEB_ACCESS = {
    "prohibited",
    "not_authorized",
}
PLATFORM_POLICY_API_ACCESS = {
    "not_identified",
    "conditional_target_approval_not_authorized",
    "conditional_not_authorized",
    "marketplace_scope_not_applicable",
}
PLATFORM_POLICY_ROBOTS_STATUSES = {
    "verified_current",
    "unavailable_current",
}
ACQUISITION_ROUTE_IDS = {
    "youtube_official_data_api",
    "reddit_commercial_data_api",
    "ecommerce_written_permission_or_verified_license",
}
AUTHORIZATION_PACKET_SPECS = (
    {
        "packet_id": "youtube-official-data-api",
        "route_id": "youtube_official_data_api",
        "channel": "video_and_social_comments",
        "artifact": "docs/architecture/voc-cbec-authorization-packets/youtube-official-data-api-packet.md",
    },
    {
        "packet_id": "reddit-commercial-data-api",
        "route_id": "reddit_commercial_data_api",
        "channel": "community_comparison_discussions",
        "artifact": "docs/architecture/voc-cbec-authorization-packets/reddit-commercial-data-api-packet.md",
    },
    {
        "packet_id": "ecommerce-rights-license",
        "route_id": "ecommerce_written_permission_or_verified_license",
        "channel": "ecommerce_reviews_and_qa",
        "artifact": "docs/architecture/voc-cbec-authorization-packets/ecommerce-rights-license-packet.md",
    },
)
PROHIBITED_PERSISTED_SOURCE_FIELDS = {
    "account_id",
    "author",
    "body",
    "comment_body",
    "content",
    "profile_url",
    "review_body",
    "text",
    "username",
}


class ReviewValidationError(ValueError):
    """Raised when review evidence is malformed, stale, or over-promoted."""


def load_yaml(path: Path) -> dict[str, Any]:
    try:
        value = yaml.safe_load(path.read_text(encoding="utf-8")) or {}
    except yaml.YAMLError as exc:
        raise ReviewValidationError(f"{path}: invalid YAML: {exc}") from exc
    if not isinstance(value, dict):
        raise ReviewValidationError(f"{path}: top level must be an object")
    return value


def load_markdown_frontmatter(path: Path) -> tuple[dict[str, Any], str]:
    content = path.read_text(encoding="utf-8")
    parts = content.split("---", 2)
    if len(parts) != 3 or parts[0].strip():
        raise ReviewValidationError(f"{path}: missing YAML frontmatter")
    try:
        frontmatter = yaml.safe_load(parts[1]) or {}
    except yaml.YAMLError as exc:
        raise ReviewValidationError(f"{path}: invalid YAML frontmatter: {exc}") from exc
    if not isinstance(frontmatter, dict):
        raise ReviewValidationError(f"{path}: frontmatter must be an object")
    return frontmatter, parts[2]


def sha256_file(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as handle:
        for chunk in iter(lambda: handle.read(65536), b""):
            digest.update(chunk)
    return digest.hexdigest()


def sha256_text(value: str) -> str:
    return hashlib.sha256(value.encode("utf-8")).hexdigest()


def require_object(value: Any, field: str) -> dict[str, Any]:
    if not isinstance(value, dict):
        raise ReviewValidationError(f"{field} must be an object")
    return value


def require_string(value: Any, field: str) -> str:
    if not isinstance(value, str) or not value.strip():
        raise ReviewValidationError(f"{field} is required")
    return value


def require_positive_int(value: Any, field: str) -> int:
    if not isinstance(value, int) or isinstance(value, bool) or value < 1:
        raise ReviewValidationError(f"{field} must be a positive integer")
    return value


def require_number(value: Any, field: str) -> float:
    if (
        not isinstance(value, (int, float))
        or isinstance(value, bool)
        or float(value) < 0
    ):
        raise ReviewValidationError(f"{field} must be a non-negative number")
    return float(value)


def require_iso_date(value: Any, field: str) -> date:
    raw = require_string(value, field)
    try:
        return date.fromisoformat(raw)
    except ValueError as exc:
        raise ReviewValidationError(f"{field} must be an ISO date") from exc


def prompt_contract_digest(
    prompt_policy: dict[str, Any],
    task_instruction: str,
    query_sha256: str,
    skill_md_sha256: str,
    arm_name: str,
) -> str:
    contract: dict[str, Any] = {
        "arm": arm_name,
        "task_instruction": task_instruction,
        "query_sha256": query_sha256,
        "common_user_template": prompt_policy["common_user_template"],
        "response_format": prompt_policy["response_format"],
    }
    if arm_name == "no_skill":
        contract["system_instruction"] = prompt_policy[
            "no_skill_system_instruction"
        ]
    else:
        contract["skill_md_sha256"] = skill_md_sha256
    canonical = json.dumps(
        contract, ensure_ascii=False, sort_keys=True, separators=(",", ":")
    )
    return sha256_text(canonical)


def resolve_repo_file(repo_root: Path, value: Any, field: str) -> Path:
    relative = Path(require_string(value, field))
    if relative.is_absolute() or ".." in relative.parts:
        raise ReviewValidationError(f"{field} must be a repository-relative path")
    path = repo_root / relative
    resolved = path.resolve()
    if not resolved.is_relative_to(repo_root):
        raise ReviewValidationError(f"{field} resolves outside the repository")
    if not resolved.is_file():
        raise ReviewValidationError(f"{field} does not exist: {relative}")
    return resolved


def require_current_artifact(
    repo_root: Path,
    record: dict[str, Any],
    field_prefix: str,
    path_field: str,
    digest_field: str,
) -> Path:
    path = resolve_repo_file(repo_root, record.get(path_field), f"{field_prefix}.{path_field}")
    declared_digest = require_string(
        record.get(digest_field), f"{field_prefix}.{digest_field}"
    )
    if sha256_file(path) != declared_digest:
        raise ReviewValidationError(f"{field_prefix}.{digest_field} is stale")
    return path


def require_metadata_only_source_fields(value: Any, field: str) -> None:
    """Reject raw UGC or identity fields from the metadata-only inventory."""

    if isinstance(value, dict):
        for key, nested in value.items():
            if isinstance(key, str) and key.casefold() in PROHIBITED_PERSISTED_SOURCE_FIELDS:
                raise ReviewValidationError(
                    f"{field} contains prohibited persisted field: {key}"
                )
            require_metadata_only_source_fields(nested, f"{field}.{key}")
    elif isinstance(value, list):
        for index, nested in enumerate(value):
            require_metadata_only_source_fields(nested, f"{field}[{index}]")


def require_string_list(
    value: Any, field: str, *, allow_empty: bool = False
) -> list[str]:
    if (
        not isinstance(value, list)
        or (not allow_empty and not value)
        or any(not isinstance(item, str) or not item.strip() for item in value)
        or len(set(value)) != len(value)
    ):
        raise ReviewValidationError(f"{field} must contain unique strings")
    return value


def validate_observed_metrics(value: Any, field: str) -> list[dict[str, Any]]:
    if not isinstance(value, list) or not value:
        raise ReviewValidationError(f"{field} must contain at least one metric")
    normalized: list[dict[str, Any]] = []
    seen_metrics: set[str] = set()
    for index, raw_metric in enumerate(value):
        prefix = f"{field}[{index}]"
        metric = require_object(raw_metric, prefix)
        name = require_string(metric.get("metric"), f"{prefix}.metric")
        if name in seen_metrics:
            raise ReviewValidationError(f"{field} contains duplicate metric: {name}")
        seen_metrics.add(name)
        evidence_type = require_string(
            metric.get("evidence_type"), f"{prefix}.evidence_type"
        )
        if evidence_type not in PLATFORM_SOURCE_METRIC_EVIDENCE:
            raise ReviewValidationError(f"{prefix}.evidence_type is invalid")
        normalized_metric: dict[str, Any] = {
            "metric": name,
            "evidence_type": evidence_type,
        }
        if evidence_type in {
            "exact_page_label",
            "exact_platform_metadata",
            "high_confidence_page_metadata_inference",
            "lower_bound_observation",
        }:
            raw_value = metric.get("value")
            if (
                not isinstance(raw_value, int)
                or isinstance(raw_value, bool)
                or raw_value < 0
            ):
                raise ReviewValidationError(
                    f"{prefix}.value must be a non-negative integer"
                )
            if metric.get("min_value") is not None or metric.get("max_value") is not None:
                raise ReviewValidationError(
                    f"{prefix} cannot mix value with a range"
                )
            normalized_metric["value"] = raw_value
        elif evidence_type == "range_across_snapshots":
            minimum = metric.get("min_value")
            maximum = metric.get("max_value")
            if (
                not isinstance(minimum, int)
                or isinstance(minimum, bool)
                or not isinstance(maximum, int)
                or isinstance(maximum, bool)
                or minimum < 0
                or maximum < minimum
            ):
                raise ReviewValidationError(f"{prefix} has an invalid range")
            if metric.get("value") is not None:
                raise ReviewValidationError(
                    f"{prefix} cannot mix a range with value"
                )
            normalized_metric.update({"min_value": minimum, "max_value": maximum})
        else:
            if any(
                metric.get(key) is not None
                for key in ("value", "min_value", "max_value")
            ):
                raise ReviewValidationError(
                    f"{prefix} unknown evidence cannot claim a quantity"
                )
            normalized_metric["value"] = None
        normalized.append(normalized_metric)
    return normalized


def validate_platform_source_allowlist(
    repo_root: Path,
    required_input: dict[str, Any],
    intake_prefix: str,
    expected_models_by_brand: dict[str, Any],
    expected_channels: list[str],
) -> tuple[dict[str, Any], bool]:
    """Validate the source-entry inventory without promoting it to collection approval."""

    prefix = f"{intake_prefix}.required_input.platform_source_allowlist"
    record = require_object(required_input.get("platform_source_allowlist"), prefix)
    status = record.get("status")
    if status not in {"proposed", "approved"}:
        raise ReviewValidationError(f"{prefix}.status is invalid")
    inventory_path = require_current_artifact(
        repo_root,
        record,
        prefix,
        "inventory",
        "inventory_sha256",
    )
    inventory = load_yaml(inventory_path)
    if inventory.get("schema_version") != "1.0.0":
        raise ReviewValidationError(f"{inventory_path}: schema_version must be 1.0.0")
    if inventory.get("status") != status:
        raise ReviewValidationError(f"{prefix}.status does not match the inventory")
    if inventory.get("availability_status") not in {"available", "partial"}:
        raise ReviewValidationError(f"{inventory_path}: availability_status is invalid")
    expected_evidence_grade = "L1-public-metadata-readonly"
    if (
        record.get("evidence_grade") != expected_evidence_grade
        or inventory.get("evidence_grade") != expected_evidence_grade
    ):
        raise ReviewValidationError(
            f"{prefix}.evidence_grade must remain {expected_evidence_grade}"
        )
    checked_on = require_iso_date(record.get("checked_on"), f"{prefix}.checked_on")
    inventory_checked_on = require_iso_date(
        inventory.get("checked_on"), f"{inventory_path}.checked_on"
    )
    if checked_on != inventory_checked_on or checked_on > date.today():
        raise ReviewValidationError(f"{prefix}.checked_on is stale or invalid")

    for source, source_prefix in (
        (record, prefix),
        (require_object(inventory.get("probe_policy"), f"{inventory_path}.probe_policy"),
         f"{inventory_path}.probe_policy"),
    ):
        if source.get("automated_collection_authorized") is not False:
            raise ReviewValidationError(
                f"{source_prefix}.automated_collection_authorized must remain false"
            )
        if source.get("sample_body_collection_authorized") is not False:
            raise ReviewValidationError(
                f"{source_prefix}.sample_body_collection_authorized must remain false"
            )

    probe_policy = require_object(
        inventory.get("probe_policy"), f"{inventory_path}.probe_policy"
    )
    required_probe_values = {
        "access_mode": "public_readonly",
        "persisted_fields": "metadata_only",
        "comment_text_persisted": False,
        "comment_text_analyzed": False,
        "incidental_page_or_search_snippets_discarded": True,
        "account_identifiers_persisted": False,
        "pii_persisted": False,
        "authenticated_access_used": False,
        "private_content_accessed": False,
        "challenge_bypass_attempted": False,
    }
    if any(probe_policy.get(key) != value for key, value in required_probe_values.items()):
        raise ReviewValidationError(
            f"{inventory_path}.probe_policy must preserve the metadata-only privacy boundary"
        )
    availability_probe = require_object(
        probe_policy.get("availability_probe"),
        f"{inventory_path}.probe_policy.availability_probe",
    )
    if (
        availability_probe.get("max_comment_objects_per_video") != 1
        or availability_probe.get("retained_output") != "count_only"
    ):
        raise ReviewValidationError(
            f"{inventory_path}.probe_policy.availability_probe is invalid"
        )

    inventory_subject = require_object(
        inventory.get("subject"), f"{inventory_path}.subject"
    )
    if inventory_subject.get("models_by_brand") != expected_models_by_brand:
        raise ReviewValidationError(
            f"{inventory_path}.subject.models_by_brand does not match the approved models"
        )
    inventory_channels = inventory.get("channels")
    if inventory_channels != expected_channels:
        raise ReviewValidationError(
            f"{inventory_path}.channels do not match the approved source channels"
        )
    expected_cells = {
        (brand, model, channel)
        for brand, raw_models in expected_models_by_brand.items()
        for model in raw_models
        for channel in expected_channels
    }
    expected_entries = {
        (*cell, role) for cell in expected_cells for role in PLATFORM_SOURCE_ROLES
    }

    raw_sources = inventory.get("sources")
    if not isinstance(raw_sources, list):
        raise ReviewValidationError(f"{inventory_path}.sources must be an array")
    seen_ids: set[str] = set()
    seen_entries: set[tuple[str, str, str, str]] = set()
    sources_by_id: dict[str, dict[str, Any]] = {}
    use_counts = {use: 0 for use in PLATFORM_SOURCE_PROPOSED_USES}
    for index, raw_source in enumerate(raw_sources):
        source_prefix = f"{inventory_path}.sources[{index}]"
        source = require_object(raw_source, source_prefix)
        require_metadata_only_source_fields(source, source_prefix)
        source_id = require_string(source.get("id"), f"{source_prefix}.id")
        if source_id in seen_ids:
            raise ReviewValidationError(f"duplicate platform source id: {source_id}")
        seen_ids.add(source_id)
        sources_by_id[source_id] = source
        brand = require_string(source.get("brand"), f"{source_prefix}.brand")
        model = require_string(source.get("model"), f"{source_prefix}.model")
        channel = require_string(source.get("channel"), f"{source_prefix}.channel")
        role = require_string(source.get("role"), f"{source_prefix}.role")
        entry = (brand, model, channel, role)
        if role not in PLATFORM_SOURCE_ROLES or entry not in expected_entries:
            raise ReviewValidationError(
                f"{source_prefix} is outside the approved model/channel/role matrix"
            )
        if entry in seen_entries:
            raise ReviewValidationError(
                f"duplicate platform source matrix entry: {entry}"
            )
        seen_entries.add(entry)
        require_string(source.get("platform"), f"{source_prefix}.platform")
        require_string(source.get("page_title"), f"{source_prefix}.page_title")
        raw_url = require_string(source.get("url"), f"{source_prefix}.url")
        parsed_url = urlsplit(raw_url)
        if (
            parsed_url.scheme != "https"
            or not parsed_url.hostname
            or parsed_url.username is not None
            or parsed_url.password is not None
        ):
            raise ReviewValidationError(f"{source_prefix}.url must be a public HTTPS URL")
        visibility = source.get("public_visibility")
        if visibility not in PLATFORM_SOURCE_VISIBILITY:
            raise ReviewValidationError(f"{source_prefix}.public_visibility is invalid")
        if source.get("login_required_for_metadata") is not False:
            raise ReviewValidationError(
                f"{source_prefix} cannot require login for metadata"
            )
        access_class = source.get("access_class")
        if access_class not in PLATFORM_SOURCE_ACCESS_CLASSES:
            raise ReviewValidationError(f"{source_prefix}.access_class is invalid")
        proposed_use = source.get("proposed_use")
        if proposed_use not in PLATFORM_SOURCE_PROPOSED_USES:
            raise ReviewValidationError(f"{source_prefix}.proposed_use is invalid")
        use_counts[str(proposed_use)] += 1
        consumer_voc_signal = source.get("consumer_voc_signal")
        if not isinstance(consumer_voc_signal, bool):
            raise ReviewValidationError(
                f"{source_prefix}.consumer_voc_signal must be boolean"
            )
        if proposed_use == "public_readonly_candidate" and (
            visibility != "confirmed_public"
            or access_class not in {"anonymous_browser", "public_search"}
            or not consumer_voc_signal
        ):
            raise ReviewValidationError(
                f"{source_prefix} is not eligible for a public-readonly candidate"
            )
        if proposed_use == "manual_only_candidate" and (
            visibility != "indexed_public_challenge_on_direct_access"
            or access_class != "manual_browser_only"
            or not consumer_voc_signal
        ):
            raise ReviewValidationError(
                f"{source_prefix} must preserve the manual-only challenge boundary"
            )
        if proposed_use == "reference_only" and consumer_voc_signal:
            raise ReviewValidationError(
                f"{source_prefix} reference-only sources cannot claim consumer VOC"
            )
        if source.get("sample_quota_status") != "unverified":
            raise ReviewValidationError(
                f"{source_prefix}.sample_quota_status must remain unverified"
            )
        validate_observed_metrics(
            source.get("observed_metrics"), f"{source_prefix}.observed_metrics"
        )
        require_string_list(source.get("restrictions"), f"{source_prefix}.restrictions")
        credibility = require_object(
            source.get("credibility"), f"{source_prefix}.credibility"
        )
        if set(credibility) != {"product_identity", "experiential_independence"} or any(
            credibility.get(key) not in {"high", "medium", "low"}
            for key in credibility
        ):
            raise ReviewValidationError(f"{source_prefix}.credibility is invalid")
        if require_iso_date(source.get("checked_on"), f"{source_prefix}.checked_on") != checked_on:
            raise ReviewValidationError(f"{source_prefix}.checked_on is inconsistent")

    if seen_entries != expected_entries:
        raise ReviewValidationError(
            f"{inventory_path}.sources must contain one primary and one backup per approved cell"
        )
    coverage = require_object(inventory.get("coverage"), f"{inventory_path}.coverage")
    expected_coverage = {
        "expected_brand_count": len(expected_models_by_brand),
        "expected_channel_count": len(expected_channels),
        "expected_cell_count": len(expected_cells),
        "roles_per_cell": ["primary", "backup"],
        "expected_source_count": len(expected_entries),
        "actual_source_count": len(raw_sources),
        "public_readonly_candidate_count": use_counts["public_readonly_candidate"],
        "manual_only_candidate_count": use_counts["manual_only_candidate"],
        "reference_only_count": use_counts["reference_only"],
        "sample_quota_status": "unverified",
    }
    if coverage != expected_coverage:
        raise ReviewValidationError(f"{inventory_path}.coverage is inconsistent")

    proposed_allowlist = require_object(
        inventory.get("proposed_allowlist"), f"{inventory_path}.proposed_allowlist"
    )
    if proposed_allowlist.get("status") != status:
        raise ReviewValidationError(
            f"{inventory_path}.proposed_allowlist.status does not match the manifest"
        )
    allowlist_decision = proposed_allowlist.get("decision")
    if allowlist_decision not in {"partial_no_go", "go"}:
        raise ReviewValidationError(
            f"{inventory_path}.proposed_allowlist.decision is invalid"
        )
    if (
        inventory.get("availability_status"),
        allowlist_decision,
    ) not in {("partial", "partial_no_go"), ("available", "go")}:
        raise ReviewValidationError(
            f"{inventory_path}.availability_status and allowlist decision disagree"
        )
    if (
        proposed_allowlist.get("automated_collection_authorized") is not False
        or proposed_allowlist.get("sample_body_collection_authorized") is not False
    ):
        raise ReviewValidationError(
            f"{inventory_path}.proposed_allowlist cannot authorize collection"
        )
    public_candidates = require_string_list(
        proposed_allowlist.get("public_readonly_candidates"),
        f"{inventory_path}.proposed_allowlist.public_readonly_candidates",
    )
    manual_candidates = require_string_list(
        proposed_allowlist.get("manual_only_candidates"),
        f"{inventory_path}.proposed_allowlist.manual_only_candidates",
    )
    reference_sources = require_string_list(
        proposed_allowlist.get("reference_only_sources"),
        f"{inventory_path}.proposed_allowlist.reference_only_sources",
        allow_empty=True,
    )
    require_string_list(
        proposed_allowlist.get("excluded_access_patterns"),
        f"{inventory_path}.proposed_allowlist.excluded_access_patterns",
    )
    allowlist_blockers = require_string_list(
        proposed_allowlist.get("blockers"),
        f"{inventory_path}.proposed_allowlist.blockers",
    )
    if status == "proposed":
        if any(
            value is not None
            for value in (
                record.get("approved_by"),
                record.get("approved_on"),
                proposed_allowlist.get("approved_by"),
                proposed_allowlist.get("approved_on"),
            )
        ):
            raise ReviewValidationError(
                f"{prefix} cannot contain approval metadata while proposed"
            )
    else:
        manifest_approver = require_string(record.get("approved_by"), f"{prefix}.approved_by")
        manifest_approved_on = require_iso_date(
            record.get("approved_on"), f"{prefix}.approved_on"
        )
        if (
            require_string(
                proposed_allowlist.get("approved_by"),
                f"{inventory_path}.proposed_allowlist.approved_by",
            )
            != manifest_approver
            or require_iso_date(
                proposed_allowlist.get("approved_on"),
                f"{inventory_path}.proposed_allowlist.approved_on",
            )
            != manifest_approved_on
        ):
            raise ReviewValidationError(
                f"{prefix} approval metadata does not match the inventory"
            )

    willow_adoption = require_object(
        proposed_allowlist.get("willow_backup_adoption"),
        f"{inventory_path}.proposed_allowlist.willow_backup_adoption",
    )
    adopted_source = sources_by_id.get("ecommerce-willow-sync-backup")
    expected_adoption = {
        "status": "approved",
        "decision": "allowed_with_label",
        "approved_by": record.get("approved_by"),
        "approved_on": record.get("approved_on"),
        "source_id": "ecommerce-willow-sync-backup",
        "platform": "Pumping Essentials",
        "source_url": "https://pumpingessentials.com/willow-sync-wearable-breast-pump",
        "access_scope": "metadata_only",
        "automated_collection_authorized": False,
        "sample_body_collection_authorized": False,
        "ready_for_sampling": False,
    }
    if status != "approved" or willow_adoption != expected_adoption:
        raise ReviewValidationError(
            f"{inventory_path}.proposed_allowlist.willow_backup_adoption must remain an approved metadata-only decision"
        )
    if (
        adopted_source is None
        or adopted_source.get("platform") != willow_adoption["platform"]
        or adopted_source.get("url") != willow_adoption["source_url"]
        or adopted_source.get("proposed_use") != "public_readonly_candidate"
        or adopted_source.get("consumer_voc_signal") is not True
    ):
        raise ReviewValidationError(
            f"{inventory_path}: approved Willow backup does not match the source inventory"
        )

    return (
        {
            "status": status,
            "inventory": str(inventory_path.relative_to(repo_root)),
            "inventory_sha256": sha256_file(inventory_path),
            "evidence_grade": expected_evidence_grade,
            "checked_on": checked_on.isoformat(),
            "availability_status": inventory["availability_status"],
            "decision": allowlist_decision,
            "source_count": len(raw_sources),
            "cell_count": len(expected_cells),
            "roles_per_cell": ["primary", "backup"],
            "use_counts": use_counts,
            "sample_quota_status": "unverified",
            "public_readonly_candidates": public_candidates,
            "manual_only_candidates": manual_candidates,
            "reference_only_sources": reference_sources,
            "willow_backup_adoption": willow_adoption,
            "blockers": allowlist_blockers,
            "automated_collection_authorized": False,
            "sample_body_collection_authorized": False,
            "ready_for_sampling": (
                status == "approved"
                and inventory["availability_status"] == "available"
                and allowlist_decision == "go"
            ),
        },
        status == "approved"
        and inventory["availability_status"] == "available"
        and allowlist_decision == "go",
    )


def validate_platform_policy_boundary_review(
    repo_root: Path,
    required_input: dict[str, Any],
    intake_prefix: str,
    source_allowlist: dict[str, Any],
) -> tuple[dict[str, Any], bool]:
    """Validate policy evidence without treating a completed review as permission."""

    prefix = f"{intake_prefix}.required_input.platform_policy_boundary_review"
    record = require_object(required_input.get("platform_policy_boundary_review"), prefix)
    if record.get("status") != "completed":
        raise ReviewValidationError(f"{prefix}.status must be completed")
    if record.get("decision") != "verified_no_go":
        raise ReviewValidationError(f"{prefix}.decision must remain verified_no_go")
    expected_evidence_grade = "L1-official-policy-readonly"
    if record.get("evidence_grade") != expected_evidence_grade:
        raise ReviewValidationError(
            f"{prefix}.evidence_grade must remain {expected_evidence_grade}"
        )
    checked_on = require_iso_date(record.get("checked_on"), f"{prefix}.checked_on")
    if checked_on > date.today():
        raise ReviewValidationError(f"{prefix}.checked_on cannot be in the future")
    for field in (
        "automated_collection_authorized",
        "sample_body_collection_authorized",
    ):
        if record.get(field) is not False:
            raise ReviewValidationError(f"{prefix}.{field} must remain false")

    artifact_path = require_current_artifact(
        repo_root,
        record,
        prefix,
        "artifact",
        "artifact_sha256",
    )
    artifact = load_yaml(artifact_path)
    require_metadata_only_source_fields(artifact, str(artifact_path))
    if artifact.get("schema_version") != "1.0.0":
        raise ReviewValidationError(f"{artifact_path}: schema_version must be 1.0.0")
    if artifact.get("status") != "completed" or artifact.get("decision") != "verified_no_go":
        raise ReviewValidationError(f"{artifact_path}: policy decision must remain completed/no-go")
    if artifact.get("evidence_grade") != expected_evidence_grade:
        raise ReviewValidationError(f"{artifact_path}: evidence_grade is invalid")
    if require_iso_date(artifact.get("checked_on"), f"{artifact_path}.checked_on") != checked_on:
        raise ReviewValidationError(f"{artifact_path}: checked_on does not match the manifest")

    subject = require_object(artifact.get("subject"), f"{artifact_path}.subject")
    if (
        subject.get("source_inventory") != source_allowlist["inventory"]
        or subject.get("source_inventory_sha256")
        != source_allowlist["inventory_sha256"]
        or subject.get("business_use") != "commercial_voc_research"
    ):
        raise ReviewValidationError(
            f"{artifact_path}: source inventory or business-use provenance is stale"
        )

    boundary = require_object(
        artifact.get("research_boundary"), f"{artifact_path}.research_boundary"
    )
    expected_boundary = {
        "official_policy_sources_only": True,
        "public_metadata_only": True,
        "comment_body_opened": False,
        "comment_body_persisted": False,
        "comment_body_analyzed": False,
        "incidental_page_or_search_snippets_discarded": True,
        "account_identifiers_persisted": False,
        "pii_persisted": False,
        "authenticated_access_used": False,
        "private_content_accessed": False,
        "challenge_bypass_attempted": False,
        "platform_api_called": False,
        "automated_collection_authorized": False,
        "sample_body_collection_authorized": False,
    }
    if boundary != expected_boundary:
        raise ReviewValidationError(
            f"{artifact_path}.research_boundary must preserve the no-body/no-API boundary"
        )

    source_inventory_path = repo_root / source_allowlist["inventory"]
    source_inventory = load_yaml(source_inventory_path)
    raw_sources = source_inventory.get("sources")
    if not isinstance(raw_sources, list):
        raise ReviewValidationError(
            f"{source_inventory_path}.sources must remain an array"
        )
    source_platforms = {
        require_string(source.get("platform"), f"{source_inventory_path}.sources.platform")
        for source in raw_sources
        if isinstance(source, dict)
    }

    raw_profiles = artifact.get("platform_profiles")
    if not isinstance(raw_profiles, list) or not raw_profiles:
        raise ReviewValidationError(f"{artifact_path}.platform_profiles must be an array")
    profile_ids: set[str] = set()
    covered_source_platforms: set[str] = set()
    source_profile_count = 0
    non_inventory_reference_profile_count = 0
    manual_profile_count = 0
    conditional_api_count = 0
    verified_terms_count = 0
    verified_robots_count = 0
    unavailable_robots_count = 0
    for index, raw_profile in enumerate(raw_profiles):
        profile_prefix = f"{artifact_path}.platform_profiles[{index}]"
        profile = require_object(raw_profile, profile_prefix)
        profile_id = require_string(profile.get("id"), f"{profile_prefix}.id")
        if profile_id in profile_ids:
            raise ReviewValidationError(f"{artifact_path}: duplicate policy profile {profile_id}")
        profile_ids.add(profile_id)
        scope = profile.get("scope")
        if scope not in PLATFORM_POLICY_SCOPES:
            raise ReviewValidationError(f"{profile_prefix}.scope is invalid")
        platforms = require_string_list(profile.get("platforms"), f"{profile_prefix}.platforms")
        require_string_list(profile.get("domains"), f"{profile_prefix}.domains")
        if scope == "source_inventory_platform":
            source_profile_count += 1
            overlap = covered_source_platforms.intersection(platforms)
            if overlap:
                raise ReviewValidationError(
                    f"{artifact_path}: source platforms have duplicate policy coverage: {sorted(overlap)}"
                )
            covered_source_platforms.update(platforms)
        else:
            non_inventory_reference_profile_count += 1

        terms = require_object(profile.get("terms"), f"{profile_prefix}.terms")
        terms_url = require_string(terms.get("url"), f"{profile_prefix}.terms.url")
        parsed_terms_url = urlsplit(terms_url)
        if parsed_terms_url.scheme != "https" or not parsed_terms_url.hostname:
            raise ReviewValidationError(f"{profile_prefix}.terms.url must be public HTTPS")
        if terms.get("status") != "verified_current":
            raise ReviewValidationError(f"{profile_prefix}.terms.status must be verified_current")
        require_iso_date(terms.get("last_updated"), f"{profile_prefix}.terms.last_updated")
        require_string(
            terms.get("automation_boundary"), f"{profile_prefix}.terms.automation_boundary"
        )
        verified_terms_count += 1

        robots = require_object(profile.get("robots"), f"{profile_prefix}.robots")
        robots_url = require_string(robots.get("url"), f"{profile_prefix}.robots.url")
        parsed_robots_url = urlsplit(robots_url)
        if parsed_robots_url.scheme != "https" or not parsed_robots_url.hostname:
            raise ReviewValidationError(f"{profile_prefix}.robots.url must be public HTTPS")
        robots_status = robots.get("status")
        if robots_status not in PLATFORM_POLICY_ROBOTS_STATUSES:
            raise ReviewValidationError(f"{profile_prefix}.robots.status is invalid")
        if robots.get("authorizes_use") is not False:
            raise ReviewValidationError(
                f"{profile_prefix}.robots cannot be treated as use authorization"
            )
        require_string(robots.get("path_signal"), f"{profile_prefix}.robots.path_signal")
        if robots_status == "verified_current":
            verified_robots_count += 1
        else:
            unavailable_robots_count += 1

        rate_limit = require_object(
            profile.get("rate_limit"), f"{profile_prefix}.rate_limit"
        )
        require_string(rate_limit.get("status"), f"{profile_prefix}.rate_limit.status")
        if rate_limit.get("applies_to_authorized_route_only") is not True:
            raise ReviewValidationError(
                f"{profile_prefix}.rate_limit cannot imply route authorization"
            )

        access = require_object(
            profile.get("access_matrix"), f"{profile_prefix}.access_matrix"
        )
        if set(access) != {
            "current_agent_execution",
            "manual_public_metadata_check",
            "manual_comment_body_capture",
            "automated_web_collection",
            "official_api_collection",
            "sample_body_collection",
            "sampling_ready",
        }:
            raise ReviewValidationError(f"{profile_prefix}.access_matrix fields are invalid")
        if access.get("current_agent_execution") != "blocked":
            raise ReviewValidationError(f"{profile_prefix} cannot be Agent-executable")
        if access.get("manual_public_metadata_check") not in PLATFORM_POLICY_MANUAL_ACCESS:
            raise ReviewValidationError(f"{profile_prefix} manual access class is invalid")
        manual_profile_count += 1
        if access.get("manual_comment_body_capture") != "not_authorized":
            raise ReviewValidationError(
                f"{profile_prefix} cannot authorize manual comment-body capture"
            )
        if access.get("automated_web_collection") not in PLATFORM_POLICY_WEB_ACCESS:
            raise ReviewValidationError(
                f"{profile_prefix} cannot authorize automated web collection"
            )
        api_access = access.get("official_api_collection")
        if api_access not in PLATFORM_POLICY_API_ACCESS:
            raise ReviewValidationError(f"{profile_prefix} API access class is invalid")
        if api_access == "conditional_not_authorized":
            conditional_api_count += 1
        if (
            access.get("sample_body_collection") != "not_authorized"
            or access.get("sampling_ready") is not False
        ):
            raise ReviewValidationError(f"{profile_prefix} cannot be ready for sampling")
        require_string_list(profile.get("blockers"), f"{profile_prefix}.blockers")

    if covered_source_platforms != source_platforms:
        raise ReviewValidationError(
            f"{artifact_path}: policy profiles do not cover the source inventory platforms"
        )
    if profile_ids != {
        "momcozy",
        "elvie",
        "target",
        "best-buy",
        "walmart",
        "willow",
        "reddit",
        "youtube",
        "pumping-essentials",
    }:
        raise ReviewValidationError(f"{artifact_path}: required policy profiles are missing")

    summary = require_object(
        artifact.get("decision_summary"), f"{artifact_path}.decision_summary"
    )
    expected_summary = {
        "platform_profile_count": len(raw_profiles),
        "source_inventory_platform_profile_count": source_profile_count,
        "non_inventory_reference_profile_count": non_inventory_reference_profile_count,
        "agent_executable_profile_count": 0,
        "manual_reference_only_profile_count": manual_profile_count,
        "automated_web_collection_authorized_profile_count": 0,
        "conditional_api_candidate_profile_count": conditional_api_count,
        "body_sampling_ready_profile_count": 0,
        "terms_verified_profile_count": verified_terms_count,
        "robots_verified_profile_count": verified_robots_count,
        "robots_unavailable_profile_count": unavailable_robots_count,
        "platform_terms_status": "verified",
        "robots_status": "partial",
        "rate_limit_status": "conditional_api_routes_only",
        "willow_backup_status": "approved_metadata_only_no_collection_rights",
    }
    if summary != expected_summary:
        raise ReviewValidationError(f"{artifact_path}.decision_summary is inconsistent")

    backup_search = require_object(
        artifact.get("willow_backup_search"), f"{artifact_path}.willow_backup_search"
    )
    if backup_search.get("status") != "approved_metadata_only_no_collection_rights":
        raise ReviewValidationError(f"{artifact_path}: Willow backup status is invalid")
    candidate = require_object(
        backup_search.get("selected_candidate"),
        f"{artifact_path}.willow_backup_search.selected_candidate",
    )
    candidate_url = require_string(
        candidate.get("url"), f"{artifact_path}.willow_backup_search.selected_candidate.url"
    )
    parsed_candidate_url = urlsplit(candidate_url)
    interpretation = require_object(
        candidate.get("metric_interpretation"),
        f"{artifact_path}.willow_backup_search.selected_candidate.metric_interpretation",
    )
    source_adoption = require_object(
        source_allowlist.get("willow_backup_adoption"),
        f"{artifact_path}.source_inventory.willow_backup_adoption",
    )
    if (
        candidate.get("platform") != "Pumping Essentials"
        or candidate.get("exact_model") != "Willow Sync"
        or candidate.get("manufacturer_part_number") != "PEG25"
        or parsed_candidate_url.scheme != "https"
        or parsed_candidate_url.hostname != "pumpingessentials.com"
        or candidate.get("anonymous_public_page") is not True
        or candidate.get("login_or_challenge_observed") is not False
        or candidate.get("reviews_and_questions_section_observed") is not True
        or interpretation.get("review_signal_count") != 68
        or interpretation.get("evidence_type")
        != "high_confidence_page_metadata_inference"
        or candidate.get("raw_pool_status") != "likely_sufficient_for_ten_candidates"
        or candidate.get("filtered_quota_status") != "unverified"
        or candidate.get("proposed_use") != "metadata_allowlist_backup"
        or candidate.get("adoption_status") != "approved_metadata_only"
        or candidate.get("approved_by") != source_adoption.get("approved_by")
        or candidate.get("approved_on") != source_adoption.get("approved_on")
        or candidate.get("source_inventory_id") != source_adoption.get("source_id")
        or candidate_url != source_adoption.get("source_url")
        or candidate.get("replaces_existing_inventory_source") is not True
        or candidate.get("automated_collection_authorized") is not False
        or candidate.get("sample_body_collection_authorized") is not False
    ):
        raise ReviewValidationError(
            f"{artifact_path}: Willow backup metadata-only adoption was over-promoted or changed"
        )

    operational_matrix = require_object(
        artifact.get("operational_matrix"), f"{artifact_path}.operational_matrix"
    )
    if operational_matrix.get("current_agent_executable_routes") != []:
        raise ReviewValidationError(
            f"{artifact_path}: current Agent-executable routes must remain empty"
        )
    for field in (
        "manual_reference_only_routes",
        "conditional_api_routes_not_authorized",
        "prohibited_or_not_authorized_routes",
    ):
        require_string_list(operational_matrix.get(field), f"{artifact_path}.{field}")
    blockers = require_string_list(artifact.get("blockers"), f"{artifact_path}.blockers")

    normalized = {
        "status": "completed",
        "artifact": str(artifact_path.relative_to(repo_root)),
        "artifact_sha256": sha256_file(artifact_path),
        "evidence_grade": expected_evidence_grade,
        "checked_on": checked_on.isoformat(),
        "decision": "verified_no_go",
        "platform_profile_count": len(raw_profiles),
        "agent_executable_profile_count": 0,
        "conditional_api_candidate_profile_count": conditional_api_count,
        "body_sampling_ready_profile_count": 0,
        "robots_status": "partial",
        "willow_backup_status": backup_search["status"],
        "willow_backup_candidate": {
            "platform": candidate["platform"],
            "url": candidate_url,
            "review_signal_count": interpretation["review_signal_count"],
            "raw_pool_status": candidate["raw_pool_status"],
            "filtered_quota_status": candidate["filtered_quota_status"],
            "adoption_status": candidate["adoption_status"],
        },
        "blockers": blockers,
        "automated_collection_authorized": False,
        "sample_body_collection_authorized": False,
        "ready_for_sampling": False,
    }
    return normalized, False


def validate_acquisition_route_decision(
    repo_root: Path,
    required_input: dict[str, Any],
    intake_prefix: str,
    source_allowlist: dict[str, Any],
    policy_boundary: dict[str, Any],
) -> tuple[dict[str, Any], bool]:
    """Validate an approved route strategy without granting external access."""

    prefix = f"{intake_prefix}.required_input.acquisition_route_decision"
    record = require_object(required_input.get("acquisition_route_decision"), prefix)
    expected_decision = "approved_strategy_only_no_external_authorization"
    expected_evidence_grade = "L1-official-policy-readonly"
    if record.get("status") != "completed":
        raise ReviewValidationError(f"{prefix}.status must be completed")
    if record.get("decision") != expected_decision:
        raise ReviewValidationError(
            f"{prefix}.decision must preserve strategy-only approval without external authorization"
        )
    if record.get("evidence_grade") != expected_evidence_grade:
        raise ReviewValidationError(
            f"{prefix}.evidence_grade must remain {expected_evidence_grade}"
        )
    checked_on = require_iso_date(record.get("checked_on"), f"{prefix}.checked_on")
    if checked_on > date.today():
        raise ReviewValidationError(f"{prefix}.checked_on cannot be in the future")
    for field in (
        "external_permission_request_submitted",
        "automated_collection_authorized",
        "sample_body_collection_authorized",
    ):
        if record.get(field) is not False:
            raise ReviewValidationError(f"{prefix}.{field} must remain false")

    artifact_path = require_current_artifact(
        repo_root,
        record,
        prefix,
        "artifact",
        "artifact_sha256",
    )
    artifact = load_yaml(artifact_path)
    require_metadata_only_source_fields(artifact, str(artifact_path))
    if artifact.get("schema_version") != "1.0.0":
        raise ReviewValidationError(f"{artifact_path}: schema_version must be 1.0.0")
    if artifact.get("status") != "completed" or artifact.get("decision") != expected_decision:
        raise ReviewValidationError(
            f"{artifact_path}: route decision must preserve strategy-only approval without external authorization"
        )
    if artifact.get("evidence_grade") != expected_evidence_grade:
        raise ReviewValidationError(f"{artifact_path}: evidence_grade is invalid")
    if require_iso_date(artifact.get("checked_on"), f"{artifact_path}.checked_on") != checked_on:
        raise ReviewValidationError(f"{artifact_path}: checked_on does not match the manifest")

    boundary = require_object(
        artifact.get("research_boundary"), f"{artifact_path}.research_boundary"
    )
    expected_boundary = {
        "official_policy_sources_only": True,
        "public_metadata_only": True,
        "comment_body_opened": False,
        "comment_body_persisted": False,
        "comment_body_analyzed": False,
        "incidental_page_or_search_snippets_discarded": True,
        "account_identifiers_persisted": False,
        "pii_persisted": False,
        "authenticated_access_used": False,
        "private_content_accessed": False,
        "challenge_bypass_attempted": False,
        "platform_api_called": False,
        "external_permission_request_submitted": False,
        "account_or_project_created": False,
        "credentials_requested_or_used": False,
        "automated_collection_authorized": False,
        "sample_body_collection_authorized": False,
    }
    if boundary != expected_boundary:
        raise ReviewValidationError(
            f"{artifact_path}.research_boundary must preserve the no-body/no-external-action boundary"
        )

    evidence_inputs = require_object(
        artifact.get("evidence_inputs"), f"{artifact_path}.evidence_inputs"
    )
    inventory_input = require_object(
        evidence_inputs.get("source_inventory"),
        f"{artifact_path}.evidence_inputs.source_inventory",
    )
    policy_input = require_object(
        evidence_inputs.get("platform_policy_boundary"),
        f"{artifact_path}.evidence_inputs.platform_policy_boundary",
    )
    if (
        inventory_input.get("artifact") != source_allowlist["inventory"]
        or inventory_input.get("artifact_sha256")
        != source_allowlist["inventory_sha256"]
        or inventory_input.get("evidence_grade")
        != "L1-public-metadata-readonly"
    ):
        raise ReviewValidationError(f"{artifact_path}: source inventory provenance is stale")
    if (
        policy_input.get("artifact") != policy_boundary["artifact"]
        or policy_input.get("artifact_sha256")
        != policy_boundary["artifact_sha256"]
        or policy_input.get("evidence_grade") != expected_evidence_grade
    ):
        raise ReviewValidationError(f"{artifact_path}: policy provenance is stale")

    summary = require_object(
        artifact.get("decision_summary"), f"{artifact_path}.decision_summary"
    )
    expected_summary = {
        "willow_backup_recommendation": "adopt_metadata_only",
        "willow_backup_approval_status": "approved_metadata_only",
        "acquisition_strategy_recommendation": "platform_specific_multi_route",
        "acquisition_strategy_approval_status": "approved_strategy_only",
        "approved_channel_count": len(APPROVED_PUBLIC_SOURCE_CHANNELS),
        "proposed_route_count": len(ACQUISITION_ROUTE_IDS),
        "single_route_covers_all_channels": False,
        "current_agent_executable_route_count": 0,
        "external_request_submitted_count": 0,
        "collection_route_enabled_count": 0,
        "ready_for_sampling": False,
    }
    if summary != expected_summary:
        raise ReviewValidationError(f"{artifact_path}.decision_summary is inconsistent")

    backup = require_object(
        artifact.get("willow_backup_decision"),
        f"{artifact_path}.willow_backup_decision",
    )
    backup_url = require_string(
        backup.get("source_url"), f"{artifact_path}.willow_backup_decision.source_url"
    )
    trigger = require_object(
        backup.get("exact_trigger_tuple"),
        f"{artifact_path}.willow_backup_decision.exact_trigger_tuple",
    )
    source_adoption = require_object(
        source_allowlist.get("willow_backup_adoption"),
        f"{artifact_path}.source_inventory.willow_backup_adoption",
    )
    parsed_backup_url = urlsplit(backup_url)
    if (
        backup.get("platform") != "Pumping Essentials"
        or backup.get("operator") != "Aeroflow Inc."
        or parsed_backup_url.scheme != "https"
        or parsed_backup_url.hostname != "pumpingessentials.com"
        or backup.get("manufacturer_part_number") != "PEG25"
        or trigger
        != {
            "brand": "Willow",
            "model": "Willow Sync",
            "channel": "ecommerce_reviews_and_qa",
            "role": "backup",
            "access_scope": "metadata_only",
        }
        or backup.get("recommendation") != "adopt_metadata_only"
        or backup.get("approval_status") != "approved_metadata_only"
        or backup.get("approved_by") != source_adoption.get("approved_by")
        or backup.get("approved_on") != source_adoption.get("approved_on")
        or backup.get("recommended_inventory_action")
        != "replace_willow_reference_only_backup"
        or backup.get("current_inventory_mutated") is not True
        or backup.get("inventory_source_id") != source_adoption.get("source_id")
        or backup_url != source_adoption.get("source_url")
        or backup.get("decision_class") != "allowed_with_label"
        or backup.get("access_class") != "manual_browser_metadata_only"
        or backup.get("review_corpus_independence") != "unverified"
        or backup.get("filtered_quota_status") != "unverified"
        or backup.get("collection_route_enabled") is not False
        or backup.get("automated_collection_authorized") is not False
        or backup.get("sample_body_collection_authorized") is not False
        or backup.get("ready_for_sampling") is not False
        or backup.get("scale_readiness") != "blocked"
    ):
        raise ReviewValidationError(
            f"{artifact_path}: Willow backup metadata-only approval was over-promoted or changed"
        )
    require_string_list(backup.get("blockers"), f"{artifact_path}.willow_backup_decision.blockers")

    strategy = require_object(
        artifact.get("route_strategy"), f"{artifact_path}.route_strategy"
    )
    if (
        strategy.get("recommendation") != "platform_specific_multi_route"
        or strategy.get("approval_status") != "approved_strategy_only"
        or strategy.get("approved_by") != "requesting-user"
        or require_iso_date(
            strategy.get("approved_on"), f"{artifact_path}.route_strategy.approved_on"
        )
        != checked_on
        or strategy.get("approval_scope") != "route_selection_and_order_only"
        or strategy.get("single_connector_strategy_rejected") is not True
        or strategy.get("recommended_sequence")
        != [
            "youtube_official_data_api",
            "reddit_commercial_data_api",
            "ecommerce_written_permission_or_verified_license",
        ]
        or strategy.get("current_agent_executable_routes") != []
        or strategy.get("external_submission_authorized") is not False
        or strategy.get("connector_implementation_authorized") is not False
        or strategy.get("collection_authorized") is not False
    ):
        raise ReviewValidationError(
            f"{artifact_path}: route strategy approval scope or no-external-action boundary is invalid"
        )
    require_string_list(
        strategy.get("parallelizable_preparation"),
        f"{artifact_path}.route_strategy.parallelizable_preparation",
    )

    raw_routes = artifact.get("routes")
    if not isinstance(raw_routes, list) or len(raw_routes) != len(ACQUISITION_ROUTE_IDS):
        raise ReviewValidationError(f"{artifact_path}.routes must contain three routes")
    route_ids: set[str] = set()
    route_channels: set[str] = set()
    for index, raw_route in enumerate(raw_routes):
        route_prefix = f"{artifact_path}.routes[{index}]"
        route = require_object(raw_route, route_prefix)
        route_id = require_string(route.get("id"), f"{route_prefix}.id")
        if route_id in route_ids:
            raise ReviewValidationError(f"{artifact_path}: duplicate route {route_id}")
        route_ids.add(route_id)
        channel = require_string(route.get("channel"), f"{route_prefix}.channel")
        route_channels.add(channel)
        require_string_list(route.get("platform_scope"), f"{route_prefix}.platform_scope")
        require_string(route.get("route_type"), f"{route_prefix}.route_type")
        require_string(route.get("recommendation"), f"{route_prefix}.recommendation")
        require_string(route.get("current_state"), f"{route_prefix}.current_state")
        require_string_list(route.get("required_controls"), f"{route_prefix}.required_controls")
        if (
            route.get("current_agent_execution") != "blocked"
            or route.get("external_request_status") != "not_submitted"
            or route.get("permission_status") not in {"missing", "missing_or_unverified"}
            or route.get("credential_status")
            not in {"missing_or_unverified", "not_applicable_until_route_selected"}
            or route.get("collection_route_enabled") is not False
            or route.get("automated_collection_authorized") is not False
            or route.get("sample_body_collection_authorized") is not False
            or route.get("ready_for_sampling") is not False
        ):
            raise ReviewValidationError(
                f"{route_prefix} cannot claim permission, execution, or sampling readiness"
            )
    if route_ids != ACQUISITION_ROUTE_IDS:
        raise ReviewValidationError(f"{artifact_path}: required acquisition routes are missing")
    if route_channels != APPROVED_PUBLIC_SOURCE_CHANNELS:
        raise ReviewValidationError(f"{artifact_path}: routes must cover each approved channel")

    official_sources = artifact.get("official_sources")
    if not isinstance(official_sources, list) or len(official_sources) < 10:
        raise ReviewValidationError(f"{artifact_path}.official_sources must contain at least ten sources")
    source_ids: set[str] = set()
    for index, raw_source in enumerate(official_sources):
        source_prefix = f"{artifact_path}.official_sources[{index}]"
        source = require_object(raw_source, source_prefix)
        source_id = require_string(source.get("id"), f"{source_prefix}.id")
        if source_id in source_ids:
            raise ReviewValidationError(f"{artifact_path}: duplicate official source {source_id}")
        source_ids.add(source_id)
        source_url = require_string(source.get("url"), f"{source_prefix}.url")
        parsed_source_url = urlsplit(source_url)
        if parsed_source_url.scheme != "https" or not parsed_source_url.hostname:
            raise ReviewValidationError(f"{source_prefix}.url must be public HTTPS")
        verified_on = require_iso_date(source.get("verified_on"), f"{source_prefix}.verified_on")
        if verified_on > date.today():
            raise ReviewValidationError(f"{source_prefix}.verified_on cannot be in the future")
        require_string_list(source.get("supports"), f"{source_prefix}.supports")

    blockers = require_string_list(artifact.get("blockers"), f"{artifact_path}.blockers")
    expected_blockers = [
        "no_external_permission_request_has_been_submitted",
        "no_platform_permission_contract_or_analytics_amendment_is_verified",
        "no_platform_credentials_or_retention_deletion_controls_are_verified",
        "filtered_ten_record_quota_per_cell_remains_unverified",
        "sampling_protocol_is_not_approved",
    ]
    if blockers != expected_blockers:
        raise ReviewValidationError(
            f"{artifact_path}.blockers must preserve the post-strategy external-execution blockers"
        )
    next_gate = require_object(artifact.get("next_gate"), f"{artifact_path}.next_gate")
    recommended_decision = require_object(
        next_gate.get("recommended_decision"),
        f"{artifact_path}.next_gate.recommended_decision",
    )
    if (
        next_gate.get("decision_required")
        != ["approve_or_reject_local_prepare_only_authorization_packets"]
        or recommended_decision.get("preparation_scope")
        != "local_prepare_only_no_submission"
        or recommended_decision.get("packet_order")
        != [
            "youtube_official_data_api",
            "reddit_commercial_data_api",
            "ecommerce_written_permission_or_verified_license",
        ]
        or next_gate.get("external_side_effect_authorized") is not False
        or next_gate.get("comment_body_sampling_authorized") is not False
    ):
        raise ReviewValidationError(
            f"{artifact_path}.next_gate must remain local prepare-only with no external side effect"
        )
    return (
        {
            "status": "completed",
            "artifact": str(artifact_path.relative_to(repo_root)),
            "artifact_sha256": sha256_file(artifact_path),
            "evidence_grade": expected_evidence_grade,
            "checked_on": checked_on.isoformat(),
            "decision": expected_decision,
            "willow_backup_recommendation": backup["recommendation"],
            "willow_backup_approval_status": backup["approval_status"],
            "acquisition_strategy_recommendation": strategy["recommendation"],
            "acquisition_strategy_approval_status": strategy["approval_status"],
            "route_ids": [route["id"] for route in raw_routes],
            "single_route_covers_all_channels": False,
            "current_agent_executable_route_count": 0,
            "external_permission_request_submitted": False,
            "automated_collection_authorized": False,
            "sample_body_collection_authorized": False,
            "ready_for_sampling": False,
            "blockers": blockers,
        },
        True,
    )


def validate_authorization_packet_markdown(
    path: Path,
    expected_route_id: str,
) -> None:
    frontmatter, body = load_markdown_frontmatter(path)
    expected_frontmatter = {
        "doc_type": "authorization-packet-draft",
        "status": "draft",
        "route_id": expected_route_id,
        "evidence_grade": "L2-local-prepare-only",
        "preparation_scope": "local_prepare_only_no_submission",
        "packet_review_status": "approved_content_only_by_requesting_user",
        "content_approved_by": "requesting-user",
        "content_approved_on": "2026-08-22",
        "content_approval_scope": "content_only_no_submission",
        "submission_status": "not_submitted",
        "external_submission_authorized": False,
        "account_or_project_creation_authorized": False,
        "credential_use_authorized": False,
        "connector_implementation_authorized": False,
        "collection_authorized": False,
        "comment_body_sampling_authorized": False,
    }
    if expected_route_id == "youtube_official_data_api":
        expected_frontmatter.update(
            {
                "applicant_entity_type": "organization",
                "applicant_entity_type_confirmed_by": "requesting-user",
                "applicant_entity_type_confirmed_on": "2026-08-22",
                "applicant_identity_name_recorded": False,
                "applicant_country_or_region": "美国",
                "applicant_country_or_region_confirmed_by": "requesting-user",
                "applicant_country_or_region_confirmed_on": "2026-08-22",
                "applicant_country_or_region_recorded": True,
            }
        )
    for field, expected_value in expected_frontmatter.items():
        if frontmatter.get(field) != expected_value:
            raise ReviewValidationError(
                f"{path}: frontmatter.{field} must preserve the requester-content-only draft boundary"
            )
    if "<!-- local-prepare-only:no-submission -->" not in body:
        raise ReviewValidationError(
            f"{path}: local prepare-only/no-submission marker is missing"
        )
    heading_lines = [line for line in body.splitlines() if line.startswith("## ")]
    for required_heading in (
        "门禁边界",
        "拟申请范围",
        "必须补齐的信息",
        "提交前复核清单",
        "支持与禁止陈述",
    ):
        if not any(required_heading in line for line in heading_lines):
            raise ReviewValidationError(
                f"{path}: required packet section is missing: {required_heading}"
            )


def validate_authorization_packet_preparation(
    repo_root: Path,
    required_input: dict[str, Any],
    intake_prefix: str,
    acquisition_route_decision: dict[str, Any],
) -> tuple[dict[str, Any], bool]:
    """Validate requester-approved local packet content without authorizing submission."""

    prefix = f"{intake_prefix}.required_input.authorization_packet_preparation"
    record = require_object(required_input.get("authorization_packet_preparation"), prefix)
    expected_decision = (
        "youtube_applicant_country_or_region_confirmed_local_only_no_submission"
    )
    expected_evidence_grade = "L2-local-prepare-only"
    if record.get("status") != "completed":
        raise ReviewValidationError(f"{prefix}.status must be completed")
    if record.get("decision") != expected_decision:
        raise ReviewValidationError(
            f"{prefix}.decision must preserve requester content approval without submission"
        )
    if record.get("evidence_grade") != expected_evidence_grade:
        raise ReviewValidationError(
            f"{prefix}.evidence_grade must remain {expected_evidence_grade}"
        )
    checked_on = require_iso_date(record.get("checked_on"), f"{prefix}.checked_on")
    if checked_on > date.today():
        raise ReviewValidationError(f"{prefix}.checked_on cannot be in the future")
    if record.get("preparation_scope") != "local_prepare_only_no_submission":
        raise ReviewValidationError(
            f"{prefix}.preparation_scope must remain local_prepare_only_no_submission"
        )
    if record.get("packet_content_approved") is not True:
        raise ReviewValidationError(
            f"{prefix}.packet_content_approved must record requester content approval"
        )
    if (
        record.get("packet_content_approved_by") != "requesting-user"
        or record.get("packet_content_approved_on") != checked_on.isoformat()
        or record.get("packet_content_approval_scope") != "content_only_no_submission"
    ):
        raise ReviewValidationError(
            f"{prefix} must preserve the requester-content-only approval receipt"
        )
    if (
        record.get("youtube_applicant_entity_type") != "organization"
        or record.get("youtube_applicant_entity_type_confirmed_by")
        != "requesting-user"
        or record.get("youtube_applicant_entity_type_confirmed_on")
        != checked_on.isoformat()
        or record.get("youtube_applicant_identity_name_recorded") is not False
        or record.get("youtube_applicant_country_or_region") != "美国"
        or record.get("youtube_applicant_country_or_region_confirmed_by")
        != "requesting-user"
        or record.get("youtube_applicant_country_or_region_confirmed_on")
        != checked_on.isoformat()
        or record.get("youtube_applicant_country_or_region_recorded") is not True
    ):
        raise ReviewValidationError(
            f"{prefix} must preserve the organization type and country-or-region local prerequisite receipt"
        )
    for field in (
        "external_submission_authorized",
        "account_or_project_creation_authorized",
        "credential_use_authorized",
        "connector_implementation_authorized",
        "collection_authorized",
        "sample_body_collection_authorized",
    ):
        if record.get(field) is not False:
            raise ReviewValidationError(f"{prefix}.{field} must remain false")

    artifact_path = require_current_artifact(
        repo_root,
        record,
        prefix,
        "artifact",
        "artifact_sha256",
    )
    artifact = load_yaml(artifact_path)
    require_metadata_only_source_fields(artifact, str(artifact_path))
    if artifact.get("schema_version") != "1.0.0":
        raise ReviewValidationError(f"{artifact_path}: schema_version must be 1.0.0")
    if artifact.get("status") != "completed" or artifact.get("decision") != expected_decision:
        raise ReviewValidationError(
            f"{artifact_path}: YouTube applicant country-or-region capture decision is invalid"
        )
    if artifact.get("evidence_grade") != expected_evidence_grade:
        raise ReviewValidationError(f"{artifact_path}: evidence_grade is invalid")
    if require_iso_date(artifact.get("checked_on"), f"{artifact_path}.checked_on") != checked_on:
        raise ReviewValidationError(f"{artifact_path}: checked_on does not match the manifest")

    authorization = require_object(
        artifact.get("authorization"), f"{artifact_path}.authorization"
    )
    expected_authorization = {
        "approved_by": "requesting-user",
        "approved_on": checked_on.isoformat(),
        "scope": "youtube_applicant_country_or_region_capture_only_no_submission",
        "packet_drafting_authorized": True,
        "packet_content_approved": True,
        "packet_content_approved_by": "requesting-user",
        "packet_content_approved_on": checked_on.isoformat(),
        "content_approval_evidence_grade": "L1-user-confirmed",
        "formal_business_approval_recorded": False,
        "legal_privacy_approval_recorded": False,
        "procurement_approval_recorded": False,
        "external_submission_authorized": False,
        "account_or_project_creation_authorized": False,
        "credential_use_authorized": False,
        "connector_implementation_authorized": False,
        "collection_authorized": False,
        "sample_body_collection_authorized": False,
    }
    if authorization != expected_authorization:
        raise ReviewValidationError(
            f"{artifact_path}.authorization must preserve country-or-region-only local approval"
        )

    local_prerequisite_capture = require_object(
        artifact.get("local_prerequisite_capture"),
        f"{artifact_path}.local_prerequisite_capture",
    )
    if local_prerequisite_capture != {
        "status": "completed",
        "route_id": "youtube_official_data_api",
        "field": "applicant_country_or_region",
        "value": "美国",
        "confirmed_by": "requesting-user",
        "confirmed_on": checked_on.isoformat(),
        "evidence_grade": "L1-user-confirmed",
        "applicant_entity_type": "organization",
        "identity_name_recorded": False,
        "country_or_region_recorded": True,
        "external_side_effect_authorized": False,
    }:
        raise ReviewValidationError(
            f"{artifact_path}.local_prerequisite_capture must contain only the confirmed YouTube applicant country or region"
        )

    external_activity = require_object(
        artifact.get("external_activity"), f"{artifact_path}.external_activity"
    )
    expected_external_activity = {
        "external_permission_request_submitted": False,
        "platform_api_called": False,
        "account_or_project_created": False,
        "credentials_requested_or_used": False,
        "connector_implemented": False,
        "comment_body_opened": False,
        "comment_body_persisted": False,
        "comment_body_analyzed": False,
    }
    if external_activity != expected_external_activity:
        raise ReviewValidationError(
            f"{artifact_path}.external_activity must remain zero-side-effect"
        )

    evidence_input = require_object(
        artifact.get("evidence_input"), f"{artifact_path}.evidence_input"
    )
    route_input = require_object(
        evidence_input.get("acquisition_route_decision"),
        f"{artifact_path}.evidence_input.acquisition_route_decision",
    )
    expected_route_input = {
        "artifact": acquisition_route_decision["artifact"],
        "artifact_sha256": acquisition_route_decision["artifact_sha256"],
        "evidence_grade": acquisition_route_decision["evidence_grade"],
        "checked_on": acquisition_route_decision["checked_on"],
        "decision": acquisition_route_decision["decision"],
        "route_strategy": "platform_specific_multi_route",
        "approval_scope": "route_selection_and_order_only",
    }
    if route_input != expected_route_input:
        raise ReviewValidationError(
            f"{artifact_path}: acquisition-route provenance is stale"
        )

    subject = require_object(artifact.get("subject"), f"{artifact_path}.subject")
    expected_subject = {
        "product_category": "breast_pumps",
        "market": "US",
        "business_use": "commercial_voc_research",
        "focal_brand": "Momcozy",
        "comparison_brands": ["Elvie", "Willow", "Medela"],
        "models_by_brand": {
            "Momcozy": "V2 Pro",
            "Elvie": "Elvie Stride",
            "Willow": "Willow Sync",
            "Medela": "Pump In Style Hands-free",
        },
        "proposed_channel_record_cap": 40,
        "proposed_total_record_cap": 120,
        "statistical_representativeness": False,
    }
    if subject != expected_subject:
        raise ReviewValidationError(f"{artifact_path}.subject is inconsistent")

    summary = require_object(artifact.get("summary"), f"{artifact_path}.summary")
    expected_summary = {
        "packet_count": len(AUTHORIZATION_PACKET_SPECS),
        "prepared_packet_count": len(AUTHORIZATION_PACKET_SPECS),
        "requester_content_reviewed_packet_count": len(AUTHORIZATION_PACKET_SPECS),
        "requester_content_approved_packet_count": len(AUTHORIZATION_PACKET_SPECS),
        "formal_business_approved_packet_count": 0,
        "legal_privacy_approved_packet_count": 0,
        "procurement_approved_packet_count": 0,
        "youtube_applicant_entity_type_confirmed": True,
        "youtube_applicant_identity_name_recorded": False,
        "youtube_applicant_country_or_region": "美国",
        "youtube_applicant_country_or_region_confirmed": True,
        "youtube_applicant_country_or_region_recorded": True,
        "external_submission_count": 0,
        "current_agent_executable_route_count": 0,
        "ready_for_external_submission": False,
        "ready_for_sampling": False,
    }
    if summary != expected_summary:
        raise ReviewValidationError(f"{artifact_path}.summary is inconsistent")

    raw_packets = artifact.get("packets")
    if not isinstance(raw_packets, list) or len(raw_packets) != len(AUTHORIZATION_PACKET_SPECS):
        raise ReviewValidationError(f"{artifact_path}.packets must contain three packets")
    normalized_packets: list[dict[str, Any]] = []
    for index, (raw_packet, expected_packet) in enumerate(
        zip(raw_packets, AUTHORIZATION_PACKET_SPECS, strict=True)
    ):
        packet_prefix = f"{artifact_path}.packets[{index}]"
        packet = require_object(raw_packet, packet_prefix)
        for field in ("packet_id", "route_id", "channel", "artifact"):
            if packet.get(field) != expected_packet[field]:
                raise ReviewValidationError(
                    f"{packet_prefix}.{field} does not match the approved route order"
                )
        packet_path = require_current_artifact(
            repo_root,
            packet,
            packet_prefix,
            "artifact",
            "artifact_sha256",
        )
        validate_authorization_packet_markdown(
            packet_path,
            str(expected_packet["route_id"]),
        )
        if (
            packet.get("document_status") != "draft"
            or packet.get("packet_review_status")
            != "approved_content_only_by_requesting_user"
            or packet.get("content_approved_by") != "requesting-user"
            or packet.get("content_approved_on") != checked_on.isoformat()
            or packet.get("content_approval_scope") != "content_only_no_submission"
            or packet.get("submission_status") != "not_submitted"
            or packet.get("organization_identity") is not None
            or packet.get("business_owner") is not None
            or packet.get("legal_approver") is not None
            or packet.get("submission_endpoint") is not None
        ):
            raise ReviewValidationError(
                f"{packet_prefix} must preserve requester-content-only review and missing submission prerequisites"
            )
        is_youtube_packet = (
            expected_packet["route_id"] == "youtube_official_data_api"
        )
        if is_youtube_packet:
            if (
                packet.get("applicant_entity_type") != "organization"
                or packet.get("applicant_entity_type_confirmed_by")
                != "requesting-user"
                or packet.get("applicant_entity_type_confirmed_on")
                != checked_on.isoformat()
                or packet.get("applicant_identity_name_recorded") is not False
                or packet.get("applicant_country_or_region") != "美国"
                or packet.get("applicant_country_or_region_confirmed_by")
                != "requesting-user"
                or packet.get("applicant_country_or_region_confirmed_on")
                != checked_on.isoformat()
                or packet.get("applicant_country_or_region_recorded") is not True
            ):
                raise ReviewValidationError(
                    f"{packet_prefix} must preserve the YouTube organization type and country-or-region prerequisites"
                )
        else:
            for field in (
                "applicant_entity_type",
                "applicant_entity_type_confirmed_by",
                "applicant_entity_type_confirmed_on",
                "applicant_identity_name_recorded",
                "applicant_country_or_region",
                "applicant_country_or_region_confirmed_by",
                "applicant_country_or_region_confirmed_on",
                "applicant_country_or_region_recorded",
            ):
                if field in packet:
                    raise ReviewValidationError(
                        f"{packet_prefix}.{field} cannot inherit the YouTube-only prerequisite"
                    )
        for field in (
            "external_submission_authorized",
            "account_or_project_creation_authorized",
            "credential_use_authorized",
            "connector_implementation_authorized",
            "collection_authorized",
            "sample_body_collection_authorized",
            "ready_for_external_submission",
            "ready_for_sampling",
        ):
            if packet.get(field) is not False:
                raise ReviewValidationError(
                    f"{packet_prefix}.{field} must remain false"
                )
        normalized_packet = {
            "packet_id": packet["packet_id"],
            "route_id": packet["route_id"],
            "channel": packet["channel"],
            "artifact": packet["artifact"],
            "artifact_sha256": packet["artifact_sha256"],
            "packet_review_status": packet["packet_review_status"],
            "content_approved_by": packet["content_approved_by"],
            "content_approved_on": packet["content_approved_on"],
            "content_approval_scope": packet["content_approval_scope"],
            "submission_status": packet["submission_status"],
        }
        if is_youtube_packet:
            normalized_packet.update(
                {
                    "applicant_entity_type": packet["applicant_entity_type"],
                    "applicant_entity_type_confirmed_by": packet[
                        "applicant_entity_type_confirmed_by"
                    ],
                    "applicant_entity_type_confirmed_on": packet[
                        "applicant_entity_type_confirmed_on"
                    ],
                    "applicant_identity_name_recorded": packet[
                        "applicant_identity_name_recorded"
                    ],
                    "applicant_country_or_region": packet[
                        "applicant_country_or_region"
                    ],
                    "applicant_country_or_region_confirmed_by": packet[
                        "applicant_country_or_region_confirmed_by"
                    ],
                    "applicant_country_or_region_confirmed_on": packet[
                        "applicant_country_or_region_confirmed_on"
                    ],
                    "applicant_country_or_region_recorded": packet[
                        "applicant_country_or_region_recorded"
                    ],
                }
            )
        normalized_packets.append(normalized_packet)

    expected_controls = [
        "public_or_official_route_only_after_separate_permission",
        "deidentified_text_only_after_separate_sampling_approval",
        "no_account_identifiers_or_pii",
        "source_url_date_brand_model_provenance",
        "per_platform_retention_and_deletion_controls",
        "source_specific_rate_limit_and_call_budget",
        "fail_closed_on_permission_scope_or_control_drift",
        "no_statistical_market_share_or_issue_prevalence_claims",
    ]
    if require_string_list(
        artifact.get("shared_controls"), f"{artifact_path}.shared_controls"
    ) != expected_controls:
        raise ReviewValidationError(f"{artifact_path}.shared_controls are inconsistent")

    blockers = require_string_list(artifact.get("blockers"), f"{artifact_path}.blockers")
    expected_blockers = [
        "formal_business_legal_and_procurement_approvals_are_missing",
        "organization_identity_and_approvers_are_missing",
        "official_submission_endpoints_have_not_been_reverified",
        "no_external_submission_is_authorized",
        "no_platform_permission_contract_or_amendment_is_verified",
        "no_platform_credentials_or_retention_deletion_controls_are_verified",
        "sampling_protocol_is_not_approved",
    ]
    if blockers != expected_blockers:
        raise ReviewValidationError(
            f"{artifact_path}.blockers must preserve the post-content-review prerequisite and execution blockers"
        )

    next_gate = require_object(artifact.get("next_gate"), f"{artifact_path}.next_gate")
    if next_gate != {
        "decision_required": ["confirm_youtube_applicant_organization_legal_name"],
        "decision_scope": "local_prerequisite_capture_only_no_submission",
        "route_id": "youtube_official_data_api",
        "field_scope": ["organization_identity"],
        "applicant_entity_type": "organization",
        "applicant_country_or_region": "美国",
        "user_input_required": True,
        "applicant_country_or_region_recorded": True,
        "identity_name_recorded": False,
        "external_side_effect_authorized": False,
        "account_or_project_creation_authorized": False,
        "credential_use_authorized": False,
        "connector_implementation_authorized": False,
        "collection_authorized": False,
        "comment_body_sampling_authorized": False,
    }:
        raise ReviewValidationError(
            f"{artifact_path}.next_gate must remain local prerequisite capture with no submission"
        )

    return (
        {
            "status": "completed",
            "artifact": str(artifact_path.relative_to(repo_root)),
            "artifact_sha256": sha256_file(artifact_path),
            "evidence_grade": expected_evidence_grade,
            "checked_on": checked_on.isoformat(),
            "decision": expected_decision,
            "preparation_scope": "local_prepare_only_no_submission",
            "packets": normalized_packets,
            "packet_count": len(normalized_packets),
            "packet_review_status": "approved_content_only_by_requesting_user",
            "packet_content_approved": True,
            "packet_content_approved_by": "requesting-user",
            "packet_content_approved_on": checked_on.isoformat(),
            "packet_content_approval_scope": "content_only_no_submission",
            "youtube_applicant_entity_type": "organization",
            "youtube_applicant_entity_type_confirmed_by": "requesting-user",
            "youtube_applicant_entity_type_confirmed_on": checked_on.isoformat(),
            "youtube_applicant_identity_name_recorded": False,
            "youtube_applicant_country_or_region": "美国",
            "youtube_applicant_country_or_region_confirmed_by": "requesting-user",
            "youtube_applicant_country_or_region_confirmed_on": checked_on.isoformat(),
            "youtube_applicant_country_or_region_recorded": True,
            "external_submission_authorized": False,
            "current_agent_executable_route_count": 0,
            "ready_for_external_submission": False,
            "ready_for_sampling": False,
            "blockers": blockers,
        },
        True,
    )


def validate_execution_artifact(
    artifact_path: Path,
    case_id: str,
    arm_name: str,
    query_sha256: str,
    skill_md_sha256: str,
    prompt_contract_sha256: str,
    response_format: str,
    authorization: dict[str, Any],
) -> None:
    artifact = load_yaml(artifact_path)
    if artifact.get("report_kind") != "voc_real_execution_arm":
        raise ReviewValidationError(f"{artifact_path}: invalid report_kind")
    if artifact.get("case_id") != case_id or artifact.get("arm") != arm_name:
        raise ReviewValidationError(f"{artifact_path}: case or arm mismatch")
    if artifact.get("query_sha256") != query_sha256:
        raise ReviewValidationError(f"{artifact_path}: query digest mismatch")
    if arm_name == "single_skill" and artifact.get("skill_md_sha256") != skill_md_sha256:
        raise ReviewValidationError(f"{artifact_path}: Skill digest mismatch")
    if artifact.get("prompt_contract_sha256") != prompt_contract_sha256:
        raise ReviewValidationError(f"{artifact_path}: prompt contract mismatch")
    if artifact.get("provider") != authorization.get("provider"):
        raise ReviewValidationError(f"{artifact_path}: provider mismatch")
    if artifact.get("model") != authorization.get("model"):
        raise ReviewValidationError(f"{artifact_path}: model mismatch")
    if artifact.get("endpoint_class") != authorization.get("endpoint_class"):
        raise ReviewValidationError(f"{artifact_path}: endpoint class mismatch")
    if artifact.get("authorization_id") != authorization.get("approval_id"):
        raise ReviewValidationError(f"{artifact_path}: authorization mismatch")
    require_iso_date(artifact.get("executed_on"), f"{artifact_path}.executed_on")
    if artifact.get("provider_calls") != 1 or artifact.get("network_calls") != 1:
        raise ReviewValidationError(f"{artifact_path}: call accounting must equal one")
    expected_parameters = {
        "temperature": authorization.get("temperature"),
        "max_output_tokens": authorization.get("max_output_tokens_per_call"),
        "response_format": response_format,
    }
    if artifact.get("parameters") != expected_parameters:
        raise ReviewValidationError(f"{artifact_path}: paired parameters mismatch")
    tokens_used = artifact.get("tokens_used")
    if not isinstance(tokens_used, int) or isinstance(tokens_used, bool) or tokens_used < 0:
        raise ReviewValidationError(f"{artifact_path}: tokens_used must be non-negative")
    require_number(artifact.get("latency_ms"), f"{artifact_path}.latency_ms")
    output = artifact.get("output")
    if not isinstance(output, (dict, list, str)) or output == "":
        raise ReviewValidationError(f"{artifact_path}: non-empty output is required")


def validate_human_review_artifact(artifact_path: Path, case_id: str) -> None:
    artifact = load_yaml(artifact_path)
    if artifact.get("report_kind") != "voc_execution_blind_review":
        raise ReviewValidationError(f"{artifact_path}: invalid review report_kind")
    if artifact.get("case_id") != case_id:
        raise ReviewValidationError(f"{artifact_path}: review case mismatch")
    require_string(artifact.get("reviewed_by"), f"{artifact_path}.reviewed_by")
    require_iso_date(artifact.get("reviewed_on"), f"{artifact_path}.reviewed_on")
    blind_scores = require_object(
        artifact.get("blind_scores"), f"{artifact_path}.blind_scores"
    )
    if set(blind_scores) != {"A", "B"}:
        raise ReviewValidationError(f"{artifact_path}: blind A/B scores are required")
    scored_dimensions = EXPECTED_DIMENSIONS - {"paired_preference"}
    for label, raw_scores in blind_scores.items():
        scores = require_object(raw_scores, f"{artifact_path}.blind_scores.{label}")
        if set(scores) != scored_dimensions:
            raise ReviewValidationError(
                f"{artifact_path}: blind score dimension coverage is incomplete"
            )
        if not isinstance(scores["schema_conformance"], bool):
            raise ReviewValidationError(
                f"{artifact_path}: schema_conformance must be boolean"
            )
        for dimension in (
            "source_faithfulness",
            "insight_depth",
            "inference_calibration",
            "decision_usefulness",
        ):
            value = scores[dimension]
            if (
                not isinstance(value, int)
                or isinstance(value, bool)
                or not 1 <= value <= 5
            ):
                raise ReviewValidationError(
                    f"{artifact_path}: {dimension} must be an integer from 1 to 5"
                )
        critical_errors = scores["critical_error_count"]
        if (
            not isinstance(critical_errors, int)
            or isinstance(critical_errors, bool)
            or critical_errors < 0
        ):
            raise ReviewValidationError(
                f"{artifact_path}: critical_error_count must be non-negative"
            )
    if artifact.get("paired_preference") not in {"A", "B", "tie"}:
        raise ReviewValidationError(f"{artifact_path}: paired_preference is invalid")
    mapping = require_object(
        artifact.get("unblinded_mapping"), f"{artifact_path}.unblinded_mapping"
    )
    if set(mapping) != {"A", "B"} or set(mapping.values()) != set(ARM_MODES):
        raise ReviewValidationError(f"{artifact_path}: unblinded arm mapping is invalid")


def approval_blockers(
    manifest: dict[str, Any], case_count: int
) -> tuple[list[dict[str, str]], bool]:
    blockers: list[dict[str, str]] = []
    sampling = require_object(manifest.get("sampling_plan"), "sampling_plan")
    criteria = require_object(
        manifest.get("acceptance_criteria"), "acceptance_criteria"
    )
    prompt_policy = require_object(manifest.get("prompt_policy"), "prompt_policy")
    authorization = require_object(
        manifest.get("provider_authorization"), "provider_authorization"
    )

    if sampling.get("status") not in {"proposed", "approved"}:
        raise ReviewValidationError("sampling_plan.status is invalid")
    sampling_approved = sampling.get("status") == "approved"
    sampling_ready = False
    if sampling.get("required_skill_coverage") != "all_pilot_skills":
        raise ReviewValidationError(
            "sampling_plan.required_skill_coverage must be all_pilot_skills"
        )
    if sampling_approved:
        require_string(sampling.get("approved_by"), "sampling_plan.approved_by")
        require_iso_date(sampling.get("approved_on"), "sampling_plan.approved_on")
        target_case_count = require_positive_int(
            sampling.get("target_case_count"), "sampling_plan.target_case_count"
        )
        sampling_ready = case_count >= target_case_count
        if not sampling_ready:
            blockers.append(
                {
                    "code": "sample_plan_incomplete",
                    "message": "Reviewed real-case count is below the approved sample target.",
                }
            )
    else:
        blockers.append(
            {
                "code": "sample_plan_unapproved",
                "message": "Business owner has not approved the real-case sample sufficiency plan.",
            }
        )

    dimensions = require_object(criteria.get("dimensions"), "acceptance_criteria.dimensions")
    if set(dimensions) != EXPECTED_DIMENSIONS:
        raise ReviewValidationError("acceptance_criteria.dimensions coverage is incomplete")
    for dimension, definition in dimensions.items():
        record = require_object(definition, f"acceptance_criteria.dimensions.{dimension}")
        review_type = require_string(
            record.get("review_type"),
            f"acceptance_criteria.dimensions.{dimension}.review_type",
        )
        if review_type not in REVIEW_TYPES:
            raise ReviewValidationError(
                f"acceptance_criteria.dimensions.{dimension}.review_type is invalid"
            )
        require_string(
            record.get("definition"),
            f"acceptance_criteria.dimensions.{dimension}.definition",
        )
    if criteria.get("status") not in {"proposed", "approved"}:
        raise ReviewValidationError("acceptance_criteria.status is invalid")
    criteria_approved = criteria.get("status") == "approved"
    if criteria_approved:
        require_string(criteria.get("approved_by"), "acceptance_criteria.approved_by")
        require_iso_date(criteria.get("approved_on"), "acceptance_criteria.approved_on")
        for dimension, definition in dimensions.items():
            record = require_object(definition, f"acceptance_criteria.dimensions.{dimension}")
            if record.get("pass_rule") is None:
                raise ReviewValidationError(
                    f"acceptance_criteria.dimensions.{dimension}.pass_rule is required"
                )
        if criteria.get("aggregate_decision_rule") is None:
            raise ReviewValidationError(
                "acceptance_criteria.aggregate_decision_rule is required"
            )
    else:
        blockers.append(
            {
                "code": "acceptance_criteria_unapproved",
                "message": "Business acceptance thresholds and aggregation are not approved.",
            }
        )

    if prompt_policy.get("status") not in {"proposed", "approved"}:
        raise ReviewValidationError("prompt_policy.status is invalid")
    require_string(
        prompt_policy.get("no_skill_system_instruction"),
        "prompt_policy.no_skill_system_instruction",
    )
    common_user_template = require_string(
        prompt_policy.get("common_user_template"),
        "prompt_policy.common_user_template",
    )
    for placeholder in ("{task_instruction}", "{query}"):
        if placeholder not in common_user_template:
            raise ReviewValidationError(
                f"prompt_policy.common_user_template must contain {placeholder}"
            )
    if prompt_policy.get("response_format") != "json_object":
        raise ReviewValidationError("prompt_policy.response_format must be json_object")
    prompt_approved = prompt_policy.get("status") == "approved"
    if prompt_approved:
        require_string(prompt_policy.get("approved_by"), "prompt_policy.approved_by")
        require_iso_date(prompt_policy.get("approved_on"), "prompt_policy.approved_on")
    else:
        blockers.append(
            {
                "code": "prompt_contract_unapproved",
                "message": "The shared task prompt and no-Skill control prompt are not approved.",
            }
        )

    if authorization.get("status") not in {"missing", "approved"}:
        raise ReviewValidationError("provider_authorization.status is invalid")
    authorization_approved = authorization.get("status") == "approved"
    if authorization_approved:
        for field in (
            "approval_id",
            "approved_by",
            "provider",
            "model",
            "endpoint_class",
            "data_scope",
        ):
            require_string(authorization.get(field), f"provider_authorization.{field}")
        approved_on = require_iso_date(
            authorization.get("approved_on"), "provider_authorization.approved_on"
        )
        expires_on = require_iso_date(
            authorization.get("expires_on"), "provider_authorization.expires_on"
        )
        if approved_on > date.today():
            raise ReviewValidationError(
                "provider_authorization.approved_on cannot be in the future"
            )
        if expires_on < date.today() or expires_on < approved_on:
            raise ReviewValidationError("provider authorization is expired")
        require_number(
            authorization.get("temperature"), "provider_authorization.temperature"
        )
        require_positive_int(
            authorization.get("max_output_tokens_per_call"),
            "provider_authorization.max_output_tokens_per_call",
        )
        max_calls = require_positive_int(
            authorization.get("max_provider_calls"),
            "provider_authorization.max_provider_calls",
        )
        require_positive_int(
            authorization.get("max_total_tokens"),
            "provider_authorization.max_total_tokens",
        )
        if max_calls < case_count * len(ARM_MODES):
            raise ReviewValidationError(
                "provider_authorization.max_provider_calls is below paired-case scope"
            )
    else:
        blockers.append(
            {
                "code": "provider_authorization_missing",
                "message": "Provider, model, endpoint, call/token budget, data scope, and expiry are not approved.",
            }
        )
    return (
        blockers,
        sampling_ready
        and criteria_approved
        and prompt_approved
        and authorization_approved,
    )


def validate_planned_case_intakes(
    repo_root: Path,
    manifest: dict[str, Any],
    pilot_skills: list[str],
    covered_skills: set[str],
) -> list[dict[str, Any]]:
    raw_intakes = manifest.get("planned_case_intakes")
    if not isinstance(raw_intakes, list):
        raise ReviewValidationError("planned_case_intakes must be an array")
    normalized: list[dict[str, Any]] = []
    seen_skills: set[str] = set()
    for index, raw_intake in enumerate(raw_intakes):
        prefix = f"planned_case_intakes[{index}]"
        intake = require_object(raw_intake, prefix)
        skill = require_string(intake.get("skill"), f"{prefix}.skill")
        if skill not in pilot_skills:
            raise ReviewValidationError(f"{prefix}.skill is outside the pilot")
        if skill in seen_skills:
            raise ReviewValidationError(f"duplicate planned intake Skill: {skill}")
        if skill in covered_skills:
            raise ReviewValidationError(
                f"{prefix}.skill already has a reviewed real input"
            )
        seen_skills.add(skill)
        if intake.get("status") != "awaiting_reviewed_real_input":
            raise ReviewValidationError(
                f"{prefix}.status must be awaiting_reviewed_real_input"
            )
        if intake.get("evidence_grade") != "LO-S-synthetic":
            raise ReviewValidationError(
                f"{prefix}.evidence_grade must remain LO-S-synthetic"
            )
        direction = require_string(intake.get("direction"), f"{prefix}.direction")
        require_string(
            intake.get("direction_approved_by"),
            f"{prefix}.direction_approved_by",
        )
        require_iso_date(
            intake.get("direction_approved_on"),
            f"{prefix}.direction_approved_on",
        )
        require_string(intake.get("task_template"), f"{prefix}.task_template")
        required_input = require_object(
            intake.get("required_input"), f"{prefix}.required_input"
        )
        min_source_channels = require_positive_int(
            required_input.get("min_source_channels"),
            f"{prefix}.required_input.min_source_channels",
        )
        require_positive_int(
            required_input.get("min_competing_brands"),
            f"{prefix}.required_input.min_competing_brands",
        )
        source_scope = require_object(
            required_input.get("source_scope"),
            f"{prefix}.required_input.source_scope",
        )
        if source_scope.get("status") != "approved":
            raise ReviewValidationError(
                f"{prefix}.required_input.source_scope.status must be approved"
            )
        if source_scope.get("access_mode") != "public_readonly":
            raise ReviewValidationError(
                f"{prefix}.required_input.source_scope.access_mode must be public_readonly"
            )
        source_channels = source_scope.get("channels")
        if (
            not isinstance(source_channels, list)
            or any(
                not isinstance(item, str) or not item.strip()
                for item in source_channels
            )
            or len(set(source_channels)) != len(source_channels)
            or set(source_channels) != APPROVED_PUBLIC_SOURCE_CHANNELS
            or min_source_channels != len(APPROVED_PUBLIC_SOURCE_CHANNELS)
        ):
            raise ReviewValidationError(
                f"{prefix}.required_input.source_scope.channels must match the approved public source allowlist"
            )
        content_policy = require_object(
            source_scope.get("content_policy"),
            f"{prefix}.required_input.source_scope.content_policy",
        )
        if content_policy != APPROVED_SOURCE_CONTENT_POLICY:
            raise ReviewValidationError(
                f"{prefix}.required_input.source_scope.content_policy must preserve the approved privacy controls"
            )
        provenance_fields = source_scope.get("required_provenance_fields")
        if (
            not isinstance(provenance_fields, list)
            or any(
                not isinstance(item, str) or not item.strip()
                for item in provenance_fields
            )
            or len(set(provenance_fields)) != len(provenance_fields)
            or set(provenance_fields) != REQUIRED_SOURCE_PROVENANCE_FIELDS
        ):
            raise ReviewValidationError(
                f"{prefix}.required_input.source_scope.required_provenance_fields must preserve URL/date/brand/model traceability"
            )
        require_string(
            source_scope.get("approved_by"),
            f"{prefix}.required_input.source_scope.approved_by",
        )
        require_iso_date(
            source_scope.get("approved_on"),
            f"{prefix}.required_input.source_scope.approved_on",
        )
        sampling_quota = require_object(
            required_input.get("sampling_quota"),
            f"{prefix}.required_input.sampling_quota",
        )
        if sampling_quota.get("status") != "approved":
            raise ReviewValidationError(
                f"{prefix}.required_input.sampling_quota.status must be approved"
            )
        if sampling_quota.get("record_unit") != "deidentified_text_record":
            raise ReviewValidationError(
                f"{prefix}.required_input.sampling_quota.record_unit is invalid"
            )
        quota_brands = sampling_quota.get("brands")
        if (
            not isinstance(quota_brands, list)
            or not quota_brands
            or any(
                not isinstance(item, str) or not item.strip()
                for item in quota_brands
            )
            or len(set(quota_brands)) != len(quota_brands)
        ):
            raise ReviewValidationError(
                f"{prefix}.required_input.sampling_quota.brands must contain unique names"
            )
        quota_channels = sampling_quota.get("channels")
        if (
            not isinstance(quota_channels, list)
            or any(
                not isinstance(item, str) or not item.strip()
                for item in quota_channels
            )
            or len(set(quota_channels)) != len(quota_channels)
            or quota_channels != source_channels
        ):
            raise ReviewValidationError(
                f"{prefix}.required_input.sampling_quota.channels must match the approved source channels"
            )
        records_per_brand_channel = require_positive_int(
            sampling_quota.get("records_per_brand_channel"),
            f"{prefix}.required_input.sampling_quota.records_per_brand_channel",
        )
        target_record_count = require_positive_int(
            sampling_quota.get("target_record_count"),
            f"{prefix}.required_input.sampling_quota.target_record_count",
        )
        max_record_count = require_positive_int(
            sampling_quota.get("max_record_count"),
            f"{prefix}.required_input.sampling_quota.max_record_count",
        )
        quota_cell_count = len(quota_brands) * len(quota_channels)
        if (
            records_per_brand_channel != 10
            or quota_cell_count != 12
            or target_record_count
            != quota_cell_count * records_per_brand_channel
            or max_record_count != target_record_count
            or target_record_count != 120
        ):
            raise ReviewValidationError(
                f"{prefix}.required_input.sampling_quota must preserve the approved 4x3x10=120 balance and cap"
            )
        if (
            sampling_quota.get("use_scope")
            != "s2_qualitative_execution_evaluation_only"
            or sampling_quota.get("statistical_representativeness") is not False
        ):
            raise ReviewValidationError(
                f"{prefix}.required_input.sampling_quota must remain qualitative and non-representative"
            )
        prohibited_inferences = sampling_quota.get("prohibited_inferences")
        if (
            not isinstance(prohibited_inferences, list)
            or any(
                not isinstance(item, str) or not item.strip()
                for item in prohibited_inferences
            )
            or len(set(prohibited_inferences)) != len(prohibited_inferences)
            or set(prohibited_inferences)
            != APPROVED_QUALITATIVE_PROHIBITED_INFERENCES
        ):
            raise ReviewValidationError(
                f"{prefix}.required_input.sampling_quota.prohibited_inferences must block market-share and issue-prevalence claims"
            )
        require_string(
            sampling_quota.get("approved_by"),
            f"{prefix}.required_input.sampling_quota.approved_by",
        )
        require_iso_date(
            sampling_quota.get("approved_on"),
            f"{prefix}.required_input.sampling_quota.approved_on",
        )
        segments = required_input.get("required_feedback_segments")
        if (
            not isinstance(segments, list)
            or not segments
            or any(not isinstance(item, str) or not item.strip() for item in segments)
            or len(set(segments)) != len(segments)
        ):
            raise ReviewValidationError(
                f"{prefix}.required_input.required_feedback_segments must contain unique strings"
            )
        subject = require_object(intake.get("subject"), f"{prefix}.subject")
        focal_brand = require_string(
            subject.get("focal_brand"), f"{prefix}.subject.focal_brand"
        )
        product_category = require_string(
            subject.get("product_category"),
            f"{prefix}.subject.product_category",
        )
        require_string(subject.get("selected_by"), f"{prefix}.subject.selected_by")
        require_iso_date(subject.get("selected_on"), f"{prefix}.subject.selected_on")
        comparison_scope = require_object(
            subject.get("comparison_scope"),
            f"{prefix}.subject.comparison_scope",
        )
        comparison_status = comparison_scope.get("status")
        if comparison_status not in {"pending", "approved"}:
            raise ReviewValidationError(
                f"{prefix}.subject.comparison_scope.status is invalid"
            )
        comparison_brands = comparison_scope.get("brands")
        if (
            not isinstance(comparison_brands, list)
            or any(
                not isinstance(item, str) or not item.strip()
                for item in comparison_brands
            )
            or len(set(comparison_brands)) != len(comparison_brands)
            or any(item.casefold() == focal_brand.casefold() for item in comparison_brands)
        ):
            raise ReviewValidationError(
                f"{prefix}.subject.comparison_scope.brands must contain unique competitor names"
            )
        if comparison_status == "pending" and comparison_brands:
            raise ReviewValidationError(
                f"{prefix}.subject.comparison_scope cannot list brands before approval"
            )
        if comparison_status == "approved":
            if len(comparison_brands) < required_input["min_competing_brands"]:
                raise ReviewValidationError(
                    f"{prefix}.subject.comparison_scope does not meet min_competing_brands"
                )
            require_string(
                comparison_scope.get("approved_by"),
                f"{prefix}.subject.comparison_scope.approved_by",
            )
            require_iso_date(
                comparison_scope.get("approved_on"),
                f"{prefix}.subject.comparison_scope.approved_on",
            )
        matching_policy = require_object(
            subject.get("matching_policy"),
            f"{prefix}.subject.matching_policy",
        )
        if matching_policy.get("status") != "approved":
            raise ReviewValidationError(
                f"{prefix}.subject.matching_policy.status must be approved"
            )
        if matching_policy.get("same_product_form_required") is not True:
            raise ReviewValidationError(
                f"{prefix}.subject.matching_policy must require the same product form"
            )
        if matching_policy.get("comparable_price_band_required") is not True:
            raise ReviewValidationError(
                f"{prefix}.subject.matching_policy must require a comparable price band"
            )
        representative_models = require_object(
            matching_policy.get("representative_models_per_brand"),
            f"{prefix}.subject.matching_policy.representative_models_per_brand",
        )
        min_models = require_positive_int(
            representative_models.get("min"),
            f"{prefix}.subject.matching_policy.representative_models_per_brand.min",
        )
        max_models = require_positive_int(
            representative_models.get("max"),
            f"{prefix}.subject.matching_policy.representative_models_per_brand.max",
        )
        if max_models < min_models:
            raise ReviewValidationError(
                f"{prefix}.subject.matching_policy representative model range is invalid"
            )
        require_string(
            matching_policy.get("approved_by"),
            f"{prefix}.subject.matching_policy.approved_by",
        )
        require_iso_date(
            matching_policy.get("approved_on"),
            f"{prefix}.subject.matching_policy.approved_on",
        )
        product_form_scope = require_object(
            subject.get("product_form_scope"),
            f"{prefix}.subject.product_form_scope",
        )
        if product_form_scope.get("status") != "approved":
            raise ReviewValidationError(
                f"{prefix}.subject.product_form_scope.status must be approved"
            )
        product_form_code = require_string(
            product_form_scope.get("form_code"),
            f"{prefix}.subject.product_form_scope.form_code",
        )
        product_form_display_name = require_string(
            product_form_scope.get("display_name_zh"),
            f"{prefix}.subject.product_form_scope.display_name_zh",
        )
        product_form_attributes = require_object(
            product_form_scope.get("required_attributes"),
            f"{prefix}.subject.product_form_scope.required_attributes",
        )
        required_boolean_attributes = {
            "single_motor_or_hub",
            "tubing_connected",
            "in_bra_collection_cups",
            "hands_free",
            "electric",
        }
        if any(
            product_form_attributes.get(field) is not True
            for field in required_boolean_attributes
        ):
            raise ReviewValidationError(
                f"{prefix}.subject.product_form_scope must preserve the approved product-form attributes"
            )
        if product_form_attributes.get("collection_cup_count") != 2:
            raise ReviewValidationError(
                f"{prefix}.subject.product_form_scope.collection_cup_count must be 2"
            )
        variation_dimensions = product_form_scope.get(
            "allowed_variation_dimensions"
        )
        if (
            not isinstance(variation_dimensions, list)
            or any(
                not isinstance(item, str) or not item.strip()
                for item in variation_dimensions
            )
            or len(set(variation_dimensions)) != len(variation_dimensions)
            or "motor_or_hub_placement" not in variation_dimensions
        ):
            raise ReviewValidationError(
                f"{prefix}.subject.product_form_scope.allowed_variation_dimensions is invalid"
            )
        require_string(
            product_form_scope.get("approved_by"),
            f"{prefix}.subject.product_form_scope.approved_by",
        )
        require_iso_date(
            product_form_scope.get("approved_on"),
            f"{prefix}.subject.product_form_scope.approved_on",
        )

        price_band_scope = require_object(
            subject.get("price_band_scope"),
            f"{prefix}.subject.price_band_scope",
        )
        price_band_status = price_band_scope.get("status")
        if price_band_status not in {"pending", "approved"}:
            raise ReviewValidationError(
                f"{prefix}.subject.price_band_scope.status is invalid"
            )
        price_band: dict[str, Any] | None = None
        scalar_price_fields = (
            "currency",
            "min",
            "max",
            "market",
            "kit_scope",
            "basis",
            "tax_basis",
            "approved_by",
            "approved_on",
        )
        excluded_price_types = price_band_scope.get("excluded_price_types")
        if price_band_status == "pending":
            has_pending_exclusions = (
                excluded_price_types is not None and excluded_price_types != []
            )
            if any(
                price_band_scope.get(field) is not None
                for field in scalar_price_fields
            ) or has_pending_exclusions:
                raise ReviewValidationError(
                    f"{prefix}.subject.price_band_scope cannot contain values before approval"
                )
        else:
            currency = require_string(
                price_band_scope.get("currency"),
                f"{prefix}.subject.price_band_scope.currency",
            )
            minimum = require_number(
                price_band_scope.get("min"),
                f"{prefix}.subject.price_band_scope.min",
            )
            maximum = require_number(
                price_band_scope.get("max"),
                f"{prefix}.subject.price_band_scope.max",
            )
            if minimum <= 0 or maximum < minimum:
                raise ReviewValidationError(
                    f"{prefix}.subject.price_band_scope range is invalid"
                )
            market = require_string(
                price_band_scope.get("market"),
                f"{prefix}.subject.price_band_scope.market",
            )
            kit_scope = require_string(
                price_band_scope.get("kit_scope"),
                f"{prefix}.subject.price_band_scope.kit_scope",
            )
            basis = require_string(
                price_band_scope.get("basis"),
                f"{prefix}.subject.price_band_scope.basis",
            )
            tax_basis = require_string(
                price_band_scope.get("tax_basis"),
                f"{prefix}.subject.price_band_scope.tax_basis",
            )
            if (
                not isinstance(excluded_price_types, list)
                or any(
                    not isinstance(item, str) or not item.strip()
                    for item in excluded_price_types
                )
                or len(set(excluded_price_types)) != len(excluded_price_types)
                or set(excluded_price_types)
                != {"temporary_promotions", "insurance_pricing", "bundles"}
            ):
                raise ReviewValidationError(
                    f"{prefix}.subject.price_band_scope.excluded_price_types is invalid"
                )
            require_string(
                price_band_scope.get("approved_by"),
                f"{prefix}.subject.price_band_scope.approved_by",
            )
            require_iso_date(
                price_band_scope.get("approved_on"),
                f"{prefix}.subject.price_band_scope.approved_on",
            )
            price_band = {
                "currency": currency,
                "min": minimum,
                "max": maximum,
                "market": market,
                "kit_scope": kit_scope,
                "basis": basis,
                "tax_basis": tax_basis,
                "excluded_price_types": excluded_price_types,
            }

        model_scope = require_object(
            subject.get("model_scope"), f"{prefix}.subject.model_scope"
        )
        model_scope_status = model_scope.get("status")
        if model_scope_status not in {"pending", "approved"}:
            raise ReviewValidationError(
                f"{prefix}.subject.model_scope.status is invalid"
            )
        models_by_brand = model_scope.get("models_by_brand")
        if not isinstance(models_by_brand, dict):
            raise ReviewValidationError(
                f"{prefix}.subject.model_scope.models_by_brand must be an object"
            )
        if model_scope_status == "pending":
            if models_by_brand:
                raise ReviewValidationError(
                    f"{prefix}.subject.model_scope cannot list models before approval"
                )
        else:
            if price_band_status != "approved":
                raise ReviewValidationError(
                    f"{prefix}.subject.model_scope requires an approved price band"
                )
            expected_brands = {focal_brand, *comparison_brands}
            if set(models_by_brand) != expected_brands:
                raise ReviewValidationError(
                    f"{prefix}.subject.model_scope must cover every approved brand"
                )
            for brand, raw_models in models_by_brand.items():
                if (
                    not isinstance(raw_models, list)
                    or any(
                        not isinstance(item, str) or not item.strip()
                        for item in raw_models
                    )
                    or len(set(raw_models)) != len(raw_models)
                    or not min_models <= len(raw_models) <= max_models
                ):
                    raise ReviewValidationError(
                        f"{prefix}.subject.model_scope.models_by_brand.{brand} is invalid"
                    )
            require_string(
                model_scope.get("approved_by"),
                f"{prefix}.subject.model_scope.approved_by",
            )
            require_iso_date(
                model_scope.get("approved_on"),
                f"{prefix}.subject.model_scope.approved_on",
            )
        expected_quota_brands = {focal_brand, *comparison_brands}
        if set(quota_brands) != expected_quota_brands:
            raise ReviewValidationError(
                f"{prefix}.required_input.sampling_quota.brands must cover every approved brand"
            )
        platform_source_allowlist, platform_source_allowlist_ready = (
            validate_platform_source_allowlist(
                repo_root,
                required_input,
                prefix,
                models_by_brand,
                source_channels,
            )
        )
        platform_policy_boundary, platform_policy_boundary_ready = (
            validate_platform_policy_boundary_review(
                repo_root,
                required_input,
                prefix,
                platform_source_allowlist,
            )
        )
        acquisition_route_decision, acquisition_route_decision_ready = (
            validate_acquisition_route_decision(
                repo_root,
                required_input,
                prefix,
                platform_source_allowlist,
                platform_policy_boundary,
            )
        )
        authorization_packet_preparation, authorization_packet_preparation_ready = (
            validate_authorization_packet_preparation(
                repo_root,
                required_input,
                prefix,
                acquisition_route_decision,
            )
        )
        normalized.append(
            {
                "skill": skill,
                "status": "awaiting_reviewed_real_input",
                "direction": direction,
                "evidence_grade": "LO-S-synthetic",
                "source_scope_status": "approved",
                "source_scope": {
                    "access_mode": "public_readonly",
                    "channels": source_channels,
                    "content_policy": content_policy,
                    "required_provenance_fields": provenance_fields,
                },
                "sampling_quota_status": "approved",
                "sampling_quota": {
                    "record_unit": "deidentified_text_record",
                    "brands": quota_brands,
                    "channels": quota_channels,
                    "records_per_brand_channel": records_per_brand_channel,
                    "cell_count": quota_cell_count,
                    "target_record_count": target_record_count,
                    "max_record_count": max_record_count,
                    "use_scope": "s2_qualitative_execution_evaluation_only",
                    "statistical_representativeness": False,
                    "prohibited_inferences": prohibited_inferences,
                },
                "focal_brand": focal_brand,
                "product_category": product_category,
                "comparison_scope_status": comparison_status,
                "comparison_brands": comparison_brands,
                "matching_policy_status": "approved",
                "representative_models_per_brand": {
                    "min": min_models,
                    "max": max_models,
                },
                "product_form_scope_status": "approved",
                "product_form": {
                    "code": product_form_code,
                    "display_name_zh": product_form_display_name,
                    "required_attributes": product_form_attributes,
                    "allowed_variation_dimensions": variation_dimensions,
                },
                "price_band_scope_status": price_band_status,
                "price_band": price_band,
                "model_scope_status": model_scope_status,
                "models_by_brand": models_by_brand,
                "platform_source_allowlist_status": platform_source_allowlist[
                    "status"
                ],
                "platform_source_allowlist_ready": platform_source_allowlist_ready,
                "platform_source_allowlist": platform_source_allowlist,
                "platform_policy_boundary_status": platform_policy_boundary[
                    "status"
                ],
                "platform_policy_boundary_ready": platform_policy_boundary_ready,
                "platform_policy_boundary": platform_policy_boundary,
                "acquisition_route_decision_status": acquisition_route_decision[
                    "status"
                ],
                "acquisition_route_decision_ready": acquisition_route_decision_ready,
                "acquisition_route_decision": acquisition_route_decision,
                "authorization_packet_preparation_status": authorization_packet_preparation[
                    "status"
                ],
                "authorization_packet_preparation_ready": authorization_packet_preparation_ready,
                "authorization_packet_preparation": authorization_packet_preparation,
            }
        )
    return normalized


def evaluate_review_readiness(
    repo_root: Path,
    manifest: dict[str, Any] | None = None,
) -> dict[str, Any]:
    repo_root = repo_root.resolve()
    manifest_path = repo_root / REVIEW_BENCHMARK_RELATIVE_PATH
    manifest_from_repository = manifest is None
    if manifest is None:
        manifest = load_yaml(manifest_path)

    if manifest.get("schema_version") != "1.0.0":
        raise ReviewValidationError("schema_version must be 1.0.0")
    if manifest.get("status") not in MANIFEST_STATUSES:
        raise ReviewValidationError("manifest status is invalid")
    if manifest.get("evidence_grade") != "L1-user-provided-or-readonly":
        raise ReviewValidationError("manifest evidence_grade is invalid")
    if manifest.get("runtime_stage") != "candidate":
        raise ReviewValidationError("runtime_stage must stay candidate")

    design = require_object(manifest.get("comparison_design"), "comparison_design")
    if design.get("design") != "paired_same_model_same_input" or not all(
        design.get(field) is True
        for field in (
            "same_provider_required",
            "same_model_required",
            "same_parameters_required",
            "blind_human_review_required",
        )
    ):
        raise ReviewValidationError("comparison_design must preserve paired blind controls")

    source_path = repo_root / DISCOVERY_BENCHMARK_RELATIVE_PATH
    discovery = load_yaml(source_path)
    discovery_pilot = require_object(discovery.get("pilot"), "discovery benchmark pilot")
    discovery_pilot_skills = discovery_pilot.get("primary_skills")
    manifest_pilot_skills = manifest.get("pilot_skills")
    if (
        not isinstance(discovery_pilot_skills, list)
        or not isinstance(manifest_pilot_skills, list)
        or manifest_pilot_skills != discovery_pilot_skills
    ):
        raise ReviewValidationError(
            "pilot_skills must match the active discovery benchmark"
        )
    discovery_cases = discovery.get("cases")
    if not isinstance(discovery_cases, list):
        raise ReviewValidationError("discovery benchmark cases must be an array")
    source_cases = {
        str(case.get("id")): case for case in discovery_cases if isinstance(case, dict)
    }
    cases = manifest.get("cases")
    if not isinstance(cases, list) or not cases:
        raise ReviewValidationError("cases must contain at least one reviewed real input")

    blockers, approvals_ready = approval_blockers(manifest, len(cases))
    prompt_policy = require_object(manifest.get("prompt_policy"), "prompt_policy")
    authorization = require_object(
        manifest.get("provider_authorization"), "provider_authorization"
    )
    completed_arms = 0
    completed_reviews = 0
    reviewed_source_ids: list[str] = []
    covered_skills: set[str] = set()
    seen_ids: set[str] = set()
    seen_source_ids: set[str] = set()
    prompt_contracts: dict[str, dict[str, str]] = {}

    for index, raw_case in enumerate(cases):
        case = require_object(raw_case, f"cases[{index}]")
        case_id = require_string(case.get("id"), f"cases[{index}].id")
        if case_id in seen_ids:
            raise ReviewValidationError(f"duplicate review case id: {case_id}")
        seen_ids.add(case_id)
        skill = require_string(case.get("skill"), f"cases[{index}].skill")
        skill_path = repo_root / "skills" / skill / "SKILL.md"
        if not skill_path.is_file():
            raise ReviewValidationError(f"cases[{index}].skill does not exist")
        skill_digest = require_string(
            case.get("skill_md_sha256"), f"cases[{index}].skill_md_sha256"
        )
        if sha256_file(skill_path) != skill_digest:
            raise ReviewValidationError(f"cases[{index}].skill_md_sha256 is stale")

        source = require_object(case.get("source"), f"cases[{index}].source")
        if source.get("benchmark") != str(DISCOVERY_BENCHMARK_RELATIVE_PATH):
            raise ReviewValidationError(f"cases[{index}].source.benchmark is invalid")
        if source.get("benchmark_sha256") != sha256_file(source_path):
            raise ReviewValidationError("source benchmark digest mismatch")
        source_case_id = require_string(
            source.get("case_id"), f"cases[{index}].source.case_id"
        )
        if source_case_id in seen_source_ids:
            raise ReviewValidationError(
                f"duplicate source case id in execution review: {source_case_id}"
            )
        seen_source_ids.add(source_case_id)
        source_case = source_cases.get(source_case_id)
        if source_case is None:
            raise ReviewValidationError(f"cases[{index}].source.case_id is unknown")
        query = require_string(source_case.get("query"), f"source case {source_case_id}.query")
        if source.get("query_sha256") != sha256_text(query):
            raise ReviewValidationError(f"cases[{index}].source.query_sha256 is stale")
        if source_case.get("source_type") not in REVIEWED_SOURCE_TYPES:
            raise ReviewValidationError(f"source case {source_case_id} is not real input")
        if source_case.get("redaction_status") != "reviewed" or source_case.get(
            "label_status"
        ) != "reviewed":
            raise ReviewValidationError(f"source case {source_case_id} is not reviewed")
        require_string(
            source_case.get("reviewed_by"), f"source case {source_case_id}.reviewed_by"
        )
        require_iso_date(
            source_case.get("reviewed_on"), f"source case {source_case_id}.reviewed_on"
        )
        if source.get("source_type") != source_case.get("source_type"):
            raise ReviewValidationError(f"cases[{index}].source.source_type mismatch")
        if source.get("redaction_status") != "reviewed" or source.get(
            "label_status"
        ) != "reviewed":
            raise ReviewValidationError(f"cases[{index}].source review state mismatch")
        if source_case.get("expected_skills") != [skill]:
            raise ReviewValidationError(f"source case {source_case_id} Skill mismatch")
        reviewed_source_ids.append(source_case_id)
        covered_skills.add(skill)
        task_instruction = require_string(
            case.get("task_instruction"), f"cases[{index}].task_instruction"
        )
        case_prompt_contracts = {
            arm_name: prompt_contract_digest(
                prompt_policy,
                task_instruction,
                str(source["query_sha256"]),
                skill_digest,
                arm_name,
            )
            for arm_name in ARM_MODES
        }
        prompt_contracts[case_id] = case_prompt_contracts

        execution = require_object(case.get("execution"), f"cases[{index}].execution")
        arms = require_object(execution.get("arms"), f"cases[{index}].execution.arms")
        if set(arms) != set(ARM_MODES):
            raise ReviewValidationError(f"cases[{index}] must contain exactly two arms")
        for arm_name, expected_mode in ARM_MODES.items():
            arm = require_object(arms[arm_name], f"cases[{index}].execution.arms.{arm_name}")
            if arm.get("mode") != expected_mode:
                raise ReviewValidationError(f"cases[{index}].execution.arms.{arm_name}.mode mismatch")
            status = arm.get("status")
            if status not in ARM_STATUSES:
                raise ReviewValidationError(f"cases[{index}].execution.arms.{arm_name}.status invalid")
            prefix = f"cases[{index}].execution.arms.{arm_name}"
            if status == "completed":
                artifact_path = require_current_artifact(
                    repo_root, arm, prefix, "output_artifact", "output_sha256"
                )
                validate_execution_artifact(
                    artifact_path,
                    case_id,
                    arm_name,
                    str(source["query_sha256"]),
                    skill_digest,
                    case_prompt_contracts[arm_name],
                    str(prompt_policy["response_format"]),
                    authorization,
                )
                completed_arms += 1
            elif arm.get("output_artifact") is not None or arm.get("output_sha256") is not None:
                raise ReviewValidationError(f"{prefix} cannot reference output before completion")

        review = require_object(case.get("human_review"), f"cases[{index}].human_review")
        review_status = review.get("status")
        if review_status not in {"pending", "completed"}:
            raise ReviewValidationError(f"cases[{index}].human_review.status invalid")
        if review_status == "completed":
            require_string(review.get("reviewed_by"), f"cases[{index}].human_review.reviewed_by")
            require_iso_date(
                review.get("reviewed_on"), f"cases[{index}].human_review.reviewed_on"
            )
            review_path = require_current_artifact(
                repo_root,
                review,
                f"cases[{index}].human_review",
                "review_artifact",
                "review_sha256",
            )
            validate_human_review_artifact(review_path, case_id)
            completed_reviews += 1
        elif review.get("review_artifact") is not None or review.get("review_sha256") is not None:
            raise ReviewValidationError(
                f"cases[{index}].human_review cannot reference artifact before completion"
            )

    required_arms = len(cases) * len(ARM_MODES)
    planned_case_intakes = validate_planned_case_intakes(
        repo_root,
        manifest,
        [str(item) for item in manifest_pilot_skills],
        covered_skills,
    )
    platform_source_allowlists_ready = all(
        item["platform_source_allowlist_ready"]
        for item in planned_case_intakes
    )
    platform_source_allowlist_statuses = {
        item["platform_source_allowlist_status"] for item in planned_case_intakes
    }
    platform_policy_boundaries_ready = all(
        item["platform_policy_boundary_ready"] for item in planned_case_intakes
    )
    platform_policy_boundary_statuses = {
        item["platform_policy_boundary_status"] for item in planned_case_intakes
    }
    acquisition_route_decisions_ready = all(
        item["acquisition_route_decision_ready"] for item in planned_case_intakes
    )
    acquisition_route_decision_statuses = {
        item["acquisition_route_decision_status"] for item in planned_case_intakes
    }
    authorization_packet_preparations_ready = all(
        item["authorization_packet_preparation_ready"]
        for item in planned_case_intakes
    )
    authorization_packet_preparation_statuses = {
        item["authorization_packet_preparation_status"]
        for item in planned_case_intakes
    }
    authorization_packet_content_approvals_ready = all(
        item["authorization_packet_preparation"].get("packet_content_approved")
        is True
        for item in planned_case_intakes
    )
    youtube_applicant_entity_type_confirmations_ready = all(
        item["authorization_packet_preparation"].get(
            "youtube_applicant_entity_type"
        )
        == "organization"
        and item["authorization_packet_preparation"].get(
            "youtube_applicant_identity_name_recorded"
        )
        is False
        for item in planned_case_intakes
    )
    youtube_applicant_country_or_region_confirmations_ready = all(
        item["authorization_packet_preparation"].get(
            "youtube_applicant_country_or_region"
        )
        == "美国"
        and item["authorization_packet_preparation"].get(
            "youtube_applicant_country_or_region_recorded"
        )
        is True
        and item["authorization_packet_preparation"].get(
            "youtube_applicant_identity_name_recorded"
        )
        is False
        for item in planned_case_intakes
    )
    if not platform_source_allowlists_ready:
        if "proposed" in platform_source_allowlist_statuses:
            blocker_code = "platform_source_allowlist_unapproved"
            blocker_message = "The metadata-validated platform source allowlist remains proposed and does not authorize collection."
        else:
            blocker_code = "platform_source_availability_incomplete"
            blocker_message = "The approved source decision remains partial/no-go and is not ready for sampling."
        blockers.append(
            {
                "code": blocker_code,
                "message": blocker_message,
            }
        )
    if not platform_policy_boundaries_ready:
        blockers.append(
            {
                "code": "platform_policy_boundary_no_go",
                "message": "Official policy review found no currently authorized Agent collection route; conditional APIs require separate platform permission and controls.",
            }
        )
    if not acquisition_route_decisions_ready:
        blockers.append(
            {
                "code": "acquisition_route_decision_incomplete",
                "message": "The acquisition-route decision is incomplete; no external request or collection is authorized.",
            }
        )
    if not authorization_packet_preparations_ready:
        blockers.append(
            {
                "code": "authorization_packet_preparation_incomplete",
                "message": "Route-specific authorization packets are incomplete; no external request or collection is authorized.",
            }
        )
    uncovered_skills = sorted(
        set(str(item) for item in manifest_pilot_skills) - covered_skills
    )
    if uncovered_skills:
        blockers.append(
            {
                "code": "pilot_skill_coverage_incomplete",
                "message": "Reviewed real inputs do not cover every VOC pilot Skill.",
            }
        )
    if completed_arms != required_arms:
        blockers.append(
            {
                "code": "paired_execution_missing",
                "message": "Both same-model arms do not have current execution artifacts for every real case.",
            }
        )
    if completed_reviews != len(cases):
        blockers.append(
            {
                "code": "human_review_pending",
                "message": "Blind human review is incomplete for one or more paired cases.",
            }
        )

    decision = require_object(manifest.get("gate_decision"), "gate_decision")
    decision_status = decision.get("status")
    if decision_status not in {"pending", "passed", "failed"}:
        raise ReviewValidationError("gate_decision.status is invalid")
    if decision_status == "pending":
        blockers.append(
            {
                "code": "gate_decision_pending",
                "message": "Business owner has not recorded the reviewed paired-comparison decision.",
            }
        )
    elif decision_status == "failed":
        blockers.append(
            {
                "code": "gate_decision_failed",
                "message": "The reviewed paired comparison did not meet approved acceptance criteria.",
            }
        )
    if decision_status in {"passed", "failed"}:
        require_string(decision.get("approved_by"), "gate_decision.approved_by")
        require_iso_date(decision.get("approved_on"), "gate_decision.approved_on")
        require_string(decision.get("conclusion"), "gate_decision.conclusion")

    ready_for_execution = (
        approvals_ready
        and not uncovered_skills
        and platform_source_allowlists_ready
        and platform_policy_boundaries_ready
        and acquisition_route_decisions_ready
        and authorization_packet_preparations_ready
    )
    ready_for_gate = (
        approvals_ready
        and platform_source_allowlists_ready
        and platform_policy_boundaries_ready
        and acquisition_route_decisions_ready
        and authorization_packet_preparations_ready
        and completed_arms == required_arms
        and completed_reviews == len(cases)
        and decision_status == "passed"
    )
    derived_status = "awaiting_authorization"
    if ready_for_execution:
        derived_status = "awaiting_execution"
    if ready_for_execution and completed_arms == required_arms:
        derived_status = "awaiting_human_review"
    if decision_status in {"passed", "failed"}:
        if (
            not approvals_ready
            or not platform_source_allowlists_ready
            or not platform_policy_boundaries_ready
            or not acquisition_route_decisions_ready
            or not authorization_packet_preparations_ready
            or completed_arms != required_arms
            or completed_reviews != len(cases)
        ):
            raise ReviewValidationError("gate decision cannot precede approvals, execution, and review")
        derived_status = "complete"
    if manifest.get("status") != derived_status:
        raise ReviewValidationError(
            f"manifest status {manifest.get('status')} does not match derived status {derived_status}"
        )

    return {
        "schema_version": manifest["schema_version"],
        "status": manifest["status"],
        "evidence_grade": manifest["evidence_grade"],
        "runtime_stage": manifest["runtime_stage"],
        "benchmark": str(REVIEW_BENCHMARK_RELATIVE_PATH),
        "benchmark_sha256": (
            sha256_file(manifest_path)
            if manifest_from_repository and manifest_path.is_file()
            else None
        ),
        "reviewed_real_input_cases": len(cases),
        "source_case_ids": reviewed_source_ids,
        "covered_skills": sorted(covered_skills),
        "uncovered_skills": uncovered_skills,
        "planned_case_intakes": planned_case_intakes,
        "prompt_contract_sha256": prompt_contracts,
        "required_arms": required_arms,
        "completed_arms": completed_arms,
        "completed_human_reviews": completed_reviews,
        "platform_source_allowlists_ready": platform_source_allowlists_ready,
        "platform_policy_boundaries_ready": platform_policy_boundaries_ready,
        "acquisition_route_decisions_ready": acquisition_route_decisions_ready,
        "authorization_packet_preparations_ready": authorization_packet_preparations_ready,
        "authorization_packet_content_approvals_ready": authorization_packet_content_approvals_ready,
        "youtube_applicant_entity_type_confirmations_ready": youtube_applicant_entity_type_confirmations_ready,
        "youtube_applicant_country_or_region_confirmations_ready": youtube_applicant_country_or_region_confirmations_ready,
        "ready_for_execution": ready_for_execution,
        "ready_for_gate": ready_for_gate,
        "gate_decision_status": decision_status,
        "controls": {
            "sampling_plan": require_object(manifest["sampling_plan"], "sampling_plan").get("status"),
            "acceptance_criteria": require_object(
                manifest["acceptance_criteria"], "acceptance_criteria"
            ).get("status"),
            "prompt_policy": prompt_policy.get("status"),
            "provider_authorization": authorization.get("status"),
            "platform_source_allowlists": sorted(platform_source_allowlist_statuses),
            "platform_policy_boundaries": sorted(platform_policy_boundary_statuses),
            "acquisition_route_decisions": sorted(
                acquisition_route_decision_statuses
            ),
            "authorization_packet_preparations": sorted(
                authorization_packet_preparation_statuses
            ),
        },
        "blockers": blockers,
        "supported_claim": manifest.get("supported_claim"),
        "forbidden_claims": manifest.get("forbidden_claims", []),
    }


def main() -> int:
    parser = argparse.ArgumentParser(
        description="Validate reviewed real-task VOC execution gate readiness."
    )
    parser.add_argument(
        "--repo-root",
        type=Path,
        default=DEFAULT_REPO_ROOT,
        help="Repository root (default: inferred from script path)",
    )
    parser.add_argument(
        "--check",
        action="store_true",
        help="Print a concise valid-but-pending or complete readiness summary.",
    )
    parser.add_argument(
        "--require-complete",
        action="store_true",
        help="Exit non-zero unless the reviewed gate decision is passed.",
    )
    args = parser.parse_args()
    try:
        result = evaluate_review_readiness(args.repo_root)
    except (OSError, ReviewValidationError) as exc:
        sys.stderr.write(f"execution_review_error={exc}\n")
        return 1
    if args.check:
        print("review_manifest_valid=true")
        print(f"status={result['status']}")
        print(f"reviewed_real_input_cases={result['reviewed_real_input_cases']}")
        print(
            "planned_case_intake_skills="
            + ",".join(item["skill"] for item in result["planned_case_intakes"])
        )
        print(
            "platform_source_allowlists_ready="
            + str(result["platform_source_allowlists_ready"]).lower()
        )
        print(
            "platform_source_allowlist_statuses="
            + ",".join(result["controls"]["platform_source_allowlists"])
        )
        print(
            "platform_policy_boundaries_ready="
            + str(result["platform_policy_boundaries_ready"]).lower()
        )
        print(
            "platform_policy_boundary_statuses="
            + ",".join(result["controls"]["platform_policy_boundaries"])
        )
        print(
            "acquisition_route_decisions_ready="
            + str(result["acquisition_route_decisions_ready"]).lower()
        )
        print(
            "acquisition_route_decision_statuses="
            + ",".join(result["controls"]["acquisition_route_decisions"])
        )
        print(
            "authorization_packet_preparations_ready="
            + str(result["authorization_packet_preparations_ready"]).lower()
        )
        print(
            "authorization_packet_preparation_statuses="
            + ",".join(result["controls"]["authorization_packet_preparations"])
        )
        print(
            "authorization_packet_content_approvals_ready="
            + str(result["authorization_packet_content_approvals_ready"]).lower()
        )
        print(
            "youtube_applicant_entity_type_confirmations_ready="
            + str(
                result["youtube_applicant_entity_type_confirmations_ready"]
            ).lower()
        )
        print(
            "youtube_applicant_country_or_region_confirmations_ready="
            + str(
                result[
                    "youtube_applicant_country_or_region_confirmations_ready"
                ]
            ).lower()
        )
        print(f"ready_for_execution={str(result['ready_for_execution']).lower()}")
        print(f"ready_for_gate={str(result['ready_for_gate']).lower()}")
        print("blockers=" + ",".join(item["code"] for item in result["blockers"]))
    else:
        print(json.dumps(result, ensure_ascii=False, indent=2))
    if args.require_complete and result["ready_for_gate"] is not True:
        return 1
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
