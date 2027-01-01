"""Shared validation, cleanroom scanning, view guard, and GT smoke utilities."""

from __future__ import annotations

from workflows_store._shared.cleanroom_scanner import (
    CROSS_BORDER_CLEANROOM_RULES,
    D04_05_MIRROR_PATH,
    load_d04_05_rules,
    scan_json_document,
    verify_d04_05_mirror_self_test,
)
from workflows_store._shared.deliverable_view_guard import (
    ALLOWED_8_BLOCKS,
    ALLOWED_CHART_TYPES,
    VIEW_SCHEMA_PATH,
    dry_render_deliverable_view,
    resolve_pointer_in_output_schema,
    validate_deliverable_view,
)
from workflows_store._shared.gt_smoke_runner import run_gt_smoke
from workflows_store._shared.schema_202012 import (
    DRAFT_2020_12_URI,
    OFFLINE_REGISTRY,
    check_metaschema_202012,
    parse_json_pointer,
    resolve_json_pointer,
    scan_forbidden_remote_refs,
    validate_instance_202012,
)

__all__ = [
    "ALLOWED_8_BLOCKS", "ALLOWED_CHART_TYPES", "CROSS_BORDER_CLEANROOM_RULES",
    "D04_05_MIRROR_PATH", "DRAFT_2020_12_URI", "OFFLINE_REGISTRY",
    "VIEW_SCHEMA_PATH", "check_metaschema_202012", "dry_render_deliverable_view",
    "load_d04_05_rules", "parse_json_pointer", "resolve_json_pointer",
    "resolve_pointer_in_output_schema", "run_gt_smoke", "scan_forbidden_remote_refs",
    "scan_json_document", "validate_deliverable_view", "validate_instance_202012",
    "verify_d04_05_mirror_self_test",
]
