"""Static and dry-render guard for sage.deliverable_view.v1 templates."""

from __future__ import annotations

import json
import re
from pathlib import Path
from typing import Any

from workflows_store._shared.cleanroom_scanner import scan_json_document
from workflows_store._shared.schema_202012 import (
    check_metaschema_202012, escape_json_pointer_token, parse_json_pointer,
    resolve_json_pointer, validate_instance_202012,
)

VIEW_SCHEMA_PATH = Path(__file__).resolve().parents[1] / "_schemas" / "deliverable_view.v1.schema.json"
ALLOWED_8_BLOCKS = frozenset({"verdict_banner", "kpi_strip", "data_table", "chart_spec", "action_board", "diff_panel", "evidence_passport", "file_downloads"})
ALLOWED_CHART_TYPES = frozenset({"bar", "waterfall", "line", "quadrant"})
_DECIMAL_KINDS = frozenset({"currency_decimal", "percent_decimal", "ratio_decimal"})
_BANNER_REQ = ("verdict_pointer", "headline_pointer")
_BANNER_OPT = ("status_tone_pointer", "severity_pointer")
_PASSPORT_PTRS = ("sample_size_pointer", "period_window_pointer", "methodology_pointer", "data_completeness_pointer", "abstention_boundaries_pointer", "content_digest_pointer")
_CONTAINER_SPECS: dict[str, tuple[str, tuple[str, ...], tuple[str, ...]]] = {
    "chart_spec": ("series_pointer", ("x_field_pointer", "y_field_pointer"), ("kind_field_pointer",)),
    "action_board": ("actions_pointer", ("priority_field_pointer", "summary_field_pointer", "owner_role_field_pointer"), ("impact_field_pointer",)),
    "diff_panel": ("pairs_pointer", ("label_field_pointer", "left_value_pointer", "right_value_pointer", "delta_value_pointer"), ()),
}
_ARRAY_IDX_RE = re.compile(r"^(?:0|[1-9][0-9]*)$")
_GUARD3_XSS_RE = re.compile(
    "(?:<\\s*/?\\s*(?:script|iframe|svg|img)\\b|dangerouslySetInnerHTML|innerHTML"
    "|javascript:|(?:linear|radial|conic)-gradient\\s*\\(|[\u200b-\u200f\u202a-\u202e\u2066-\u2069\ufeff])",
    re.IGNORECASE,
)
_GUARD3_URL_RE = re.compile(r"https?://", re.IGNORECASE)


def _deref(node: dict[str, Any], root: dict[str, Any], seen: frozenset[str] = frozenset()) -> dict[str, Any]:
    ref = node.get("$ref")
    if isinstance(ref, str) and ref.startswith("#/") and ref not in seen:
        ok, target = resolve_json_pointer(root, ref[1:])
        if ok and isinstance(target, dict):
            return {**_deref(target, root, seen | {ref}), **{k: v for k, v in node.items() if k != "$ref"}}
    return node


def _non_null_branches(node: dict[str, Any]) -> list[dict[str, Any]]:
    out: list[dict[str, Any]] = []
    for kw in ("allOf", "anyOf", "oneOf"):
        raw = node.get(kw)
        if isinstance(raw, list):
            out.extend(b for b in raw if isinstance(b, dict) and not (b.get("type") == "null" and len(b) == 1))
    return out


def _step_schema_token(schema_node: dict[str, Any], token: str, root: dict[str, Any]) -> dict[str, Any] | None:
    node = _deref(schema_node, root)
    props = node.get("properties")
    if isinstance(props, dict) and isinstance(props.get(token), dict):
        return _deref(props[token], root)
    if _ARRAY_IDX_RE.match(token):
        idx, prefix = int(token), node.get("prefixItems")
        if isinstance(prefix, list) and idx < len(prefix) and isinstance(prefix[idx], dict):
            return _deref(prefix[idx], root)
        if isinstance(node.get("items"), dict):
            return _deref(node["items"], root)
    for br in _non_null_branches(node):
        if (found := _step_schema_token(br, token, root)) is not None:
            return found
    return _deref(node["additionalProperties"], root) if isinstance(node.get("additionalProperties"), dict) else None


def resolve_pointer_in_output_schema(
    output_schema: dict[str, Any], pointer: str, *, root_schema: dict[str, Any] | None = None
) -> tuple[bool, dict[str, Any] | None, str]:
    """Statically resolve an RFC 6901 pointer against a Draft 2020-12 schema."""
    root = root_schema if root_schema is not None else output_schema
    try:
        tokens = parse_json_pointer(pointer)
    except ValueError as exc:
        return False, None, str(exc)
    cur = _deref(output_schema, root)
    for tok in tokens:
        if (nxt := _step_schema_token(cur, tok, root)) is None:
            return False, None, f"unresolved pointer {pointer!r} at token {tok!r}"
        cur = nxt
    return True, cur, ""


def _extract_array_item_schema(schema_node: dict[str, Any], root: dict[str, Any]) -> dict[str, Any] | None:
    node = _deref(schema_node, root)
    ntype = node.get("type")
    if (ntype == "array" or (isinstance(ntype, list) and "array" in ntype)) and isinstance(node.get("items"), dict):
        return _deref(node["items"], root)
    for br in _non_null_branches(node):
        if (item_s := _extract_array_item_schema(br, root)) is not None:
            return item_s
    return None


def _scan_guard3(node: Any, pointer: str, *, forbid_urls: bool, errors: list[str]) -> None:
    if isinstance(node, dict):
        for k, v in node.items():
            cptr = f"{pointer}/{escape_json_pointer_token(str(k))}"
            _scan_guard3(str(k), cptr, forbid_urls=forbid_urls, errors=errors)
            _scan_guard3(v, cptr, forbid_urls=forbid_urls, errors=errors)
    elif isinstance(node, list):
        for i, item in enumerate(node):
            _scan_guard3(item, f"{pointer}/{i}", forbid_urls=forbid_urls, errors=errors)
    elif isinstance(node, str):
        if m := _GUARD3_XSS_RE.search(node):
            errors.append(f"GUARD3_FORBIDDEN_TOKEN at {pointer or '/'}: {m.group(0)!r}")
        if forbid_urls and _GUARD3_URL_RE.search(node):
            errors.append(f"GUARD3_EXTERNAL_URL_FORBIDDEN at {pointer or '/'}")


def _iter_root_ptrs(blk: dict[str, Any], bctx: str) -> list[tuple[str, Any, str]]:
    bt = blk.get("block_type")
    if bt == "verdict_banner":
        return [(f"{bctx}.{k}", blk.get(k), "") for k in _BANNER_REQ + tuple(k for k in _BANNER_OPT if blk.get(k) is not None)]
    if bt == "kpi_strip":
        return [
            (f"{bctx}.items[{j}].{k}", it.get(k), m)
            for j, it in enumerate(blk.get("items", []))
            for k, m in (("value_pointer", "decimal" if it.get("format_kind") in _DECIMAL_KINDS else ""), ("currency_pointer", ""), ("delta_pointer", "no_float"))
            if k == "value_pointer" or it.get(k) is not None
        ]
    if bt == "chart_spec" and blk.get("currency_pointer") is not None:
        return [(f"{bctx}.currency_pointer", blk.get("currency_pointer"), "")]
    if bt == "evidence_passport":
        return [(f"{bctx}.{k}", blk.get(k), "") for k in _PASSPORT_PTRS]
    if bt == "file_downloads":
        return [(f"{bctx}.artifacts[{j}].filename_pointer", a.get("filename_pointer"), "") for j, a in enumerate(blk.get("artifacts", []))]
    return []


def _rel_specs(blk: dict[str, Any]) -> tuple[str, list[tuple[str, Any, str]]] | None:
    bt = blk.get("block_type")
    if bt == "data_table":
        return "rows_pointer", [(f"columns[{j}].{c.get('col_key')}", c.get("cell_pointer"), "decimal" if c.get("value_kind") in _DECIMAL_KINDS else "") for j, c in enumerate(blk.get("columns", []))]
    if bt in _CONTAINER_SPECS:
        arr_k, rel_req, rel_opt = _CONTAINER_SPECS[bt]
        keys = rel_req + tuple(k for k in rel_opt if blk.get(k) is not None)
        return arr_k, [(k, blk.get(k), "decimal" if (bt == "diff_panel" and k != "label_field_pointer") else ("no_float" if k in ("y_field_pointer", "impact_field_pointer") else "")) for k in keys]
    return None


def _check_ptr(schema: dict[str, Any], root: dict[str, Any], pointer: Any, ctx: str, errors: list[str]) -> dict[str, Any] | None:
    if not isinstance(pointer, str):
        errors.append(f"{ctx}: pointer must be str")
        return None
    ok, sub, reason = resolve_pointer_in_output_schema(schema, pointer, root_schema=root)
    if not ok or sub is None:
        errors.append(f"{ctx}: {reason}")
        return None
    return sub


def validate_deliverable_view(
    view_template: dict[str, Any], output_schema: dict[str, Any], *, view_schema_path: Path = VIEW_SCHEMA_PATH
) -> list[str]:
    """Enforce schema, GUARD-1..5, cleanroom, and static RFC 6901 pointer resolution."""
    errors = check_metaschema_202012(output_schema, label="output_schema")
    if not view_schema_path.is_file():
        return [f"Missing view schema: {view_schema_path}"]
    view_schema = json.loads(view_schema_path.read_text(encoding="utf-8"))
    errors.extend(validate_instance_202012(view_schema, view_template, label="view_template"))
    errors.extend(f"CLEANROOM({h['rule_id']}) at {h['pointer']}: {h['matched']!r}" for h in scan_json_document(view_template, file_role="view_template", doc_name="view_template.json"))
    _scan_guard3(view_template, "", forbid_urls=True, errors=errors)
    notices = view_template.get("constitutional_notices")
    for cond, msg in (
        (view_template.get("action_ceiling") not in ("WR-L0", "WR-L1"), "GUARD4_ACTION_CEILING_VIOLATION"),
        (view_template.get("external_write_authorized") is not False, "GUARD4_EXTERNAL_WRITE_FORBIDDEN"),
        (view_template.get("auto_create_matter_allowed") is not False, "GUARD5_AUTO_CREATE_MATTER_FORBIDDEN"),
        (not isinstance(notices, dict) or notices.get("matter_outcome_non_equivalence") is not True, "GUARD5_NON_EQUIVALENCE_REQUIRED"),
    ):
        if cond:
            errors.append(msg)
    if isinstance(fb := view_template.get("indeterminate_fallback"), dict):
        for k in ("when_verdict_pointer", "missing_fields_pointer"):
            _check_ptr(output_schema, output_schema, fb.get(k), f"indeterminate_fallback.{k}", errors)
    has_passport = False
    for idx, blk in enumerate(view_template.get("blocks", []) if isinstance(view_template.get("blocks"), list) else []):
        if not isinstance(blk, dict):
            continue
        bt, bctx = str(blk.get("block_type", "")), f"blocks[{idx}]({blk.get('block_type')})"
        if bt not in ALLOWED_8_BLOCKS:
            errors.append(f"{bctx}: UNKNOWN_BLOCK_TYPE")
            continue
        if bt == "chart_spec" and (blk.get("chart_type") not in ALLOWED_CHART_TYPES or blk.get("allow_gradients") is not False):
            errors.append(f"{bctx}: INVALID_CHART_TYPE_OR_GRADIENT")
        elif bt == "action_board" and (blk.get("action_mode") != "read_only_advisory" or blk.get("external_write_buttons_allowed") is not False):
            errors.append(f"{bctx}: GUARD4_ACTION_BOARD_READ_ONLY_REQUIRED")
        elif bt == "evidence_passport":
            has_passport = True
            if blk.get("dismissible") is not False:
                errors.append(f"{bctx}: EVIDENCE_PASSPORT_MUST_NOT_BE_DISMISSIBLE")
        for ctx, ptr, _ in _iter_root_ptrs(blk, bctx):
            _check_ptr(output_schema, output_schema, ptr, ctx, errors)
        if spec := _rel_specs(blk):
            arr_k, rel_fields = spec
            sub = _check_ptr(output_schema, output_schema, blk.get(arr_k), f"{bctx}.{arr_k}", errors)
            item_s = _extract_array_item_schema(sub, output_schema) if sub else None
            if sub and not item_s:
                errors.append(f"{bctx}.{arr_k}: POINTER_NOT_ARRAY")
            elif item_s:
                for fctx, rptr, _ in rel_fields:
                    _check_ptr(item_s, output_schema, rptr, f"{bctx}.{fctx}", errors)
    if not has_passport:
        errors.append("MISSING_EVIDENCE_PASSPORT")
    return errors


def _resolve_rt(doc: Any, ptr: Any, ctx: str, errors: list[str], mode: str = "") -> tuple[bool, Any]:
    if not isinstance(ptr, str):
        errors.append(f"{ctx}: pointer must be str")
        return False, None
    ok, val = resolve_json_pointer(doc, ptr)
    if not ok:
        errors.append(f"{ctx}: unresolved runtime pointer {ptr!r}")
    elif isinstance(val, float) and mode in ("decimal", "no_float"):
        errors.append(f"{ctx}: FLOAT_PRECISION_FORBIDDEN ({val!r})")
    elif mode == "decimal" and not isinstance(val, str):
        errors.append(f"{ctx}: expected decimal str, got {type(val).__name__}")
    return ok, val


def dry_render_deliverable_view(view_template: dict[str, Any], sample_output: dict[str, Any]) -> list[str]:
    """Dry-render view_template against sample_output checking pointers, types, and abstention."""
    errors = [f"CLEANROOM({h['rule_id']}) at {h['pointer']}: {h['matched']!r}" for h in scan_json_document(sample_output, file_role="sample_output", doc_name="sample_output")]
    _scan_guard3(sample_output, "", forbid_urls=False, errors=errors)
    fb = view_template.get("indeterminate_fallback", {})
    ok_v, verdict = _resolve_rt(sample_output, fb.get("when_verdict_pointer", "/verdict"), "indeterminate_fallback.when_verdict_pointer", errors)
    if not ok_v:
        return errors
    blocks = view_template.get("blocks", [])
    if verdict == "INDETERMINATE_MISSING_INPUT":
        ok_m, mf = _resolve_rt(sample_output, fb.get("missing_fields_pointer", "/missing_fields"), "indeterminate_fallback.missing_fields_pointer", errors)
        if ok_m and (not isinstance(mf, list) or not mf):
            errors.append("INDETERMINATE_MISSING_FIELDS_EMPTY")
        if sample_output.get("deterministic_outputs") is not None:
            errors.append("ABSTAIN_INVARIANT_VIOLATION: deterministic_outputs must be null")
        for idx, blk in enumerate(blocks):
            if blk.get("block_type") in ("verdict_banner", "evidence_passport"):
                for ctx, ptr, _ in _iter_root_ptrs(blk, f"blocks[{idx}]"):
                    _resolve_rt(sample_output, ptr, ctx, errors)
        return errors
    for idx, blk in enumerate(blocks):
        bctx = f"blocks[{idx}]({blk.get('block_type')})"
        for ctx, ptr, mode in _iter_root_ptrs(blk, bctx):
            _resolve_rt(sample_output, ptr, ctx, errors, mode)
        if spec := _rel_specs(blk):
            arr_k, rel_fields = spec
            ok, rows = _resolve_rt(sample_output, blk.get(arr_k), f"{bctx}.{arr_k}", errors)
            for r_i, row in enumerate(rows if ok and isinstance(rows, list) else []):
                for fctx, rptr, mode in rel_fields:
                    _resolve_rt(row, rptr, f"{bctx}[{r_i}].{fctx}", errors, mode)
    return errors
