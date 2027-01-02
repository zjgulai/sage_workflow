"""Offline deterministic Golden-Eval smoke runner for workflow packs."""

from __future__ import annotations

import json
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from pathlib import Path
from typing import Any

from workflows_store._shared.cleanroom_scanner import scan_json_document
from workflows_store._shared.deliverable_view_guard import dry_render_deliverable_view
from workflows_store._shared.gt_domain_assertions import verify_domain_positive_math
from workflows_store._shared.gt_growth_merch_assertions import (
    WF3_GROWTH_MERCH_SLUGS,
    verify_growth_merch_positive_math,
)
from workflows_store._shared.gt_sourcing_3pl_assertions import (
    WF4_SOURCING_3PL_SLUGS,
    verify_sourcing_3pl_positive_math,
)
from workflows_store._shared.gt_risk_omni_assertions import (
    WF5_RISK_OMNI_SLUGS,
    verify_risk_omni_positive_math,
)
from workflows_store._shared.gt_batch3_e9_e10_assertions import (
    WF6_BATCH3_E9_E10_SLUGS,
    verify_batch3_e9_e10_positive_math,
)
from workflows_store._shared.gt_batch3_e11_e12_assertions import WF7_BATCH3_E11_E12_SLUGS, verify_batch3_e11_e12_positive_math
from workflows_store._shared.schema_202012 import resolve_json_pointer, validate_instance_202012

_Q2 = Decimal("0.01")
_ZERO = Decimal("0.00")
_ABSTAIN_ACCOUNTING: dict[str, Any] = {
    "run_stop_state": "completed_abstained",
    "quota_settlement_state": "released_zero_credit",
    "billable": False,
}


def _d(val: Any) -> Decimal:
    return Decimal(str(val))


def _q2(val: Decimal) -> Decimal:
    return val.quantize(_Q2, rounding=ROUND_HALF_UP)


def _resolve_gt_path(pack_dir: Path, rel: str) -> Path:
    cand = pack_dir / "golden_eval" / rel
    return cand if cand.is_file() else pack_dir / rel


def _find_missing_columns(inputs: dict[str, Any], uploads: list[dict[str, Any]]) -> list[str]:
    missing: list[str] = []
    for spec in uploads:
        slot = str(spec["slot"])
        is_req = bool(spec.get("required", False))
        req_cols = [str(c) for c in spec.get("required_columns", [])]
        table = inputs.get(slot)
        if table is None:
            if is_req:
                missing.extend(f"{slot}.{c}" for c in req_cols)
            continue
        if isinstance(table, dict):
            cols, rows = table.get("columns", []), table.get("rows", [])
            if not is_req and not cols and not rows:
                continue
            present = {str(c) for c in cols}
            missing.extend(f"{slot}.{col}" for col in req_cols if col not in present)
    return sorted(missing)


def _verify_positive_math(
    cid: str, inputs: dict[str, Any], expected: dict[str, Any], errors: list[str]
) -> None:
    det = expected.get("deterministic_outputs")
    if not isinstance(det, dict):
        errors.append(f"{cid}: deterministic_outputs must be object for positive case")
        return
    kpis = det.get("kpis", {})
    exp_txn, exp_settle, booked = _ZERO, _ZERO, _ZERO
    try:
        for row in inputs.get("settlement_table", {}).get("rows", []):
            net_f = _d(row["settled_net_foreign"])
            exp_txn += _q2(net_f * _d(row["trade_date_fx_rate"]))
            exp_settle += _q2(net_f * _d(row["settlement_date_fx_rate"]))
            booked += _q2(_d(row["ledger_booked_base"]))
        fx_diff, net_var = exp_settle - exp_txn, booked - exp_txn
        checks = (
            ("expected_txn_basis_total", exp_txn),
            ("expected_settle_basis_total", exp_settle),
            ("fx_timing_diff_total", fx_diff),
            ("actual_booked_total", booked),
            ("net_variance_total", net_var),
        )
        for field, want in checks:
            if _d(kpis[field]) != want:
                errors.append(f"{cid}: {field} mismatch ({kpis[field]} != {want})")
        if net_var + _d(kpis["total_adjustment_amount"]) != _ZERO:
            errors.append(f"{cid}: net_variance_total + total_adjustment_amount != 0.00")
        if kpis.get("reconciliation_closure_delta") != "0.00":
            errors.append(f"{cid}: reconciliation_closure_delta != '0.00'")
        bv_sum = sum((_d(b["variance_base"]) for b in det.get("batch_variances", [])), _ZERO)
        if bv_sum != net_var:
            errors.append(f"{cid}: sum(batch_variances.variance_base) != net_variance_total ({bv_sum} != {net_var})")
        pools = det.get("cost_pool_allocations", [])
        if pools:
            f_pools = inputs.get("cost_pool_table", {}).get("rows", [])
            if len(f_pools) == 6 and len(pools) != 6:
                errors.append(f"{cid}: expected 6 cost_pool_allocations, got {len(pools)}")
            pool_sum = _ZERO
            for pool in pools:
                pt, sc = _d(pool["pool_total_base"]), _d(pool["sum_cells_base"])
                if sc != pt:
                    errors.append(f"{cid}: pool {pool.get('pool_id')} sum_cells_base != pool_total_base")
                if pool.get("post_plug_residual_base") != "0.00":
                    errors.append(f"{cid}: pool {pool.get('pool_id')} post_plug_residual_base != '0.00'")
                pool_sum += pt
            if pool_sum != _d(kpis["allocated_pool_expense_total"]):
                errors.append(f"{cid}: sum(pool_total_base) != allocated_pool_expense_total")
        gp, alloc, op = _d(kpis["gross_profit_total"]), _d(kpis["allocated_pool_expense_total"]), _d(kpis["operating_profit_total"])
        if gp - alloc != op:
            errors.append(f"{cid}: gross_profit_total - allocated_pool_expense_total != operating_profit_total")
        if kpis.get("waterfall_closure_delta") != "0.00":
            errors.append(f"{cid}: waterfall_closure_delta != '0.00'")
        wf = det.get("waterfall_steps", [])
        non_sub = [s for s in wf if s.get("step_kind") != "subtotal"]
        subs = [s for s in wf if s.get("step_kind") == "subtotal"]
        if non_sub and subs:
            final_sub = _d(subs[-1]["amount_base"])
            signed_s = sum((_d(s["amount_base"]) for s in non_sub), _ZERO)
            unsigned_s = sum((_d(s["amount_base"]) if s.get("step_kind") == "inflow" else -abs(_d(s["amount_base"])) for s in non_sub), _ZERO)
            if final_sub != op or (signed_s != op and unsigned_s != op):
                errors.append(f"{cid}: waterfall_steps do not reconcile to operating_profit_total ({op})")
    except (KeyError, InvalidOperation, TypeError) as exc:
        errors.append(f"{cid}: Decimal math verification error: {exc}")


def _resolve_wildcard(doc: Any, pointer: str) -> list[Any]:
    if "/*/" not in pointer and not pointer.endswith("/*"):
        ok, val = resolve_json_pointer(doc, pointer)
        return [val] if ok else []
    head, _, tail = pointer.partition("/*")
    ok, arr = resolve_json_pointer(doc, head)
    if not ok or not isinstance(arr, list):
        return []
    out: list[Any] = []
    for item in arr:
        out.extend(_resolve_wildcard(item, tail) if tail else [item])
    return out


def _eval_criteria(
    cid: str, case_kind: str, expected: dict[str, Any], criteria: list[dict[str, Any]], errors: list[str]
) -> None:
    for crit in criteria:
        if not isinstance(crit, dict):
            continue
        cr_id = str(crit.get("criterion_id") or crit.get("id") or "criterion")
        applies = crit.get("applies_to") or crit.get("case_kind") or crit.get("scope") or "all"
        if applies in ("positive", "negative") and applies != case_kind:
            continue
        if isinstance(applies, list) and case_kind not in applies and cid not in applies:
            continue
        if crit.get("when_verdict") and expected.get("verdict") != crit.get("when_verdict"):
            continue
        ptr = crit.get("pointer") or crit.get("target_pointer") or crit.get("json_pointer")
        op = crit.get("operator") or crit.get("op") or crit.get("assertion")
        if not isinstance(ptr, str) or not isinstance(op, str):
            continue
        vals = _resolve_wildcard(expected, ptr)
        exp_val = crit.get("expected_value", crit.get("expected", crit.get("value")))
        if op in ("eq", "==") and (not vals or any(v != exp_val for v in vals)):
            errors.append(f"{cid}[{cr_id}]: {ptr} != {exp_val!r}")
        elif op in ("ne", "!=") and (not vals or any(v == exp_val for v in vals)):
            errors.append(f"{cid}[{cr_id}]: {ptr} unexpectedly equaled {exp_val!r}")
        elif op == "is_null" and (not vals or any(v is not None for v in vals)):
            errors.append(f"{cid}[{cr_id}]: {ptr} must be null")
        elif op == "not_null" and (not vals or any(v is None for v in vals)):
            errors.append(f"{cid}[{cr_id}]: {ptr} must not be null")
        elif op == "non_empty" and (not vals or any(not v for v in vals)):
            errors.append(f"{cid}[{cr_id}]: {ptr} must be non-empty")
        elif op == "in" and isinstance(exp_val, list) and (not vals or any(v not in exp_val for v in vals)):
            errors.append(f"{cid}[{cr_id}]: {ptr} not in {exp_val!r}")
        elif op == "all_eq" and (not vals or any(v != exp_val for v in vals)):
            errors.append(f"{cid}[{cr_id}]: not all {ptr} == {exp_val!r}")


def run_gt_smoke(
    pack_dir: Path,
    *,
    input_schema: dict[str, Any],
    output_schema: dict[str, Any],
    view_template: dict[str, Any],
    workflow_ir: dict[str, Any],
    run_llm_judge: bool = False,
) -> tuple[bool, list[str], dict[str, Any]]:
    """Run offline Golden-Eval smoke checks across all fixtures and criteria."""
    _ = run_llm_judge
    errors: list[str] = []
    gt_dir = pack_dir / "golden_eval"
    cases_path, rubrics_path = gt_dir / "cases.json", gt_dir / "rubrics.json"
    if not cases_path.is_file() or not rubrics_path.is_file():
        return False, ["Missing golden_eval/cases.json or golden_eval/rubrics.json"], {}
    cases_doc = json.loads(cases_path.read_text(encoding="utf-8"))
    rubrics_doc = json.loads(rubrics_path.read_text(encoding="utf-8"))
    for name, doc in (("cases.json", cases_doc), ("rubrics.json", rubrics_doc)):
        errors.extend(f"GT_CLEANROOM({name} {h['rule_id']}) at {h['pointer']}" for h in scan_json_document(doc, file_role="golden_eval", doc_name=name))
    criteria = rubrics_doc.get("criteria")
    if not isinstance(criteria, list) or not criteria:
        errors.append("golden_eval/rubrics.json must contain a non-empty 'criteria' list")
        criteria = []
    cases = cases_doc.get("cases")
    if not isinstance(cases, list) or not cases:
        return False, errors + ["golden_eval/cases.json must contain a non-empty 'cases' list"], {}
    uploads = workflow_ir.get("stages", {}).get("input_gate", {}).get("tabular_uploads", [])
    pos_count, neg_count = 0, 0
    for case in cases:
        cid = str(case.get("case_id", "unknown"))
        f_path = _resolve_gt_path(pack_dir, str(case["fixture_file"]))
        e_path = _resolve_gt_path(pack_dir, str(case["expected_output_file"]))
        if not f_path.is_file() or not e_path.is_file():
            errors.append(f"{cid}: missing fixture or expected_output file")
            continue
        fixture = json.loads(f_path.read_text(encoding="utf-8"))
        expected = json.loads(e_path.read_text(encoding="utf-8"))
        for fname, fdoc in ((f_path.name, fixture), (e_path.name, expected)):
            errors.extend(f"GT_CLEANROOM({cid}/{fname} {h['rule_id']}) at {h['pointer']}" for h in scan_json_document(fdoc, file_role="golden_eval", doc_name=fname))
        inputs = fixture.get("inputs")
        if not isinstance(inputs, dict):
            errors.append(f"{cid}: fixture must contain 'inputs' object")
            continue
        errors.extend(validate_instance_202012(input_schema, inputs, label=f"{cid}.inputs"))
        errors.extend(validate_instance_202012(output_schema, expected, label=f"{cid}.expected"))
        errors.extend(f"{cid}.view: {e}" for e in dry_render_deliverable_view(view_template, expected))
        if case.get("expected_verdict") and expected.get("verdict") != case.get("expected_verdict"):
            errors.append(f"{cid}: verdict mismatch ({expected.get('verdict')!r} != {case.get('expected_verdict')!r})")
        missing = _find_missing_columns(inputs, uploads)
        if missing:
            neg_count += 1
            if expected.get("verdict") != "INDETERMINATE_MISSING_INPUT":
                errors.append(f"{cid}: missing columns require INDETERMINATE_MISSING_INPUT")
            if expected.get("deterministic_outputs") is not None:
                errors.append(f"{cid}: ABSTAIN_INVARIANT_VIOLATION deterministic_outputs must be null")
            if sorted(expected.get("missing_fields", [])) != missing:
                errors.append(f"{cid}: missing_fields {sorted(expected.get('missing_fields', []))} != {missing}")
            if expected.get("settlement_accounting") != _ABSTAIN_ACCOUNTING:
                errors.append(f"{cid}: settlement_accounting mismatch for abstention")
            _eval_criteria(cid, "negative", expected, criteria, errors)
        elif expected.get("verdict") == "INDETERMINATE_MISSING_INPUT":
            errors.append(f"{cid}: INDETERMINATE_MISSING_INPUT without missing required columns")
        else:
            pos_count += 1
            if pack_dir.name == "monthly-settlement-reconciliation":
                _verify_positive_math(cid, inputs, expected, errors)
            elif pack_dir.name in WF3_GROWTH_MERCH_SLUGS:
                verify_growth_merch_positive_math(pack_dir.name, cid, inputs, expected, errors)
            elif pack_dir.name in WF4_SOURCING_3PL_SLUGS:
                verify_sourcing_3pl_positive_math(pack_dir.name, cid, inputs, expected, errors)
            elif pack_dir.name in WF5_RISK_OMNI_SLUGS:
                verify_risk_omni_positive_math(pack_dir.name, cid, inputs, expected, errors)
            elif pack_dir.name in WF6_BATCH3_E9_E10_SLUGS:
                verify_batch3_e9_e10_positive_math(pack_dir.name, cid, inputs, expected, errors)
            elif pack_dir.name in WF7_BATCH3_E11_E12_SLUGS:
                verify_batch3_e11_e12_positive_math(pack_dir.name, cid, inputs, expected, errors)
            else:
                verify_domain_positive_math(pack_dir.name, cid, inputs, expected, errors)
            _eval_criteria(cid, "positive", expected, criteria, errors)
    if pos_count < 3:
        errors.append(f"GT requires >= 3 positive cases, got {pos_count}")
    if neg_count < 1:
        errors.append(f"GT requires >= 1 negative INDETERMINATE_MISSING_INPUT case, got {neg_count}")
    summary = {
        "total_cases": len(cases), "positive_cases": pos_count,
        "negative_indeterminate_cases": neg_count, "criteria_count": len(criteria), "error_count": len(errors),
    }
    return len(errors) == 0, errors, summary
