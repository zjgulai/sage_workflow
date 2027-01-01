"""Domain-specific deterministic Decimal assertions for WF-2A store workflow packs."""

from __future__ import annotations

from collections.abc import Callable
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from typing import Any

_Q2 = Decimal("0.01")
_ZERO = Decimal("0.00")
_COLD_CAP, _MATURE_CAP = Decimal("0.45"), Decimal("0.30")
_Obj = dict[str, Any]
_Checker = Callable[[str, _Obj, _Obj, _Obj, list[str]], None]
_LEGS = ("leg1_pickup_days", "leg2_export_days", "leg3_linehaul_days", "leg4_import_days", "leg5_inbound_days")


def _d(val: Any) -> Decimal:
    return Decimal(str(val))


def _q2(val: Decimal) -> Decimal:
    return val.quantize(_Q2, rounding=ROUND_HALF_UP)


def _rows(container: _Obj, key: str) -> list[_Obj]:
    raw = container.get(key)
    if isinstance(raw, dict):
        items = raw.get("rows", [])
        return items if isinstance(items, list) else []
    return raw if isinstance(raw, list) else []


def _sum_col(rows: list[_Obj], col: str) -> Decimal:
    return sum((_d(r[col]) for r in rows), _ZERO)


def _sum_q2_mul(rows: list[_Obj], col_a: str, col_b: str) -> Decimal:
    return sum((_q2(_d(r[col_a]) * _d(r[col_b])) for r in rows), _ZERO)


def _eq(err: list[str], cid: str, label: str, got: Any, want: Any) -> None:
    if got != want:
        err.append(f"{cid}: {label} ({got} != {want})")


def _eq_d(err: list[str], cid: str, kpis: _Obj, key: str, want: Decimal) -> None:
    _eq(err, cid, key, _d(kpis[key]), want)


def _eq_sums(err: list[str], cid: str, kpis: _Obj, rows: list[_Obj], pairs: tuple[tuple[str, str], ...]) -> None:
    for kpi_key, col in pairs:
        _eq_d(err, cid, kpis, kpi_key, _sum_col(rows, col))


def _zero_str(err: list[str], cid: str, kpis: _Obj, key: str) -> None:
    _eq(err, cid, key, kpis.get(key), "0.00")


def _check_waterfall(err: list[str], cid: str, wf: list[_Obj], target: Decimal, label: str) -> None:
    non_sub = [s for s in wf if s.get("step_kind") != "subtotal"]
    subs = [s for s in wf if s.get("step_kind") == "subtotal"]
    if not non_sub or not subs:
        err.append(f"{cid}: waterfall_steps missing non-subtotal or subtotal entries")
        return
    signed_s = sum((_d(s["amount_base"]) for s in non_sub), _ZERO)
    unsigned_s = sum((_d(s["amount_base"]) if s.get("step_kind") == "inflow" else -abs(_d(s["amount_base"])) for s in non_sub), _ZERO)
    if _d(subs[-1]["amount_base"]) != target or (signed_s != target and unsigned_s != target):
        err.append(f"{cid}: waterfall_steps do not reconcile to {label} ({target})")


def _check_payment_psp(cid: str, inp: _Obj, det: _Obj, kpis: _Obj, err: list[str]) -> None:
    psp, ords, banks = _rows(inp, "psp_statement_table"), _rows(inp, "internal_order_table"), _rows(inp, "bank_receipt_table")
    disc, jrn = _rows(det, "discrepancy_rows"), _rows(det, "journal_draft_rows")
    _eq_sums(err, cid, kpis, psp, (("psp_gross_total_base", "gross_amount_base"), ("psp_fee_total_base", "psp_fee_base")))
    psp_net = _d(kpis["psp_net_settlement_total_base"])
    _eq(err, cid, "psp_gross - psp_fee", _d(kpis["psp_gross_total_base"]) - _d(kpis["psp_fee_total_base"]), psp_net)
    _eq(err, cid, "sum(psp.net_settlement_base)", _sum_col(psp, "net_settlement_base"), psp_net)
    _eq_d(err, cid, kpis, "internal_expected_net_total_base", _sum_col(ords, "expected_net_base"))
    _eq_d(err, cid, kpis, "bank_received_total_base", _sum_col(banks, "bank_received_base"))
    var = _d(kpis["three_way_variance_total_base"])
    _eq(err, cid, "bank - internal_expected", _d(kpis["bank_received_total_base"]) - _d(kpis["internal_expected_net_total_base"]), var)
    _eq(err, cid, "sum(discrepancy_rows.variance_base)", _sum_col(disc, "variance_base"), var)
    tot_dr, tot_cr = _d(kpis["total_debit_base"]), _d(kpis["total_credit_base"])
    _eq(err, cid, "sum(debit_base)", _sum_col(jrn, "debit_base"), tot_dr)
    _eq(err, cid, "total_debit == total_credit", tot_dr, tot_cr)
    _eq(err, cid, "sum(credit_base)", _sum_col(jrn, "credit_base"), tot_cr)
    _zero_str(err, cid, kpis, "journal_balance_delta")
    _eq(err, cid, "three_way_closure", var + _d(kpis["net_adjustment_total_base"]) - _d(kpis["escalated_unadjustable_base"]), _ZERO)
    _zero_str(err, cid, kpis, "reconciliation_closure_delta")


def _check_sku_ue(cid: str, inp: _Obj, det: _Obj, kpis: _Obj, err: list[str]) -> None:
    costs, cohorts = _rows(inp, "cost_ledger_table"), _rows(inp, "cohort_metrics_table")
    _eq_d(err, cid, kpis, "total_gl_cost_base", _sum_col(costs, "gl_amount_base"))
    _eq_d(err, cid, kpis, "variable_cost_total_base", _sum_q2_mul(costs, "gl_amount_base", "variable_share_ratio"))
    _eq(err, cid, "variable + excluded_fixed", _d(kpis["variable_cost_total_base"]) + _d(kpis["excluded_fixed_cost_total_base"]), _d(kpis["total_gl_cost_base"]))
    _zero_str(err, cid, kpis, "gl_cost_tieout_delta")
    _eq_d(err, cid, kpis, "total_cohort_clv_12m_base", _sum_q2_mul(cohorts, "acquired_users", "dcf_clv_12m_per_user_base"))
    _eq_d(err, cid, kpis, "total_cac_spend_base", _sum_q2_mul(cohorts, "acquired_users", "cac_per_user_base"))
    net_val = _d(kpis["net_cohort_value_12m_base"])
    _eq(err, cid, "total_clv - total_cac", _d(kpis["total_cohort_clv_12m_base"]) - _d(kpis["total_cac_spend_base"]), net_val)
    _zero_str(err, cid, kpis, "ue_waterfall_closure_delta")
    _check_waterfall(err, cid, _rows(det, "waterfall_steps"), net_val, "net_cohort_value_12m_base")
    budgets = _rows(inp, "budget_bounds_table")
    if budgets:
        base_tot, opt_tot = _d(kpis["baseline_budget_total_base"]), _d(kpis["optimized_budget_total_base"])
        _eq(err, cid, "sum(baseline_budget_base)", _sum_col(budgets, "baseline_budget_base"), base_tot)
        _eq(err, cid, "optimized_budget_total_base", opt_tot, base_tot)
        _eq(err, cid, "sum(optimized_budget_base)", _sum_col(budgets, "optimized_budget_base"), opt_tot)
        for i, row in enumerate(budgets):
            lo, opt, hi = _d(row["min_budget_base"]), _d(row["optimized_budget_base"]), _d(row["max_budget_base"])
            if not (lo <= opt <= hi):
                err.append(f"{cid}: budget_bounds_table[{i}] {opt} outside [{lo}, {hi}]")
        _zero_str(err, cid, kpis, "budget_conservation_delta")


def _check_vat_tax(cid: str, inp: _Obj, det: _Obj, kpis: _Obj, err: list[str]) -> None:
    sales, nexus = _rows(inp, "jurisdiction_sales_table"), _rows(det, "nexus_obligation_rows")
    _eq_sums(err, cid, kpis, sales, (("gross_consideration_total_base", "gross_sales_base"), ("gross_output_tax_total_base", "output_tax_base"), ("refund_tax_reversal_total_base", "refund_tax_reversal_base"), ("marketplace_withheld_total_base", "marketplace_withheld_tax_base")))
    net_tax, direct = _d(kpis["net_tax_liability_total_base"]), _d(kpis["seller_direct_remit_total_base"])
    _eq(err, cid, "output - refund_reversal", _d(kpis["gross_output_tax_total_base"]) - _d(kpis["refund_tax_reversal_total_base"]), net_tax)
    _eq(err, cid, "withheld + seller_direct_remit", _d(kpis["marketplace_withheld_total_base"]) + direct, net_tax)
    _zero_str(err, cid, kpis, "tax_liability_split_delta")
    _eq(err, cid, "gross - output", _d(kpis["gross_consideration_total_base"]) - _d(kpis["gross_output_tax_total_base"]), _d(kpis["tax_exclusive_net_proceeds_base"]))
    _zero_str(err, cid, kpis, "proceeds_normalization_delta")
    _eq(err, cid, "sum(nexus.seller_remit_payable_base)", _sum_col(nexus, "seller_remit_payable_base"), direct)
    _eq(err, cid, "triggered_nexus_count", sum(1 for r in nexus if r.get("nexus_triggered") is True), int(kpis["triggered_nexus_count"]))


def _check_demand_forecast(cid: str, inp: _Obj, det: _Obj, kpis: _Obj, err: list[str]) -> None:
    hist, fcs = _rows(inp, "demand_history_table"), _rows(det, "sku_forecast_rows")
    _eq_sums(err, cid, kpis, hist, (("raw_observed_total_units", "observed_sales_units"), ("stockout_backfill_total_units", "stockout_lost_units"), ("promo_stripped_total_units", "promo_spike_units")))
    norm_tot = _d(kpis["normalized_baseline_total_units"])
    _eq(err, cid, "raw + stockout - promo", _d(kpis["raw_observed_total_units"]) + _d(kpis["stockout_backfill_total_units"]) - _d(kpis["promo_stripped_total_units"]), norm_tot)
    for i, r in enumerate(fcs):
        base_u, adj_u, fin_u = _d(r["normalized_baseline_units"]), _d(r["clamped_adj_units"]), _d(r["final_forecast_units"])
        if base_u < _ZERO or fin_u < _ZERO:
            err.append(f"{cid}: sku_forecast_rows[{i}] negative baseline or final units")
        _eq(err, cid, f"sku_forecast_rows[{i}] base+adj", base_u + adj_u, fin_u)
        cap = _q2(base_u * (_COLD_CAP if r.get("is_cold_start") else _MATURE_CAP))
        if abs(adj_u) > cap:
            err.append(f"{cid}: sku_forecast_rows[{i}] |{adj_u}| > clamp cap {cap}")
    net_adj, fin_tot = _d(kpis["net_clamped_adjustment_units"]), _d(kpis["final_forecast_total_units"])
    _eq_sums(err, cid, kpis, fcs, (("normalized_baseline_total_units", "normalized_baseline_units"), ("net_clamped_adjustment_units", "clamped_adj_units"), ("final_forecast_total_units", "final_forecast_units")))
    _eq(err, cid, "normalized + net_clamped_adj", norm_tot + net_adj, fin_tot)
    _zero_str(err, cid, kpis, "forecast_bridge_closure_delta")


def _check_replenishment(cid: str, inp: _Obj, det: _Obj, kpis: _Obj, err: list[str]) -> None:
    _ = inp
    plans, gates = _rows(det, "replenishment_plan_rows"), _rows(det, "constraint_gate_rows")
    ss_sum, rec_sum, spend_sum = 0, 0, _ZERO
    for i, r in enumerate(plans):
        ss, tgt, avail = int(r["safety_stock_units"]), int(r["target_stock_units"]), int(r["net_available_units"])
        raw_gap, rec = int(r["raw_gap_units"]), int(r["recommended_order_units"])
        if ss < 0 or tgt < ss or avail < 0 or rec < 0:
            err.append(f"{cid}: replenishment_plan_rows[{i}] invalid unit bounds")
        _eq(err, cid, f"replenishment_plan_rows[{i}].raw_gap_units", raw_gap, max(0, tgt - avail))
        if r.get("disposition_tag") == "BLOCK" and rec != 0:
            err.append(f"{cid}: replenishment_plan_rows[{i}] BLOCK requires recommended_order_units == 0")
        if rec > 0:
            moq, cp = int(r["moq_units"]), int(r["case_pack_units"])
            if rec < moq or cp <= 0 or rec % cp != 0:
                err.append(f"{cid}: replenishment_plan_rows[{i}] rec={rec} violates MOQ={moq}/case_pack={cp}")
        spend = _d(r["planned_spend_base"])
        _eq(err, cid, f"replenishment_plan_rows[{i}].planned_spend_base", spend, _q2(Decimal(rec) * _d(r["tiered_unit_cost_base"])))
        ss_sum, rec_sum, spend_sum = ss_sum + ss, rec_sum + rec, spend_sum + spend
    _eq(err, cid, "total_safety_stock_units", ss_sum, int(kpis["total_safety_stock_units"]))
    _eq(err, cid, "constrained_planned_order_units", rec_sum, int(kpis["constrained_planned_order_units"]))
    _eq_d(err, cid, kpis, "total_planned_procurement_base", spend_sum)
    _zero_str(err, cid, kpis, "replenishment_closure_delta")
    for i, r in enumerate(gates):
        alloc, cap = _d(r["allocated_amount"]), _d(r["cap_limit"])
        if alloc > cap:
            err.append(f"{cid}: constraint_gate_rows[{i}] allocated {alloc} > cap {cap}")
        _eq(err, cid, f"constraint_gate_rows[{i}].remaining_headroom", _d(r["remaining_headroom"]), cap - alloc)


def _check_inventory_aging(cid: str, inp: _Obj, det: _Obj, kpis: _Obj, err: list[str]) -> None:
    ledger, paths = _rows(inp, "batch_aging_ledger_table"), _rows(det, "eight_path_rows")
    sell_sum, risk_sum, book_sum, alloc_sum = 0, 0, _ZERO, 0
    for i, r in enumerate(ledger):
        closing = int(r["closing_total_units"])
        _eq(err, cid, f"batch_aging_ledger[{i}].closing_total_units", int(r["opening_units"]) + int(r["inbound_units"]) - int(r["outbound_units"]), closing)
        sellable = closing - int(r["damaged_locked_units"])
        if sellable < 0:
            err.append(f"{cid}: batch_aging_ledger[{i}] negative sellable units ({sellable})")
        risk_u = int(r["risk_units_for_clearance"])
        sell_sum, risk_sum, book_sum = sell_sum + sellable, risk_sum + risk_u, book_sum + _q2(Decimal(risk_u) * _d(r["unit_book_cost_base"]))
    _eq(err, cid, "total_sellable_closing_units", sell_sum, int(kpis["total_sellable_closing_units"]))
    _eq(err, cid, "total_risk_units_cleared", risk_sum, int(kpis["total_risk_units_cleared"]))
    _eq_d(err, cid, kpis, "cleared_book_cost_base", book_sum)
    _eq(err, cid, "len(eight_path_rows)", len(paths), 8)
    for i, r in enumerate(paths):
        alloc, cap = int(r["allocated_units"]), int(r["capacity_cap_units"])
        if not (0 <= alloc <= cap):
            err.append(f"{cid}: eight_path_rows[{i}] allocated {alloc} outside [0, {cap}]")
        _eq(err, cid, f"eight_path_rows[{i}].net_recovery_base", _d(r["gross_proceeds_base"]) - _d(r["execution_cost_base"]), _d(r["net_recovery_base"]))
        alloc_sum += alloc
    _eq(err, cid, "sum(eight_path_rows.allocated_units)", alloc_sum, int(kpis["total_risk_units_cleared"]))
    _eq_sums(err, cid, kpis, paths, (("gross_clearance_proceeds_base", "gross_proceeds_base"), ("clearance_execution_cost_base", "execution_cost_base")))
    net_cash, net_pnl = _d(kpis["net_cash_recovery_base"]), _d(kpis["net_clearance_pnl_base"])
    _eq(err, cid, "gross_proceeds - exec_cost", _d(kpis["gross_clearance_proceeds_base"]) - _d(kpis["clearance_execution_cost_base"]), net_cash)
    _eq(err, cid, "net_cash - cleared_book_cost", net_cash - _d(kpis["cleared_book_cost_base"]), net_pnl)
    _eq(err, cid, "net_cash - passive_hold", net_cash - _d(kpis["passive_hold_net_value_base"]), _d(kpis["net_recovery_advantage_base"]))
    _zero_str(err, cid, kpis, "clearance_waterfall_closure_delta")
    _check_waterfall(err, cid, _rows(det, "waterfall_steps"), net_pnl, "net_clearance_pnl_base")


def _check_first_leg_freight(cid: str, inp: _Obj, det: _Obj, kpis: _Obj, err: list[str]) -> None:
    cargo, routes, legs = _rows(inp, "shipment_cargo_table"), _rows(det, "route_allocation_rows"), _rows(det, "five_leg_customs_rows")
    demand_u, routed_u, held_u = int(kpis["total_demand_units"]), int(kpis["total_routed_units"]), int(kpis["customs_held_units"])
    _eq(err, cid, "routed + customs_held", routed_u + held_u, demand_u)
    _eq(err, cid, "total_demand_units", demand_u, sum(int(r["units"]) for r in cargo))
    _eq(err, cid, "sum(route_allocation_rows.routed_units)", sum(int(r["routed_units"]) for r in routes), routed_u)
    for i, r in enumerate(routes):
        act, vol, chg = _d(r["actual_weight_kg"]), _d(r["volumetric_weight_kg"]), _d(r["chargeable_weight_kg"])
        _eq(err, cid, f"route_allocation_rows[{i}].chargeable_weight_kg", chg, max(act, vol))
        lh = _d(r["linehaul_freight_base"])
        _eq(err, cid, f"route_allocation_rows[{i}].linehaul_freight_base", lh, _q2(chg * _d(r["rate_per_kg_base"])))
        _eq(err, cid, f"route_allocation_rows[{i}].total_landed_cost_base", lh + _d(r["customs_fee_base"]), _d(r["total_landed_cost_base"]))
    _eq_sums(err, cid, kpis, routes, (("total_actual_weight_kg", "actual_weight_kg"), ("total_volumetric_weight_kg", "volumetric_weight_kg"), ("total_chargeable_weight_kg", "chargeable_weight_kg"), ("selected_landed_freight_total_base", "total_landed_cost_base")))
    _eq(err, cid, "baseline - selected_landed", _d(kpis["baseline_unoptimized_cost_base"]) - _d(kpis["selected_landed_freight_total_base"]), _d(kpis["net_freight_savings_base"]))
    _zero_str(err, cid, kpis, "freight_cost_closure_delta")
    for i, r in enumerate(legs):
        _eq(err, cid, f"five_leg_customs_rows[{i}].total_transit_days", sum(_d(r[k]) for k in _LEGS), _d(r["total_transit_days"]))
    _zero_str(err, cid, kpis, "five_leg_sla_closure_delta")


_DISPATCH: dict[str, _Checker] = {
    "payment-psp-reconciliation": _check_payment_psp,
    "sku-unit-economics-clv": _check_sku_ue,
    "crossborder-vat-tax-prep": _check_vat_tax,
    "demand-forecast-anomaly-guard": _check_demand_forecast,
    "demand-replenishment-planner": _check_replenishment,
    "inventory-aging-clearance-pnl": _check_inventory_aging,
    "first-leg-freight-route-compare": _check_first_leg_freight,
}


def verify_domain_positive_math(slug: str, cid: str, inputs: _Obj, expected: _Obj, errors: list[str]) -> None:
    """Fail-closed dispatcher verifying exact Decimal identities for WF-2A slugs."""
    checker = _DISPATCH.get(slug)
    if checker is None:
        errors.append(f"{cid}: unsupported workflow slug {slug!r} in gt_domain_assertions")
        return
    det = expected.get("deterministic_outputs")
    kpis = det.get("kpis") if isinstance(det, dict) else None
    if not isinstance(det, dict) or not isinstance(kpis, dict):
        errors.append(f"{cid}: deterministic_outputs and kpis must be objects for positive case")
        return
    try:
        checker(cid, inputs, det, kpis, errors)
    except (KeyError, InvalidOperation, TypeError, ValueError) as exc:
        errors.append(f"{cid}: Decimal math verification error: {exc}")
