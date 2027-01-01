"""Domain-specific deterministic Decimal assertions for WF-3A growth & merch packs."""

from __future__ import annotations

from collections import Counter
from collections.abc import Callable
from decimal import Decimal, InvalidOperation
from typing import Any

from workflows_store._shared.gt_domain_assertions import _ZERO, _d, _eq, _q2, _rows, _sum_col, _zero_str

_Obj = dict[str, Any]
_Checker = Callable[[str, _Obj, _Obj, _Obj, list[str]], None]
_RAG, _MIG = frozenset({"GREEN", "AMBER", "RED"}), frozenset({"UPGRADE", "RETENTION", "DOWNGRADE"})
_SUPP = ("suppressed_blacklist", "suppressed_open_ticket", "suppressed_recent_order", "suppressed_invalid_contact")


def _eq_dm(err: list[str], cid: str, obj: _Obj, pfx: str, *pairs: tuple[str, Decimal]) -> None:
    for k, want in pairs:
        _eq(err, cid, f"{pfx}{k}", _d(obj[k]), want)


def _eq_im(err: list[str], cid: str, kpis: _Obj, *pairs: tuple[str, int]) -> None:
    for k, want in pairs:
        _eq(err, cid, k, int(kpis[k]), want)


def _zeros(err: list[str], cid: str, kpis: _Obj, *keys: str) -> None:
    for k in keys:
        _zero_str(err, cid, kpis, k)


def _zip_eq(err: list[str], cid: str, lbl: str, left: list[_Obj], right: list[_Obj]) -> list[tuple[int, tuple[_Obj, _Obj]]]:
    if len(left) != len(right):
        err.append(f"{cid}: {lbl} length mismatch ({len(right)} != {len(left)})")
        return []
    return list(enumerate(zip(left, right)))


def _wf_bridge(err: list[str], cid: str, wf: list[_Obj], infl: Decimal, ded: Decimal, sub: Decimal, lbl: str) -> None:
    non_sub, subs = [s for s in wf if s.get("step_kind") != "subtotal"], [s for s in wf if s.get("step_kind") == "subtotal"]
    if not non_sub or not subs:
        err.append(f"{cid}: waterfall_steps missing non-subtotal or subtotal entries")
        return
    in_s = sum((_d(s["amount_base"]) for s in non_sub if s.get("step_kind") == "inflow"), _ZERO)
    deds = [_d(s["amount_base"]) for s in non_sub if s.get("step_kind") == "deduction"]
    s_ded, u_ded = sum(deds, _ZERO), sum((-abs(x) for x in deds), _ZERO)
    s_tot = sum((_d(s["amount_base"]) for s in non_sub), _ZERO)
    u_tot = sum((_d(s["amount_base"]) if s.get("step_kind") == "inflow" else -abs(_d(s["amount_base"])) for s in non_sub), _ZERO)
    ded_ok = s_ded == -ded or (ded >= _ZERO and u_ded == -ded)
    if in_s != infl or not ded_ok or _d(subs[-1]["amount_base"]) != sub or (s_tot != sub and u_tot != sub):
        err.append(f"{cid}: waterfall_steps do not reconcile to {lbl} ({sub})")


def _check_category_tam(cid: str, inp: _Obj, det: _Obj, kpis: _Obj, err: list[str]) -> None:
    _ = inp
    sizing, tgt = _rows(det, "sizing_funnel_rows"), _rows(det, "target_balance_rows")
    for i, r in enumerate(sizing):
        tam, sam, som = _d(r["tam_gmv_base"]), _d(r["sam_gmv_base"]), _d(r["constrained_som_gmv_base"])
        if not (tam >= sam >= som >= _ZERO):
            err.append(f"{cid}: sizing_funnel_rows[{i}] monotonicity violated ({tam}, {sam}, {som})")
        _eq(err, cid, f"sizing[{i}].som", som, min(_d(r["uncapped_som_gmv_base"]), _d(r["supply_cap_gmv_base"])))
    for i, r in enumerate(tgt):
        bal = _d(r["balanced_target_gmv_base"])
        _eq(err, cid, f"target[{i}].balanced_gp", _d(r["balanced_gross_profit_base"]), _q2(bal * _d(r["target_gross_margin_rate"])))
        if r.get("is_compliance_frozen") is True:
            _eq(err, cid, f"target[{i}].frozen_gmv", bal, _d(r["draft_target_gmv_base"]))
    t_tam, t_sam, t_som = _sum_col(sizing, "tam_gmv_base"), _sum_col(sizing, "sam_gmv_base"), _sum_col(sizing, "constrained_som_gmv_base")
    dr, bl = _sum_col(tgt, "draft_target_gmv_base"), _sum_col(tgt, "balanced_target_gmv_base")
    _eq_dm(err, cid, kpis, "", ("total_tam_gmv_base", t_tam), ("total_sam_gmv_base", t_sam), ("total_som_gmv_base", t_som), ("draft_group_gmv_total_base", dr), ("balanced_group_gmv_total_base", bl), ("balanced_group_gross_profit_base", _sum_col(tgt, "balanced_gross_profit_base")), ("total_ad_pool_allocated_base", _sum_col(tgt, "ad_budget_alloc_base")), ("total_inventory_pool_allocated_base", _sum_col(tgt, "inventory_budget_alloc_base")))
    if not (t_tam >= t_sam >= t_som):
        err.append(f"{cid}: total TAM >= SAM >= SOM violated ({t_tam}, {t_sam}, {t_som})")
    _eq(err, cid, "draft_group_gmv == balanced_group_gmv", dr, bl)
    _zeros(err, cid, kpis, "funnel_monotonicity_closure_delta", "gmv_rebalance_closure_delta")


def _check_assortment_health(cid: str, inp: _Obj, det: _Obj, kpis: _Obj, err: list[str]) -> None:
    sales, sku_r = _rows(inp, "sku_channel_sales_table"), _rows(det, "sku_health_rows")
    cat_r, band_r, ch_r = _rows(det, "category_rollup_rows"), _rows(det, "price_band_rollup_rows"), _rows(det, "channel_rollup_rows")
    for i, r in enumerate(sales):
        _eq(err, cid, f"sales[{i}].net_sales_base", _d(r["gross_sales_base"]) - _d(r["coupon_discount_base"]) - _d(r["return_refund_base"]), _d(r["net_sales_base"]))
    for i, r in enumerate(band_r):
        _eq(err, cid, f"band[{i}].yoy_delta_base", _d(r["net_sales_base"]) - _d(r["prior_net_sales_base"]), _d(r["yoy_delta_base"]))
    for lbl, rows in (("sales", sales), ("sku", sku_r), ("cat", cat_r), ("band", band_r), ("ch", ch_r)):
        _eq(err, cid, f"net_sales({lbl})", _d(kpis["portfolio_net_sales_total_base"]), _sum_col(rows, "net_sales_base"))
        if lbl != "band":
            _eq(err, cid, f"gross_profit({lbl})", _d(kpis["portfolio_gross_profit_total_base"]), _sum_col(rows, "gross_profit_base"))
    rag = Counter(str(r.get("rag_status")) for r in sku_r)
    if bad := set(rag) - _RAG:
        err.append(f"{cid}: invalid rag_status {sorted(bad)!r}")
    g, a, rd, act = int(kpis["green_sku_count"]), int(kpis["amber_sku_count"]), int(kpis["red_sku_count"]), int(kpis["active_sku_count"])
    _eq_im(err, cid, kpis, ("active_sku_count", len(sku_r)), ("green_sku_count", rag["GREEN"]), ("amber_sku_count", rag["AMBER"]), ("red_sku_count", rag["RED"]))
    _eq(err, cid, "rag_sum == active_sku_count", g + a + rd, act)
    _zeros(err, cid, kpis, "five_layer_closure_delta")


def _check_target_margin_pricing(cid: str, inp: _Obj, det: _Obj, kpis: _Obj, err: list[str]) -> None:
    quotes, audit, sens = _rows(inp, "competitor_quote_table"), _rows(det, "sku_pricing_audit_rows"), _rows(det, "six_tier_sensitivity_rows")
    q_val = sum(1 for q in quotes if q["is_authorized_seller"] is True and q["is_outlier_excluded"] is False)
    _eq_im(err, cid, kpis, ("total_quotes_ingested", len(quotes)), ("valid_benchmark_quote_count", q_val), ("excluded_quote_count", len(quotes) - q_val))
    for i, r in enumerate(audit):
        rlz, cost = _d(r["post_coupon_realized_price_base"]), _d(r["total_unit_cost_base"])
        _eq_dm(err, cid, r, f"audit[{i}].", ("post_coupon_realized_price_base", _d(r["proposed_list_price_base"]) - _d(r["max_stack_coupon_base"])), ("total_unit_cost_base", _d(r["unit_fixed_cost_base"]) + _d(r["variable_fee_total_base"])), ("post_coupon_unit_profit_base", rlz - cost))
        _eq(err, cid, f"audit[{i}].floor_breach", bool(r["floor_breach"]), rlz < _d(r["redline_floor_price_base"]))
    if len(sens) < 6 or len(sens) % 6 != 0:
        err.append(f"{cid}: six_tier_sensitivity_rows len={len(sens)} must be >= 6 and % 6 == 0")
    for i, r in enumerate(sens):
        rev = _d(r["simulated_revenue_base"])
        _eq_dm(err, cid, r, f"sens[{i}].", ("simulated_revenue_base", _q2(Decimal(int(r["simulated_units"])) * _d(r["simulated_price_base"]))), ("simulated_gross_profit_base", rev - _d(r["simulated_total_cost_base"])))
    _eq_im(err, cid, kpis, ("audited_sku_channel_count", len(audit)), ("floor_breach_count", sum(1 for r in audit if r["floor_breach"] is True)))
    rs, cs, ps = _sum_col(audit, "post_coupon_realized_price_base"), _sum_col(audit, "total_unit_cost_base"), _sum_col(audit, "post_coupon_unit_profit_base")
    _eq_dm(err, cid, kpis, "", ("post_coupon_revenue_sum_base", rs), ("post_coupon_cost_sum_base", cs), ("post_coupon_profit_sum_base", ps))
    _eq(err, cid, "post_coupon_rev - cost", rs - cs, ps)
    _zeros(err, cid, kpis, "pricing_stack_closure_delta")


def _check_multilingual_listing_gate(cid: str, inp: _Obj, det: _Obj, kpis: _Obj, err: list[str]) -> None:
    sp_in, sp_out = _rows(inp, "erp_spec_conversion_table"), _rows(det, "localized_spec_rows")
    for i, (si, so) in _zip_eq(err, cid, "localized_spec_rows", sp_in, sp_out):
        _eq_dm(err, cid, so, f"spec[{i}].", ("converted_locale_value", _q2(_d(si["metric_source_value"]) * _d(si["conversion_factor"]))), ("export_diff_delta", _d(so["converted_locale_value"]) - _d(si["historical_exported_value"])))
    tx_in, tx_out = _rows(inp, "sku_tax_duty_table"), _rows(det, "landed_tax_fee_rows")
    for i, (ti, to) in _zip_eq(err, cid, "landed_tax_fee_rows", tx_in, tx_out):
        decl, frt = _d(ti["declared_value_base"]), _d(ti["freight_alloc_base"])
        exm = decl <= _d(ti["de_minimis_threshold_base"])
        duty = _ZERO if exm else _q2(decl * _d(ti["duty_rate"]))
        vat = _q2((decl + frt + duty) * _d(ti["vat_rate"]))
        cfee = _q2(decl * _d(ti["channel_commission_rate"])) + _d(ti["payment_fixed_fee_base"])
        tfee = frt + duty + vat + cfee
        _eq(err, cid, f"tax[{i}].duty_exempt", to["duty_exempt"], exm)
        _eq_dm(err, cid, to, f"tax[{i}].", ("import_duty_base", duty), ("import_vat_base", vat), ("channel_fee_base", cfee), ("total_landed_tax_fee_base", tfee), ("total_landed_cost_base", decl + tfee))
    _eq_im(err, cid, kpis, ("audited_spec_cell_count", len(sp_out)), ("spec_defect_count", sum(1 for r in sp_out if r["has_regression_defect"] is True)))
    ds, fs = _sum_col(tx_in, "declared_value_base"), _sum_col(tx_in, "freight_alloc_base")
    du, vs, ch, ls = _sum_col(tx_out, "import_duty_base"), _sum_col(tx_out, "import_vat_base"), _sum_col(tx_out, "channel_fee_base"), _sum_col(tx_out, "total_landed_cost_base")
    _eq_dm(err, cid, kpis, "", ("total_declared_value_base", ds), ("total_freight_alloc_base", fs), ("total_import_duty_base", du), ("total_import_vat_base", vs), ("total_channel_fee_base", ch), ("total_landed_cost_base", ls))
    _eq(err, cid, "declared+freight+duty+vat+channel_fee", ds + fs + du + vs + ch, ls)
    _zeros(err, cid, kpis, "landed_cost_closure_delta")


def _check_rfm_clv_segmentation(cid: str, inp: _Obj, det: _Obj, kpis: _Obj, err: list[str]) -> None:
    snaps, mig, clv = _rows(inp, "customer_rfm_snapshot_table"), _rows(det, "tier_migration_rows"), _rows(det, "tier_clv_rollup_rows")
    t1_e, t2_e = Counter(str(s["t1_tier"]) for s in snaps), Counter(str(s["t2_tier"]) for s in snaps)
    t1_g, t2_g, dr_g = Counter[str](), Counter[str](), Counter[str]()
    for i, r in enumerate(mig):
        cnt, dr = int(r["customer_count"]), str(r.get("migration_direction"))
        if cnt < 0 or dr not in _MIG:
            err.append(f"{cid}: tier_migration_rows[{i}] invalid count={cnt} or direction={dr!r}")
        if cnt:
            t1_g[str(r["t1_tier"])] += cnt
            t2_g[str(r["t2_tier"])] += cnt
        dr_g[dr] += cnt
    _eq(err, cid, "t1_marginals", t1_g, t1_e)
    _eq(err, cid, "t2_marginals", t2_g, t2_e)
    co_reg = len(snaps)
    _eq_im(err, cid, kpis, ("co_registered_member_count", co_reg), ("upgraded_member_count", dr_g["UPGRADE"]), ("retained_member_count", dr_g["RETENTION"]), ("downgraded_member_count", dr_g["DOWNGRADE"]))
    _eq(err, cid, "sum(migration.customer_count)", sum(dr_g.values()), co_reg)
    _eq(err, cid, "up+ret+down", dr_g["UPGRADE"] + dr_g["RETENTION"] + dr_g["DOWNGRADE"], co_reg)
    for i, r in enumerate(clv):
        _eq(err, cid, f"clv[{i}].total", _d(r["historical_net_contrib_base"]) + _d(r["predicted_retention_clv_base"]), _d(r["total_member_clv_base"]))
    _eq(err, cid, "sum(clv.member_count)", sum(int(r["member_count"]) for r in clv), co_reg)
    hi = sum((_d(s["net_gmv_365d_base"]) - _d(s["returns_deduction_base"]) - _d(s["benefit_cost_base"]) for s in snaps), _ZERO)
    pi = _sum_col(snaps, "retention_clv_pred_base")
    _eq_dm(err, cid, kpis, "", ("historical_net_contrib_total_base", hi), ("predicted_retention_clv_total_base", pi), ("portfolio_total_clv_base", hi + pi))
    for lbl, col, want in (("hist", "historical_net_contrib_base", hi), ("pred", "predicted_retention_clv_base", pi), ("total", "total_member_clv_base", hi + pi)):
        _eq(err, cid, f"sum(clv.{lbl})", _sum_col(clv, col), want)
    _zeros(err, cid, kpis, "migration_conservation_delta", "clv_closure_delta")


def _check_churn_winback_lift(cid: str, inp: _Obj, det: _Obj, kpis: _Obj, err: list[str]) -> None:
    pool, exp, out = _rows(inp, "churn_screening_pool_table"), _rows(inp, "winback_experiment_strata_table"), _rows(det, "strata_lift_rows")
    supp_t = pool_t = tm_t = cm_t = 0
    if len(pool) != len(exp) or len(out) != len(pool):
        err.append(f"{cid}: strata_lift_rows length mismatch (pool={len(pool)}, exp={len(exp)}, out={len(out)})")
    else:
        for i, (p, e, r) in enumerate(zip(pool, exp, out)):
            supp, pm = sum(int(p[k]) for k in _SUPP), int(p["total_pool_members"])
            ta, ca, tm, cm = int(p["treatment_assigned_members"]), int(p["control_assigned_members"]), int(e["treatment_members"]), int(e["control_members"])
            _eq(err, cid, f"strata[{i}].contactable", pm - supp, ta + ca)
            _eq(err, cid, f"strata[{i}].tm", tm, ta)
            _eq(err, cid, f"strata[{i}].cm", cm, ca)
            supp_t, pool_t, tm_t, cm_t = supp_t + supp, pool_t + pm, tm_t + tm, cm_t + cm
            if tm <= 0 or cm <= 0:
                err.append(f"{cid}: strata[{i}] requires treatment_members > 0 and control_members > 0")
                continue
            sc = _q2(_d(e["control_gross_profit_base"]) * Decimal(tm) / Decimal(cm))
            inc, cost = _d(e["treatment_gross_profit_base"]) - sc, _d(e["outreach_touch_cost_base"]) + _d(e["coupon_subsidy_cost_base"])
            _eq_dm(err, cid, r, f"strata[{i}].", ("scaled_control_baseline_gp_base", sc), ("incremental_gross_profit_base", inc), ("total_winback_cost_base", cost), ("net_incremental_profit_base", inc - cost))
    cont = pool_t - supp_t
    _eq_im(err, cid, kpis, ("total_pool_members", pool_t), ("total_suppressed_members", supp_t), ("total_contactable_members", cont), ("total_treatment_members", tm_t), ("total_control_members", cm_t))
    _eq(err, cid, "treat+ctrl == contactable", tm_t + cm_t, cont)
    ins, cs, ns = _sum_col(out, "incremental_gross_profit_base"), _sum_col(out, "total_winback_cost_base"), _sum_col(out, "net_incremental_profit_base")
    _eq_dm(err, cid, kpis, "", ("incremental_gross_profit_total_base", ins), ("total_campaign_cost_base", cs), ("net_winback_profit_total_base", ns), ("incremental_winback_roi", _q2(ns / cs)))
    _eq(err, cid, "inc_gp - total_cost", ins - cs, ns)
    _zeros(err, cid, kpis, "sample_conservation_delta", "winback_roi_closure_delta")


def _check_reverse_rma_cost(cid: str, inp: _Obj, det: _Obj, kpis: _Obj, err: list[str]) -> None:
    qc, var = _rows(inp, "rma_qc_reconciliation_table"), _rows(det, "rma_variance_rows")
    for i, (q, v) in _zip_eq(err, cid, "rma_variance_rows", qc, var):
        _eq(err, cid, f"rma[{i}].net_qty_delta", int(v["net_qty_delta_units"]), int(q["qc_received_units"]) - int(q["authorized_units"]))
        if int(q["unauthorized_units"]) < 0:
            err.append(f"{cid}: rma_qc[{i}].unauthorized_units must be >= 0")
    lg_r, disp = _rows(inp, "reverse_cost_ledger_table"), _rows(det, "disposition_cost_rows")
    for i, (lg, cr) in _zip_eq(err, cid, "disposition_cost_rows", lg_r, disp):
        d_ex = _d(lg["reverse_freight_cost_base"]) + _d(lg["qc_handling_cost_base"]) + _d(lg["refurbishment_cost_base"])
        net_s = _d(lg["salvage_gross_recovery_base"]) - d_ex
        _eq_dm(err, cid, cr, f"disp[{i}].", ("direct_reverse_expense_base", d_ex), ("total_four_component_cost_base", d_ex + _d(lg["grade_depreciation_loss_base"])), ("net_salvage_realization_base", net_s), ("unrecovered_net_loss_base", _d(lg["gross_return_value_base"]) - net_s))
    _eq_im(err, cid, kpis, ("total_authorized_units", sum(int(q["authorized_units"]) for q in qc)), ("total_qc_received_units", sum(int(q["qc_received_units"]) for q in qc)), ("total_unauthorized_units", sum(int(q["unauthorized_units"]) for q in qc)), ("discrepancy_rma_count", sum(1 for r in var if r["has_4d_discrepancy"] is True)))
    gs, sv, dr, gr = _sum_col(lg_r, "gross_return_value_base"), _sum_col(lg_r, "salvage_gross_recovery_base"), _sum_col(disp, "direct_reverse_expense_base"), _sum_col(lg_r, "grade_depreciation_loss_base")
    _eq_dm(err, cid, kpis, "", ("gross_return_value_total_base", gs), ("salvage_gross_recovery_total_base", sv), ("direct_reverse_expense_total_base", dr), ("grade_depreciation_total_base", gr), ("four_component_cost_total_base", dr + gr), ("net_salvage_realization_total_base", sv - dr))
    _wf_bridge(err, cid, _rows(det, "waterfall_steps"), sv, dr, sv - dr, "net_salvage_realization_total_base")
    _zeros(err, cid, kpis, "rma_cost_closure_delta")


def _check_multichannel_ad_iroas(cid: str, inp: _Obj, det: _Obj, kpis: _Obj, err: list[str]) -> None:
    ch_in, ch_out = _rows(inp, "channel_budget_pool_table"), _rows(det, "channel_allocation_rows")
    for i, (ci, co) in _zip_eq(err, cid, "channel_allocation_rows", ch_in, ch_out):
        al, cap = _d(co["allocated_active_budget_base"]), _d(ci["channel_cap_base"])
        if not (_ZERO <= al <= cap):
            err.append(f"{cid}: channel_alloc[{i}] {al} outside [0.00, {cap}]")
        _eq(err, cid, f"ch[{i}].effective_cpa", _d(co["effective_stage_cpa_base"]), _q2(_d(ci["target_cpa_base"]) * _d(ci["cpa_tolerance_multiplier"])))
    geo_all, geo_out = _rows(inp, "geo_holdout_pairs_table"), _rows(det, "geo_lift_pair_rows")
    valid = [p for p in geo_all if p["is_contaminated_excluded"] is False]
    for i, (gi, go) in _zip_eq(err, cid, "geo_lift_pair_rows", valid, geo_out):
        td, cd = _d(gi["treat_post_rev_base"]) - _d(gi["treat_pre_rev_base"]), _d(gi["ctrl_post_rev_base"]) - _d(gi["ctrl_pre_rev_base"])
        did = td - cd
        _eq_dm(err, cid, go, f"geo[{i}].", ("treat_delta_rev_base", td), ("ctrl_delta_rev_base", cd), ("did_incremental_rev_base", did), ("pair_iroas", _q2(did / _d(gi["incremental_ad_spend_base"]))), ("attribution_inflation_gap_base", _d(gi["platform_attributed_rev_base"]) - did))
    pool, res, act = _d(inp["total_budget_pool_base"]), _d(inp["contingency_reserve_budget_base"]), _sum_col(ch_out, "allocated_active_budget_base")
    plat, did_t, sp = _sum_col(valid, "platform_attributed_rev_base"), _sum_col(geo_out, "did_incremental_rev_base"), _sum_col(valid, "incremental_ad_spend_base")
    _eq_dm(err, cid, kpis, "", ("total_budget_pool_base", pool), ("contingency_reserve_budget_base", res), ("active_allocated_budget_total_base", act), ("platform_attributed_rev_total_base", plat), ("did_incremental_rev_total_base", did_t), ("geo_test_spend_total_base", sp), ("attribution_gap_total_base", plat - did_t), ("blended_geo_iroas", _q2(did_t / sp)))
    _eq(err, cid, "active + reserve", act + res, pool)
    _eq_im(err, cid, kpis, ("valid_geo_pair_count", len(geo_out)), ("excluded_contaminated_pair_count", len(geo_all) - len(geo_out)))
    _wf_bridge(err, cid, _rows(det, "waterfall_steps"), plat, plat - did_t, did_t, "did_incremental_rev_total_base")
    _zeros(err, cid, kpis, "budget_pool_closure_delta", "geo_iroas_closure_delta")


_DISPATCH: dict[str, _Checker] = {
    "category-strategy-tam-planner": _check_category_tam, "assortment-price-band-health": _check_assortment_health,
    "target-margin-pricing-simulator": _check_target_margin_pricing, "multilingual-listing-launch-gate": _check_multilingual_listing_gate,
    "omnichannel-rfm-clv-segmentation": _check_rfm_clv_segmentation, "customer-churn-winback-lift": _check_churn_winback_lift,
    "reverse-rma-disposition-cost": _check_reverse_rma_cost, "multichannel-ad-budget-iroas": _check_multichannel_ad_iroas,
}
WF3_GROWTH_MERCH_SLUGS: frozenset[str] = frozenset(_DISPATCH)


def verify_growth_merch_positive_math(slug: str, cid: str, inputs: _Obj, expected: _Obj, errors: list[str]) -> None:
    """Fail-closed dispatcher verifying exact Decimal identities for WF-3A slugs."""
    checker = _DISPATCH.get(slug)
    if checker is None:
        errors.append(f"{cid}: unsupported workflow slug {slug!r} in gt_growth_merch_assertions")
        return
    det = expected.get("deterministic_outputs")
    kpis = det.get("kpis") if isinstance(det, dict) else None
    if not isinstance(det, dict) or not isinstance(kpis, dict):
        errors.append(f"{cid}: deterministic_outputs and kpis must be objects for positive case")
        return
    try:
        checker(cid, inputs, det, kpis, errors)
    except (KeyError, InvalidOperation, TypeError, ValueError, ZeroDivisionError) as exc:
        errors.append(f"{cid}: Decimal math verification error: {exc}")
