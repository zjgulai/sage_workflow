"""Domain-specific deterministic Decimal assertions for WF-5A sourcing & 3PL packs."""

from __future__ import annotations

from collections.abc import Callable
from decimal import Decimal, InvalidOperation
from typing import Any

from workflows_store._shared.gt_domain_assertions import _ZERO, _d, _eq, _q2, _rows, _sum_col, _zero_str
from workflows_store._shared.gt_growth_merch_assertions import _eq_dm, _eq_im, _wf_bridge, _zip_eq

_Obj = dict[str, Any]
_Checker = Callable[[str, _Obj, _Obj, _Obj, list[str]], None]
_ONE, _HUNDRED, _MILLION, _DAYS_YR = Decimal("1.00"), Decimal("100"), Decimal("1000000"), Decimal(365)
_A_OTIF, _A_DPPM = Decimal("95.00"), Decimal("1500.00")
_B_OTIF, _B_DPPM, _CONC_GATE = Decimal("90.00"), Decimal("3500.00"), Decimal("40.00")


def _sum_i(rows: list[_Obj], col: str) -> int:
    return sum(int(r[col]) for r in rows)


def _cnt(rows: list[_Obj], key: str, val: Any = True) -> int:
    return sum(1 for r in rows if (r[key] is True if val is True else r[key] == val))


def _pct(num: Decimal | int, den: Decimal | int, scale: Decimal = _HUNDRED) -> Decimal:
    return _q2(Decimal(num) * scale / Decimal(den))


def _check_oem_sourcing_rank(cid: str, inp: _Obj, det: _Obj, kpis: _Obj, err: list[str]) -> None:
    c_in, c_out = _rows(inp, "supplier_capability_table"), _rows(det, "capability_score_rows")
    for i, (si, so) in _zip_eq(err, cid, "capability_score_rows", c_in, c_out):
        wq, wd, wc, wcp = _d(si["quality_weight"]), _d(si["delivery_weight"]), _d(si["cost_weight"]), _d(si["compliance_weight"])
        _eq(err, cid, f"cap[{i}].weight_sum", wq + wd + wc + wcp, _ONE)
        ws = _q2(_d(si["quality_score"]) * wq + _d(si["delivery_score"]) * wd + _d(si["cost_score"]) * wc + _d(si["compliance_score"]) * wcp)
        _eq(err, cid, f"cap[{i}].weighted_capability_score", _d(so["weighted_capability_score"]), ws)
        _eq(err, cid, f"cap[{i}].qualification_gate_passed", bool(so["qualification_gate_passed"]), bool(si["cert_iso9001_valid"]) and bool(si["export_cert_valid"]))
    q_in, q_out = _rows(inp, "moq_tiered_quote_table"), _rows(det, "tiered_landed_quote_rows")
    for i, (qi, qo) in _zip_eq(err, cid, "tiered_landed_quote_rows", q_in, q_out):
        u_cost = _d(qi["exw_unit_price_base"]) + _d(qi["inland_export_freight_unit_base"]) + _d(qi["duty_tariff_unit_base"]) + _d(qi["tooling_amort_unit_base"])
        qty = int(qi["order_qty_units"])
        _eq_dm(err, cid, qo, f"quote[{i}].", ("unit_landed_cost_base", u_cost), ("tier_total_landed_spend_base", _q2(Decimal(qty) * u_cost)))
        _eq(err, cid, f"quote[{i}].moq_compliant", bool(qo["moq_compliant"]), qty >= int(qi["tier_moq_units"]))
    qual = _cnt(c_out, "qualification_gate_passed")
    _eq_im(err, cid, kpis, ("evaluated_supplier_count", len(c_out)), ("qualified_supplier_count", qual), ("disqualified_supplier_count", len(c_out) - qual), ("evaluated_quote_tier_count", len(q_out)), ("moq_compliant_quote_count", _cnt(q_out, "moq_compliant")))
    if not q_out:
        err.append(f"{cid}: tiered_landed_quote_rows must be non-empty")
    else:
        units = [_d(r["unit_landed_cost_base"]) for r in q_out]
        lo, hi = min(units), max(units)
        _eq_dm(err, cid, kpis, "", ("total_quoted_landed_spend_base", _sum_col(q_out, "tier_total_landed_spend_base")), ("lowest_unit_landed_cost_base", lo), ("highest_unit_landed_cost_base", hi), ("unit_quote_spread_base", hi - lo))
    _zero_str(err, cid, kpis, "sourcing_rank_closure_delta")


def _check_oem_should_cost_tco(cid: str, inp: _Obj, det: _Obj, kpis: _Obj, err: list[str]) -> None:
    b_in, b_out = _rows(inp, "bom_should_cost_table"), _rows(det, "bom_variance_rows")
    for i, (bi, bo) in _zip_eq(err, cid, "bom_variance_rows", b_in, b_out):
        q_u, s_u, vol = _d(bi["supplier_quoted_unit_base"]), _d(bi["should_cost_unit_base"]), Decimal(int(bi["annual_volume_units"]))
        aq, as_ = _q2(vol * q_u), _q2(vol * s_u)
        _eq_dm(err, cid, bo, f"bom[{i}].", ("unit_overquote_delta_base", q_u - s_u), ("annual_quoted_total_base", aq), ("annual_should_cost_total_base", as_), ("annual_negotiation_target_base", aq - as_))
    t_in, t_out = _rows(inp, "payment_tco_scenarios_table"), _rows(det, "tco_npv_rows")
    for i, (ti, to) in _zip_eq(err, cid, "tco_npv_rows", t_in, t_out):
        po, dt = _d(ti["annual_po_spend_base"]), int(ti["payment_term_days"]) - int(ti["baseline_term_days"])
        gross = po + _d(ti["logistics_duty_tco_base"]) + _d(ti["quality_rework_tco_base"])
        npv = _q2(po * _d(ti["annual_wacc_rate"]) * Decimal(dt) / _DAYS_YR)
        _eq(err, cid, f"tco[{i}].term_delta_days", int(to["term_delta_days"]), dt)
        _eq_dm(err, cid, to, f"tco[{i}].", ("gross_tco_base", gross), ("working_capital_npv_benefit_base", npv), ("net_tco_after_npv_base", gross - npv))
    cl_in, cl_out = _rows(inp, "contract_clause_audit_table"), _rows(det, "clause_delta_rows")
    for i, (ci, co) in _zip_eq(err, cid, "clause_delta_rows", cl_in, cl_out):
        _eq(err, cid, f"clause[{i}].clause_gap_base", _d(co["clause_gap_base"]), _d(ci["quoted_cap_value_base"]) - _d(ci["benchmark_cap_value_base"]))
        _eq(err, cid, f"clause[{i}].is_redline_breach", bool(co["is_redline_breach"]), bool(ci["is_redline_breach"]))
    qt, st = _sum_col(b_out, "annual_quoted_total_base"), _sum_col(b_out, "annual_should_cost_total_base")
    gt, npvt = _sum_col(t_out, "gross_tco_base"), _sum_col(t_out, "working_capital_npv_benefit_base")
    _eq_dm(err, cid, kpis, "", ("total_annual_quoted_base", qt), ("total_annual_should_cost_base", st), ("total_negotiation_savings_base", qt - st), ("total_gross_tco_base", gt), ("total_payment_npv_benefit_base", npvt), ("total_net_tco_base", gt - npvt))
    _eq(err, cid, "sum(bom.annual_negotiation_target_base)", _sum_col(b_out, "annual_negotiation_target_base"), qt - st)
    _eq(err, cid, "sum(tco.net_tco_after_npv_base)", _sum_col(t_out, "net_tco_after_npv_base"), gt - npvt)
    _eq_im(err, cid, kpis, ("redline_breach_clause_count", _cnt(cl_out, "is_redline_breach")))
    _wf_bridge(err, cid, _rows(det, "waterfall_steps"), qt, qt - st, st, "total_annual_should_cost_base")
    _zero_str(err, cid, kpis, "should_cost_tco_closure_delta")


def _check_incoming_qc_aql(cid: str, inp: _Obj, det: _Obj, kpis: _Obj, err: list[str]) -> None:
    l_in, l_out = _rows(inp, "aql_lot_inspection_table"), _rows(det, "lot_verdict_rows")
    for i, (li, lo) in _zip_eq(err, cid, "lot_verdict_rows", l_in, l_out):
        lot_u, samp_u = int(li["lot_size_units"]), int(li["sample_size_units"])
        m_ac, m_re, n_ac, n_re = int(li["aql_major_ac"]), int(li["aql_major_re"]), int(li["aql_minor_ac"]), int(li["aql_minor_re"])
        cr, mj, mn = int(li["critical_defects"]), int(li["major_defects"]), int(li["minor_defects"])
        if not (0 < samp_u <= lot_u) or m_re != m_ac + 1 or n_re != n_ac + 1 or min(cr, mj, mn) < 0:
            err.append(f"{cid}: aql_lot[{i}] invalid sampling/Ac-Re/defect bounds")
            continue
        tot_d = cr + mj + mn
        _eq(err, cid, f"lot[{i}].total_defect_units", int(lo["total_defect_units"]), tot_d)
        _eq(err, cid, f"lot[{i}].defect_rate_pct", _d(lo["defect_rate_pct"]), _pct(tot_d, samp_u))
        _eq(err, cid, f"lot[{i}].lot_acceptance_verdict", str(lo["lot_acceptance_verdict"]), "ACCEPT" if (cr == 0 and mj <= m_ac and mn <= n_ac) else "REJECT")
    sp_in, sp_out = _rows(inp, "lab_spec_tolerance_table"), _rows(det, "spec_tolerance_rows")
    _eq(err, cid, "sum(lab_spec.spec_weight)", _sum_col(sp_in, "spec_weight"), _ONE)
    for i, (si, so) in _zip_eq(err, cid, "spec_tolerance_rows", sp_in, sp_out):
        ok = _d(si["lower_spec_limit"]) <= _d(si["measured_value"]) <= _d(si["upper_spec_limit"])
        _eq(err, cid, f"spec[{i}].within_tolerance", bool(so["within_tolerance"]), ok)
        _eq(err, cid, f"spec[{i}].weighted_pass_contribution_pct", _d(so["weighted_pass_contribution_pct"]), _q2(_d(si["spec_weight"]) * _HUNDRED) if ok else _ZERO)
    tot_l, tot_s, tot_def = _sum_i(l_in, "lot_size_units"), _sum_i(l_in, "sample_size_units"), _sum_i(l_out, "total_defect_units")
    acc, rej = _cnt(l_out, "lot_acceptance_verdict", "ACCEPT"), _cnt(l_out, "lot_acceptance_verdict", "REJECT")
    _eq_im(err, cid, kpis, ("total_lot_units", tot_l), ("total_sampled_units", tot_s), ("total_defect_units", tot_def), ("accepted_lot_count", acc), ("rejected_lot_count", rej))
    _eq(err, cid, "accepted + rejected == len(lots)", acc + rej, len(l_out))
    _eq_dm(err, cid, kpis, "", ("blended_defect_rate_pct", _pct(tot_def, tot_s)), ("weighted_tolerance_pass_rate_pct", _sum_col(sp_out, "weighted_pass_contribution_pct")))
    _zero_str(err, cid, kpis, "aql_gate_closure_delta")


def _check_supplier_otif_scorecard(cid: str, inp: _Obj, det: _Obj, kpis: _Obj, err: list[str]) -> None:
    p_in, p_out = _rows(inp, "supplier_performance_table"), _rows(det, "supplier_scorecard_rows")
    tot_spend = _sum_col(p_in, "annual_spend_base")
    if tot_spend <= _ZERO:
        err.append(f"{cid}: total_annual_spend_base must be > 0.00")
        return
    for i, (si, so) in _zip_eq(err, cid, "supplier_scorecard_rows", p_in, p_out):
        sh, ot_u, ins, df = int(si["total_shipments"]), int(si["on_time_and_in_full_shipments"]), int(si["inspected_units"]), int(si["defect_units"])
        if sh <= 0 or not (0 <= ot_u <= sh) or ins <= 0 or not (0 <= df <= ins):
            err.append(f"{cid}: supplier[{i}] invalid shipment/inspection bounds")
            continue
        otif, dppm, share = _pct(ot_u, sh), _pct(df, ins, _MILLION), _pct(_d(si["annual_spend_base"]), tot_spend)
        tier = "TIER_A" if (otif >= _A_OTIF and dppm <= _A_DPPM) else ("TIER_B" if (otif >= _B_OTIF and dppm <= _B_DPPM) else "TIER_C")
        _eq_dm(err, cid, so, f"sup[{i}].", ("otif_rate_pct", otif), ("dppm_score", dppm), ("spend_share_pct", share), ("hhi_component", _q2(share * share)))
        _eq(err, cid, f"sup[{i}].vendor_tier", str(so["vendor_tier"]), tier)
        _eq(err, cid, f"sup[{i}].rectification_required", bool(so["rectification_required"]), tier == "TIER_C" or share > _CONC_GATE)
    t_sh, t_ot, t_ins, t_df = _sum_i(p_in, "total_shipments"), _sum_i(p_in, "on_time_and_in_full_shipments"), _sum_i(p_in, "inspected_units"), _sum_i(p_in, "defect_units")
    _eq_im(err, cid, kpis, ("supplier_count", len(p_out)), ("total_shipments", t_sh), ("total_otif_shipments", t_ot), ("total_inspected_units", t_ins), ("total_defect_units", t_df), ("rectification_vendor_count", _cnt(p_out, "rectification_required")))
    _eq_dm(err, cid, kpis, "", ("portfolio_otif_rate_pct", _pct(t_ot, t_sh)), ("portfolio_dppm_score", _pct(t_df, t_ins, _MILLION)), ("total_annual_spend_base", tot_spend), ("spend_hhi_index", _sum_col(p_out, "hhi_component")))
    _zero_str(err, cid, kpis, "scorecard_closure_delta")


def _check_3pl_zone_network(cid: str, inp: _Obj, det: _Obj, kpis: _Obj, err: list[str]) -> None:
    z_in, z_out = _rows(inp, "zip_zone_demand_table"), _rows(det, "zone_allocation_rows")
    for i, (zi, zo) in _zip_eq(err, cid, "zone_allocation_rows", z_in, z_out):
        oc = Decimal(int(zi["order_count"]))
        s_t, m_t = _q2(oc * _d(zi["single_node_ship_cost_per_order_base"])), _q2(oc * _d(zi["multi_node_ship_cost_per_order_base"]))
        _eq_dm(err, cid, zo, f"zone[{i}].", ("single_node_zone_ship_total_base", s_t), ("multi_node_zone_ship_total_base", m_t), ("zone_shipping_savings_base", s_t - m_t))
    w_in, w_out = _rows(inp, "warehouse_node_cost_table"), _rows(det, "warehouse_cost_rows")
    for i, (wi, wo) in _zip_eq(err, cid, "warehouse_cost_rows", w_in, w_out):
        st = _q2(Decimal(int(wi["pallet_slots"])) * _d(wi["monthly_storage_rate_per_pallet_base"]))
        _eq_dm(err, cid, wo, f"wh[{i}].", ("monthly_storage_cost_base", st), ("node_fixed_and_storage_total_base", st + _d(wi["inbound_drayage_fixed_base"])))
    tot_ord = _sum_i(z_in, "order_count")
    s_tot, m_tot, wh_tot = _sum_col(z_out, "single_node_zone_ship_total_base"), _sum_col(z_out, "multi_node_zone_ship_total_base"), _sum_col(w_out, "node_fixed_and_storage_total_base")
    w_days = _q2(sum((Decimal(int(r["order_count"])) * _d(r["transit_days_multi_node"]) for r in z_in), _ZERO) / Decimal(tot_ord))
    _eq_im(err, cid, kpis, ("total_order_count", tot_ord), ("active_warehouse_count", len(w_out)))
    _eq_dm(err, cid, kpis, "", ("single_node_shipping_total_base", s_tot), ("multi_node_shipping_total_base", m_tot), ("gross_shipping_savings_base", s_tot - m_tot), ("total_storage_and_drayage_base", wh_tot), ("multi_node_total_network_cost_base", m_tot + wh_tot), ("net_network_savings_base", s_tot - (m_tot + wh_tot)), ("weighted_avg_transit_days", w_days))
    _zero_str(err, cid, kpis, "network_cost_closure_delta")


def _check_last_mile_carrier_audit(cid: str, inp: _Obj, det: _Obj, kpis: _Obj, err: list[str]) -> None:
    s_in, s_out = _rows(inp, "carrier_sla_lane_table"), _rows(det, "carrier_sla_rows")
    for i, (si, so) in _zip_eq(err, cid, "carrier_sla_rows", s_in, s_out):
        tp, ot, dm = int(si["total_parcels"]), int(si["on_time_parcels"]), int(si["damaged_parcels"])
        if tp <= 0 or not (0 <= ot <= tp) or not (0 <= dm <= tp):
            err.append(f"{cid}: carrier_sla[{i}] invalid parcel counts")
            continue
        _eq_dm(err, cid, so, f"sla[{i}].", ("otd_rate_pct", _pct(ot, tp)), ("damage_rate_pct", _pct(dm, tp)))
    p_in, p_out = _rows(inp, "parcel_invoice_audit_table"), _rows(det, "invoice_audit_rows")
    for i, (pi, po) in _zip_eq(err, cid, "invoice_audit_rows", p_in, p_out):
        dim_w = _q2((_d(pi["length_in"]) * _d(pi["width_in"]) * _d(pi["height_in"])) / _d(pi["dim_divisor"]))
        bill_w = max(_d(pi["actual_weight_lb"]), dim_w)
        base_f = _q2(bill_w * _d(pi["contract_rate_per_lb_base"]))
        aud_t = base_f + _d(pi["expected_fuel_surcharge_base"]) + _d(pi["expected_residential_surcharge_base"])
        var = _d(pi["billed_total_charge_base"]) - aud_t
        _eq_dm(err, cid, po, f"inv[{i}].", ("dim_weight_lb", dim_w), ("billable_weight_lb", bill_w), ("audited_base_freight_base", base_f), ("audited_total_charge_base", aud_t), ("surcharge_audit_variance_base", var))
        _eq(err, cid, f"inv[{i}].is_overbilled", bool(po["is_overbilled"]), var > _ZERO)
    t_p, t_ot, t_dm = _sum_i(s_in, "total_parcels"), _sum_i(s_in, "on_time_parcels"), _sum_i(s_in, "damaged_parcels")
    b_tot, a_tot = _sum_col(p_in, "billed_total_charge_base"), _sum_col(p_out, "audited_total_charge_base")
    _eq_im(err, cid, kpis, ("total_parcels_audited", t_p), ("overbilled_parcel_count", _cnt(p_out, "is_overbilled")))
    _eq_dm(err, cid, kpis, "", ("blended_otd_rate_pct", _pct(t_ot, t_p)), ("blended_damage_rate_pct", _pct(t_dm, t_p)), ("total_billed_charge_base", b_tot), ("total_audited_charge_base", a_tot), ("total_overbilling_variance_base", b_tot - a_tot))
    _eq(err, cid, "sum(inv.surcharge_audit_variance_base)", _sum_col(p_out, "surcharge_audit_variance_base"), b_tot - a_tot)
    _zero_str(err, cid, kpis, "carrier_audit_closure_delta")


def _check_cross_wh_transfer(cid: str, inp: _Obj, det: _Obj, kpis: _Obj, err: list[str]) -> None:
    a_in, a_out = _rows(inp, "warehouse_atp_table"), _rows(det, "atp_allocation_rows")
    for i, (ai, ao) in _zip_eq(err, cid, "atp_allocation_rows", a_in, a_out):
        _eq(err, cid, f"atp[{i}].available_to_promise_units", int(ao["available_to_promise_units"]), int(ai["on_hand_units"]) - int(ai["reserved_units"]) + int(ai["inbound_available_units"]))
    t_in, t_out = _rows(inp, "transfer_candidate_table"), _rows(det, "transfer_plan_rows")
    for i, (ti, to) in _zip_eq(err, cid, "transfer_plan_rows", t_in, t_out):
        gm, cost = _q2(Decimal(int(ti["transfer_units"])) * _d(ti["unit_gross_margin_base"])), _d(ti["transfer_freight_cost_base"]) + _d(ti["placement_handling_fee_base"])
        _eq_dm(err, cid, to, f"xfer[{i}].", ("avoided_stockout_gross_margin_base", gm), ("total_transfer_cost_base", cost), ("transfer_net_benefit_base", gm - cost))
        _eq(err, cid, f"xfer[{i}].recommend_execute", bool(to["recommend_execute"]), gm - cost > _ZERO)
    oh, rs, ib = _sum_i(a_in, "on_hand_units"), _sum_i(a_in, "reserved_units"), _sum_i(a_in, "inbound_available_units")
    atp_t, gm_t, c_t = oh - rs + ib, _sum_col(t_out, "avoided_stockout_gross_margin_base"), _sum_col(t_out, "total_transfer_cost_base")
    _eq_im(err, cid, kpis, ("total_on_hand_units", oh), ("total_reserved_units", rs), ("total_inbound_available_units", ib), ("total_atp_units", atp_t), ("recommended_transfer_count", _cnt(t_out, "recommend_execute")))
    _eq(err, cid, "sum(atp.available_to_promise_units)", _sum_i(a_out, "available_to_promise_units"), atp_t)
    _eq_dm(err, cid, kpis, "", ("total_avoided_margin_base", gm_t), ("total_transfer_cost_base", c_t), ("total_transfer_net_benefit_base", gm_t - c_t))
    _eq(err, cid, "sum(xfer.transfer_net_benefit_base)", _sum_col(t_out, "transfer_net_benefit_base"), gm_t - c_t)
    _zero_str(err, cid, kpis, "transfer_plan_closure_delta")


def _check_shrinkage_claim_recovery(cid: str, inp: _Obj, det: _Obj, kpis: _Obj, err: list[str]) -> None:
    s_in, s_out = _rows(inp, "shrinkage_ledger_table"), _rows(det, "shrinkage_claim_rows")
    for i, (si, so) in _zip_eq(err, cid, "shrinkage_claim_rows", s_in, s_out):
        sh_u = max(0, int(si["shipped_or_book_units"]) - int(si["received_or_counted_units"]))
        gross, open_w = _q2(Decimal(sh_u) * _d(si["unit_reimbursement_value_base"])), int(si["days_since_event"]) <= int(si["claim_window_limit_days"])
        _eq(err, cid, f"shrink[{i}].shrinkage_units", int(so["shrinkage_units"]), sh_u)
        _eq(err, cid, f"shrink[{i}].claim_window_open", bool(so["claim_window_open"]), open_w)
        _eq_dm(err, cid, so, f"shrink[{i}].", ("gross_claim_value_base", gross), ("net_recoverable_claim_base", max(_ZERO, gross - _d(si["already_reimbursed_base"])) if open_w else _ZERO))
    r_in, r_out = _rows(inp, "refund_without_return_table"), _rows(det, "refund_leakage_rows")
    for i, (ri, ro) in _zip_eq(err, cid, "refund_leakage_rows", r_in, r_out):
        leak = (ri["return_received"] is False) and (int(ri["days_past_return_due"]) > int(ri["return_due_grace_days"]))
        _eq(err, cid, f"refund[{i}].is_unreturned_leakage", bool(ro["is_unreturned_leakage"]), leak)
        _eq(err, cid, f"refund[{i}].leakage_exposure_base", _d(ro["leakage_exposure_base"]), _d(ri["refunded_amount_base"]) if leak else _ZERO)
    g_tot, alr_tot, net_tot, lk_tot = _sum_col(s_out, "gross_claim_value_base"), _sum_col(s_in, "already_reimbursed_base"), _sum_col(s_out, "net_recoverable_claim_base"), _sum_col(r_out, "leakage_exposure_base")
    open_cnt = sum(1 for r in s_out if r["claim_window_open"] is True and _d(r["net_recoverable_claim_base"]) > _ZERO)
    _eq_im(err, cid, kpis, ("total_shrinkage_units", _sum_i(s_out, "shrinkage_units")), ("open_claim_count", open_cnt), ("refund_leakage_order_count", _cnt(r_out, "is_unreturned_leakage")))
    _eq_dm(err, cid, kpis, "", ("gross_shrinkage_claim_total_base", g_tot), ("already_reimbursed_total_base", alr_tot), ("net_recoverable_claim_total_base", net_tot), ("refund_leakage_total_base", lk_tot), ("total_recovery_opportunity_base", net_tot + lk_tot))
    _wf_bridge(err, cid, _rows(det, "waterfall_steps"), g_tot, g_tot - net_tot, net_tot, "net_recoverable_claim_total_base")
    _zero_str(err, cid, kpis, "shrinkage_claim_closure_delta")


_DISPATCH: dict[str, _Checker] = {
    "oem-supplier-sourcing-quote-rank": _check_oem_sourcing_rank, "oem-should-cost-tco-negotiation": _check_oem_should_cost_tco,
    "incoming-qc-aql-inspection-gate": _check_incoming_qc_aql, "supplier-otif-quality-scorecard": _check_supplier_otif_scorecard,
    "overseas-3pl-zone-network-cost": _check_3pl_zone_network, "last-mile-carrier-sla-rate-audit": _check_last_mile_carrier_audit,
    "cross-warehouse-transfer-planner": _check_cross_wh_transfer, "fba-3pl-shrinkage-claim-recovery": _check_shrinkage_claim_recovery,
}
WF4_SOURCING_3PL_SLUGS: frozenset[str] = frozenset(_DISPATCH)


def verify_sourcing_3pl_positive_math(slug: str, cid: str, inputs: _Obj, expected: _Obj, errors: list[str]) -> None:
    """Fail-closed dispatcher verifying exact Decimal identities for WF-5A slugs."""
    checker = _DISPATCH.get(slug)
    if checker is None:
        errors.append(f"{cid}: unsupported workflow slug {slug!r} in gt_sourcing_3pl_assertions")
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
