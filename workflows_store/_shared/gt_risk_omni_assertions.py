"""Domain-specific deterministic Decimal assertions for WF-5B risk & omni packs."""

from __future__ import annotations

from collections.abc import Callable
from decimal import Decimal, InvalidOperation
from typing import Any

from workflows_store._shared.gt_domain_assertions import _ZERO, _d, _eq, _q2, _rows, _sum_col, _zero_str
from workflows_store._shared.gt_growth_merch_assertions import _eq_dm, _eq_im, _wf_bridge, _zip_eq

_Obj = dict[str, Any]
_Checker = Callable[[str, _Obj, _Obj, _Obj, list[str]], None]
_ONE, _HUNDRED, _DAYS_YR = Decimal("1.00"), Decimal("100"), Decimal(365)


def _sum_i(rows: list[_Obj], col: str) -> int:
    return sum(int(r[col]) for r in rows)


def _cnt(rows: list[_Obj], key: str, val: Any = True) -> int:
    return sum(1 for r in rows if (r[key] is True if val is True else r[key] == val))


def _pct(num: Decimal | int, den: Decimal | int) -> Decimal:
    return _q2(Decimal(num) * _HUNDRED / Decimal(den))


def _check_account_health_poa(cid: str, inp: _Obj, det: _Obj, kpis: _Obj, err: list[str]) -> None:
    m_in, m_out = _rows(inp, "account_metrics_table"), _rows(det, "account_health_rows")
    for i, (mi, mo) in _zip_eq(err, cid, "account_health_rows", m_in, m_out):
        tot, df, lt, vt = int(mi["total_orders"]), int(mi["defect_orders"]), int(mi["late_ship_orders"]), int(mi["valid_tracking_orders"])
        if tot <= 0 or not (0 <= df <= tot) or not (0 <= lt <= tot) or not (0 <= vt <= tot):
            err.append(f"{cid}: account_metrics[{i}] invalid order/defect bounds")
            continue
        odr, lsr, vtr = _pct(df, tot), _pct(lt, tot), _pct(vt, tot)
        ob, lb, vb, ab = _d(mi["odr_limit_pct"]) - odr, _d(mi["lsr_limit_pct"]) - lsr, vtr - _d(mi["vtr_min_pct"]), int(mi["ahr_score"]) - int(mi["ahr_deactivation_floor"])
        _eq_dm(err, cid, mo, f"ah[{i}].", ("odr_pct", odr), ("lsr_pct", lsr), ("vtr_pct", vtr), ("odr_buffer_pct", ob), ("lsr_buffer_pct", lb), ("vtr_buffer_pct", vb))
        _eq(err, cid, f"ah[{i}].ahr_buffer_points", int(mo["ahr_buffer_points"]), ab)
        _eq(err, cid, f"ah[{i}].deactivation_risk_flag", bool(mo["deactivation_risk_flag"]), ob < _ZERO or lb < _ZERO or vb < _ZERO or ab < 0)
    v_in, v_out = _rows(inp, "policy_violation_poa_table"), _rows(det, "violation_poa_rows")
    for i, (vi, vo) in _zip_eq(err, cid, "violation_poa_rows", v_in, v_out):
        req, ver = int(vi["required_evidence_items"]), int(vi["verified_evidence_items"])
        if req <= 0 or not (0 <= ver <= req):
            err.append(f"{cid}: violation_poa[{i}] invalid evidence bounds")
            continue
        _eq(err, cid, f"poa[{i}].poa_completeness_pct", _d(vo["poa_completeness_pct"]), _pct(ver, req))
        _eq(err, cid, f"poa[{i}].poa_ready", bool(vo["poa_ready"]), ver >= req)
    t_ord, p_rdy = _sum_i(m_in, "total_orders"), _cnt(v_out, "poa_ready")
    _eq_im(err, cid, kpis, ("evaluated_store_count", len(m_out)), ("deactivation_risk_store_count", _cnt(m_out, "deactivation_risk_flag")), ("total_orders_evaluated", t_ord), ("total_violation_points", _sum_i(v_in, "severity_points")), ("poa_ready_count", p_rdy), ("poa_incomplete_count", len(v_out) - p_rdy))
    _eq_dm(err, cid, kpis, "", ("blended_odr_pct", _pct(_sum_i(m_in, "defect_orders"), t_ord)), ("blended_lsr_pct", _pct(_sum_i(m_in, "late_ship_orders"), t_ord)), ("blended_vtr_pct", _pct(_sum_i(m_in, "valid_tracking_orders"), t_ord)), ("total_at_risk_funds_base", _sum_col(v_in, "at_risk_funds_base")), ("overall_poa_completeness_pct", _pct(_sum_i(v_in, "verified_evidence_items"), _sum_i(v_in, "required_evidence_items"))))
    _zero_str(err, cid, kpis, "account_health_closure_delta")


def _check_brand_ip_dispute(cid: str, inp: _Obj, det: _Obj, kpis: _Obj, err: list[str]) -> None:
    c_in, c_out = _rows(inp, "contract_redline_table"), _rows(det, "contract_redline_rows")
    for i, (ci, co) in _zip_eq(err, cid, "contract_redline_rows", c_in, c_out):
        delta, av_ok = _d(ci["counterparty_liability_cap_base"]) - _d(ci["standard_liability_cap_base"]), bool(ci["signatory_authorized"]) and bool(ci["jurisdiction_acceptable"])
        _eq(err, cid, f"clause[{i}].liability_cap_delta_base", _d(co["liability_cap_delta_base"]), delta)
        _eq(err, cid, f"clause[{i}].authority_and_venue_pass", bool(co["authority_and_venue_pass"]), av_ok)
        _eq(err, cid, f"clause[{i}].clause_redline_breach", bool(co["clause_redline_breach"]), delta > _ZERO or not av_ok)
    i_in, i_out = _rows(inp, "ip_dispute_exposure_table"), _rows(det, "ip_exposure_rows")
    for i, (ii, io) in _zip_eq(err, cid, "ip_exposure_rows", i_in, i_out):
        gross = _d(ii["frozen_escrow_base"]) + _d(ii["estimated_settlement_base"]) + _d(ii["defense_legal_fee_base"])
        _eq_dm(err, cid, io, f"ip[{i}].", ("gross_dispute_exposure_base", gross), ("net_dispute_exposure_base", gross - _d(ii["insurance_recovery_base"])))
    g_tot, ins_tot = _sum_col(i_out, "gross_dispute_exposure_base"), _sum_col(i_in, "insurance_recovery_base")
    _eq_im(err, cid, kpis, ("audited_clause_count", len(c_out)), ("redline_breach_count", _cnt(c_out, "clause_redline_breach")), ("authority_venue_fail_count", len(c_out) - _cnt(c_out, "authority_and_venue_pass")))
    _eq_dm(err, cid, kpis, "", ("total_liability_cap_delta_base", _sum_col(c_out, "liability_cap_delta_base")), ("total_frozen_escrow_base", _sum_col(i_in, "frozen_escrow_base")), ("total_gross_ip_exposure_base", g_tot), ("total_insurance_recovery_base", ins_tot), ("total_net_ip_exposure_base", g_tot - ins_tot))
    _eq(err, cid, "sum(ip.net_dispute_exposure_base)", _sum_col(i_out, "net_dispute_exposure_base"), g_tot - ins_tot)
    _wf_bridge(err, cid, _rows(det, "waterfall_steps"), g_tot, ins_tot, g_tot - ins_tot, "total_net_ip_exposure_base")
    _zero_str(err, cid, kpis, "contract_exposure_closure_delta")


def _check_product_safety_recall(cid: str, inp: _Obj, det: _Obj, kpis: _Obj, err: list[str]) -> None:
    l_in, l_out = _rows(inp, "lot_trace_inventory_table"), _rows(det, "lot_recall_rows")
    for i, (li, lo) in _zip_eq(err, cid, "lot_recall_rows", l_in, l_out):
        prod, shp, hld = int(li["produced_units"]), int(li["shipped_to_buyer_units"]), int(li["warehouse_hold_units"])
        unacc = prod - shp - hld
        if prod <= 0 or shp < 0 or hld < 0 or unacc < 0:
            err.append(f"{cid}: lot_trace[{i}] invalid unit bounds")
            continue
        rev, wo = _q2(Decimal(shp) * _d(li["reverse_logistics_unit_base"])), _q2(Decimal(prod) * _d(li["unit_cogs_base"]))
        disp = _q2(Decimal(hld) * _d(li["disposal_unit_base"]) + Decimal(shp) * _d(li["remediation_credit_unit_base"]))
        _eq(err, cid, f"lot[{i}].unaccounted_units", int(lo["unaccounted_units"]), unacc)
        _eq_dm(err, cid, lo, f"lot[{i}].", ("reverse_logistics_cost_base", rev), ("inventory_writeoff_cost_base", wo), ("disposal_and_remediation_cost_base", disp), ("lot_total_recall_cost_base", rev + wo + disp))
    s_in, s_out = _rows(inp, "safety_incident_severity_table"), _rows(det, "incident_severity_rows")
    for i, (si, so) in _zip_eq(err, cid, "incident_severity_rows", s_in, s_out):
        inj, rep, thr = bool(si["injury_or_thermal_flag"]), int(si["reported_incidents"]), int(si["mandatory_report_threshold"])
        tier = "CLASS_I_CRITICAL" if inj else ("CLASS_II_MANDATORY" if rep >= thr else "CLASS_III_ADVISORY")
        _eq(err, cid, f"inc[{i}].mandatory_filing_triggered", bool(so["mandatory_filing_triggered"]), inj or (rep >= thr))
        _eq(err, cid, f"inc[{i}].severity_tier", str(so["severity_tier"]), tier)
    t_prod, t_shp, t_hld = _sum_i(l_in, "produced_units"), _sum_i(l_in, "shipped_to_buyer_units"), _sum_i(l_in, "warehouse_hold_units")
    r_tot, w_tot, d_tot = _sum_col(l_out, "reverse_logistics_cost_base"), _sum_col(l_out, "inventory_writeoff_cost_base"), _sum_col(l_out, "disposal_and_remediation_cost_base")
    _eq_im(err, cid, kpis, ("traced_lot_count", len(l_out)), ("total_produced_units", t_prod), ("total_shipped_buyer_units", t_shp), ("total_warehouse_hold_units", t_hld), ("total_unaccounted_units", t_prod - t_shp - t_hld), ("mandatory_filing_incident_count", _cnt(s_out, "mandatory_filing_triggered")))
    _eq_dm(err, cid, kpis, "", ("total_reverse_logistics_cost_base", r_tot), ("total_inventory_writeoff_base", w_tot), ("total_disposal_remediation_base", d_tot), ("total_recall_cost_base", r_tot + w_tot + d_tot))
    _eq(err, cid, "sum(lot.lot_total_recall_cost_base)", _sum_col(l_out, "lot_total_recall_cost_base"), r_tot + w_tot + d_tot)
    _zero_str(err, cid, kpis, "recall_cost_closure_delta")


def _check_order_fraud_risk(cid: str, inp: _Obj, det: _Obj, kpis: _Obj, err: list[str]) -> None:
    o_in, o_out = _rows(inp, "order_risk_signal_table"), _rows(det, "order_risk_rows")
    for i, (oi, oo) in _zip_eq(err, cid, "order_risk_rows", o_in, o_out):
        score = (30 if bool(oi["avs_mismatch"]) else 0) + (25 if bool(oi["cvv_mismatch"]) else 0) + (25 if bool(oi["bin_ip_country_mismatch"]) else 0) + min(20, int(oi["velocity_24h_count"]) * 5)
        amt, prob = _d(oi["order_amount_base"]), _d(oi["fraud_prob_rate"])
        ecb, egm = _q2(prob * (amt + _d(oi["chargeback_fee_base"]))), _q2((_ONE - prob) * amt * _d(oi["unit_margin_rate"]))
        nev = egm - ecb
        _eq(err, cid, f"ord[{i}].risk_signal_score", int(oo["risk_signal_score"]), score)
        _eq_dm(err, cid, oo, f"ord[{i}].", ("expected_chargeback_loss_base", ecb), ("expected_good_margin_base", egm), ("net_expected_order_value_base", nev))
        _eq(err, cid, f"ord[{i}].recommend_hold_advisory", bool(oo["recommend_hold_advisory"]), nev < _ZERO)
    c_in, c_out = _rows(inp, "cutoff_threshold_table"), _rows(det, "cutoff_frontier_rows")
    for i, (ci, co) in _zip_eq(err, cid, "cutoff_frontier_rows", c_in, c_out):
        _eq(err, cid, f"cut[{i}].cutoff_score", int(co["cutoff_score"]), int(ci["cutoff_score"]))
        _eq(err, cid, f"cut[{i}].total_fraud_and_decline_cost_base", _d(co["total_fraud_and_decline_cost_base"]), _d(ci["false_decline_margin_loss_base"]) + _d(ci["escaped_fraud_loss_base"]) + _d(ci["escaped_cb_fees_base"]))
    if not c_out:
        err.append(f"{cid}: cutoff_frontier_rows must be non-empty")
        return
    best = min(c_out, key=lambda r: (_d(r["total_fraud_and_decline_cost_base"]), int(r["cutoff_score"])))
    cb_tot, gm_tot = _sum_col(o_out, "expected_chargeback_loss_base"), _sum_col(o_out, "expected_good_margin_base")
    _eq_im(err, cid, kpis, ("evaluated_order_count", len(o_out)), ("advisory_hold_order_count", _cnt(o_out, "recommend_hold_advisory")), ("optimal_cutoff_score", int(best["cutoff_score"])))
    _eq_dm(err, cid, kpis, "", ("total_order_gmv_base", _sum_col(o_in, "order_amount_base")), ("total_expected_cb_loss_base", cb_tot), ("total_expected_good_margin_base", gm_tot), ("total_net_expected_value_base", gm_tot - cb_tot), ("optimal_cutoff_total_cost_base", _d(best["total_fraud_and_decline_cost_base"])))
    _eq(err, cid, "sum(ord.net_expected_order_value_base)", _sum_col(o_out, "net_expected_order_value_base"), gm_tot - cb_tot)
    _zero_str(err, cid, kpis, "fraud_cutoff_closure_delta")


def _check_omnichannel_pnl(cid: str, inp: _Obj, det: _Obj, kpis: _Obj, err: list[str]) -> None:
    p_in, g_in, p_out = _rows(inp, "channel_unit_pnl_table"), _rows(inp, "entry_guardrail_table"), _rows(det, "channel_pnl_rows")
    if len(p_in) != len(g_in) or len(p_out) != len(p_in):
        err.append(f"{cid}: channel_pnl_rows length mismatch (pnl={len(p_in)}, guard={len(g_in)}, out={len(p_out)})")
    else:
        for i, (pi, gi, po) in enumerate(zip(p_in, g_in, p_out)):
            if not (pi["channel_code"] == gi["channel_code"] == po["channel_code"]):
                err.append(f"{cid}: ch[{i}].channel_code mismatch")
            gmv, comm, fulf, ad = _d(pi["projected_monthly_gmv_base"]), _d(pi["commission_rate"]), _d(pi["fulfillment_rate"]), _d(pi["ad_spend_rate"])
            take, cm, drag = _q2((comm + fulf + ad) * _HUNDRED), _q2(gmv * (_ONE - _d(pi["cogs_rate"]) - comm - fulf - ad)), _q2(gmv * _d(pi["cannibalization_rate"]) * _d(pi["existing_channel_cm_rate"]))
            ebitda = cm - drag - _d(pi["fixed_monthly_opex_base"])
            payback = _q2(_d(pi["one_time_launch_capex_base"]) / ebitda) if ebitda > _ZERO else Decimal("999.00")
            passed = bool(gi["compliance_ready"]) and (ebitda > _ZERO) and (ebitda >= _d(gi["min_incremental_ebitda_base"])) and (payback <= _d(gi["max_payback_months"]))
            _eq_dm(err, cid, po, f"ch[{i}].", ("take_rate_pct", take), ("channel_contribution_margin_base", cm), ("cannibalization_margin_drag_base", drag), ("incremental_monthly_ebitda_base", ebitda), ("payback_months", payback))
            _eq(err, cid, f"ch[{i}].entry_gate_passed", bool(po["entry_gate_passed"]), passed)
    cm_t, dr_t, op_t = _sum_col(p_out, "channel_contribution_margin_base"), _sum_col(p_out, "cannibalization_margin_drag_base"), _sum_col(p_in, "fixed_monthly_opex_base")
    _eq_im(err, cid, kpis, ("evaluated_channel_count", len(p_out)), ("approved_entry_channel_count", _cnt(p_out, "entry_gate_passed")))
    _eq_dm(err, cid, kpis, "", ("total_projected_monthly_gmv_base", _sum_col(p_in, "projected_monthly_gmv_base")), ("total_channel_cm_base", cm_t), ("total_cannibalization_drag_base", dr_t), ("total_fixed_opex_base", op_t), ("total_incremental_ebitda_base", cm_t - dr_t - op_t), ("total_launch_capex_base", _sum_col(p_in, "one_time_launch_capex_base")))
    _eq(err, cid, "sum(ch.incremental_monthly_ebitda_base)", _sum_col(p_out, "incremental_monthly_ebitda_base"), cm_t - dr_t - op_t)
    _wf_bridge(err, cid, _rows(det, "waterfall_steps"), cm_t, dr_t + op_t, cm_t - dr_t - op_t, "total_incremental_ebitda_base")
    _zero_str(err, cid, kpis, "expansion_pnl_closure_delta")


def _check_b2b_ka_rebate(cid: str, inp: _Obj, det: _Obj, kpis: _Obj, err: list[str]) -> None:
    q_in, q_out = _rows(inp, "ka_quote_tier_table"), _rows(det, "ka_pocket_margin_rows")
    for i, (qi, qo) in _zip_eq(err, cid, "ka_pocket_margin_rows", q_in, q_out):
        units = Decimal(int(qi["order_units"]))
        gross = _q2(units * _d(qi["list_wholesale_unit_base"]))
        reb, mdf = _q2(gross * _d(qi["tier_rebate_rate"])), _q2(gross * (_d(qi["mdf_coop_rate"]) + _d(qi["chargeback_allowance_rate"])))
        ar_c = _q2(gross * _d(qi["annual_wacc_rate"]) * Decimal(int(qi["payment_term_days"])) / _DAYS_YR)
        net_rev, cogs = gross - reb - mdf - ar_c, _q2(units * _d(qi["unit_cogs_base"]))
        pm, pm_pct = net_rev - cogs, _pct(net_rev - cogs, gross)
        _eq_dm(err, cid, qo, f"ka[{i}].", ("gross_invoice_base", gross), ("rebate_deduction_base", reb), ("mdf_and_cb_deduction_base", mdf), ("ar_carrying_cost_base", ar_c), ("net_pocket_revenue_base", net_rev), ("total_cogs_base", cogs), ("pocket_margin_base", pm), ("pocket_margin_pct", pm_pct))
        _eq(err, cid, f"ka[{i}].price_floor_passed", bool(qo["price_floor_passed"]), pm_pct >= _d(qi["min_pocket_margin_pct"]))
    c_in, c_out = _rows(inp, "ka_credit_guardrail_table"), _rows(det, "ka_credit_rows")
    for i, (ci, co) in _zip_eq(err, cid, "ka_credit_rows", c_in, c_out):
        hr = _d(ci["credit_limit_base"]) - _d(ci["existing_ar_base"])
        _eq(err, cid, f"cred[{i}].credit_headroom_base", _d(co["credit_headroom_base"]), hr)
        _eq(err, cid, f"cred[{i}].credit_gate_passed", bool(co["credit_gate_passed"]), hr >= _ZERO and bool(ci["credit_insured"]))
    g_t, r_t, m_t, a_t, cg_t = _sum_col(q_out, "gross_invoice_base"), _sum_col(q_out, "rebate_deduction_base"), _sum_col(q_out, "mdf_and_cb_deduction_base"), _sum_col(q_out, "ar_carrying_cost_base"), _sum_col(q_out, "total_cogs_base")
    nr_t, pm_t = g_t - r_t - m_t - a_t, g_t - r_t - m_t - a_t - cg_t
    _eq_im(err, cid, kpis, ("quote_line_count", len(q_out)), ("price_floor_pass_count", _cnt(q_out, "price_floor_passed")), ("credit_gate_pass_count", _cnt(c_out, "credit_gate_passed")))
    _eq_dm(err, cid, kpis, "", ("total_gross_invoice_base", g_t), ("total_rebate_deduction_base", r_t), ("total_mdf_cb_deduction_base", m_t), ("total_ar_carrying_cost_base", a_t), ("total_net_pocket_revenue_base", nr_t), ("total_cogs_base", cg_t), ("total_pocket_margin_base", pm_t), ("blended_pocket_margin_pct", _pct(pm_t, g_t)))
    _eq(err, cid, "sum(ka.pocket_margin_base)", _sum_col(q_out, "pocket_margin_base"), pm_t)
    _wf_bridge(err, cid, _rows(det, "waterfall_steps"), g_t, r_t + m_t + a_t + cg_t, pm_t, "total_pocket_margin_base")
    _zero_str(err, cid, kpis, "ka_pocket_margin_closure_delta")


def _check_creator_affiliate_roi(cid: str, inp: _Obj, det: _Obj, kpis: _Obj, err: list[str]) -> None:
    v_in, v_out = _rows(inp, "creator_vetting_table"), _rows(det, "creator_vetting_rows")
    for i, (vi, vo) in _zip_eq(err, cid, "creator_vetting_rows", v_in, v_out):
        _eq(err, cid, f"vet[{i}].authenticity_gate_passed", bool(vo["authenticity_gate_passed"]), _d(vi["audience_fit_score"]) >= _d(vi["min_fit_score"]) and _d(vi["suspicious_follower_pct"]) <= _d(vi["max_suspicious_pct"]))
    e_in, e_out = _rows(inp, "creator_economics_table"), _rows(det, "creator_roi_rows")
    for i, (ei, eo) in _zip_eq(err, cid, "creator_roi_rows", e_in, e_out):
        gmv, cr, flat = _d(ei["expected_attributed_gmv_base"]), _d(ei["commission_rate"]), _d(ei["flat_fee_base"])
        seed, comm = _q2(Decimal(int(ei["samples_sent_units"])) * _d(ei["sample_unit_cost_base"])), _q2(gmv * cr)
        tot_c, nmr = seed + flat + comm, _d(ei["product_cm_rate"]) - cr
        if nmr <= _ZERO or tot_c <= _ZERO:
            err.append(f"{cid}: creator[{i}] invalid net margin rate or total cost")
            continue
        be_gmv, contrib = _q2((seed + flat) / nmr), _q2(gmv * _d(ei["product_cm_rate"]))
        iroas = _q2(contrib / tot_c)
        tier = "TIER_S_SCALE" if iroas >= Decimal("2.00") else ("TIER_A_KEEP" if iroas >= _ONE else "TIER_C_PAUSE")
        _eq_dm(err, cid, eo, f"cr[{i}].", ("seeding_cost_base", seed), ("unposted_seeding_loss_base", _q2(seed * (_ONE - _d(ei["post_completion_rate"])))), ("expected_commission_cost_base", comm), ("total_creator_cost_base", tot_c), ("breakeven_gmv_base", be_gmv), ("expected_gross_contribution_base", contrib), ("expected_net_profit_base", contrib - tot_c), ("expected_net_iroas", iroas))
        _eq(err, cid, f"cr[{i}].portfolio_tier", str(eo["portfolio_tier"]), tier)
    sd_t, ff_t, cm_t = _sum_col(e_out, "seeding_cost_base"), _sum_col(e_in, "flat_fee_base"), _sum_col(e_out, "expected_commission_cost_base")
    tc_t, ct_t = sd_t + ff_t + cm_t, _sum_col(e_out, "expected_gross_contribution_base")
    _eq_im(err, cid, kpis, ("vetted_creator_count", len(v_out)), ("authentic_creator_count", _cnt(v_out, "authenticity_gate_passed")))
    _eq_dm(err, cid, kpis, "", ("total_seeding_cost_base", sd_t), ("total_unposted_seeding_loss_base", _sum_col(e_out, "unposted_seeding_loss_base")), ("total_flat_fee_base", ff_t), ("total_commission_cost_base", cm_t), ("total_creator_cost_base", tc_t), ("total_expected_gmv_base", _sum_col(e_in, "expected_attributed_gmv_base")), ("total_expected_contribution_base", ct_t), ("total_expected_net_profit_base", ct_t - tc_t), ("portfolio_net_iroas", _q2(ct_t / tc_t)))
    _zero_str(err, cid, kpis, "creator_roi_closure_delta")


def _check_integrated_campaign_iroas(cid: str, inp: _Obj, det: _Obj, kpis: _Obj, err: list[str]) -> None:
    b_in, b_out = _rows(inp, "campaign_channel_budget_table"), _rows(det, "campaign_channel_rows")
    tot_bud = _sum_col(b_in, "allocated_budget_base")
    if tot_bud <= _ZERO:
        err.append(f"{cid}: total_allocated_budget_base must be > 0.00")
        return
    for i, (bi, bo) in _zip_eq(err, cid, "campaign_channel_rows", b_in, b_out):
        bud = _d(bi["allocated_budget_base"])
        if bud <= _ZERO:
            err.append(f"{cid}: campaign_channel[{i}].allocated_budget_base must be > 0.00")
            continue
        igmv = _d(bi["direct_incremental_gmv_base"]) + _d(bi["halo_lift_gmv_base"])
        ictr = _q2(igmv * _d(bi["blended_cm_rate"]))
        _eq_dm(err, cid, bo, f"ch[{i}].", ("total_incremental_gmv_base", igmv), ("incremental_contribution_base", ictr), ("net_campaign_profit_base", ictr - bud), ("channel_iroas", _q2(igmv / bud)), ("channel_profit_roi", _q2(ictr / bud)), ("budget_share_pct", _pct(bud, tot_bud)))
    c_in, c_out = _rows(inp, "claim_consistency_table"), _rows(det, "claim_audit_rows")
    for i, (ci, co) in _zip_eq(err, cid, "claim_audit_rows", c_in, c_out):
        _eq(err, cid, f"claim[{i}].claim_gate_passed", bool(co["claim_gate_passed"]), bool(ci["core_claim_aligned"]) and bool(ci["substantiation_attached"]))
    cp_cnt, dir_t, halo_t, ctr_t = _cnt(c_out, "claim_gate_passed"), _sum_col(b_in, "direct_incremental_gmv_base"), _sum_col(b_in, "halo_lift_gmv_base"), _sum_col(b_out, "incremental_contribution_base")
    _eq_im(err, cid, kpis, ("channel_count", len(b_out)), ("audited_claim_count", len(c_out)), ("claim_consistency_pass_count", cp_cnt))
    _eq_dm(err, cid, kpis, "", ("total_allocated_budget_base", tot_bud), ("total_direct_gmv_base", dir_t), ("total_halo_lift_gmv_base", halo_t), ("total_incremental_gmv_base", dir_t + halo_t), ("total_incremental_contribution_base", ctr_t), ("total_net_campaign_profit_base", ctr_t - tot_bud), ("blended_campaign_iroas", _q2((dir_t + halo_t) / tot_bud)), ("claim_consistency_pass_rate_pct", _pct(cp_cnt, len(c_out))))
    _wf_bridge(err, cid, _rows(det, "waterfall_steps"), ctr_t, tot_bud, ctr_t - tot_bud, "total_net_campaign_profit_base")
    _zero_str(err, cid, kpis, "campaign_halo_closure_delta")


_DISPATCH: dict[str, _Checker] = {
    "store-account-health-poa-audit": _check_account_health_poa, "brand-ip-contract-dispute-audit": _check_brand_ip_dispute,
    "product-safety-batch-recall-gate": _check_product_safety_recall, "order-chargeback-fraud-risk-gate": _check_order_fraud_risk,
    "omnichannel-expansion-pnl-model": _check_omnichannel_pnl, "b2b-ka-retail-rebate-quote-desk": _check_b2b_ka_rebate,
    "creator-affiliate-roi-commission": _check_creator_affiliate_roi, "integrated-campaign-budget-iroas": _check_integrated_campaign_iroas,
}
WF5_RISK_OMNI_SLUGS: frozenset[str] = frozenset(_DISPATCH)


def verify_risk_omni_positive_math(slug: str, cid: str, inputs: _Obj, expected: _Obj, errors: list[str]) -> None:
    """Fail-closed dispatcher verifying exact Decimal identities for WF-5B slugs."""
    checker = _DISPATCH.get(slug)
    if checker is None:
        errors.append(f"{cid}: unsupported workflow slug {slug!r} in gt_risk_omni_assertions")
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
