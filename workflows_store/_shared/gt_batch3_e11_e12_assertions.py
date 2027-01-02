"""Domain-specific deterministic Decimal assertions for WF-7 (Batch 3 E11+E12) packs."""

from __future__ import annotations

from collections.abc import Callable
from decimal import Decimal, InvalidOperation
from typing import Any

from workflows_store._shared.gt_batch3_e9_e10_assertions import _Z4, _eq_s, _q4
from workflows_store._shared.gt_domain_assertions import _ZERO, _d, _eq, _q2, _rows, _sum_col, _zero_str
from workflows_store._shared.gt_growth_merch_assertions import _eq_dm, _eq_im, _zip_eq
from workflows_store._shared.gt_risk_omni_assertions import _ONE, _cnt, _pct, _sum_i

_Obj = dict[str, Any]
_Checker = Callable[[str, _Obj, _Obj, _Obj, list[str]], None]


def _check_annual_budget_rolling(cid: str, inp: _Obj, det: _Obj, kpis: _Obj, err: list[str]) -> None:
    b_in, b_out = _rows(inp, "budget_three_statement_table"), _rows(det, "three_statement_rows")
    for i, (bi, bo) in _zip_eq(err, cid, "three_statement_rows", b_in, b_out):
        ebitda = _d(bi["net_revenue_base"]) - _d(bi["cogs_base"]) - _d(bi["fulfillment_base"]) - _d(bi["marketing_base"]) - _d(bi["opex_base"])
        imp, rep = ebitda - _d(bi["delta_wc_base"]) - _d(bi["capex_base"]) - _d(bi["tax_paid_base"]), _d(bi["end_cash_base"]) - _d(bi["beg_cash_base"])
        _eq_dm(err, cid, bo, f"bs[{i}].", ("ebitda_base", ebitda), ("implied_cash_delta_base", imp), ("reported_cash_delta_base", rep), ("articulation_gap_base", imp - rep))
        _eq(err, cid, f"bs[{i}].articulation_passed", bool(bo["articulation_passed"]), abs(imp - rep) <= Decimal("0.01"))
    r_in, r_out = _rows(inp, "rolling_forecast_period_table"), _rows(det, "rolling_forecast_rows")
    for i, (ri, ro) in _zip_eq(err, cid, "rolling_forecast_rows", r_in, r_out):
        bud, eff = _d(ri["fy_budget_base"]), (_d(ri["actual_rev_base"]) if ri["period_status"] == "CLOSED" else _d(ri["togo_forecast_base"]))
        _eq_dm(err, cid, ro, f"rf[{i}].", ("effective_rf_base", eff), ("var_vs_budget_base", eff - bud), ("attainment_pct", _pct(eff, bud)))
    s_in, s_out = _rows(inp, "assumption_shock_table"), _rows(det, "stress_scenario_rows")
    for i, (si, so) in _zip_eq(err, cid, "stress_scenario_rows", s_in, s_out):
        base, g_imp = _d(si["base_ebit_base"]), _q2(_d(si["delta_gmv_base"]) * _d(si["cm_rate"]))
        shk = base + g_imp - _d(si["delta_freight_cost_base"]) - _d(si["delta_ad_spend_base"])
        _eq_dm(err, cid, so, f"shk[{i}].", ("gmv_cm_impact_base", g_imp), ("shocked_ebit_base", shk), ("ebit_delta_base", shk - base))
        _eq(err, cid, f"shk[{i}].ebit_resilience_tier", str(so["ebit_resilience_tier"]), "RESILIENT" if (shk >= _ZERO and shk >= base) else ("BUFFER_WATCH" if shk >= _ZERO else "LOSS_BREACH"))
    imp_t, rep_t, bud_t = _sum_col(b_out, "implied_cash_delta_base"), _sum_col(b_out, "reported_cash_delta_base"), _sum_col(r_in, "fy_budget_base")
    act_t, togo_t = sum((_d(r["actual_rev_base"]) for r in r_in if r["period_status"] == "CLOSED"), _ZERO), sum((_d(r["togo_forecast_base"]) for r in r_in if r["period_status"] == "OPEN"), _ZERO)
    rf_t = act_t + togo_t
    _eq_im(err, cid, kpis, ("evaluated_entity_count", len(b_out)), ("articulation_passed_count", _cnt(b_out, "articulation_passed")), ("closed_period_count", _cnt(r_in, "period_status", "CLOSED")), ("open_period_count", _cnt(r_in, "period_status", "OPEN")), ("stress_breach_scenario_count", _cnt(s_out, "ebit_resilience_tier", "LOSS_BREACH")))
    _eq_dm(err, cid, kpis, "", ("total_net_revenue_base", _sum_col(b_in, "net_revenue_base")), ("total_ebitda_base", _sum_col(b_out, "ebitda_base")), ("total_implied_cash_delta_base", imp_t), ("total_reported_cash_delta_base", rep_t), ("total_articulation_gap_base", imp_t - rep_t), ("total_fy_budget_base", bud_t), ("total_closed_actual_base", act_t), ("total_open_togo_base", togo_t), ("total_fy_rolling_forecast_base", rf_t), ("total_rf_var_vs_budget_base", rf_t - bud_t), ("worst_case_shocked_ebit_base", min(_d(r["shocked_ebit_base"]) for r in s_out)))
    _eq_s(err, cid, "", ("sum(bs.gap)", _sum_col(b_out, "articulation_gap_base"), imp_t - rep_t), ("sum(rf.eff)", _sum_col(r_out, "effective_rf_base"), rf_t), ("sum(rf.var)", _sum_col(r_out, "var_vs_budget_base"), rf_t - bud_t))
    _zero_str(err, cid, kpis, "budget_closure_delta")


def _check_fx_hedge_landed(cid: str, inp: _Obj, det: _Obj, kpis: _Obj, err: list[str]) -> None:
    f_in, f_out = _rows(inp, "fx_exposure_hedge_table"), _rows(det, "fx_exposure_rows")
    for i, (fi, fo) in _zip_eq(err, cid, "fx_exposure_rows", f_in, f_out):
        net, s0, s1, fwd, hr = _d(fi["receivables_ccy"]) - _d(fi["payables_ccy"]), _d(fi["spot_t0_rate"]), _d(fi["spot_t1_rate"]), _d(fi["forward_rate"]), _d(fi["hedge_ratio"])
        unh = _q2(net * (s1 - s0))
        hdg = _q2(hr * net * (fwd - s0) + (_ONE - hr) * unh)
        _eq_dm(err, cid, fo, f"fx[{i}].", ("net_exposure_ccy", net), ("unhedged_pnl_base", unh), ("hedged_pnl_base", hdg), ("hedge_protection_delta_base", hdg - unh))
    r_in, r_out = _rows(inp, "fx_repricing_threshold_table"), _rows(det, "fx_repricing_rows")
    for i, (ri, ro) in _zip_eq(err, cid, "fx_repricing_rows", r_in, r_out):
        flr, spot = _q4(_d(ri["home_landed_cost_base"]) / (_d(ri["local_net_price"]) * (_ONE - _d(ri["target_margin_floor"]) - _d(ri["platform_fee_rate"])))), _d(ri["current_spot_rate"])
        _eq_dm(err, cid, ro, f"rp[{i}].", ("fx_floor_rate", flr), ("fx_buffer_rate", _q4(spot - flr)))
        _eq(err, cid, f"rp[{i}].repricing_triggered", bool(ro["repricing_triggered"]), spot < flr)
    l_in, l_out = _rows(inp, "landed_cost_stack_table"), _rows(det, "landed_cost_rows")
    for i, (li, lo) in _zip_eq(err, cid, "landed_cost_rows", l_in, l_out):
        ovh = _d(li["customs_duty_base"]) + _d(li["non_recoverable_vat_base"]) + _d(li["fx_conversion_spread_base"])
        lnd = _d(li["exw_cost_base"]) + _d(li["first_leg_freight_base"]) + ovh
        _eq_dm(err, cid, lo, f"lc[{i}].", ("duty_vat_fx_overhead_base", ovh), ("landed_cost_base", lnd), ("overhead_share_pct", _pct(ovh, lnd)))
    unh_t, hdg_t = _sum_col(f_out, "unhedged_pnl_base"), _sum_col(f_out, "hedged_pnl_base")
    exw_t, fl_t, dt_t, vt_t, sp_t = _sum_col(l_in, "exw_cost_base"), _sum_col(l_in, "first_leg_freight_base"), _sum_col(l_in, "customs_duty_base"), _sum_col(l_in, "non_recoverable_vat_base"), _sum_col(l_in, "fx_conversion_spread_base")
    lnd_t = exw_t + fl_t + dt_t + vt_t + sp_t
    _eq_im(err, cid, kpis, ("evaluated_exposure_count", len(f_out)), ("evaluated_repricing_sku_count", len(r_out)), ("repricing_triggered_sku_count", _cnt(r_out, "repricing_triggered")), ("evaluated_landed_sku_count", len(l_out)))
    _eq_dm(err, cid, kpis, "", ("total_unhedged_fx_pnl_base", unh_t), ("total_hedged_fx_pnl_base", hdg_t), ("total_hedge_protection_delta_base", hdg_t - unh_t), ("total_exw_cost_base", exw_t), ("total_first_leg_freight_base", fl_t), ("total_customs_duty_base", dt_t), ("total_non_recoverable_vat_base", vt_t), ("total_fx_conversion_spread_base", sp_t), ("total_landed_cost_base", lnd_t), ("blended_duty_vat_fx_share_pct", _pct(dt_t + vt_t + sp_t, lnd_t)))
    _eq_s(err, cid, "", ("sum(fx.delta)", _sum_col(f_out, "hedge_protection_delta_base"), hdg_t - unh_t), ("sum(lc.landed)", _sum_col(l_out, "landed_cost_base"), lnd_t))
    _zero_str(err, cid, kpis, "fx_landed_closure_delta")


def _check_group_kpi_variance(cid: str, inp: _Obj, det: _Obj, kpis: _Obj, err: list[str]) -> None:
    d_in, d_out = _rows(inp, "dept_kpi_rollup_table"), _rows(det, "dept_variance_rows")
    for i, (di, do) in _zip_eq(err, cid, "dept_variance_rows", d_in, d_out):
        q0, q1 = int(di["budget_units"]), int(di["actual_units"])
        p0, p1, m0, m1 = _d(di["budget_asp_base"]), _d(di["actual_asp_base"]), _d(di["budget_unit_margin_base"]), _d(di["actual_unit_margin_base"])
        r0, r1, rv, rp = _q2(Decimal(q0) * p0), _q2(Decimal(q1) * p1), _q2(Decimal(q1 - q0) * p0), _q2(Decimal(q1) * (p1 - p0))
        g0, g1, gv, gr = _q2(Decimal(q0) * m0), _q2(Decimal(q1) * m1), _q2(Decimal(q1 - q0) * m0), _q2(Decimal(q1) * (m1 - m0))
        st = "ON_TARGET" if g1 >= g0 else ("WATCH_GAP" if _pct(g1 - g0, g0) >= Decimal("-10.00") else "CRITICAL_GAP")
        _eq_dm(err, cid, do, f"dept[{i}].", ("budget_rev_base", r0), ("actual_rev_base", r1), ("rev_vol_effect_base", rv), ("rev_price_effect_base", rp), ("rev_variance_base", r1 - r0), ("budget_gm_base", g0), ("actual_gm_base", g1), ("gm_vol_effect_base", gv), ("gm_rate_effect_base", gr), ("gm_variance_base", g1 - g0))
        _eq(err, cid, f"dept[{i}].dept_status", str(do["dept_status"]), st)
    l_in, l_out = _rows(inp, "gap_closure_lever_table"), _rows(det, "gap_closure_lever_rows")
    for i, (li, lo) in _zip_eq(err, cid, "gap_closure_lever_rows", l_in, l_out):
        gl = _q2(Decimal(int(li["incremental_units"])) * _d(li["unit_margin_lift_base"]))
        nl = gl - _d(li["execution_cost_base"])
        _eq_dm(err, cid, lo, f"lev[{i}].", ("gross_margin_lift_base", gl), ("net_incremental_margin_base", nl), ("risk_adjusted_margin_base", _q2(nl * _d(li["confidence_rate"]))), ("lever_roi", _q2(nl / _d(li["execution_cost_base"]))))
    r0_t, r1_t, rv_t, rp_t = _sum_col(d_out, "budget_rev_base"), _sum_col(d_out, "actual_rev_base"), _sum_col(d_out, "rev_vol_effect_base"), _sum_col(d_out, "rev_price_effect_base")
    g0_t, g1_t, gv_t, gr_t = _sum_col(d_out, "budget_gm_base"), _sum_col(d_out, "actual_gm_base"), _sum_col(d_out, "gm_vol_effect_base"), _sum_col(d_out, "gm_rate_effect_base")
    sf_t, lev_t = sum((max(_ZERO, -_d(r["gm_variance_base"])) for r in d_out), _ZERO), _sum_col(l_out, "risk_adjusted_margin_base")
    _eq_im(err, cid, kpis, ("evaluated_dept_count", len(d_out)), ("evaluated_lever_count", len(l_out)), ("critical_gap_dept_count", _cnt(d_out, "dept_status", "CRITICAL_GAP")))
    _eq_dm(err, cid, kpis, "", ("group_gmv_target_base", _sum_col(d_in, "dept_gmv_target_base")), ("group_ebit_target_base", _sum_col(d_in, "dept_ebit_target_base")), ("total_budget_rev_base", r0_t), ("total_actual_rev_base", r1_t), ("total_rev_vol_effect_base", rv_t), ("total_rev_price_effect_base", rp_t), ("total_rev_variance_base", r1_t - r0_t), ("total_budget_gm_base", g0_t), ("total_actual_gm_base", g1_t), ("total_gm_vol_effect_base", gv_t), ("total_gm_rate_effect_base", gr_t), ("total_gm_variance_base", g1_t - g0_t), ("total_margin_shortfall_base", sf_t), ("total_lever_risk_adj_margin_base", lev_t), ("gap_closure_rate", _q4(lev_t / sf_t)))
    _eq_s(err, cid, "", ("gmv_rollup", _sum_col(d_in, "dept_gmv_target_base"), _d(inp["group_gmv_target_base"])), ("ebit_rollup", _sum_col(d_in, "dept_ebit_target_base"), _d(inp["group_ebit_target_base"])), ("pvm_rev", rv_t + rp_t, r1_t - r0_t), ("pvm_gm", gv_t + gr_t, g1_t - g0_t))
    _zero_str(err, cid, kpis, "kpi_variance_closure_delta")


def _check_retail_internal_control(cid: str, inp: _Obj, det: _Obj, kpis: _Obj, err: list[str]) -> None:
    c_in, c_out, mat = _rows(inp, "control_sampling_table"), _rows(det, "control_test_rows"), _d(inp["materiality_threshold_base"])
    for i, (ci, co) in _zip_eq(err, cid, "control_test_rows", c_in, c_out):
        ts, fs, tol, exp = int(ci["tested_samples"]), int(ci["failed_samples"]), _d(ci["tolerable_deviation_rate"]), _d(ci["potential_financial_exposure_base"])
        if ts <= 0 or not (0 <= fs <= ts):
            err.append(f"{cid}: ctrl[{i}] invalid sample bounds")
            continue
        dr = _q4(Decimal(fs) / Decimal(ts))
        uel, mw = _q4(dr + _d(ci["precision_allowance"])), (exp >= mat) and (dr > tol)
        grd = "MATERIAL_WEAKNESS" if mw else ("SIGNIFICANT_DEFICIENCY" if (uel > tol or int(ci["remediation_age_days"]) > 90) else "EFFECTIVE")
        _eq_dm(err, cid, co, f"ctrl[{i}].", ("deviation_rate", dr), ("upper_error_limit", uel))
        _eq_s(err, cid, f"ctrl[{i}].", ("material_weakness", bool(co["material_weakness"]), mw), ("deficiency_grade", str(co["deficiency_grade"]), grd), ("control_effective", bool(co["control_effective"]), grd == "EFFECTIVE"))
    p_in, p_out = _rows(inp, "procurement_sod_table"), _rows(det, "procurement_sod_rows")
    for i, (pi, po) in _zip_eq(err, cid, "procurement_sod_rows", p_in, p_out):
        po_a, grn_a, inv_a = _q2(Decimal(int(pi["po_qty"])) * _d(pi["po_unit_price_base"])), _q2(Decimal(int(pi["grn_qty"])) * _d(pi["po_unit_price_base"])), _d(pi["invoice_amt_base"])
        mv, qv = abs(inv_a - po_a), int(pi["po_qty"]) - int(pi["grn_qty"])
        sod = (str(pi["creator_actor_id"]) == str(pi["approver_actor_id"])) or (str(pi["approver_actor_id"]) == str(pi["payer_actor_id"]))
        st = "FAIL_SOD_AND_MATCH" if (sod and (mv > _ZERO or qv != 0)) else ("FAIL_SOD" if sod else ("FAIL_THREE_WAY_MATCH" if (mv > _ZERO or qv != 0) else "PASS"))
        _eq_dm(err, cid, po, f"tx[{i}].", ("po_amount_base", po_a), ("grn_amount_base", grn_a), ("match_variance_base", mv))
        _eq_s(err, cid, f"tx[{i}].", ("qty_variance", int(po["qty_variance"]), qv), ("sod_violation", bool(po["sod_violation"]), sod), ("tx_audit_status", str(po["tx_audit_status"]), st))
    ts_t, fs_t, mv_t, exp_t = _sum_i(c_in, "tested_samples"), _sum_i(c_in, "failed_samples"), _sum_col(p_out, "match_variance_base"), _sum_col(c_in, "potential_financial_exposure_base")
    _eq_im(err, cid, kpis, ("evaluated_control_count", len(c_out)), ("material_weakness_count", _cnt(c_out, "material_weakness")), ("significant_deficiency_count", _cnt(c_out, "deficiency_grade", "SIGNIFICANT_DEFICIENCY")), ("total_tested_samples", ts_t), ("total_failed_samples", fs_t), ("evaluated_tx_count", len(p_out)), ("sod_violation_count", _cnt(p_out, "sod_violation")))
    _eq_dm(err, cid, kpis, "", ("blended_deviation_rate", _q4(Decimal(fs_t) / Decimal(ts_t))), ("total_po_amount_base", _sum_col(p_out, "po_amount_base")), ("total_invoice_amount_base", _sum_col(p_in, "invoice_amt_base")), ("total_match_variance_base", mv_t), ("total_potential_exposure_base", exp_t), ("total_audit_risk_exposure_base", exp_t + mv_t))
    _zero_str(err, cid, kpis, "ic_audit_closure_delta")


def _check_presale_advisory_routing(cid: str, inp: _Obj, det: _Obj, kpis: _Obj, err: list[str]) -> None:
    q_in, q_out = _rows(inp, "presale_routing_sla_table"), _rows(det, "presale_routing_rows")
    for i, (qi, qo) in _zip_eq(err, cid, "presale_routing_rows", q_in, q_out):
        tot, wit, esc, prev = int(qi["total_tickets"]), int(qi["tickets_within_tz_sla"]), int(qi["escalated_tickets"]), int(qi["size_spec_prevented_errors"])
        if tot <= 0 or not (0 <= wit <= tot) or not (0 <= esc <= tot) or prev < 0:
            err.append(f"{cid}: queue[{i}] invalid ticket bounds")
            continue
        sr, er, av = _q4(Decimal(wit) / Decimal(tot)), _q4(Decimal(esc) / Decimal(tot)), _q2(Decimal(prev) * _d(qi["avg_reverse_rma_cost_base"]))
        tier = "SLA_HEALTHY" if (sr >= Decimal("0.9200") and er <= Decimal("0.1500")) else ("SLA_WATCH" if sr >= Decimal("0.8500") else "SLA_BREACH")
        _eq_dm(err, cid, qo, f"queue[{i}].", ("sla_pass_rate", sr), ("escalation_rate", er), ("avoided_return_cost_base", av))
        _eq_s(err, cid, f"queue[{i}].", ("sla_health_tier", str(qo["sla_health_tier"]), tier))
    r_in, r_out = _rows(inp, "presale_reply_guardrail_table"), _rows(det, "reply_guardrail_rows")
    for i, (ri, ro) in _zip_eq(err, cid, "reply_guardrail_rows", r_in, r_out):
        aud, cmp_c, hits = int(ri["audited_replies"]), int(ri["compliant_kb_replies"]), int(ri["prohibited_claim_hits"])
        if aud <= 0 or not (0 <= cmp_c <= aud) or not (0 <= hits <= aud):
            err.append(f"{cid}: reply[{i}] invalid reply bounds")
            continue
        cr, exp = _q4(Decimal(cmp_c) / Decimal(aud)), _q2(Decimal(hits) * _d(ri["avg_order_value_base"]))
        _eq_dm(err, cid, ro, f"reply[{i}].", ("compliance_pass_rate", cr), ("prohibited_claim_exposure_base", exp))
        _eq_s(err, cid, f"reply[{i}].", ("non_compliant_replies", int(ro["non_compliant_replies"]), aud - cmp_c), ("guardrail_status", str(ro["guardrail_status"]), "PASS" if (hits == 0 and cr >= Decimal("0.9500")) else "BLOCK"))
    t_tk, t_wt, t_es, t_au, t_cp = _sum_i(q_in, "total_tickets"), _sum_i(q_in, "tickets_within_tz_sla"), _sum_i(q_in, "escalated_tickets"), _sum_i(r_in, "audited_replies"), _sum_i(r_in, "compliant_kb_replies")
    av_t, exp_t = _sum_col(q_out, "avoided_return_cost_base"), _sum_col(r_out, "prohibited_claim_exposure_base")
    _eq_im(err, cid, kpis, ("evaluated_queue_count", len(q_out)), ("total_presale_tickets", t_tk), ("total_within_sla_tickets", t_wt), ("total_escalated_tickets", t_es), ("total_prevented_size_spec_errors", _sum_i(q_in, "size_spec_prevented_errors")), ("total_audited_replies", t_au), ("total_compliant_kb_replies", t_cp), ("total_prohibited_claim_hits", _sum_i(r_in, "prohibited_claim_hits")), ("blocked_guardrail_group_count", _cnt(r_out, "guardrail_status", "BLOCK")))
    _eq_dm(err, cid, kpis, "", ("overall_sla_pass_rate", _q4(Decimal(t_wt) / Decimal(t_tk))), ("overall_escalation_rate", _q4(Decimal(t_es) / Decimal(t_tk))), ("total_avoided_return_cost_base", av_t), ("overall_compliance_pass_rate", _q4(Decimal(t_cp) / Decimal(t_au))), ("total_prohibited_claim_exposure_base", exp_t), ("net_advisory_protection_value_base", av_t - exp_t))
    _eq_s(err, cid, "", ("sum(reply.non_compliant_replies)", _sum_i(r_out, "non_compliant_replies"), t_au - t_cp))
    _zero_str(err, cid, kpis, "presale_guard_closure_delta")


def _check_multilingual_complaint_sla(cid: str, inp: _Obj, det: _Obj, kpis: _Obj, err: list[str]) -> None:
    t_in, t_out = _rows(inp, "complaint_sla_ticket_table"), _rows(det, "complaint_sla_rows")
    for i, (ti, to) in _zip_eq(err, cid, "complaint_sla_rows", t_in, t_out):
        ov, ep, df, od = _d(ti["order_value_base"]), _d(ti["escalation_prob_rate"]), _d(ti["dispute_fee_base"]), bool(ti["is_overdue_sla"])
        if ov <= _ZERO or not (_ZERO <= ep <= _ONE) or df < _ZERO:
            err.append(f"{cid}: ticket[{i}] invalid order/escalation bounds")
            continue
        cb, clv_cap = (_q2(ov * ep + df) if od else _ZERO), _q2(_d(ti["expected_retained_clv_base"]) * _d(ti["max_remedy_clv_ratio"]))
        tier = "ESCALATION_CRITICAL" if (od and cb >= Decimal("100.00")) else ("SLA_OVERDUE_WATCH" if od else "ON_SLA_CONTROLLED")
        _eq_dm(err, cid, to, f"ticket[{i}].", ("chargeback_risk_cost_base", cb), ("clv_remedy_ceiling_base", clv_cap), ("recommended_remedy_cap_base", min(_d(ti["policy_tier_cap_base"]), clv_cap)))
        _eq_s(err, cid, f"ticket[{i}].", ("is_overdue_sla", bool(to["is_overdue_sla"]), od), ("sla_triage_tier", str(to["sla_triage_tier"]), tier))
    f_in, f_out = _rows(inp, "fault_attribution_table"), _rows(det, "fault_attribution_rows")
    rem_t = _sum_col(f_in, "remedy_cost_base")
    if not t_out or rem_t <= _ZERO:
        err.append(f"{cid}: complaint_sla_rows and total remedy_cost_base must be positive")
        return
    for i, (fi, fo) in _zip_eq(err, cid, "fault_attribution_rows", f_in, f_out):
        _eq_dm(err, cid, fo, f"fault[{i}].", ("fault_share_rate", _q4(_d(fi["remedy_cost_base"]) / rem_t)))
    od_c, cb_t, cap_t, sh_t = _cnt(t_out, "is_overdue_sla"), _sum_col(t_out, "chargeback_risk_cost_base"), _sum_col(t_out, "recommended_remedy_cap_base"), _sum_col(f_out, "fault_share_rate")
    _eq_im(err, cid, kpis, ("evaluated_ticket_count", len(t_out)), ("overdue_sla_ticket_count", od_c), ("critical_escalation_ticket_count", _cnt(t_out, "sla_triage_tier", "ESCALATION_CRITICAL")), ("total_attributed_fault_tickets", _sum_i(f_in, "attributed_ticket_count")))
    _eq_dm(err, cid, kpis, "", ("on_time_sla_rate", _q4(Decimal(len(t_out) - od_c) / Decimal(len(t_out)))), ("total_order_value_base", _sum_col(t_in, "order_value_base")), ("total_chargeback_risk_cost_base", cb_t), ("total_recommended_remedy_cap_base", cap_t), ("total_attributed_remedy_cost_base", rem_t), ("fault_share_sum_rate", sh_t), ("remedy_cap_headroom_base", cap_t - rem_t))
    _eq_s(err, cid, "", ("fault_share_sum == 1.0000", sh_t, Decimal("1.0000")))
    _zero_str(err, cid, kpis, "complaint_audit_closure_delta")


def _check_pr_media_sentiment(cid: str, inp: _Obj, det: _Obj, kpis: _Obj, err: list[str]) -> None:
    m_in, m_out = _rows(inp, "media_coverage_sentiment_table"), _rows(det, "media_coverage_rows")
    for i, (mi, mo) in _zip_eq(err, cid, "media_coverage_rows", m_in, m_out):
        w, base_m, cat_m = _d(mi["tier_reach_weight"]), _d(mi["baseline_daily_mentions"]), int(mi["category_mentions"])
        if w <= _ZERO or base_m <= _ZERO or cat_m <= 0:
            err.append(f"{cid}: cov[{i}] invalid weight/baseline/category bounds")
            continue
        vel = _q2(Decimal(int(mi["tier1_neg_mentions_24h"])) / base_m)
        _eq_dm(err, cid, mo, f"cov[{i}].", ("weighted_tone_contrib", _q2(w * _d(mi["tone_score"]))), ("share_of_voice_pct", _pct(Decimal(int(mi["brand_mentions"])), Decimal(cat_m))), ("velocity_index", vel))
        _eq(err, cid, f"cov[{i}].escalation_alert", bool(mo["escalation_alert"]), vel >= Decimal("1.50"))
    f_in, f_out = _rows(inp, "pr_fact_claim_table"), _rows(det, "pr_fact_claim_rows")
    for i, (fi, fo) in _zip_eq(err, cid, "pr_fact_claim_rows", f_in, f_out):
        tc, vc = int(fi["total_pr_claims"]), int(fi["claims_with_primary_source"])
        if tc <= 0 or not (0 <= vc <= tc):
            err.append(f"{cid}: clm[{i}] invalid claim count bounds")
            continue
        fvr, ok = _q4(Decimal(vc) / Decimal(tc)), (vc == tc) and bool(fi["legal_signoff_attached"])
        _eq_s(err, cid, f"clm[{i}].", ("unverified_claim_count", int(fo["unverified_claim_count"]), tc - vc), ("release_gate_passed", bool(fo["release_gate_passed"]), ok), ("fact_gate_status", str(fo["fact_gate_status"]), "PASS" if ok else "BLOCK"))
        _eq_dm(err, cid, fo, f"clm[{i}].", ("fact_verified_rate", fvr), ("unverified_risk_exposure_base", _ZERO if ok else _q2(_d(fi["reputational_exposure_base"]))))
    w_t, tc_t, vc_t, pass_c = _sum_col(m_in, "tier_reach_weight"), _sum_i(f_in, "total_pr_claims"), _sum_i(f_in, "claims_with_primary_source"), _cnt(f_out, "release_gate_passed")
    _eq_im(err, cid, kpis, ("evaluated_outlet_count", len(m_out)), ("escalation_alert_count", _cnt(m_out, "escalation_alert")), ("evaluated_claim_section_count", len(f_out)), ("passed_claim_section_count", pass_c), ("blocked_claim_section_count", len(f_out) - pass_c), ("total_pr_claims_count", tc_t), ("total_verified_claims_count", vc_t), ("total_unverified_claims_count", tc_t - vc_t))
    _eq_dm(err, cid, kpis, "", ("total_reach_weight", w_t), ("weighted_media_tone_score", _q2(_sum_col(m_out, "weighted_tone_contrib") / w_t)), ("blended_share_of_voice_pct", _pct(Decimal(_sum_i(m_in, "brand_mentions")), Decimal(_sum_i(m_in, "category_mentions")))), ("max_escalation_velocity_index", max(_d(r["velocity_index"]) for r in m_out)), ("overall_fact_verified_rate", _q4(Decimal(vc_t) / Decimal(tc_t))), ("total_unverified_risk_exposure_base", _sum_col(f_out, "unverified_risk_exposure_base")))
    _eq(err, cid, "sum(clm.unverified_claim_count)", _sum_i(f_out, "unverified_claim_count"), tc_t - vc_t)
    _zero_str(err, cid, kpis, "pr_fact_audit_closure_delta")


def _check_retail_data_quality(cid: str, inp: _Obj, det: _Obj, kpis: _Obj, err: list[str]) -> None:
    q_in, q_out = _rows(inp, "dq_dimension_audit_table"), _rows(det, "dq_dimension_rows")
    for i, (qi, qo) in _zip_eq(err, cid, "dq_dimension_rows", q_in, q_out):
        tr, fr = int(qi["total_rows"]), int(qi["failed_rows"])
        pr = _q4(_ONE - Decimal(fr) / Decimal(tr))
        _eq_dm(err, cid, qo, f"dq[{i}].", ("pass_rate", pr), ("weighted_score_contrib", _q4(_d(qi["dim_weight"]) * pr)))
        _eq(err, cid, f"dq[{i}].dim_gate_passed", bool(qo["dim_gate_passed"]), pr >= _d(qi["pass_threshold_rate"]))
    l_in, l_out = _rows(inp, "lineage_blast_radius_table"), _rows(det, "lineage_blast_rows")
    for i, (li, lo) in _zip_eq(err, cid, "lineage_blast_rows", l_in, l_out):
        brk = bool(li["upstream_broken_flag"])
        bgmv = _q2(_d(li["downstream_report_gmv_base"])) if brk else _ZERO
        sbr = _q4(Decimal(int(li["impacted_tier0_metrics"])) / Decimal(int(li["total_tier0_metrics"]))) if brk else _Z4
        _eq(err, cid, f"lin[{i}].upstream_broken_flag", bool(lo["upstream_broken_flag"]), brk)
        _eq_dm(err, cid, lo, f"lin[{i}].", ("blast_gmv_exposure_base", bgmv), ("sla_breach_ratio", sbr))
    c_in, c_out = _rows(inp, "cross_system_recon_table"), _rows(det, "cross_system_recon_rows")
    for i, (ci, co) in _zip_eq(err, cid, "cross_system_recon_rows", c_in, c_out):
        oms, wms = _d(ci["oms_order_sum_base"]), _d(ci["wms_ship_sum_base"])
        ad, dr = _q2(abs(oms - wms)), _q4(abs(oms - wms) / oms)
        _eq_dm(err, cid, co, f"rec[{i}].", ("abs_drift_amount_base", ad), ("drift_rate", dr))
        _eq(err, cid, f"rec[{i}].drift_gate_passed", bool(co["drift_gate_passed"]), dr <= _d(ci["max_drift_tolerance_rate"]))
    t0_tot, t0_imp = _sum_i(l_in, "total_tier0_metrics"), sum(int(r["impacted_tier0_metrics"]) for r in l_in if bool(r["upstream_broken_flag"]))
    oms_t, wms_t, adr_t = _sum_col(c_in, "oms_order_sum_base"), _sum_col(c_in, "wms_ship_sum_base"), _sum_col(c_out, "abs_drift_amount_base")
    _eq_s(err, cid, "", ("sum(dq.dim_weight)", _sum_col(q_in, "dim_weight"), Decimal("1.0000")), ("dq_bounds_valid", all(int(r["total_rows"]) > 0 and 0 <= int(r["failed_rows"]) <= int(r["total_rows"]) for r in q_in), True))
    _eq_im(err, cid, kpis, ("evaluated_dq_dim_count", len(q_out)), ("passed_dq_dim_count", _cnt(q_out, "dim_gate_passed")), ("impacted_lineage_node_count", _cnt(l_out, "upstream_broken_flag")), ("total_tier0_metrics_count", t0_tot), ("impacted_tier0_metrics_count", t0_imp), ("recon_breach_count", len(c_out) - _cnt(c_out, "drift_gate_passed")))
    _eq_dm(err, cid, kpis, "", ("composite_dq_score", _sum_col(q_out, "weighted_score_contrib")), ("total_blast_gmv_exposure_base", _sum_col(l_out, "blast_gmv_exposure_base")), ("overall_sla_breach_ratio", _q4(Decimal(t0_imp) / Decimal(t0_tot))), ("total_oms_order_sum_base", oms_t), ("total_wms_ship_sum_base", wms_t), ("total_abs_drift_amount_base", adr_t), ("blended_cross_table_drift_rate", _q4(adr_t / oms_t)))
    _zero_str(err, cid, kpis, "data_governance_closure_delta")


_DISPATCH: dict[str, _Checker] = {
    "annual-budget-rolling-forecast": _check_annual_budget_rolling, "fx-hedge-exposure-landed-cost": _check_fx_hedge_landed,
    "group-kpi-variance-correction": _check_group_kpi_variance, "retail-internal-control-audit": _check_retail_internal_control,
    "presale-advisory-routing-guard": _check_presale_advisory_routing, "multilingual-complaint-sla-audit": _check_multilingual_complaint_sla,
    "pr-media-sentiment-fact-audit": _check_pr_media_sentiment, "retail-data-quality-lineage-gate": _check_retail_data_quality,
}
WF7_BATCH3_E11_E12_SLUGS: frozenset[str] = frozenset(_DISPATCH)


def verify_batch3_e11_e12_positive_math(slug: str, cid: str, inputs: _Obj, expected: _Obj, errors: list[str]) -> None:
    """Fail-closed dispatcher verifying exact Decimal identities for WF-7 E11/E12 slugs."""
    checker = _DISPATCH.get(slug)
    if checker is None:
        errors.append(f"{cid}: unsupported workflow slug '{slug}' in gt_batch3_e11_e12_assertions")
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
