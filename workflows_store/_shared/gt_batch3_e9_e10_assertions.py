"""Domain-specific deterministic Decimal assertions for WF-6 (Batch 3 E9+E10) packs."""

from __future__ import annotations

from collections.abc import Callable
from datetime import date
from decimal import Decimal, InvalidOperation, ROUND_CEILING, ROUND_HALF_UP
from typing import Any

from workflows_store._shared.gt_domain_assertions import _ZERO, _d, _eq, _q2, _rows, _sum_col, _zero_str
from workflows_store._shared.gt_growth_merch_assertions import _eq_dm, _eq_im, _wf_bridge, _zip_eq
from workflows_store._shared.gt_risk_omni_assertions import _HUNDRED, _ONE, _cnt, _pct, _sum_i

_Obj = dict[str, Any]
_Checker = Callable[[str, _Obj, _Obj, _Obj, list[str]], None]
_Q4, _Z4, _THOUSAND = Decimal("0.0001"), Decimal("0.0000"), Decimal("1000")


def _q4(val: Decimal) -> Decimal:
    return val.quantize(_Q4, rounding=ROUND_HALF_UP)


def _ceil(val: Decimal) -> int:
    return int(val.to_integral_value(rounding=ROUND_CEILING))


def _eq_s(err: list[str], cid: str, pfx: str, *triples: tuple[str, Any, Any]) -> None:
    for k, got, want in triples:
        _eq(err, cid, f"{pfx}{k}", got, want)


def _check_prd_acceptance(cid: str, inp: _Obj, det: _Obj, kpis: _Obj, err: list[str]) -> None:
    p_in, p_out = _rows(inp, "prd_acceptance_table"), _rows(det, "prd_acceptance_rows")
    for i, (pi, po) in _zip_eq(err, cid, "prd_acceptance_rows", p_in, p_out):
        tm, pm = int(pi["total_must_criteria"]), int(pi["passed_must_criteria"])
        if tm <= 0 or not (0 <= pm <= tm):
            err.append(f"{cid}: prd[{i}] invalid criteria bounds")
            continue
        ok = (pm == tm) and (_d(pi["readiness_score_pct"]) >= Decimal("85.00"))
        _eq_dm(err, cid, po, f"prd[{i}].", ("mandatory_pass_rate", _q4(Decimal(pm) / Decimal(tm))), ("weighted_readiness_points", _q2(_d(pi["criteria_weight"]) * _d(pi["readiness_score_pct"]))))
        _eq_s(err, cid, f"prd[{i}].", ("acceptance_gate_passed", bool(po["acceptance_gate_passed"]), ok), ("gate_status", str(po["gate_status"]), "PASS" if ok else "BLOCK"))
    m_in, m_out = _rows(inp, "milestone_schedule_table"), _rows(det, "milestone_slippage_rows")
    for i, (mi, mo) in _zip_eq(err, cid, "milestone_slippage_rows", m_in, m_out):
        pd = int(mi["planned_duration_days"])
        if pd <= 0:
            err.append(f"{cid}: ms[{i}] planned_duration_days must be > 0")
            continue
        slip = int(mi["forecast_day"]) - int(mi["baseline_day"])
        eff, srat = max(0, slip), _q4(Decimal(slip) / Decimal(pd))
        mar, tier = _q2(Decimal(eff) * Decimal(int(mi["daily_planned_units"])) * _d(mi["unit_contribution_margin_base"])), ("ON_TRACK" if slip <= 0 else ("WATCH" if srat <= Decimal("0.1500") else "CRITICAL_DELAY"))
        _eq_s(err, cid, f"ms[{i}].", ("slip_days", int(mo["slip_days"]), slip), ("effective_delay_days", int(mo["effective_delay_days"]), eff), ("schedule_risk_tier", str(mo["schedule_risk_tier"]), tier))
        _eq_dm(err, cid, mo, f"ms[{i}].", ("slippage_ratio", srat), ("delay_margin_at_risk_base", mar))
    t_tm, t_pm, p_ok = _sum_i(p_in, "total_must_criteria"), _sum_i(p_in, "passed_must_criteria"), _cnt(p_out, "acceptance_gate_passed")
    _eq_im(err, cid, kpis, ("evaluated_prd_count", len(p_out)), ("passed_prd_count", p_ok), ("blocked_prd_count", len(p_out) - p_ok), ("total_must_criteria_count", t_tm), ("total_passed_must_criteria_count", t_pm), ("total_effective_delay_days", _sum_i(m_out, "effective_delay_days")), ("critical_delay_milestone_count", _cnt(m_out, "schedule_risk_tier", "CRITICAL_DELAY")))
    _eq_dm(err, cid, kpis, "", ("overall_mandatory_pass_rate", _q4(Decimal(t_pm) / Decimal(t_tm))), ("weighted_readiness_score", _sum_col(p_out, "weighted_readiness_points")), ("total_delay_margin_at_risk_base", _sum_col(m_out, "delay_margin_at_risk_base")))
    _zero_str(err, cid, kpis, "prd_gate_closure_delta")


def _check_search_ranking_drift(cid: str, inp: _Obj, det: _Obj, kpis: _Obj, err: list[str]) -> None:
    b_in, b_out = _rows(inp, "feature_drift_bin_table"), _rows(det, "feature_drift_rows")
    cum_e = cum_a = _ZERO
    for i, (bi, bo) in _zip_eq(err, cid, "feature_drift_rows", b_in, b_out):
        ex, ac = _d(bi["expected_share"]), _d(bi["actual_share"])
        if ex <= _ZERO or ac <= _ZERO:
            err.append(f"{cid}: bin[{i}] expected_share and actual_share must be > 0")
            continue
        cum_e, cum_a = cum_e + ex, cum_a + ac
        psi, ks = _q4((ac - ex) * (ac / ex).ln()), _q4(abs(cum_a - cum_e))
        _eq_dm(err, cid, bo, f"bin[{i}].", ("bin_psi", psi), ("cum_ks_gap", ks))
        _eq(err, cid, f"bin[{i}].bin_drift_flag", bool(bo["bin_drift_flag"]), psi >= Decimal("0.0500"))
    s_in, s_out = _rows(inp, "ranking_slot_perf_table"), _rows(det, "ranking_slot_rows")
    for i, (si, so) in _zip_eq(err, cid, "ranking_slot_rows", s_in, s_out):
        impr = int(si["impressions"])
        if impr <= 0:
            err.append(f"{cid}: slot[{i}] impressions must be > 0")
            continue
        g0, g1 = _q2(Decimal(impr) * _d(si["ctr_t0"]) * _d(si["cvr_t0"]) * _d(si["aov_t0_base"])), _q2(Decimal(impr) * _d(si["ctr_t1"]) * _d(si["cvr_t1"]) * _d(si["aov_t1_base"]))
        gd = g1 - g0
        _eq_dm(err, cid, so, f"slot[{i}].", ("gmv_t0_base", g0), ("gmv_t1_base", g1), ("gmv_delta_base", gd), ("margin_delta_base", _q2(gd * _d(si["gross_margin_rate"]))))
    xs = [Decimal(int(r["impressions"])) for r in s_in]
    if not b_out or not xs:
        err.append(f"{cid}: feature_drift_rows and ranking_slot_perf_table must be non-empty")
        return
    gini = _q4(sum((abs(a - b) for a in xs for b in xs), _ZERO) / (Decimal(2) * Decimal(len(xs)) * sum(xs, _ZERO)))
    g0_t, g1_t = _sum_col(s_out, "gmv_t0_base"), _sum_col(s_out, "gmv_t1_base")
    _eq_im(err, cid, kpis, ("drift_bin_count", len(b_out)), ("evaluated_slot_count", len(s_out)), ("total_impressions", _sum_i(s_in, "impressions")))
    _eq_dm(err, cid, kpis, "", ("total_feature_psi", _sum_col(b_out, "bin_psi")), ("max_ks_drift_gap", max(_d(r["cum_ks_gap"]) for r in b_out)), ("exposure_gini", gini), ("total_gmv_t0_base", g0_t), ("total_gmv_t1_base", g1_t), ("total_gmv_delta_base", g1_t - g0_t), ("total_margin_delta_base", _sum_col(s_out, "margin_delta_base")))
    _eq(err, cid, "sum(slot.gmv_delta_base)", _sum_col(s_out, "gmv_delta_base"), g1_t - g0_t)
    _zero_str(err, cid, kpis, "ranking_audit_closure_delta")


def _check_listing_claim_compliance(cid: str, inp: _Obj, det: _Obj, kpis: _Obj, err: list[str]) -> None:
    c_in, c_out = _rows(inp, "claim_evidence_table"), _rows(det, "claim_audit_rows")
    for i, (ci, co) in _zip_eq(err, cid, "claim_audit_rows", c_in, c_out):
        buf = (date.fromisoformat(str(ci["cert_expiry_date"])) - date.fromisoformat(str(ci["launch_date"]))).days
        ok = bool(ci["evidence_attached"]) and (buf >= int(ci["min_buffer_days"]))
        _eq_s(err, cid, f"clm[{i}].", ("remaining_buffer_days", int(co["remaining_buffer_days"]), buf), ("cert_buffer_passed", bool(co["cert_buffer_passed"]), ok), ("claim_gate_status", str(co["claim_gate_status"]), "PASS" if ok else "BLOCK"))
    p_in, p_out = _rows(inp, "restricted_policy_table"), _rows(det, "policy_risk_rows")
    for i, (pi, po) in _zip_eq(err, cid, "policy_risk_rows", p_in, p_out):
        br = bool(pi["policy_breach_flag"])
        tk, pen = (_q2(_d(pi["sku_monthly_gmv_base"]) * _d(pi["takedown_prob_rate"])) if br else _ZERO), (_q2(_d(pi["penalty_cap_base"])) if br else _ZERO)
        _eq(err, cid, f"pol[{i}].policy_breach_flag", bool(po["policy_breach_flag"]), br)
        _eq_dm(err, cid, po, f"pol[{i}].", ("takedown_gmv_exposure_base", tk), ("statutory_penalty_exposure_base", pen), ("total_rule_risk_exposure_base", tk + pen))
    v_cnt, tk_t, pn_t = _cnt(c_out, "cert_buffer_passed"), _sum_col(p_out, "takedown_gmv_exposure_base"), _sum_col(p_out, "statutory_penalty_exposure_base")
    _eq_im(err, cid, kpis, ("total_regulated_claim_count", len(c_out)), ("valid_substantiated_claim_count", v_cnt), ("blocked_claim_count", len(c_out) - v_cnt), ("evaluated_policy_rule_count", len(p_out)), ("policy_breach_count", _cnt(p_out, "policy_breach_flag")))
    _eq_dm(err, cid, kpis, "", ("claim_evidence_coverage_rate", _q4(Decimal(v_cnt) / Decimal(len(c_out)))), ("total_takedown_gmv_exposure_base", tk_t), ("total_statutory_penalty_exposure_base", pn_t), ("total_compliance_risk_exposure_base", tk_t + pn_t))
    _eq(err, cid, "sum(pol.total_rule_risk_exposure_base)", _sum_col(p_out, "total_rule_risk_exposure_base"), tk_t + pn_t)
    _zero_str(err, cid, kpis, "compliance_gate_closure_delta")


def _check_customs_hs_origin_duty(cid: str, inp: _Obj, det: _Obj, kpis: _Obj, err: list[str]) -> None:
    d_in, d_out = _rows(inp, "customs_declaration_table"), _rows(det, "customs_duty_rows")
    for i, (di, do) in _zip_eq(err, cid, "customs_duty_rows", d_in, d_out):
        fob, non_o = _d(di["fob_value_base"]), _d(di["non_originating_bom_base"])
        if fob <= _ZERO or not (_ZERO <= non_o <= fob):
            err.append(f"{cid}: cust[{i}] invalid FOB/non-originating BOM bounds")
            continue
        cif, rvc = _q2(fob + _d(di["intl_freight_base"]) + _d(di["insurance_base"])), _q4((fob - non_o) / fob)
        elig = rvc >= _d(di["fta_min_rvc_rate"])
        pref = _d(di["fta_pref_discount_rate"]) if elig else _Z4
        eff_r, mfn, add_t, sav = _q4(max(_Z4, _d(di["mfn_duty_rate"]) + _d(di["additional_tariff_rate"]) - pref)), _q2(cif * _d(di["mfn_duty_rate"])), _q2(cif * _d(di["additional_tariff_rate"])), _q2(cif * pref)
        net_d = mfn + add_t - sav
        _eq(err, cid, f"cust[{i}].fta_origin_eligible", bool(do["fta_origin_eligible"]), elig)
        _eq_dm(err, cid, do, f"cust[{i}].", ("cif_value_base", cif), ("rvc_rate", rvc), ("effective_tariff_rate", eff_r), ("mfn_duty_base", mfn), ("additional_tariff_base", add_t), ("fta_tariff_savings_base", sav), ("net_total_duty_base", net_d), ("landed_duty_inclusive_base", cif + net_d))
    p_in, p_out = _rows(inp, "hs_permit_compliance_table"), _rows(det, "hs_permit_rows")
    for i, (pi, po) in _zip_eq(err, cid, "hs_permit_rows", p_in, p_out):
        req, ver = int(pi["required_hs_permits"]), int(pi["verified_mandatory_permits"])
        if req <= 0 or not (0 <= ver <= req):
            err.append(f"{cid}: perm[{i}] invalid permit bounds")
            continue
        ok = ver >= req
        risk = _ZERO if ok else _q2(_d(pi["shipment_value_base"]) * _d(pi["demurrage_rate_per_day"]) * Decimal(int(pi["expected_hold_days"])))
        _eq(err, cid, f"perm[{i}].permit_gate_passed", bool(po["permit_gate_passed"]), ok)
        _eq_dm(err, cid, po, f"perm[{i}].", ("doc_completeness_rate", _q4(Decimal(ver) / Decimal(req))), ("customs_hold_risk_base", risk))
    cif_t, mfn_t, add_t, sav_t = _sum_col(d_out, "cif_value_base"), _sum_col(d_out, "mfn_duty_base"), _sum_col(d_out, "additional_tariff_base"), _sum_col(d_out, "fta_tariff_savings_base")
    net_t = mfn_t + add_t - sav_t
    _eq_im(err, cid, kpis, ("declaration_line_count", len(d_out)), ("fta_eligible_line_count", _cnt(d_out, "fta_origin_eligible")), ("permit_passed_line_count", _cnt(p_out, "permit_gate_passed")))
    _eq_dm(err, cid, kpis, "", ("total_cif_value_base", cif_t), ("total_mfn_duty_base", mfn_t), ("total_additional_tariff_base", add_t), ("total_fta_tariff_savings_base", sav_t), ("total_net_duty_base", net_t), ("total_landed_duty_inclusive_base", cif_t + net_t), ("overall_permit_pass_rate", _q4(Decimal(_sum_i(p_in, "verified_mandatory_permits")) / Decimal(_sum_i(p_in, "required_hs_permits")))), ("total_customs_hold_risk_base", _sum_col(p_out, "customs_hold_risk_base")))
    _eq_s(err, cid, "", ("sum(cust.net_total_duty_base)", _sum_col(d_out, "net_total_duty_base"), net_t), ("sum(cust.landed_duty_inclusive_base)", _sum_col(d_out, "landed_duty_inclusive_base"), cif_t + net_t))
    _zero_str(err, cid, kpis, "customs_duty_closure_delta")


def _check_livestream_conversion_risk(cid: str, inp: _Obj, det: _Obj, kpis: _Obj, err: list[str]) -> None:
    s_in, s_out = _rows(inp, "live_slot_conversion_table"), _rows(det, "live_slot_rows")
    for i, (si, so) in _zip_eq(err, cid, "live_slot_rows", s_in, s_out):
        gmv, vw = _d(si["sku_gmv_base"]), int(si["total_views"])
        gpm, gmaf = _q2(gmv * _THOUSAND / Decimal(vw)), _q2(gmv * (_d(si["gross_margin_rate"]) - _d(si["platform_fee_rate"])))
        np_s = gmaf - _d(si["paid_boost_spend_base"]) - _d(si["host_commission_base"])
        tier = "SCALE_SLOT" if (np_s > _ZERO and gpm >= Decimal("40.00")) else ("OPTIMIZE_SLOT" if np_s >= _ZERO else "PAUSE_SLOT")
        _eq_dm(err, cid, so, f"slot[{i}].", ("gpm_base", gpm), ("gross_margin_after_fee_base", gmaf), ("slot_net_profit_base", np_s))
        _eq(err, cid, f"slot[{i}].slot_efficiency_tier", str(so["slot_efficiency_tier"]), tier)
    m_in, m_out = _rows(inp, "minute_traffic_table"), _rows(det, "minute_traffic_rows")
    for i, (mi, mo) in _zip_eq(err, cid, "minute_traffic_rows", m_in, m_out):
        z = _q2((Decimal(int(mi["curr_min_viewers"])) - _d(mi["rolling_mean_viewers"])) / _d(mi["rolling_std_viewers"]))
        _eq_s(err, cid, f"min[{i}].", ("z_score", _d(mo["z_score"]), z), ("drop_alert_triggered", bool(mo["drop_alert_triggered"]), z <= Decimal("-2.50")))
    for i, (ci, co) in _zip_eq(err, cid, "compliance_event_rows", _rows(inp, "compliance_event_table"), _rows(det, "compliance_event_rows")):
        _eq(err, cid, f"evt[{i}].weighted_risk_points", _d(co["weighted_risk_points"]), _q2(_d(ci["severity_weight"]) * Decimal(int(ci["hit_count"]))))
    vw_t, gmv_t, gm_t, bst_t, hc_t = _sum_i(s_in, "total_views"), _sum_col(s_in, "sku_gmv_base"), _sum_col(s_out, "gross_margin_after_fee_base"), _sum_col(s_in, "paid_boost_spend_base"), _sum_col(s_in, "host_commission_base")
    np_t, vri = gm_t - bst_t - hc_t, _sum_col(_rows(det, "compliance_event_rows"), "weighted_risk_points")
    frz = "HIGH" if vri >= Decimal("12.00") else ("MEDIUM" if vri >= Decimal("5.00") else "LOW")
    _eq_im(err, cid, kpis, ("evaluated_slot_count", len(s_out)), ("total_views", vw_t), ("traffic_drop_alert_count", _cnt(m_out, "drop_alert_triggered")))
    _eq_dm(err, cid, kpis, "", ("total_session_gmv_base", gmv_t), ("blended_gpm_base", _q2(gmv_t * _THOUSAND / Decimal(vw_t))), ("total_gross_margin_after_fee_base", gm_t), ("total_paid_boost_spend_base", bst_t), ("total_host_commission_base", hc_t), ("total_slot_net_profit_base", np_t), ("violation_risk_index", vri))
    _eq_s(err, cid, "", ("freeze_risk_level", str(kpis["freeze_risk_level"]), frz), ("sum(slot.slot_net_profit_base)", _sum_col(s_out, "slot_net_profit_base"), np_t))
    _zero_str(err, cid, kpis, "livestream_pnl_closure_delta")


def _check_mega_promo_war_room(cid: str, inp: _Obj, det: _Obj, kpis: _Obj, err: list[str]) -> None:
    p_in, p_out = _rows(inp, "promo_sku_pnl_table"), _rows(det, "promo_sku_rows")
    for i, (pi, po) in _zip_eq(err, cid, "promo_sku_rows", p_in, p_out):
        p30, pp, vc, df, ad = _d(pi["min_30d_price_base"]), _d(pi["promo_price_base"]), _d(pi["unit_var_cost_base"]), _d(pi["platform_deal_fee_base"]), _d(pi["promo_ad_spend_base"])
        max_p, ucm, bu, iu = _q2(p30 * (_ONE - _d(pi["required_discount_pct"]))), pp - vc, int(pi["baseline_units"]), int(pi["incremental_units"])
        tu = bu + iu
        gmv, tvc, sub = _q2(Decimal(tu) * pp), _q2(Decimal(tu) * vc), _q2(Decimal(bu) * (p30 - pp))
        _eq_s(err, cid, f"sku[{i}].", ("price_floor_gate_passed", bool(po["price_floor_gate_passed"]), (pp <= max_p) and (ucm >= _d(pi["min_unit_margin_floor_base"]))), ("total_promo_units", int(po["total_promo_units"]), tu))
        _eq_dm(err, cid, po, f"sku[{i}].", ("max_allowed_promo_price_base", max_p), ("unit_contrib_after_promo_base", ucm), ("promo_gmv_base", gmv), ("total_var_cost_base", tvc), ("baseline_markdown_subsidy_base", sub), ("promo_net_profit_base", gmv - tvc - df - ad), ("incremental_net_profit_base", _q2(Decimal(iu) * ucm) - sub - df - ad))
    w_in, w_out = _rows(inp, "war_room_pacing_table"), _rows(det, "war_room_pacing_rows")
    for i, (wi, wo) in _zip_eq(err, cid, "war_room_pacing_rows", w_in, w_out):
        sh = _q2(Decimal(int(wi["remaining_sellable_units"])) / _d(wi["trailing_hourly_velocity"]))
        _eq_dm(err, cid, wo, f"pace[{i}].", ("pacing_index", _q4(_d(wi["actual_gmv_to_hour_base"]) / _d(wi["planned_gmv_to_hour_base"]))), ("stockout_hours", sh))
        _eq(err, cid, f"pace[{i}].stockout_alert", bool(wo["stockout_alert"]), sh <= Decimal("12.00"))
    gmv_t, vc_t, df_t, ad_t = _sum_col(p_out, "promo_gmv_base"), _sum_col(p_out, "total_var_cost_base"), _sum_col(p_in, "platform_deal_fee_base"), _sum_col(p_in, "promo_ad_spend_base")
    pnp_t = gmv_t - vc_t - df_t - ad_t
    _eq_im(err, cid, kpis, ("evaluated_sku_count", len(p_out)), ("eligible_sku_count", _cnt(p_out, "price_floor_gate_passed")), ("stockout_alert_slot_count", _cnt(w_out, "stockout_alert")))
    _eq_dm(err, cid, kpis, "", ("total_promo_gmv_base", gmv_t), ("total_var_cost_base", vc_t), ("total_platform_deal_fee_base", df_t), ("total_promo_ad_spend_base", ad_t), ("total_baseline_markdown_subsidy_base", _sum_col(p_out, "baseline_markdown_subsidy_base")), ("total_promo_net_profit_base", pnp_t), ("total_incremental_net_profit_base", _sum_col(p_out, "incremental_net_profit_base")), ("blended_pacing_index", _q4(_sum_col(w_in, "actual_gmv_to_hour_base") / _sum_col(w_in, "planned_gmv_to_hour_base"))))
    _eq(err, cid, "sum(sku.promo_net_profit_base)", _sum_col(p_out, "promo_net_profit_base"), pnp_t)
    _wf_bridge(err, cid, _rows(det, "waterfall_steps"), gmv_t, vc_t + df_t + ad_t, pnp_t, "total_promo_net_profit_base")
    _zero_str(err, cid, kpis, "promo_pnl_waterfall_closure_delta")


def _check_member_tier_perks(cid: str, inp: _Obj, det: _Obj, kpis: _Obj, err: list[str]) -> None:
    r_in, r_out = _rows(inp, "perk_issuance_recon_table"), _rows(det, "perk_issuance_recon_rows")
    for i, (ri, ro) in _zip_eq(err, cid, "perk_issuance_recon_rows", r_in, r_out):
        var = _d(ri["issued_value_base"]) - _d(ri["entitled_value_base"])
        _eq_dm(err, cid, ro, f"rec[{i}].", ("variance_base", var), ("over_issuance_leakage_base", var if var > _ZERO else _ZERO), ("under_issuance_liability_base", -var if var < _ZERO else _ZERO))
        _eq(err, cid, f"rec[{i}].recon_status", str(ro["recon_status"]), "OVER_ISSUED" if var > _ZERO else ("UNDER_ISSUED" if var < _ZERO else "MATCHED"))
    t_in, t_out = _rows(inp, "member_tier_economics_table"), _rows(det, "member_tier_rows")
    for i, (ti, to) in _zip_eq(err, cid, "member_tier_rows", t_in, t_out):
        pc = _d(ti["coupon_burn_base"]) + _d(ti["points_liability_base"]) + _d(ti["free_ship_subsidy_base"]) + _d(ti["gift_cogs_base"])
        tnp = _d(ti["matched_incremental_margin_base"]) + _d(ti["subscription_fee_rev_base"]) - pc
        roi = _q2(tnp / pc)
        _eq_dm(err, cid, to, f"tier[{i}].", ("tier_perk_cost_base", pc), ("perk_cost_ratio_pct", _pct(pc, _d(ti["member_gross_margin_base"]))), ("tier_net_program_profit_base", tnp), ("tier_net_program_roi", roi))
        _eq(err, cid, f"tier[{i}].tier_roi_health", str(to["tier_roi_health"]), "HEALTHY_SCALE" if roi >= _ONE else ("WATCH_COST" if roi >= _ZERO else "DEFICIT_TRIM"))
    ent_t, iss_t, ov_t, un_t = _sum_col(r_in, "entitled_value_base"), _sum_col(r_in, "issued_value_base"), _sum_col(r_out, "over_issuance_leakage_base"), _sum_col(r_out, "under_issuance_liability_base")
    pc_t, gm_t, im_t, sf_t = _sum_col(t_out, "tier_perk_cost_base"), _sum_col(t_in, "member_gross_margin_base"), _sum_col(t_in, "matched_incremental_margin_base"), _sum_col(t_in, "subscription_fee_rev_base")
    np_t = im_t + sf_t - pc_t
    _eq_im(err, cid, kpis, ("evaluated_tier_count", len(t_out)), ("total_active_members", _sum_i(t_in, "active_members")))
    _eq_dm(err, cid, kpis, "", ("total_entitled_perk_value_base", ent_t), ("total_issued_perk_value_base", iss_t), ("total_over_issuance_leakage_base", ov_t), ("total_under_issuance_liability_base", un_t), ("total_perk_cost_base", pc_t), ("total_member_gross_margin_base", gm_t), ("blended_perk_cost_ratio_pct", _pct(pc_t, gm_t)), ("total_matched_incremental_margin_base", im_t), ("total_subscription_fee_rev_base", sf_t), ("total_net_program_profit_base", np_t), ("blended_net_program_roi", _q2(np_t / pc_t)))
    _eq_s(err, cid, "", ("recon_closure", (iss_t - ent_t) - (ov_t - un_t), _ZERO), ("sum(tier.tier_net_program_profit_base)", _sum_col(t_out, "tier_net_program_profit_base"), np_t))
    _zero_str(err, cid, kpis, "perk_recon_and_roi_closure_delta")


def _check_pdp_video_cro(cid: str, inp: _Obj, det: _Obj, kpis: _Obj, err: list[str]) -> None:
    f_in, f_out = _rows(inp, "funnel_stage_dropoff_table"), _rows(det, "funnel_stage_rows")
    for i, (fi, fo) in _zip_eq(err, cid, "funnel_stage_rows", f_in, f_out):
        ps, cs = int(fi["prev_step_sessions"]), int(fi["curr_step_sessions"])
        rgmv = _q2(Decimal(ps) * _d(fi["target_cvr_lift"]) * _d(fi["aov_base"]))
        _eq(err, cid, f"fnl[{i}].dropoff_sessions", int(fo["dropoff_sessions"]), ps - cs)
        _eq_dm(err, cid, fo, f"fnl[{i}].", ("stage_cvr_pct", _pct(cs, ps)), ("recoverable_gmv_base", rgmv), ("recoverable_cm_base", _q2(rgmv * _d(fi["product_cm_rate"]))))
    e_in, e_out = _rows(inp, "cro_experiment_hypothesis_table"), _rows(det, "experiment_design_rows")
    for i, (ei, eo) in _zip_eq(err, cid, "experiment_design_rows", e_in, e_out):
        p0, p1 = _d(ei["baseline_cvr"]), _d(ei["target_cvr"])
        n_arm = _ceil(((_d(ei["z_alpha"]) + _d(ei["z_beta"])) ** 2 * (p0 * (_ONE - p0) + p1 * (_ONE - p1))) / ((p1 - p0) ** 2))
        days = _ceil(Decimal(n_arm) / Decimal(int(ei["daily_arm_sessions"])))
        _eq_s(err, cid, f"exp[{i}].", ("n_per_arm", int(eo["n_per_arm"]), n_arm), ("required_days", int(eo["required_days"]), days), ("experiment_feasibility", str(eo["experiment_feasibility"]), "READY_TO_RUN" if days <= 28 else ("EXTENDED_WINDOW" if days <= 56 else "UNDERPOWERED_REDESIGN")))
        _eq_dm(err, cid, eo, f"exp[{i}].", ("mde_abs_pct", _q2((p1 - p0) * _HUNDRED)), ("ice_score", _q2(_d(ei["impact_score"]) * _d(ei["confidence_score"]) * _d(ei["ease_score"]))))
    if not e_out:
        err.append(f"{cid}: experiment_design_rows must be non-empty")
        return
    drop_t, rgmv_t, rcm_t = _sum_i(f_in, "prev_step_sessions") - _sum_i(f_in, "curr_step_sessions"), _sum_col(f_out, "recoverable_gmv_base"), _sum_col(f_out, "recoverable_cm_base")
    _eq_im(err, cid, kpis, ("evaluated_funnel_stage_count", len(f_out)), ("evaluated_experiment_count", len(e_out)), ("ready_experiment_count", _cnt(e_out, "experiment_feasibility", "READY_TO_RUN")), ("total_dropoff_sessions", drop_t), ("total_required_sample_all_arms", sum(int(r["n_per_arm"]) * 2 for r in e_out)))
    _eq(err, cid, "sum(fnl.dropoff_sessions)", _sum_i(f_out, "dropoff_sessions"), drop_t)
    _eq_dm(err, cid, kpis, "", ("total_recoverable_gmv_base", rgmv_t), ("total_recoverable_cm_base", rcm_t), ("blended_recoverable_cm_pct", _pct(rcm_t, rgmv_t)), ("top_ice_score", max(_d(r["ice_score"]) for r in e_out)))
    _zero_str(err, cid, kpis, "cro_funnel_closure_delta")


_DISPATCH: dict[str, _Checker] = {
    "product-prd-acceptance-gate": _check_prd_acceptance, "search-ranking-drift-bias-audit": _check_search_ranking_drift,
    "listing-claim-compliance-gate": _check_listing_claim_compliance, "customs-hs-origin-duty-gate": _check_customs_hs_origin_duty,
    "livestream-conversion-risk-audit": _check_livestream_conversion_risk, "mega-promo-war-room-margin-pnl": _check_mega_promo_war_room,
    "member-tier-perks-cost-roi": _check_member_tier_perks, "pdp-video-cro-funnel-experiment": _check_pdp_video_cro,
}
WF6_BATCH3_E9_E10_SLUGS: frozenset[str] = frozenset(_DISPATCH)


def verify_batch3_e9_e10_positive_math(slug: str, cid: str, inputs: _Obj, expected: _Obj, errors: list[str]) -> None:
    """Fail-closed dispatcher verifying exact Decimal identities for WF-6 E9/E10 slugs."""
    checker = _DISPATCH.get(slug)
    if checker is None:
        errors.append(f"{cid}: unsupported workflow slug '{slug}' in gt_batch3_e9_e10_assertions")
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
