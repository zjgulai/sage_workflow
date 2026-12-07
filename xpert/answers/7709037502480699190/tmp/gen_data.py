#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037502480699190 指标体系与经营看板工作流 > 发布指标口径版本（P1，meta_hit=true）
场景：棉朵BloomBaby《国内新零售与会员私域指标字典 v3.0》版本发布管控
  - 主体与币种：棉朵BloomBaby 国内新零售与会员运营中心（微信小程序商城/直营旗舰店SH-S01与CD-S01/O2O同城达/导购企微私域），全表 CNY
  - 基准时间：发布评审基准日 2026-01-25 18:00（T-7），计划发布窗口 2026-02-01 00:00
  - 历史回测窗口：2025-07 至 2025-12（6个完整闭账自然月）
  - 7项核心变更：M-01会员90天复购率 / M-02 O2O同城达2h履约准时率 / M-03促销与储值净补贴额 /
                M-04直营旗舰店月均人效 / M-05直营旗舰店日均坪效 / M-06导购企微私域归因GMV / M-07国内新零售净GMV
  - 12个下游消费方：C-01~C-12（P0×5 / P1×4 / P2×3），含双跑对账误差验证与阻断识别
  - 10项治理门禁：G-01~G-10（硬门禁×8 / 软门禁×2），含年货节管控窗口审查与放行裁决
  - 双轨回滚预案：T1~T4熔断阈值、SLA响应与双轨保留周期
产出：
  - attachments/ 5份输入 .xlsx
  - deliverables/ 国内新零售与会员私域指标字典v3.0发布管控方案.xlsx（7个Sheet）
  - tmp/stats.json（全量程序化复算真值）
"""
import json
import os
import sys
from decimal import Decimal, ROUND_HALF_UP

ROOT = os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", ".."))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))

import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from xlsx_common import style_header, autowidth, write_title, pct, wrap_all  # noqa: F401

TID = "7709037502480699190"
BASE = os.path.join(ROOT, "answers", TID)
ATT = os.path.join(BASE, "attachments")
DEL = os.path.join(BASE, "deliverables")
TMP = os.path.join(BASE, "tmp")
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ASOF = "2026-01-25 18:00"
PLANNED_RELEASE = "2026-02-01 00:00"
PROMO_CONTROL_WINDOW = "2026-01-28 ~ 2026-02-05"
SUGGESTED_RELEASE = "2026-02-18 00:00"

# ============ 样式常量 ============
HDR_FILL = PatternFill("solid", fgColor="1F4E78")
SUB_FILL = PatternFill("solid", fgColor="D9E1F2")
ALERT_FILL = PatternFill("solid", fgColor="FCE4D6")
OK_FILL = PatternFill("solid", fgColor="E2EFDA")
HDR_FONT = Font(color="FFFFFF", bold=True, size=10)
TITLE_FONT = Font(bold=True, size=13, color="1F4E78")
SECT_FONT = Font(bold=True, size=11, color="1F4E78")
NOTE_FONT = Font(size=9, color="595959", italic=True)
THIN = Border(*[Side(style="thin", color="D0D0D0")] * 4)
WRAP = Alignment(wrap_text=True, vertical="top")


def q2(val):
    return float(Decimal(str(val)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))


def q4(val):
    return float(Decimal(str(val)).quantize(Decimal("0.0001"), rounding=ROUND_HALF_UP))


def put_table(ws, start_row, headers, data, fmts=None, widths=None, freeze=True):
    for j, h in enumerate(headers, 1):
        c = ws.cell(row=start_row, column=j, value=h)
        c.fill = HDR_FILL
        c.font = HDR_FONT
        c.border = THIN
        c.alignment = Alignment(wrap_text=True, vertical="center")
    for i, row in enumerate(data):
        for j, v in enumerate(row, 1):
            c = ws.cell(row=start_row + 1 + i, column=j, value=v)
            c.border = THIN
            c.alignment = WRAP
            if fmts and j in fmts:
                c.number_format = fmts[j]
    if widths:
        for j, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(j)].width = w
    if freeze:
        ws.freeze_panes = ws.cell(row=start_row + 1, column=1)
    return start_row + 1 + len(data)


def put_title(ws, row, text):
    c = ws.cell(row=row, column=1, value=text)
    c.font = TITLE_FONT
    return row + 1


def put_note(ws, row, text):
    c = ws.cell(row=row, column=1, value=text)
    c.font = NOTE_FONT
    c.alignment = WRAP
    return row + 1


# ============ 1. 7项核心口径变更定义（附件01） ============
METRICS = [
    {
        "id": "M-01",
        "name": "会员90天复购率",
        "domain": "会员私域",
        "unit": "%",
        "is_rate": True,
        "is_finance_core": False,
        "compat": "非兼容重构(Breaking)",
        "v2_4_formula": "自然90天窗口内(未跨端打通平台买家ID)复购买家数 / 当期活跃消费买家总数 × 100%（含0元赠品/测试单）",
        "v3_0_formula": "支付成功日起滚动90天内(UnionID打通小程序+门店)有效复购会员数 / 滚动90天有效活跃会员基数 × 100%（剔除测试账号及0元赠品单）",
        "upstream": "dwd_member_unionid_map, dwd_trade_order_d",
        "boundary": "跨渠道同一UnionID合并计1人；退单全退不计入有效购买",
        "owner": "张敏（会员运营分析）",
    },
    {
        "id": "M-02",
        "name": "O2O同城达2h履约准时率",
        "domain": "同城履约",
        "unit": "%",
        "is_rate": True,
        "is_finance_core": False,
        "compat": "非兼容重构(Breaking)",
        "v2_4_formula": "门店ERP接单起120分钟内妥投单数 / 已完成非预约O2O单数 × 100%（未含超时取消单）",
        "v3_0_formula": "用户支付成功起120分钟内妥投非预约单数 / (已完成非预约O2O单数 + 超时用户取消O2O单数) × 100%",
        "upstream": "dwd_o2o_fulfillment_d, dwd_store_dispatch_d",
        "boundary": "剔除用户主动预约次日达/定时达单；起算时钟由接单前移至支付成功",
        "owner": "周宇（O2O履约分析）",
    },
    {
        "id": "M-03",
        "name": "新零售促销与储值净补贴额",
        "domain": "营销财务",
        "unit": "CNY",
        "is_rate": False,
        "is_finance_core": True,
        "compat": "财务口径重构(Breaking)",
        "v2_4_formula": "微信小程序满减券核销毛额(元)（未扣退货回冲券，未计门店储值赠金摊销）",
        "v3_0_formula": "小程序满减券核销毛额 - 退货订单回冲返还券额 + 门店储值卡赠金当期消费摊销额",
        "upstream": "dwd_mkt_coupon_use_d, dwd_store_stored_card_amort_d",
        "boundary": "含SH-S01与CD-S01储值赠金按实际消费比例摊销；跨月退卡赠金须同步冲减",
        "owner": "林婉（财务分析师）",
    },
    {
        "id": "M-04",
        "name": "直营旗舰店月均人效",
        "domain": "门店运营",
        "unit": "CNY/人",
        "is_rate": False,
        "is_finance_core": False,
        "compat": "非兼容重构(Breaking)",
        "v2_4_formula": "直营旗舰店(SH-S01+CD-S01)POS毛销额 / 在编全职导购人数",
        "v3_0_formula": "(门店POS净销额 + 门店履约O2O净销额) / (全职在岗折算FTE + 兼职导购总工时/168)",
        "upstream": "dwd_store_pos_order_d, dwd_hr_attendance_m, dwd_o2o_fulfillment_d",
        "boundary": "POS净销额=POS毛销额-POS退货额；兼职导购按168h标准月工时折算FTE",
        "owner": "王琳（零售运营经理）",
    },
    {
        "id": "M-05",
        "name": "直营旗舰店日均坪效",
        "domain": "门店运营",
        "unit": "CNY/(㎡·天)",
        "is_rate": False,
        "is_finance_core": False,
        "compat": "口径微调(Non-Breaking)",
        "v2_4_formula": "门店POS毛销额 / Σ(门店合同租赁总面积 × 当月自然天数)（SH-S01=200㎡, CD-S01=160㎡）",
        "v3_0_formula": "门店POS净销额 / Σ(门店零售营业面积 × 当月实际营业天数)（剔除后仓打包区：SH-S01=185㎡, CD-S01=145㎡）",
        "upstream": "dwd_store_pos_order_d, dim_store_space_m",
        "boundary": "如遇闭店改造则按实际营业天数折算（如SH-S01 2025-08闭店2天按29天计）",
        "owner": "王琳（零售运营经理）",
    },
    {
        "id": "M-06",
        "name": "导购企微私域归因GMV",
        "domain": "私域归因",
        "unit": "CNY",
        "is_rate": False,
        "is_finance_core": False,
        "compat": "归因模型重构(Breaking)",
        "v2_4_formula": "企微触达后7日内末次点击(Last-Touch 7D)订单毛GMV（含导购转发公域大促会场链接）",
        "v3_0_formula": "企微专属券/导购码绑定48小时内有效归因毛GMV - 发货前取消订单金额（剔除公域泛链接跳转）",
        "upstream": "dwd_wecom_touch_attr_d, dwd_trade_order_d",
        "boundary": "仅认48h专属券核销或导购企微码直接下单，杜绝公域自然流抢功",
        "owner": "陈浩（BI工程师）",
    },
    {
        "id": "M-07",
        "name": "国内新零售净GMV",
        "domain": "经营总账",
        "unit": "CNY",
        "is_rate": False,
        "is_finance_core": True,
        "compat": "财务口径重构(Breaking)",
        "v2_4_formula": "全渠道支付毛GMV - 发货前秒退金额（未扣签收后退货退款及物流拒收退回）",
        "v3_0_formula": "全渠道支付毛GMV - 发货前秒退金额 - 签收后实退退款金额 - 物流拒收退回金额",
        "upstream": "dwd_trade_order_d, dwd_refund_settlement_d, dwd_tms_reject_d",
        "boundary": "涵盖小程序+直营旗舰店+O2O同城达+企微私域全国内零售；与财务现金实收对齐",
        "owner": "林婉（财务分析师）",
    },
]

METRIC_MAP = {m["id"]: m for m in METRICS}

# ============ 2. 门店底层月度明细（SH-S01 / CD-S01，2025-07 ~ 2025-12） ============
# 每行：(month, store_id, store_name, pos_gross, pos_return, o2o_net, stored_bonus_amort,
#        ft_headcount, ft_fte, pt_hours, lease_sqm, retail_sqm, cal_days, op_days)
STORE_MONTHLY_RAW = [
    # 2025-07 (31天)
    ("2025-07", "SH-S01", "上海静安直营旗舰店", 568000.00, 36920.00, 92000.00, 34500.00, 12, 11.4, 210.0, 200, 185, 31, 31),
    ("2025-07", "CD-S01", "成都太古里直营旗舰店", 412000.00, 25956.00, 68000.00, 24200.00, 9, 8.6, 126.0, 160, 145, 31, 31),
    # 2025-08 (31天；SH-S01陈列区微改造闭店2天 -> 29天)
    ("2025-08", "SH-S01", "上海静安直营旗舰店", 554000.00, 35456.00, 96000.00, 35800.00, 12, 11.2, 168.0, 200, 185, 31, 29),
    ("2025-08", "CD-S01", "成都太古里直营旗舰店", 428000.00, 27392.00, 71000.00, 25600.00, 9, 8.5, 168.0, 160, 145, 31, 31),
    # 2025-09 (30天)
    ("2025-09", "SH-S01", "上海静安直营旗舰店", 612000.00, 39168.00, 104000.00, 38400.00, 12, 11.5, 252.0, 200, 185, 30, 30),
    ("2025-09", "CD-S01", "成都太古里直营旗舰店", 446000.00, 28098.00, 75000.00, 26800.00, 9, 8.6, 168.0, 160, 145, 30, 30),
    # 2025-10 (31天)
    ("2025-10", "SH-S01", "上海静安直营旗舰店", 665000.00, 42560.00, 116000.00, 41200.00, 12, 11.6, 252.0, 200, 185, 31, 31),
    ("2025-10", "CD-S01", "成都太古里直营旗舰店", 482000.00, 30366.00, 82000.00, 29400.00, 9, 8.7, 168.0, 160, 145, 31, 31),
    # 2025-11 (30天；双11大促)
    ("2025-11", "SH-S01", "上海静安直营旗舰店", 842000.00, 58940.00, 152000.00, 54600.00, 13, 12.6, 336.0, 200, 185, 30, 30),
    ("2025-11", "CD-S01", "成都太古里直营旗舰店", 618000.00, 42642.00, 109000.00, 38800.00, 10, 9.6, 252.0, 160, 145, 30, 30),
    # 2025-12 (31天；双12+圣诞季)
    ("2025-12", "SH-S01", "上海静安直营旗舰店", 718000.00, 46670.00, 126000.00, 44800.00, 13, 12.2, 252.0, 200, 185, 31, 31),
    ("2025-12", "CD-S01", "成都太古里直营旗舰店", 525000.00, 33600.00, 91000.00, 32100.00, 10, 9.4, 168.0, 160, 145, 31, 31),
]

# 按月汇总门店数据，确保附件02两个Sheet完全严格钩稽
STORE_BY_MONTH = {}
for row in STORE_MONTHLY_RAW:
    m = row[0]
    d = STORE_BY_MONTH.setdefault(m, {
        "pos_gross": 0.0, "pos_return": 0.0, "o2o_net": 0.0, "stored_bonus_amort": 0.0,
        "ft_headcount": 0, "ft_fte": 0.0, "pt_hours": 0.0,
        "old_area_days": 0, "new_area_days": 0, "cal_days": row[12],
    })
    d["pos_gross"] += row[3]
    d["pos_return"] += row[4]
    d["o2o_net"] += row[5]
    d["stored_bonus_amort"] += row[6]
    d["ft_headcount"] += row[7]
    d["ft_fte"] = q2(d["ft_fte"] + row[8])
    d["pt_hours"] += row[9]
    d["old_area_days"] += row[10] * row[12]
    d["new_area_days"] += row[11] * row[13]

# ============ 3. 月度基础事实数据（6个月，全渠道合并，附件02主表） ============
# 包含 M-01, M-02, M-03(小程序券部分), M-06, M-07 的原始事实，M-03储值/M-04/M-05 从 STORE_BY_MONTH 联动合并
MONTH_FACTS_CORE = [
    # month, old_rep, old_act, new_rep_uid, new_act_uid,
    # o2o_ontime_acc, o2o_non_sched_comp, o2o_ontime_pay, o2o_timeout_cancel,
    # mini_cp_gross, mini_cp_clawback,
    # wecom_7d_gmv, wecom_48h_gross, wecom_cancel_pre,
    # gross_paid_gmv, instant_cancel, post_return, reject_refund
    ("2025-07", 4180, 16920, 4460, 15280,
     2058, 2180, 1945, 62,
     162000.00, 11800.00,
     584000.00, 448000.00, 21000.00,
     4380000.00, 184000.00, 276000.00, 52000.00),
    ("2025-08", 4340, 17450, 4630, 15740,
     2194, 2320, 2065, 68,
     168500.00, 12400.00,
     612000.00, 464000.00, 22500.00,
     4520000.00, 191000.00, 289000.00, 54500.00),
    ("2025-09", 4760, 19180, 5110, 17320,
     2425, 2560, 2285, 74,
     186000.00, 13900.00,
     685000.00, 518000.00, 25000.00,
     4960000.00, 212000.00, 326000.00, 61000.00),
    ("2025-10", 5280, 21340, 5710, 19420,
     2726, 2890, 2568, 92,
     224000.00, 17200.00,
     792000.00, 588000.00, 28500.00,
     5480000.00, 241000.00, 372000.00, 69000.00),
    ("2025-11", 7180, 28460, 7890, 26120,
     3462, 3690, 3210, 188,
     378000.00, 33600.00,
     1120000.00, 815000.00, 46000.00,
     7850000.00, 392000.00, 658000.00, 122000.00),
    ("2025-12", 5940, 23850, 6460, 21780,
     2968, 3140, 2784, 108,
     256000.00, 20400.00,
     865000.00, 638000.00, 31000.00,
     6120000.00, 275000.00, 442000.00, 81500.00),
]

MONTHLY_ROWS = []
for mf in MONTH_FACTS_CORE:
    m = mf[0]
    st = STORE_BY_MONTH[m]
    MONTHLY_ROWS.append({
        "month": m,
        "old_rep": mf[1], "old_act": mf[2],
        "new_rep_uid": mf[3], "new_act_uid": mf[4],
        "o2o_ontime_acc": mf[5], "o2o_non_sched_comp": mf[6],
        "o2o_ontime_pay": mf[7], "o2o_timeout_cancel": mf[8],
        "mini_cp_gross": mf[9], "mini_cp_clawback": mf[10],
        "store_bonus_amort": st["stored_bonus_amort"],
        "store_pos_gross": st["pos_gross"],
        "store_pos_return": st["pos_return"],
        "store_o2o_net": st["o2o_net"],
        "store_ft_hc": st["ft_headcount"],
        "store_ft_fte": st["ft_fte"],
        "store_pt_hours": st["pt_hours"],
        "old_area_days": st["old_area_days"],
        "new_area_days": st["new_area_days"],
        "wecom_7d_gmv": mf[11], "wecom_48h_gross": mf[12], "wecom_cancel_pre": mf[13],
        "gross_paid_gmv": mf[14], "instant_cancel": mf[15],
        "post_return": mf[16], "reject_refund": mf[17],
    })


def calc_metric_month(mid, r):
    """按附件01 R-02严格计算单月旧值、新值及分子分母"""
    if mid == "M-01":
        on, od = r["old_rep"], r["old_act"]
        nn, nd = r["new_rep_uid"], r["new_act_uid"]
        ov = q2(on / od * 100.0)
        nv = q2(nn / nd * 100.0)
        return ov, nv, on, od, nn, nd
    if mid == "M-02":
        on, od = r["o2o_ontime_acc"], r["o2o_non_sched_comp"]
        nn, nd = r["o2o_ontime_pay"], (r["o2o_non_sched_comp"] + r["o2o_timeout_cancel"])
        ov = q2(on / od * 100.0)
        nv = q2(nn / nd * 100.0)
        return ov, nv, on, od, nn, nd
    if mid == "M-03":
        ov = q2(r["mini_cp_gross"])
        nv = q2(r["mini_cp_gross"] - r["mini_cp_clawback"] + r["store_bonus_amort"])
        return ov, nv, ov, 1.0, nv, 1.0
    if mid == "M-04":
        on, od = r["store_pos_gross"], float(r["store_ft_hc"])
        nn = r["store_pos_gross"] - r["store_pos_return"] + r["store_o2o_net"]
        nd = r["store_ft_fte"] + r["store_pt_hours"] / 168.0
        ov = q2(on / od)
        nv = q2(nn / nd)
        return ov, nv, on, od, nn, nd
    if mid == "M-05":
        on, od = r["store_pos_gross"], float(r["old_area_days"])
        nn, nd = (r["store_pos_gross"] - r["store_pos_return"]), float(r["new_area_days"])
        ov = q2(on / od)
        nv = q2(nn / nd)
        return ov, nv, on, od, nn, nd
    if mid == "M-06":
        ov = q2(r["wecom_7d_gmv"])
        nv = q2(r["wecom_48h_gross"] - r["wecom_cancel_pre"])
        return ov, nv, ov, 1.0, nv, 1.0
    if mid == "M-07":
        ov = q2(r["gross_paid_gmv"] - r["instant_cancel"])
        nv = q2(ov - r["post_return"] - r["reject_refund"])
        return ov, nv, ov, 1.0, nv, 1.0
    raise ValueError(mid)


def grade_impact(mid, abs_impact_pct):
    """按 R-01 判定变更影响分级"""
    is_fin = METRIC_MAP[mid]["is_finance_core"]
    if abs_impact_pct >= 10.0 or (is_fin and abs_impact_pct >= 5.0):
        return "重大变更(S1)"
    if abs_impact_pct >= 3.0:
        return "中度变更(S2)"
    return "轻度变更(S3)"


# 执行6个月逐月与加权汇总复算
METRIC_MONTHLY_DETAILS = []
METRIC_SUMMARIES = []

for m in METRICS:
    mid = m["id"]
    sum_on = sum_od = sum_nn = sum_nd = 0.0
    sum_ov_amt = sum_nv_amt = 0.0
    month_recs = []
    for r in MONTHLY_ROWS:
        ov, nv, on, od, nn, nd = calc_metric_month(mid, r)
        diff = q2(nv - ov)
        imp = q2((nv - ov) / abs(ov) * 100.0)
        month_recs.append({
            "metric_id": mid,
            "metric_name": m["name"],
            "month": r["month"],
            "unit": m["unit"],
            "old_val": ov,
            "new_val": nv,
            "diff": diff,
            "impact_pct": imp,
            "abs_impact_pct": abs(imp),
            "spike_alert": "是" if abs(imp) >= 10.0 else "否",
        })
        sum_on += on
        sum_od += od
        sum_nn += nn
        sum_nd += nd
        sum_ov_amt += ov
        sum_nv_amt += nv
    METRIC_MONTHLY_DETAILS.extend(month_recs)

    # 6个月整体合并值（按 R-03：比率/人均日均采用累计分子÷累计分母加权口径；金额采用6个月合计）
    if m["is_rate"]:
        tot_ov = q2(sum_on / sum_od * 100.0)
        tot_nv = q2(sum_nn / sum_nd * 100.0)
    elif mid in ("M-04", "M-05"):
        tot_ov = q2(sum_on / sum_od)
        tot_nv = q2(sum_nn / sum_nd)
    else:
        tot_ov = q2(sum_ov_amt)
        tot_nv = q2(sum_nv_amt)

    tot_diff = q2(tot_nv - tot_ov)
    tot_imp = q2((tot_nv - tot_ov) / abs(tot_ov) * 100.0)
    tier = grade_impact(mid, abs(tot_imp))
    max_m = max(month_recs, key=lambda x: abs(x["impact_pct"]))
    promoted = (m["is_finance_core"] and abs(tot_imp) < 10.0 and abs(tot_imp) >= 5.0)
    dual_days = 30 if tier == "重大变更(S1)" else 14
    METRIC_SUMMARIES.append({
        "metric_id": mid,
        "metric_name": m["name"],
        "domain": m["domain"],
        "unit": m["unit"],
        "is_finance_core": "是" if m["is_finance_core"] else "否",
        "compat": m["compat"],
        "old_6m": tot_ov,
        "new_6m": tot_nv,
        "diff_6m": tot_diff,
        "impact_pct_6m": tot_imp,
        "direction": "上升" if tot_diff > 0 else ("下降" if tot_diff < 0 else "持平"),
        "impact_tier": tier,
        "promoted_by_fin": "是(财务主口径≥5%升格)" if promoted else "否",
        "max_spike_month": max_m["month"],
        "max_spike_pct": max_m["impact_pct"],
        "dual_retain_days": dual_days,
        "history_backfill": "强制6个月重刷" if tier == "重大变更(S1)" else "建议增量衔接",
    })

# ============ 4. 12个下游消费方迁移台账（附件03） ============
# (cid, name, ctype, priority, deps, owner, due_date, status, dual_diff_pct, val_result, blocker, fallback)
CONSUMERS_RAW = [
    ("C-01", "国内新零售经营驾驶舱(总经办日报)", "BI看板", "P0", "M-01, M-02, M-03, M-07", "张敏", "2026-01-24",
     "已完成", 0.03, "已通过", "无（双跑误差0.03%≤0.10%）", "保留v2.4对比浮窗"),
    ("C-02", "ADS_国内新零售核心指标日汇总(ads_dom_retail_kpi_d)", "ADS调度", "P0", "M-01~M-07", "陈浩", "2026-01-23",
     "已完成", 0.04, "已通过", "无（全量7指标历史分区重刷一致）", "双表视图ads_dom_retail_kpi_v24_shadow"),
    ("C-03", "财务月结净GMV与营销补贴核销对账表", "财务对账", "P0", "M-03, M-07", "林婉", "2026-01-25",
     "联调阻断", 0.42, "不通过", "CD-S01门店12月储值卡跨月退卡赠金回冲漏扣，双跑误差0.42%>0.10%红线", "维持v2.4对账底表并由财务手工补调"),
    ("C-04", "直营旗舰店(SH-S01/CD-S01)店长早报看板", "BI看板", "P0", "M-02, M-04, M-05", "王琳", "2026-01-24",
     "已完成", 0.05, "已通过", "无（含SH-S01 8月闭店2日日均验证通过）", "切换至v2.4兼容列"),
    ("C-05", "小程序与私域会员复购生命周期看板", "BI看板", "P0", "M-01, M-06", "张敏", "2026-01-25",
     "已完成", 0.06, "已通过", "无（UnionID跨端去重抽样100%对齐）", "保留自然日复购辅助字段"),
    ("C-06", "导购企微私域绩效与提成日算调度(dws_wecom_guide_perf_d)", "ADS调度", "P1", "M-06", "陈浩", "2026-01-30",
     "开发中", None, "待验证", "待销售运营确认48h专属券边界后重跑归因作业", "暂沿用v2.4提成口径过渡"),
    ("C-07", "O2O同城达履约SLA与骑手运力预警看板", "BI看板", "P1", "M-02", "周宇", "2026-01-24",
     "已完成", 0.02, "已通过", "无（已接入超时取消单分母校验）", "双跑并行视图"),
    ("C-08", "年货节大促补贴预算与ROI实时监控看板", "BI看板", "P1", "M-03, M-07", "林婉", "2026-01-25",
     "已完成", 0.07, "已通过", "无（大促压测及券回冲验证通过）", "切回v2.4券毛额指标卡"),
    ("C-09", "华东/西南区域督导企微自动推送日报", "企微推送", "P1", "M-04, M-05, M-07", "周宇", "2026-01-25",
     "已完成", 0.05, "已通过", "无（模板字段映射更新完成）", "恢复v2.4日报推送模板"),
    ("C-10", "全渠道退货与物流拒收根因专题看板", "BI看板", "P2", "M-07", "吴雪", "2026-01-24",
     "已完成", 0.01, "已通过", "无（签收退货与拒收拆解对齐）", "切回旧版退货统计表"),
    ("C-11", "直营门店周度坪效人效自助取数模板", "自助取数", "P2", "M-04, M-05", "王琳", "2026-01-26",
     "已完成", 0.14, "不通过", "SQL已部署但漏剔除SH-S01 8月闭店2日，双跑误差0.14%>0.10%门禁", "暂禁开放自助下载，切回旧模板"),
    ("C-12", "会员高价值人群UnionID圈选推送任务", "数据服务", "P2", "M-01", "吴雪", "2026-01-24",
     "已完成", 0.08, "已通过", "无（人群覆盖量及复购标签校验通过）", "沿用旧人群标签表"),
]

CONSUMERS = []
for row in CONSUMERS_RAW:
    cid, name, ctype, prio, deps, owner, due, status, diff, val, blocker, fb = row
    ready = (status == "已完成" and val == "已通过" and diff is not None and diff <= 0.10)
    CONSUMERS.append({
        "cid": cid, "name": name, "ctype": ctype, "priority": prio,
        "deps": deps, "owner": owner, "due": due, "status": status,
        "dual_diff_pct": diff, "val_result": val,
        "ready": "是" if ready else "否",
        "blocker": blocker, "fallback": fb,
    })

TOTAL_CONS = len(CONSUMERS)
READY_CONS = sum(1 for c in CONSUMERS if c["ready"] == "是")
DEPLOYED_CONS = sum(1 for c in CONSUMERS if c["status"] == "已完成")
P0_TOTAL = sum(1 for c in CONSUMERS if c["priority"] == "P0")
P0_READY = sum(1 for c in CONSUMERS if c["priority"] == "P0" and c["ready"] == "是")
P1_TOTAL = sum(1 for c in CONSUMERS if c["priority"] == "P1")
P1_READY = sum(1 for c in CONSUMERS if c["priority"] == "P1" and c["ready"] == "是")
P2_TOTAL = sum(1 for c in CONSUMERS if c["priority"] == "P2")
P2_READY = sum(1 for c in CONSUMERS if c["priority"] == "P2" and c["ready"] == "是")
MIGRATION_READY_RATE = q2(READY_CONS / TOTAL_CONS * 100.0)
P0_READY_RATE = q2(P0_READY / P0_TOTAL * 100.0)
DEPLOYED_RATE = q2(DEPLOYED_CONS / TOTAL_CONS * 100.0)

# ============ 5. 10项治理门禁检查（程序化联动裁决，附件04） ============
# 文档与流程类门禁证据状态（来自附件04签署台账）
WORKFLOW_EVIDENCE = {
    "G-01": {"passed": True, "evidence": "7/7指标已完成v2.4/v3.0公式、上游表血缘及边界说明登记", "owner": "指标治理专员", "signoff": "2026-01-20"},
    "G-03": {"passed": True, "evidence": "4项重大变更(M-01/M-03/M-06/M-07)均已获财务分析师(林婉)+经营分析经理双会签", "owner": "林婉/经营分析经理", "signoff": "2026-01-23"},
    "G-06": {"passed": True, "evidence": "ads_dom_retail_kpi_d 2025-07~12共6个月分区底表已完成v3.0双轨影子表回刷并抽检对齐", "owner": "陈浩(BI工程师)", "signoff": "2026-01-24"},
    "G-07": {"passed": True, "evidence": "UnionID采用SHA-256加盐脱敏，导购工号及储值流水已启用行列权限脱敏", "owner": "数据治理专员", "signoff": "2026-01-22"},
    "G-09": {"passed": True, "evidence": "沙盒全链路回滚演练实测耗时18分钟≤30分钟SLA，熔断监控规则已配置就绪", "owner": "陈浩/数据产品经理", "signoff": "2026-01-24"},
    "G-10": {"passed": True, "evidence": "《v3.0口径对比FAQ》与看板Tooltip提示文案已定稿，待放行指令触发推送", "owner": "数据产品经理", "signoff": "2026-01-25"},
}

g02_pass = (len(METRIC_MONTHLY_DETAILS) == 42)
g04_pass = (P0_READY == P0_TOTAL)
g05_pass = (MIGRATION_READY_RATE >= 90.0)
# R-05 G-08: 计划发布窗 2026-02-01 落在年货节封网峰值窗口 2026-01-28~02-05 内，必须零硬门禁阻塞才允许特批放行
other_hard_ok = (WORKFLOW_EVIDENCE["G-01"]["passed"] and g02_pass
                 and WORKFLOW_EVIDENCE["G-03"]["passed"] and g04_pass and g05_pass
                 and WORKFLOW_EVIDENCE["G-06"]["passed"] and WORKFLOW_EVIDENCE["G-09"]["passed"])
g08_pass = other_hard_ok

GATES = [
    ("G-01", "口径字典与血缘登记完整性", "硬门禁", "R-05", "7/7变更完成新旧公式、血缘表及边界条件登记",
     "通过" if WORKFLOW_EVIDENCE["G-01"]["passed"] else "不通过",
     WORKFLOW_EVIDENCE["G-01"]["evidence"], WORKFLOW_EVIDENCE["G-01"]["owner"], WORKFLOW_EVIDENCE["G-01"]["signoff"]),
    ("G-02", "近6个月历史数据回测完整性", "硬门禁", "R-03", "2025-07~12共6个月×7指标(42单元)零缺失且加权可复算",
     "通过" if g02_pass else "不通过",
     f"已核验{len(METRIC_MONTHLY_DETAILS)}/42个测算单元全部闭环且无缺失", "指标治理专员", "2026-01-25"),
    ("G-03", "重大变更财务与业务双会签", "硬门禁", "R-01", "全部重大变更(S1)须取得财务+业务双签",
     "通过" if WORKFLOW_EVIDENCE["G-03"]["passed"] else "不通过",
     WORKFLOW_EVIDENCE["G-03"]["evidence"], WORKFLOW_EVIDENCE["G-03"]["owner"], WORKFLOW_EVIDENCE["G-03"]["signoff"]),
    ("G-04", "P0核心消费方100%就绪与双跑达标", "硬门禁", "R-04", "所有P0消费方须已完成且双跑误差≤0.10%",
     "通过" if g04_pass else "不通过",
     f"P0就绪{P0_READY}/{P0_TOTAL}={P0_READY_RATE:.1f}%；C-03财务对账表联调阻断(误差0.42%>0.10%)", "林婉/陈浩", "待整改关闭"),
    ("G-05", "全体消费方迁移就绪率≥90%", "硬门禁", "R-04", "12个消费方就绪率须≥90.0%(至少11/12就绪)",
     "通过" if g05_pass else "不通过",
     f"当前真正就绪{READY_CONS}/{TOTAL_CONS}={MIGRATION_READY_RATE:.1f}%<90.0%（C-03阻断、C-06开发中、C-11双跑误差0.14%>0.10%）", "数据产品经理", "待整改关闭"),
    ("G-06", "ADS历史6个月分区底表回刷验收", "硬门禁", "R-03", "ADS层2025-07~12历史影子表已完成v3.0重刷并抽检通过",
     "通过" if WORKFLOW_EVIDENCE["G-06"]["passed"] else "不通过",
     WORKFLOW_EVIDENCE["G-06"]["evidence"], WORKFLOW_EVIDENCE["G-06"]["owner"], WORKFLOW_EVIDENCE["G-06"]["signoff"]),
    ("G-07", "敏感字段与隐私脱敏合规审查", "软门禁", "R-05", "UnionID哈希加密、导购工号权限隔离及储值流水掩码",
     "通过" if WORKFLOW_EVIDENCE["G-07"]["passed"] else "不通过",
     WORKFLOW_EVIDENCE["G-07"]["evidence"], WORKFLOW_EVIDENCE["G-07"]["owner"], WORKFLOW_EVIDENCE["G-07"]["signoff"]),
    ("G-08", "年货节管控窗口(01-28~02-05)发布审批", "硬门禁", "R-05", "管控窗口内计划02-01发布须零硬门禁阻塞并获大促特批",
     "通过" if g08_pass else "不通过",
     "计划发布日2026-02-01处于年货节封网峰值窗口，且G-04/G-05硬门禁未通过，风控委驳回强切申请，建议错峰至2026-02-18", "经营分析经理/风控委", "驳回(02-01强切)"),
    ("G-09", "双轨回滚预案配置与熔断演练", "硬门禁", "R-07", "具备自动熔断阈值、回滚剧本且演练耗时≤30分钟SLA",
     "通过" if WORKFLOW_EVIDENCE["G-09"]["passed"] else "不通过",
     WORKFLOW_EVIDENCE["G-09"]["evidence"], WORKFLOW_EVIDENCE["G-09"]["owner"], WORKFLOW_EVIDENCE["G-09"]["signoff"]),
    ("G-10", "版本上下线公告与宣导材料就绪", "软门禁", "R-05", "新旧口径对照FAQ与看板Tooltip悬停说明完备",
     "通过" if WORKFLOW_EVIDENCE["G-10"]["passed"] else "不通过",
     WORKFLOW_EVIDENCE["G-10"]["evidence"], WORKFLOW_EVIDENCE["G-10"]["owner"], WORKFLOW_EVIDENCE["G-10"]["signoff"]),
]

GATE_PASS = sum(1 for g in GATES if g[5] == "通过")
GATE_FAIL = sum(1 for g in GATES if g[5] == "不通过")
HARD_TOTAL = sum(1 for g in GATES if g[2] == "硬门禁")
HARD_PASS = sum(1 for g in GATES if g[2] == "硬门禁" and g[5] == "通过")
HARD_FAIL = HARD_TOTAL - HARD_PASS
SOFT_PASS = sum(1 for g in GATES if g[2] == "软门禁" and g[5] == "通过")

if HARD_FAIL > 0:
    VERDICT = "No-Go（暂缓2026-02-01全量发布）"
elif READY_CONS < TOTAL_CONS or SOFT_PASS < 2:
    VERDICT = "Conditional Go（有条件分批切流）"
else:
    VERDICT = "Go（准予按期全量发布）"

# ============ 6. 双轨回滚预案与熔断规则（附件05 & 交付物） ============
ROLLBACK_TRIGGERS = [
    ("T1", "核心财务对账偏差熔断", "M-03, M-07", "生产双跑日对账绝对差异 > 0.10%，或非财务核心指标连续2日差异 > 0.50%",
     "P0 立即熔断", "≤ 30分钟", "一键将BI/财务视图别名切回v2.4影子视图，冻结ADS新口径下游推送"),
    ("T2", "调度超时与早报SLA延迟熔断", "ads_dom_retail_kpi_d", "核心ADS调度耗时超历史基线 > 50% 或 08:30 AM 早报看板未按时产出(延迟 ≥ 30min)",
     "P1 快速降级", "≤ 30分钟", "切回v2.4生产表分区输出早报，阻断异常调度依赖并唤醒值班BI工程师"),
    ("T3", "口径异常波动与空值熔断", "M-01~M-07", "无大促/业务活动支撑下单日环比突增/突降 > 25% 或 核心字段空值率 > 1.0%",
     "P1 视图回退", "≤ 60分钟", "触发DQC拦截，自动回退至前一日基线快照或v2.4兜底指标卡"),
    ("T4", "门店/导购口径争议集中申诉", "M-04, M-05, M-06", "直营店或导购端单日有效申诉 ≥ 5单 且核实为规则边界Bug",
     "P2 双轨过渡", "≤ 24小时热修", "看板开启v2.4+v3.0双列并排展示7天缓冲区，24小时内发布口径补丁"),
]

ROLLBACK_PLAYBOOK = [
    ("Step 1", "0~5分钟", "自动告警与熔断判定", "DQC监控/对账巡检触发T1~T4阈值，企微告警群@指标治理专员、BI工程师、财务分析师确认熔断级别"),
    ("Step 2", "5~12分钟", "元数据与视图路由切换", "在指标语义层(Metric Layer)将生产别名由 `_v30` 切回 `_v24_shadow`，停止v3.0向C-01~C-12同步"),
    ("Step 3", "12~20分钟", "ADS调度与缓存刷新", "暂停 `dws_wecom_guide_perf_d` 等下游任务，刷新BI看板CDN缓存并重跑v2.4兜底视图"),
    ("Step 4", "20~25分钟", "关键消费方回退校验", "逐一抽检P0消费方(C-01~C-05)数值与回滚前v2.4基线一致（误差=0.00%），财务确认对账平账"),
    ("Step 5", "25~30分钟", "企微公告与跨部门同步", "向经营管理层、门店店长(SH-S01/CD-S01)及财务发布《口径临时回退通知》，明确恢复时间表"),
    ("Step 6", "T+24h内", "根因复盘与沙盒复测", "保留v3.0影子数据用于线下排查，修复后重新走双跑72小时验证与门禁评审，再择期二次切流"),
]

# ============ 7. 写出 附件01~05 ============
# --- 附件01 ---
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "口径说明"
r = put_title(ws, 1, "附件01 · 棉朵BloomBaby《国内新零售与会员私域指标字典 v3.0》变更清单与治理规则")
r = put_note(ws, r + 1, f"适用主体：棉朵BloomBaby国内新零售与会员运营中心（微信小程序商城 / 直营旗舰店SH-S01、CD-S01 / O2O同城达 / 导购企微私域）。")
r = put_note(ws, r, f"版本跨度：v2.4 → v3.0 | 评估基准时间：{ASOF} | 计划发布窗口：{PLANNED_RELEASE} | 年货节管控窗口：{PROMO_CONTROL_WINDOW} | 币种统一：CNY。")
r = put_note(ws, r, "本附件为版本发布影响测算、消费方迁移门禁与最终放行裁决的唯一规则依据（R-01~R-08）。")

ws2 = wb.create_sheet("发布治理规则R01_R08")
RULES_ROWS = [
    ("R-01", "变更影响度分级",
     "单月及6个月相对影响度 Impact% = (v3.0 - v2.4) / |v2.4| × 100%；比率类指标同步计算百分点差值 pp = v3.0 - v2.4。"
     "分级阈值：重大变更(S1) = |Impact%| ≥ 10.0% 或（财务主口径=是 且 |Impact%| ≥ 5.0%）；"
     "中度变更(S2) = 3.0% ≤ |Impact%| < 10.0%（未触发财务升格）；轻度变更(S3) = |Impact%| < 3.0%。"
     "要求：S1须强制6个月历史重刷+双轨保留30天+财务业务双会签；S2/S3双轨保留14天。",
     "7项指标变更"),
    ("R-02", "7项新旧口径公式",
     "M-01会员90天复购率：v2.4=自然90天未打通ID复购/活跃×100%；v3.0=滚动90天UnionID有效复购/活跃×100%。\n"
     "M-02 O2O同城达2h准时率：v2.4=接单起2h妥投/完成非预约单×100%；v3.0=支付起2h妥投/(完成非预约+超时取消)×100%。\n"
     "M-03促销与储值净补贴额：v2.4=小程序满减券核销毛额；v3.0=满减券毛额-退货回冲+门店储值赠金摊销。\n"
     "M-04直营旗舰店月均人效：v2.4=POS毛销额/在编人数；v3.0=(POS净销额+门店O2O净销额)/(全职FTE+兼职工时/168)。\n"
     "M-05直营旗舰店日均坪效：v2.4=POS毛销额/Σ(租赁面积×自然天数)；v3.0=POS净销额/Σ(零售面积×实际营业天数)。\n"
     "M-06导购企微归因GMV：v2.4=7日末次点击毛GMV；v3.0=48h专属券/导购码毛GMV-发货前取消额。\n"
     "M-07国内新零售净GMV：v2.4=支付毛GMV-发货前秒退；v3.0=v2.4-签收后实退-物流拒收退回。",
     "历史重算"),
    ("R-03", "6个月历史汇总口径",
     "历史回测窗口固定为 2025-07 至 2025-12（6个完整闭账月，42个指标-月单元）。"
     "6个月整体汇总统一采用「累计分子÷累计分母加权口径」（金额类M-03/M-06/M-07采用6个月合计；比率类M-01/M-02采用6个月累计分子÷累计分母×100%；人效M-04采用6个月累计销额÷6个月累计人月；坪效M-05采用6个月累计POS销额÷6个月累计面积天数㎡·天），不得做简单算术平均。",
     "历史影响汇总"),
    ("R-04", "消费方就绪与迁移门禁",
     "消费方(C-01~C-12)真正就绪需同时满足：①迁移状态=已完成；②双跑验证=已通过；③双跑对账误差≤0.10%。"
     "门禁标准：P0核心消费方就绪率必须=100%（红线），且全体消费方迁移就绪率须≥90.0%（至少11/12）。",
     "12个消费方"),
    ("R-05", "10项治理门禁检查",
     "G-01~G-10共10项（硬门禁8项+软门禁2项）。"
     "特别规定(G-08)：2026-01-28~2026-02-05为棉朵年货节峰值封网管控窗口，计划2026-02-01发布须零硬门禁阻塞并获大促风控特批，否则驳回强切建议错峰至2026-02-18。",
     "G-01~G-10"),
    ("R-06", "发布放行裁决逻辑",
     "Go（准予全量发布）：8项硬门禁全部通过 且 消费方100%就绪 且 软门禁全部通过；\n"
     "Conditional Go（有条件放行）：8项硬门禁全过（含全体≥90%与P0=100%），仅存在非阻塞软门禁或≤1个P2未迁移；\n"
     "No-Go（暂缓发布）：存在任意≥1项硬门禁不通过。须出具阻塞清单(Blockers)、整改Path-to-Green与错峰排期。",
     "最终裁决"),
    ("R-07", "双轨回滚与熔断机制",
     "T1财务对账差异>0.10%或非财务连续2日>0.50%→30min内P0熔断；T2调度耗时超基线>50%或早报延迟≥30min→30min内降级；"
     "T3无活动单日异常波动>25%或空值>1.0%→60min回退；T4门店/导购口径申诉单日≥5单→24h内热修缓冲。双轨保留期：S1=30天，S2/S3=14天。",
     "回滚预案"),
    ("R-08", "数值精度与呈现规范",
     "所有金额统一CNY保留2位小数；比率%与Impact%保留2位小数；人效/坪效保留2位小数；百分比均须显式标注分母。",
     "全链路一致"),
]
put_table(ws2, 1, ["规则编号", "规则名称", "规则公式与判定标准", "适用范围"], RULES_ROWS, widths=[10, 20, 96, 16])

ws3 = wb.create_sheet("7项口径变更映射明细")
M_ROWS = [[m["id"], m["name"], m["domain"], m["unit"], "是" if m["is_finance_core"] else "否",
           m["compat"], m["v2_4_formula"], m["v3_0_formula"], m["upstream"], m["boundary"], m["owner"]]
          for m in METRICS]
put_table(ws3, 1, ["指标编号", "指标名称", "业务域", "单位", "财务主口径", "变更兼容性",
                   "v2.4旧口径公式", "v3.0新口径公式", "上游血缘表", "统计边界与口径说明", "指标Owner"],
          M_ROWS, widths=[9, 22, 10, 12, 11, 20, 44, 48, 30, 38, 18])
wb.save(os.path.join(ATT, "附件01_指标版本变更清单与规则口径.xlsx"))

# --- 附件02 ---
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "口径说明"
r = put_title(ws, 1, "附件02 · 近6个月国内新零售与私域基础事实明细（2025-07 ~ 2025-12）")
r = put_note(ws, r + 1, "时间范围：2025-07至2025-12（6个完整闭账月）。所有金额字段单位均为人民币元(CNY)。")
r = put_note(ws, r, "《月度基础事实数据_202507_12》为7项指标新旧口径双算唯一原始输入；门店关联汇总字段与《直营旗舰店分店事实明细》逐月100%钩稽（其中面积天数=Σ(各门店面积×对应天数)）。")
r = put_note(ws, r, "特殊业务事件标注：2025-08上海旗舰店(SH-S01)因陈列柜微改造闭店2天（实际营业29天/自然31天）；2025-11为双11大促峰值月。")

ws2 = wb.create_sheet("月度基础事实数据_202507_12")
H2 = [
    "月份", "旧复购买家数", "旧活跃买家数", "新复购UnionID数", "新活跃UnionID数",
    "O2O接单2h妥投数", "O2O已完成非预约单", "O2O支付2h妥投数", "O2O超时取消单",
    "小程序满减券毛额CNY", "满减券退货回冲CNY", "门店储值赠金摊销CNY",
    "门店POS毛销额CNY", "门店POS退货额CNY", "门店O2O净销额CNY",
    "门店在编全职人数", "门店全职在岗FTE", "门店兼职工时h", "旧门店面积天数(㎡·天)", "新零售面积天数(㎡·天)",
    "企微7日末次点击GMV", "企微48h专属归因毛GMV", "企微发货前取消额",
    "全渠道支付毛GMV", "发货前秒退额", "签收后实退额", "物流拒收退回额",
]
D2 = [[
    r["month"], r["old_rep"], r["old_act"], r["new_rep_uid"], r["new_act_uid"],
    r["o2o_ontime_acc"], r["o2o_non_sched_comp"], r["o2o_ontime_pay"], r["o2o_timeout_cancel"],
    r["mini_cp_gross"], r["mini_cp_clawback"], r["store_bonus_amort"],
    r["store_pos_gross"], r["store_pos_return"], r["store_o2o_net"],
    r["store_ft_hc"], r["store_ft_fte"], r["store_pt_hours"], r["old_area_days"], r["new_area_days"],
    r["wecom_7d_gmv"], r["wecom_48h_gross"], r["wecom_cancel_pre"],
    r["gross_paid_gmv"], r["instant_cancel"], r["post_return"], r["reject_refund"],
] for r in MONTHLY_ROWS]
FMTS2 = {j: "#,##0.00" for j in (10, 11, 12, 13, 14, 15, 21, 22, 23, 24, 25, 26, 27)}
FMTS2[17] = "0.0"
FMTS2[18] = "0.0"
put_table(ws2, 1, H2, D2, fmts=FMTS2, widths=[10] + [16] * 26)

ws3 = wb.create_sheet("直营旗舰店分店事实明细")
H3 = ["月份", "门店代码", "门店名称", "POS毛销额CNY", "POS退货额CNY", "门店O2O净销额CNY",
      "储值赠金摊销CNY", "全职在编人数", "全职在岗FTE", "兼职导购工时h",
      "合同租赁面积㎡", "零售营业面积㎡", "自然天数", "实际营业天数"]
D3 = [list(row) for row in STORE_MONTHLY_RAW]
put_table(ws3, 1, H3, D3, fmts={4: "#,##0.00", 5: "#,##0.00", 6: "#,##0.00", 7: "#,##0.00", 9: "0.0", 10: "0.0"},
          widths=[10, 10, 24, 14, 14, 15, 14, 12, 12, 13, 13, 13, 10, 13])
wb.save(os.path.join(ATT, "附件02_近6个月指标新旧口径基础事实明细.xlsx"))

# --- 附件03 ---
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "口径说明"
r = put_title(ws, 1, "附件03 · 下游消费方清单与迁移状态台账（共12个消费方）")
r = put_note(ws, r + 1, f"统计截至时间：{ASOF} | 依据规则 R-04：消费方真正就绪必须同时满足 状态=已完成 且 双跑验证=已通过 且 双跑误差≤0.10%。")
r = put_note(ws, r, "注意：若代码已上线(状态=已完成)但双跑误差>0.10%导致验证不通过（如C-11），仍判定为未就绪，须拦截修正。")
ws2 = wb.create_sheet("消费方迁移台账")
H_C = ["消费方ID", "消费方名称", "消费方类型", "重要级", "依赖指标", "负责人",
       "计划完成日", "迁移状态", "双跑对账误差%", "双跑验证结果", "阻断原因/核查说明", "回滚兜底方案"]
D_C = [[c["cid"], c["name"], c["ctype"], c["priority"], c["deps"], c["owner"], c["due"],
        c["status"], c["dual_diff_pct"] if c["dual_diff_pct"] is not None else "—",
        c["val_result"], c["blocker"], c["fallback"]] for c in CONSUMERS]
put_table(ws2, 1, H_C, D_C, fmts={9: "0.00"}, widths=[10, 42, 11, 8, 20, 10, 12, 11, 14, 13, 46, 30])
wb.save(os.path.join(ATT, "附件03_下游消费方清单与迁移状态.xlsx"))

# --- 附件04 ---
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "口径说明"
r = put_title(ws, 1, "附件04 · v3.0版本发布治理门禁检查记录（评估基准 2026-01-25 18:00）")
r = put_note(ws, r + 1, f"包含G-01~G-10共10项门禁（硬门禁8项+软门禁2项）。年货节封网峰值管控窗口：{PROMO_CONTROL_WINDOW}。")
r = put_note(ws, r, "G-04/G-05/G-08须联动附件02与附件03的实测数据动态复核判定。")
ws2 = wb.create_sheet("门禁检查明细")
H_G = ["门禁ID", "门禁名称", "门禁级别", "规则依据", "核查标准", "当前核查结论", "证据与阻塞详情", "责任人", "签署/核查日期"]
D_G = [[g[0], g[1], g[2], g[3], g[4], g[5], g[6], g[7], g[8]] for g in GATES]
put_table(ws2, 1, H_G, D_G, widths=[9, 28, 10, 9, 44, 13, 52, 18, 15])
wb.save(os.path.join(ATT, "附件04_发布治理门禁检查表.xlsx"))

# --- 附件05 ---
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "任务单"
r = put_title(ws, 1, "附件05 · 指标版本发布管控任务单、回滚要求与验收标准")
TASK_META = [
    ("任务背景", f"棉朵BloomBaby拟将《国内新零售与会员私域指标字典》由v2.4升级至v3.0（全表CNY口径，原计划发布窗口{PLANNED_RELEASE}）。现需在发布前T-7评审基准时间({ASOF})完成7项变更映射、近6个月(2025-07~12)新旧影响重算、12个下游消费方迁移评估、10项治理门禁合规检查，并形成可执行的发布放行裁决与双轨回滚预案。"),
    ("场景边界", "仅覆盖国内新零售与会员私域（微信小程序商城、直营旗舰店SH-S01/CD-S01、O2O同城达、导购企微私域），全表人民币CNY，不涉及境外多币种及海外仓履约口径。"),
    ("输入附件", "附件01_指标版本变更清单与规则口径.xlsx；附件02_近6个月指标新旧口径基础事实明细.xlsx；附件03_下游消费方清单与迁移状态.xlsx；附件04_发布治理门禁检查表.xlsx；附件05_发布任务单回滚要求与验收标准.xlsx。"),
    ("交付物要求", "国内新零售与会员私域指标字典v3.0发布管控方案.xlsx（7个Sheet：发布总览与放行裁决 / 7项口径变更映射表 / 6个月新旧影响汇总 / 月度新旧影响明细 / 12消费方迁移管理台账 / 治理门禁核查清单 / 双轨回滚预案与熔断矩阵）。"),
    ("核心质量要求", "①6个月汇总严格采用累计分子÷累计分母加权口径；②消费方就绪须同时检验状态=已完成且双跑误差≤0.10%；③严格按R-01~R-08执行放行裁决；④百分比均须标明分母；⑤全部数据可由附件01~05独立复算。"),
]
rr = 3
for k, v in TASK_META:
    ws.cell(row=rr, column=1, value=k).font = SECT_FONT
    ws.cell(row=rr, column=2, value=v).alignment = WRAP
    ws.merge_cells(start_row=rr, start_column=2, end_row=rr, end_column=6)
    rr += 1
ws.column_dimensions["A"].width = 16
for col in "BCDEF":
    ws.column_dimensions[col].width = 25

ws2 = wb.create_sheet("验收标准")
ACC_ROWS = [
    ("AC-01", "变更映射完整性", "7项变更(M-01~M-07)新旧公式、上游血缘表、兼容性分类、财务主口径标识与双轨保留周期完整无遗漏"),
    ("AC-02", "6个月新旧重算精确", "2025-07~12共42个指标-月单元及6个月加权汇总全可由附件02独立复算，含SH-S01 8月闭店2日日均折算校验"),
    ("AC-03", "R-01影响分级准确", "正确识别4项重大(含M-07财务主口径≥5%升格)、2项中度(M-02/M-04)、1项轻度(M-05)"),
    ("AC-04", "12消费方就绪核查", "准确剔除代码完成但双跑超差的C-11(0.14%>0.10%)，判定就绪9/12=75.0%<90%、P0就绪4/5=80.0%<100%"),
    ("AC-05", "门禁与放行裁决", "准确判定G-04/G-05/G-08三项硬门禁不通过，严格按R-06裁决为No-Go（暂缓2026-02-01全量发布）"),
    ("AC-06", "整改与错峰排期", "给出C-03/C-06/C-11闭环整改期限(01-29前)与避让年货节封网(01-28~02-05)后的错峰建议发布窗(2026-02-18)"),
    ("AC-07", "双轨回滚预案完备", "包含T1~T4定量熔断阈值、30min/60min/24h SLA、S1=30天/S2&S3=14天双轨保留及6步可操作回滚剧本"),
    ("AC-08", "交付物与全文自洽", "7个Sheet齐全，汇总与明细加总一致，正文/Rubric/交付物数字与附件复算零偏差"),
]
put_table(ws2, 1, ["编号", "验收项", "验收标准"], ACC_ROWS, widths=[9, 22, 88])

ws3 = wb.create_sheet("双轨回滚预案基准参数")
r3 = put_title(ws3, 1, "双轨并行与熔断回滚基准参数（R-07唯一依据）")
r3 = put_note(ws3, r3 + 1, "正式切流后若触发下表任意T1~T4熔断阈值，须严格在对应SLA内完成降级或切回v2.4影子视图；重大变更(S1)双轨视图保留30天，中度/轻度变更(S2/S3)保留14天。")
r3_end = put_table(ws3, r3 + 1, ["熔断编号", "熔断场景", "覆盖范围", "定量触发阈值", "响应等级", "回滚SLA", "标准处置动作"],
                   ROLLBACK_TRIGGERS, widths=[10, 24, 20, 44, 14, 14, 48])
ws3.cell(row=r3_end + 2, column=1, value="核心门禁与回滚剧本基准参数（R-01~R-07）").font = SECT_FONT
BASE_PARAMS = [
    ("影响度分级阈值(R-01)", "重大S1: |Impact%|≥10.0% 或 (财务主口径=是 且 ≥5.0%)；中度S2: 3.0%≤|Impact%|<10.0%；轻度S3: <3.0%"),
    ("消费方就绪与迁移门禁(R-04)", "就绪=状态已完成 且 验证已通过 且 双跑误差≤0.10%；门禁：P0就绪=100% 且 全体就绪率≥90.0%"),
    ("年货节管控窗口(R-05 G-08)", "2026-01-28 ~ 2026-02-05 为峰值封网期；存在硬门禁阻塞则驳回2026-02-01强切，建议错峰至2026-02-18"),
    ("双轨视图保留期与剧本(R-07)", "S1保留30天 / S2·S3保留14天；6步剧本：0~5min告警→5~12min路由切回→12~20min刷新→20~25minP0校验→25~30min公告→24h内复盘"),
]
put_table(ws3, r3_end + 3, ["基准参数项", "规则阈值与标准内容"], BASE_PARAMS, widths=[28, 98], freeze=False)
wb.save(os.path.join(ATT, "附件05_发布任务单回滚要求与验收标准.xlsx"))
print("attachments written:", sorted(os.listdir(ATT)))

# ============ 8. 生成交付物（7个Sheet） ============
wb = openpyxl.Workbook()

# Sheet1: 发布总览与放行裁决
ws = wb.active
ws.title = "发布总览与放行裁决"
r_ = put_title(ws, 1, f"《国内新零售与会员私域指标字典 v3.0》发布管控总览（基准 {ASOF}）")
r_ = put_note(ws, r_ + 1, f"主体：棉朵BloomBaby国内新零售与会员运营中心 | 币种：CNY | 原计划窗口：{PLANNED_RELEASE} | 年货节封网：{PROMO_CONTROL_WINDOW}")
SUM_ROWS = [
    ["版本跨度", "v2.4 → v3.0", "全量7项核心口径变更（财务主口径2项：M-03, M-07）"],
    ["评估基准时间", ASOF, "T-7 发布评审基准（历史回测区间 2025-07 ~ 2025-12，共6个完整闭账月）"],
    ["计划发布窗口", PLANNED_RELEASE, f"落在年货节封网峰值窗口({PROMO_CONTROL_WINDOW})内"],
    ["最终放行裁决", VERDICT, f"存在{HARD_FAIL}项硬门禁不通过（G-04/G-05/G-08），按R-06强制阻断02-01强切"],
    ["建议调整发布窗口", SUGGESTED_RELEASE, "01-29前关闭3个未就绪消费方整改，避让年货节峰值后错峰切流"],
    ["7项变更影响分级", f"重大4 / 中度2 / 轻度1", "重大:M-01,M-03,M-06,M-07(财务升格) | 中度:M-02,M-04 | 轻度:M-05"],
    ["6个月回测单元完成度", f"{len(METRIC_MONTHLY_DETAILS)}/42=100.0%", "分母=7指标×6个月=42单元（全部按累计分子/分母加权复算）"],
    ["12消费方真正就绪率", f"{READY_CONS}/{TOTAL_CONS}={MIGRATION_READY_RATE:.1f}%", f"须满足已完成+已通过+误差≤0.10%（目标≥90.0%；代码上线10/12={DEPLOYED_RATE:.1f}%含C-11超差）"],
    ["P0核心消费方就绪率", f"{P0_READY}/{P0_TOTAL}={P0_READY_RATE:.1f}%", "目标=100.0%（红线）；C-03财务对账表双跑误差0.42%>0.10%阻断"],
    ["治理门禁通过情况", f"总通过{GATE_PASS}/{len(GATES)}={GATE_PASS/len(GATES)*100:.1f}%（硬门禁{HARD_PASS}/{HARD_TOTAL}，软门禁{SOFT_PASS}/2）", "未通过3项：G-04、G-05、G-08"],
    ["双轨保留与演练SLA", "S1保留30天 / S2·S3保留14天 | 演练回滚18分钟", "满足≤30分钟P0回滚SLA要求"],
]
r_end = put_table(ws, 4, ["管控维度", "关键结论/数值", "口径与依据说明"], SUM_ROWS, widths=[24, 38, 62])
ws.cell(row=r_end + 2, column=1, value="核心阻塞项(Blockers)与整改路线图(Path-to-Green)").font = SECT_FONT
BLK_ROWS = [
    ["BLK-01 (P0红线)", "C-03 财务月结净GMV与补贴核销对账表", "CD-S01门店12月储值卡跨月退卡赠金回冲漏扣，双跑误差0.42%>0.10%", "林婉 / 陈浩", "2026-01-28", "补全跨月退卡回冲逻辑并连续3日双跑误差≤0.05%"],
    ["BLK-02 (P1迁移)", "C-06 导购企微私域绩效与提成日算调度", "待销售运营确认48h专属券边界，历史重刷未完成", "陈浩", "2026-01-29", "锁定48h归因规则后完成双跑校验(误差≤0.10%)"],
    ["BLK-03 (P2超差)", "C-11 直营门店周度坪效人效自助取数模板", "SQL漏剔除SH-S01 8月闭店2日导致误差0.14%>0.10%", "王琳", "2026-01-27", "补充dim_store_space_m营业天数过滤条件并复测≤0.10%"],
    ["BLK-04 (窗口合规)", "G-08 年货节封网窗口(01-28~02-05)切流风险", "硬门禁未清零，风控委驳回2026-02-01强切", "经营分析经理", "2026-02-18", "保持双轨影子表运行至年货节结束，02-18稳态切流"],
]
put_table(ws, r_end + 3, ["阻塞编号", "关联对象", "根因与量化偏差", "责任人", "整改截止", "关闭验收标准"],
          BLK_ROWS, widths=[16, 36, 46, 14, 13, 44])

# Sheet2: 7项口径变更映射表
ws = wb.create_sheet("7项口径变更映射表")
put_title(ws, 1, "v2.4 → v3.0 7项核心指标口径变更映射表")
H_S2 = ["指标ID", "指标名称", "业务域", "单位", "财务主口径", "变更兼容性", "影响分级(R-01)",
        "6个月旧口径", "6个月新口径", "相对影响度%", "双轨保留天数", "v2.4旧口径公式", "v3.0新口径公式", "上游血缘表", "Owner"]
D_S2 = []
for ms in METRIC_SUMMARIES:
    m = METRIC_MAP[ms["metric_id"]]
    D_S2.append([ms["metric_id"], ms["metric_name"], ms["domain"], ms["unit"], ms["is_finance_core"],
                 ms["compat"], ms["impact_tier"], ms["old_6m"], ms["new_6m"], ms["impact_pct_6m"],
                 ms["dual_retain_days"], m["v2_4_formula"], m["v3_0_formula"], m["upstream"], m["owner"]])
put_table(ws, 3, H_S2, D_S2, fmts={8: "#,##0.00", 9: "#,##0.00", 10: "+0.00;-0.00;0.00"},
          widths=[9, 22, 10, 11, 10, 20, 14, 14, 14, 12, 12, 42, 46, 28, 16])

# Sheet3: 6个月新旧影响汇总
ws = wb.create_sheet("6个月新旧影响汇总")
put_title(ws, 1, "近6个月（2025-07~12）新旧口径加权汇总影响测算")
put_note(ws, 2, "口径说明（R-03）：M-01/02/04/05采用6个月累计分子÷累计分母加权合并值；M-03/06/07采用6个月合计金额(CNY)。")
H_S3 = ["指标ID", "指标名称", "单位", "财务主口径", "6个月v2.4旧值", "6个月v3.0新值",
        "绝对差值/pp", "相对影响度%", "波动方向", "影响分级", "财务升格触发",
        "单月最大波动月", "单月最大波动%", "历史重刷要求"]
D_S3 = [[s["metric_id"], s["metric_name"], s["unit"], s["is_finance_core"], s["old_6m"], s["new_6m"],
         s["diff_6m"], s["impact_pct_6m"], s["direction"], s["impact_tier"], s["promoted_by_fin"],
         s["max_spike_month"], s["max_spike_pct"], s["history_backfill"]] for s in METRIC_SUMMARIES]
put_table(ws, 4, H_S3, D_S3, fmts={5: "#,##0.00", 6: "#,##0.00", 7: "+#,##0.00;-#,##0.00;0.00",
                                   8: "+0.00;-0.00;0.00", 13: "+0.00;-0.00;0.00"},
          widths=[9, 24, 12, 11, 16, 16, 15, 13, 10, 14, 22, 14, 14, 18])

# Sheet4: 月度新旧影响明细
ws = wb.create_sheet("月度新旧影响明细")
put_title(ws, 1, "2025-07 ~ 2025-12 逐月新旧口径影响测算明细（共42行）")
H_S4 = ["指标ID", "指标名称", "月份", "单位", "v2.4旧口径值", "v3.0新口径值", "绝对差值/pp", "相对影响度%", "月度|影响|≥10%告警"]
D_S4 = [[d["metric_id"], d["metric_name"], d["month"], d["unit"], d["old_val"], d["new_val"],
         d["diff"], d["impact_pct"], d["spike_alert"]] for d in METRIC_MONTHLY_DETAILS]
put_table(ws, 3, H_S4, D_S4, fmts={5: "#,##0.00", 6: "#,##0.00", 7: "+#,##0.00;-#,##0.00;0.00", 8: "+0.00;-0.00;0.00"},
          widths=[9, 24, 10, 12, 16, 16, 15, 13, 18])

# Sheet5: 12消费方迁移管理台账
ws = wb.create_sheet("12消费方迁移管理台账")
put_title(ws, 1, f"下游12个消费方迁移状态与双跑校验台账（真正就绪 {READY_CONS}/{TOTAL_CONS}={MIGRATION_READY_RATE:.1f}%，P0就绪 {P0_READY}/{P0_TOTAL}={P0_READY_RATE:.1f}%）")
H_S5 = ["消费方ID", "消费方名称", "类型", "级别", "依赖指标", "负责人", "计划截止",
        "迁移状态", "双跑误差%", "双跑验证", "是否真正就绪", "阻断根因/校验详情", "兜底方案"]
D_S5 = [[c["cid"], c["name"], c["ctype"], c["priority"], c["deps"], c["owner"], c["due"],
         c["status"], c["dual_diff_pct"] if c["dual_diff_pct"] is not None else "—",
         c["val_result"], c["ready"], c["blocker"], c["fallback"]] for c in CONSUMERS]
put_table(ws, 3, H_S5, D_S5, fmts={9: "0.00"}, widths=[10, 42, 10, 7, 20, 9, 12, 10, 11, 10, 12, 46, 28])

# Sheet6: 治理门禁核查清单
ws = wb.create_sheet("治理门禁核查清单")
put_title(ws, 1, f"版本发布治理门禁核查清单（通过 {GATE_PASS}/{len(GATES)}，硬门禁 {HARD_PASS}/{HARD_TOTAL}，裁决：{VERDICT}）")
put_table(ws, 3, ["门禁ID", "门禁名称", "门禁级别", "规则依据", "核查标准", "核查结果", "证据与阻塞详情", "责任人", "签署/状态"],
          D_G, widths=[9, 28, 10, 9, 44, 11, 52, 18, 15])

# Sheet7: 双轨回滚预案与熔断矩阵
ws = wb.create_sheet("双轨回滚预案与熔断矩阵")
r7 = put_title(ws, 1, "v3.0 双轨并行与自动熔断回滚预案（R-07，演练实测耗时18分钟≤30分钟SLA）")
r7 = put_note(ws, r7 + 1, "表一：定量熔断触发阈值与SLA矩阵（S1重大变更保留v2.4影子视图30天，S2/S3保留14天）")
r7_end = put_table(ws, 4, ["熔断ID", "熔断场景", "覆盖对象", "触发阈值", "响应级别", "回滚SLA", "标准处置动作"],
                   ROLLBACK_TRIGGERS, widths=[10, 24, 20, 44, 14, 14, 48])
ws.cell(row=r7_end + 2, column=1, value="表二：30分钟标准化回滚操作剧本（Playbook）").font = SECT_FONT
put_table(ws, r7_end + 3, ["阶段", "时间窗口", "核心步骤", "操作详情与角色协同"],
          ROLLBACK_PLAYBOOK, widths=[10, 14, 24, 78], freeze=False)

DLV_FN = "国内新零售与会员私域指标字典v3.0发布管控方案.xlsx"
wb.save(os.path.join(DEL, DLV_FN))
print("deliverable written:", sorted(os.listdir(DEL)))

# ============ 9. 输出 stats.json ============
stats = {
    "scenario": {
        "brand": "棉朵BloomBaby",
        "scope": "国内新零售与会员私域指标字典 v2.4→v3.0",
        "currency": "CNY",
        "asof": ASOF,
        "planned_release": PLANNED_RELEASE,
        "promo_window": PROMO_CONTROL_WINDOW,
        "suggested_release": SUGGESTED_RELEASE,
        "history_months": [r["month"] for r in MONTHLY_ROWS],
        "stores": ["SH-S01(200→185㎡)", "CD-S01(160→145㎡)"],
        "verdict": VERDICT,
    },
    "metrics_summary": METRIC_SUMMARIES,
    "metrics_by_id": {s["metric_id"]: s for s in METRIC_SUMMARIES},
    "impact_tier_counts": {
        "重大变更(S1)": sum(1 for s in METRIC_SUMMARIES if s["impact_tier"] == "重大变更(S1)"),
        "中度变更(S2)": sum(1 for s in METRIC_SUMMARIES if s["impact_tier"] == "中度变更(S2)"),
        "轻度变更(S3)": sum(1 for s in METRIC_SUMMARIES if s["impact_tier"] == "轻度变更(S3)"),
    },
    "monthly_details": METRIC_MONTHLY_DETAILS,
    "monthly_cells_count": len(METRIC_MONTHLY_DETAILS),
    "consumers": {
        "total": TOTAL_CONS,
        "ready": READY_CONS,
        "ready_rate": MIGRATION_READY_RATE,
        "deployed": DEPLOYED_CONS,
        "deployed_rate": DEPLOYED_RATE,
        "p0_total": P0_TOTAL,
        "p0_ready": P0_READY,
        "p0_ready_rate": P0_READY_RATE,
        "p1_total": P1_TOTAL,
        "p1_ready": P1_READY,
        "p2_total": P2_TOTAL,
        "p2_ready": P2_READY,
        "unready_ids": [c["cid"] for c in CONSUMERS if c["ready"] == "否"],
        "details": CONSUMERS,
    },
    "gates": {
        "total": len(GATES),
        "pass": GATE_PASS,
        "fail": GATE_FAIL,
        "hard_total": HARD_TOTAL,
        "hard_pass": HARD_PASS,
        "hard_fail": HARD_FAIL,
        "soft_pass": SOFT_PASS,
        "failed_ids": [g[0] for g in GATES if g[5] == "不通过"],
    },
    "rollback": {
        "triggers": len(ROLLBACK_TRIGGERS),
        "drill_minutes": 18,
        "p0_sla_minutes": 30,
        "s1_dual_days": 30,
        "s2_s3_dual_days": 14,
    },
}

with open(os.path.join(TMP, "stats.json"), "w", encoding="utf-8") as f:
    json.dump(stats, f, ensure_ascii=False, indent=1)

print("VERDICT:", VERDICT)
print("TIERS:", stats["impact_tier_counts"])
for s in METRIC_SUMMARIES:
    print(f"  {s['metric_id']} {s['metric_name']}: {s['old_6m']} -> {s['new_6m']} (diff={s['diff_6m']}, imp={s['impact_pct_6m']}%, tier={s['impact_tier']}, max={s['max_spike_month']} {s['max_spike_pct']}%)")
print("CONSUMERS:", f"ready={READY_CONS}/{TOTAL_CONS}={MIGRATION_READY_RATE}%", f"deployed={DEPLOYED_CONS}/{TOTAL_CONS}={DEPLOYED_RATE}%", f"P0={P0_READY}/{P0_TOTAL}={P0_READY_RATE}%", "unready=", stats["consumers"]["unready_ids"])
print("GATES:", f"pass={GATE_PASS}/{len(GATES)}", f"hard={HARD_PASS}/{HARD_TOTAL}", "failed=", stats["gates"]["failed_ids"])
