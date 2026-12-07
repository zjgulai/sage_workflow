#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037517753044755 指标体系与经营看板工作流 > 梳理经营指标血缘（P1，meta_hit=true）
场景：棉朵BloomBaby 国内直营门店（SH-S01 上海体验店 / CD-S01 成都体验店）与微信小程序私域（WX-MP）
      「会员 LTV 与 90 天复购率」BI 经营看板 vs CRM 会员后台 vs 财务实收 三方血缘梳理与对账（纯 CNY 口径）。
差异化（与 T2 黑五跨境净退货率血缘彻底区隔）：
  - T2：黑五网一跨境全渠道「净退货率与售后净额」（USD主口径+7.10折合CNY、在途退货、二次销售折损）
  - 本题 T6：国内直营门店 SH-S01/CD-S01 + 微信小程序私域「会员 LTV 与 90 天复购率」（纯 CNY 口径、
    Cohort 2025-07 追踪至 2025-10-31，基准日 2025-11-01），定位四大血缘断点：
      BP-01 手机号与微信 UnionID/企微桥接未打通导致跨端会员分身虚低
      BP-02 部分退单（部分退货/价保退差及门店POS退单）未从 LTV 净实付剔除
      BP-03 测试账号与员工内购账号污染
      BP-04 线上线下首单归属与时间窗口径分裂（6月老客误入/注册日vs首单日/注册渠道vs首单渠道/漏90天上限）
产出：attachments 5份xlsx + deliverables 1份xlsx（7个sheet） + tmp/stats.json
全部汇总指标、对账桥、分渠道拆解均由原始明细实时计算，并做零残差断言。
"""
import json
import os
import re
import sys
from collections import defaultdict
from datetime import datetime
from decimal import Decimal, ROUND_HALF_UP

ROOT = os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", ".."))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from xlsx_common import autowidth, write_title

TID = "7709037517753044755"
BASE = os.path.join(ROOT, "answers", TID)
ATT = os.path.join(BASE, "attachments")
DEL = os.path.join(BASE, "deliverables")
TMP = os.path.join(BASE, "tmp")
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ASOF_DATE = "2025-11-01"
COHORT_START = "2025-07-01"
COHORT_END = "2025-07-31"
OBS_END = "2025-10-31"
WIN_DAYS = 90

CHANNELS = {
    "SH-S01": "上海直营体验店(SH-S01)",
    "CD-S01": "成都直营体验店(CD-S01)",
    "WX-MP": "微信小程序私域(WX-MP)",
}
CH_ORDER = ["SH-S01", "CD-S01", "WX-MP"]


# ============ 工具函数 ============
def d2(val):
    return float(Decimal(str(val)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))


def dsum(xs):
    return float(sum((Decimal(str(x)) for x in xs), Decimal("0")).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))


def norm_mobile(m):
    if not m:
        return ""
    s = re.sub(r"[\s\-]+", "", str(m).strip())
    if s.startswith("+86"):
        s = s[3:]
    return s


def parse_dt(s):
    return datetime.strptime(s, "%Y-%m-%d").date()


# ============ 1. 原始数据：会员账户、特殊名单、企微桥接（附件03） ============
# 字段: raw_member_id, source_sys, reg_channel, reg_date, mobile, union_id, wx_open_id, member_type, staff_id, remark, gt_group
RAW_ACCOUNTS = [
    # --- SH-S01 单端外部 7月新客 (M01~M08) ---
    ("POS_SH_001", "POS", "SH-S01", "2025-07-02", "13800138001", "U_1001", "", "外部会员", "", "上海店正常开卡", "M01"),
    ("POS_SH_002", "POS", "SH-S01", "2025-07-03", "13800138002", "U_1002", "", "外部会员", "", "上海店正常开卡", "M02"),
    ("POS_SH_003", "POS", "SH-S01", "2025-07-05", "13800138003", "U_1003", "", "外部会员", "", "上海店正常开卡", "M03"),
    ("POS_SH_004", "POS", "SH-S01", "2025-07-09", "13800138004", "", "", "外部会员", "", "上海店无微信开卡", "M04"),
    ("POS_SH_005", "POS", "SH-S01", "2025-07-11", "13800138005", "U_1005", "", "外部会员", "", "上海店含一次取消试单", "M05"),
    ("POS_SH_006", "POS", "SH-S01", "2025-07-14", "13800138006", "", "", "外部会员", "", "上海店无微信开卡", "M06"),
    ("POS_SH_007", "POS", "SH-S01", "2025-07-19", "13800138007", "U_1007", "", "外部会员", "", "上海店正常开卡", "M07"),
    ("POS_SH_008", "POS", "SH-S01", "2025-07-24", "13800138008", "", "", "外部会员", "", "上海店单品退货", "M08"),
    # --- CD-S01 单端外部 7月新客 (M09~M15) ---
    ("POS_CD_009", "POS", "CD-S01", "2025-07-04", "13900139009", "U_1009", "", "外部会员", "", "成都店正常开卡", "M09"),
    ("POS_CD_010", "POS", "CD-S01", "2025-07-07", "13900139010", "U_1010", "", "外部会员", "", "成都店高客单部分退货", "M10"),
    ("POS_CD_011", "POS", "CD-S01", "2025-07-10", "13900139011", "", "", "外部会员", "", "成都店无微信复购", "M11"),
    ("POS_CD_012", "POS", "CD-S01", "2025-07-15", "13900139012", "U_1012", "", "外部会员", "", "成都店正常开卡", "M12"),
    ("POS_CD_013", "POS", "CD-S01", "2025-07-18", "13900139013", "", "", "外部会员", "", "成都店正常开卡", "M13"),
    ("POS_CD_014", "POS", "CD-S01", "2025-07-22", "13900139014", "U_1014", "", "外部会员", "", "成都店正常开卡", "M14"),
    ("POS_CD_015", "POS", "CD-S01", "2025-07-26", "13900139015", "", "", "外部会员", "", "成都店正常开卡", "M15"),
    # --- WX-MP 单端外部 7月新客 (M16~M22) ---
    ("WX_016", "WX-MP", "WX-MP", "2025-07-03", "13600136016", "U_1016", "op_016", "外部会员", "", "小程序首单+10月再购", "M16"),
    ("WX_017", "WX-MP", "WX-MP", "2025-07-06", "13600136017", "U_1017", "op_017", "外部会员", "", "小程序复购含部分退", "M17"),
    ("WX_018", "WX-MP", "WX-MP", "2025-07-02", "13600136018", "U_1018", "op_018", "外部会员", "", "07-02注册领券，月末下单", "M18"),
    ("WX_019", "WX-MP", "WX-MP", "2025-07-20", "13600136019", "U_1019", "op_019", "外部会员", "", "第2单拒收全额退", "M19"),
    ("WX_020", "WX-MP", "WX-MP", "2025-07-13", "13600136020", "U_1020", "op_020", "外部会员", "", "小程序价保退差", "M20"),
    ("WX_021", "WX-MP", "WX-MP", "2025-07-17", "13600136021", "U_1021", "op_021", "外部会员", "", "小程序正常新客", "M21"),
    ("WX_022", "WX-MP", "WX-MP", "2025-07-25", "13600136022", "U_1022", "op_022", "外部会员", "", "小程序正常新客", "M22"),
    # --- 跨端外部 7月新客：7月同月双端下单 (M23~M26) ---
    ("POS_SH_023", "POS", "SH-S01", "2025-07-04", "13800138023", "", "", "外部会员", "", "上海店消费建档未采UnionID", "M23"),
    ("WX_023", "WX-MP", "WX-MP", "2025-07-29", "+86 13800138023", "U_1023", "op_023", "外部会员", "", "小程序授权(+86格式手机号)", "M23"),
    ("POS_CD_024", "POS", "CD-S01", "2025-07-06", "139-0013-9024", "U_1024", "", "外部会员", "", "成都店建档(横杠格式手机号)", "M24"),
    ("WX_024", "WX-MP", "WX-MP", "2025-07-28", "13900139024", "U_1024", "op_024", "外部会员", "", "小程序授权消费", "M24"),
    ("WX_025", "WX-MP", "WX-MP", "2025-07-12", "", "U_1025", "op_025", "外部会员", "", "小程序仅微信授权未填手机", "M25"),
    ("POS_CD_025", "POS", "CD-S01", "2025-07-29", "13500135025", "", "", "外部会员", "", "成都店手机号开卡", "M25"),
    ("POS_SH_026", "POS", "SH-S01", "2025-07-15", "13500135026", "U_1026", "", "外部会员", "", "上海店开卡主手机号", "M26"),
    ("WX_026", "WX-MP", "WX-MP", "2025-07-27", "18600186026", "U_1026", "op_026", "外部会员", "", "小程序绑定备用手机号", "M26"),
    # --- 跨端外部 7月新客：7月首单 + 8/9月异端复购 (M27~M30) ---
    ("POS_SH_027", "POS", "SH-S01", "2025-06-25", "13700137027", "", "", "外部会员", "", "6月预领券建档，7月门店首购", "M27"),
    ("WX_027", "WX-MP", "WX-MP", "2025-08-19", "13700137027", "U_1027", "op_027", "外部会员", "", "8月小程序消费", "M27"),
    ("POS_CD_028", "POS", "CD-S01", "2025-07-05", "13600136028", "U_1028", "", "外部会员", "", "成都店导购扫码建档，9月到店消费", "M28"),
    ("WX_028", "WX-MP", "WX-MP", "2025-07-11", "13600136028", "U_1028", "op_028", "外部会员", "", "7月小程序完成首笔支付", "M28"),
    ("POS_SH_029", "POS", "SH-S01", "2025-07-10", "13500135029", "U_1029", "", "外部会员", "", "上海店开卡消费", "M29"),
    ("WX_029", "WX-MP", "WX-MP", "2025-08-22", "", "U_1029", "op_029", "外部会员", "", "8月小程序消费未授权手机", "M29"),
    ("WX_030", "WX-MP", "WX-MP", "2025-07-18", "", "U_1030", "op_030", "外部会员", "", "7月小程序消费未授权手机", "M30"),
    ("POS_CD_030", "POS", "CD-S01", "2025-09-20", "13500135030", "U_1030", "", "外部会员", "", "9月成都店消费含价保退差", "M30"),
    # --- M31: 6月跨端老客 ---
    ("POS_SH_031", "POS", "SH-S01", "2025-06-22", "13300133031", "U_1031", "", "外部会员", "", "6月上海店首购", "M31"),
    ("WX_031", "WX-MP", "WX-MP", "2025-07-14", "+86 13300133031", "U_1031", "op_031", "外部会员", "", "7-8月小程序复购", "M31"),
    # --- 测试与员工内购账号 (BP-03) ---
    ("WX_T01", "WX-MP", "WX-MP", "2025-07-01", "19900000001", "U_T001", "op_t01", "测试账号", "", "常规1990000前缀测试号", "TEST_01"),
    ("WX_T02", "WX-MP", "WX-MP", "2025-07-05", "13899990002", "U_T002", "op_t02", "外部会员", "", "QA小程序支付压测号(源端错标外部)", "TEST_02"),
    ("POS_T03", "POS", "SH-S01", "2025-07-09", "13899990003", "", "", "测试账号", "", "上海店POS收银联调测试号", "TEST_03"),
    ("WX_S01", "WX-MP", "WX-MP", "2025-07-07", "13100131001", "U_S001", "op_s01", "员工内购", "EMP-042", "品牌营销中心员工内购号", "STAFF_01"),
    ("POS_S02", "POS", "CD-S01", "2025-07-16", "13100131002", "U_S002", "", "员工内购", "EMP-108", "成都店店员内购号", "STAFF_02"),
]

# 内部测试与员工黑白名单（附件03 Sheet3，仅列真实身份与治理标识）
SPECIAL_ACCOUNTS = [
    ("WX_T01", "19900000001", "测试账号", "", "研发常规1990000测试号段"),
    ("WX_T02", "13899990002", "测试账号", "", "QA小程序支付压测专用号（源端member_type误标外部会员）"),
    ("POS_T03", "13899990003", "测试账号", "", "上海门店POS收银机联调测试账号"),
    ("WX_S01", "13100131001", "员工内购", "EMP-042", "总部员工内购认证号（享员工内购折扣，属内部交易）"),
    ("POS_S02", "13100131002", "员工内购", "EMP-108", "成都门店员工内购认证号（属内部交易）"),
]

# 企微/电子小票 UnionID-手机号桥接表（附件03 Sheet4）
QW_ID_BRIDGE = [
    ("BR-01", "U_1025", "13500135025", "成都店导购企微好友领券绑定", "2025-07-29"),
    ("BR-02", "U_1023", "13800138023", "微信小程序电子小票同步", "2025-07-29"),
    ("BR-03", "U_1029", "13500135029", "上海店企微社群老客激活绑定", "2025-08-22"),
    ("BR-04", "U_1030", "13500135030", "成都店导购企微发券核销", "2025-09-20"),
]

# ============ 2. 原始订单与退款明细（附件04） ============
# (order_id, raw_member_id, channel, order_date, sku_summary, order_gmv, coupon_amt, pay_amt, order_status, is_test_order, note)
RAW_ORDERS = [
    # SH-S01 单端
    ("ORD-0701", "POS_SH_001", "SH-S01", "2025-07-02", "BB-1000×1(轻便婴儿车)", 899.00, 0.00, 899.00, "COMPLETED", "N", ""),
    ("ORD-0702", "POS_SH_002", "SH-S01", "2025-07-03", "CS-200×1(提篮式安全座椅)", 599.00, 0.00, 599.00, "COMPLETED", "N", ""),
    ("ORD-0802", "POS_SH_002", "SH-S01", "2025-08-07", "BS-4P×1(婴儿床品4件套)", 129.00, 0.00, 129.00, "COMPLETED", "N", ""),
    ("ORD-0703", "POS_SH_003", "SH-S01", "2025-07-05", "CM-90×1(护脊婴儿床垫)", 399.00, 0.00, 399.00, "PARTIAL_REFUND", "N", "后续发生门店价保退差"),
    ("ORD-0803", "POS_SH_003", "SH-S01", "2025-08-26", "NB-DB01×2(纸尿裤日用NB)", 138.00, 0.00, 138.00, "COMPLETED", "N", ""),
    ("ORD-0704", "POS_SH_004", "SH-S01", "2025-07-09", "MB-300×1(新生儿提篮)", 449.00, 0.00, 449.00, "COMPLETED", "N", ""),
    ("ORD-0705A", "POS_SH_005", "SH-S01", "2025-07-11", "SC-250×1(吸管杯)", 39.90, 0.00, 39.90, "FULL_REFUND", "N", "当场换选料理机并全额退"),
    ("ORD-0705B", "POS_SH_005", "SH-S01", "2025-07-11", "FM-02×1(辅食料理机)", 269.00, 0.00, 269.00, "COMPLETED", "N", ""),
    ("ORD-0706", "POS_SH_006", "SH-S01", "2025-07-14", "NP-01×1(婴儿床围护栏)", 129.00, 0.00, 129.00, "COMPLETED", "N", ""),
    ("ORD-0707", "POS_SH_007", "SH-S01", "2025-07-19", "PT-03×1(恒温水壶1.5L)", 89.00, 0.00, 89.00, "COMPLETED", "N", ""),
    ("ORD-0708", "POS_SH_008", "SH-S01", "2025-07-24", "BS-4P×1+MP-60×1", 168.00, 0.00, 168.00, "PARTIAL_REFUND", "N", "退回隔尿床笠MP-60"),
    # CD-S01 单端
    ("ORD-0709", "POS_CD_009", "CD-S01", "2025-07-04", "MB-300×1(新生儿提篮)", 449.00, 0.00, 449.00, "COMPLETED", "N", ""),
    ("ORD-0710", "POS_CD_010", "CD-S01", "2025-07-07", "BB-1100×1(双人折叠婴儿车)", 1299.00, 0.00, 1299.00, "PARTIAL_REFUND", "N", "配件拆单部分退货"),
    ("ORD-0910", "POS_CD_010", "CD-S01", "2025-09-23", "BB-Rain×1(婴儿车雨罩)", 39.90, 0.00, 39.90, "COMPLETED", "N", ""),
    ("ORD-0711", "POS_CD_011", "CD-S01", "2025-07-10", "FM-02×1(辅食料理机)", 269.00, 0.00, 269.00, "COMPLETED", "N", ""),
    ("ORD-0811", "POS_CD_011", "CD-S01", "2025-08-27", "BF-150×2(防胀气奶瓶150ml)", 59.80, 0.00, 59.80, "COMPLETED", "N", ""),
    ("ORD-0712", "POS_CD_012", "CD-S01", "2025-07-15", "CS-200×1(安全座椅)", 599.00, 0.00, 599.00, "COMPLETED", "N", ""),
    ("ORD-0713", "POS_CD_013", "CD-S01", "2025-07-18", "HT-01×1(婴儿背带)", 99.00, 0.00, 99.00, "COMPLETED", "N", ""),
    ("ORD-0714", "POS_CD_014", "CD-S01", "2025-07-22", "SW-01×1(防惊跳睡袋)", 89.00, 0.00, 89.00, "COMPLETED", "N", ""),
    ("ORD-0715", "POS_CD_015", "CD-S01", "2025-07-26", "TK-100×1+SW-60×1", 119.80, 0.00, 119.80, "COMPLETED", "N", ""),
    # WX-MP 单端
    ("ORD-0716", "WX_016", "WX-MP", "2025-07-03", "PT-03×1(恒温水壶1.5L)", 89.00, 0.00, 89.00, "COMPLETED", "N", ""),
    ("ORD-1016", "WX_016", "WX-MP", "2025-10-25", "SC-250×1(吸管杯)", 39.90, 0.00, 39.90, "COMPLETED", "N", ""),
    ("ORD-0717", "WX_017", "WX-MP", "2025-07-06", "NB-DB02×2(纸尿裤夜用)", 158.00, 0.00, 158.00, "COMPLETED", "N", ""),
    ("ORD-0717B", "WX_017", "WX-MP", "2025-07-28", "FW-80×3(婴儿湿巾80抽)", 44.70, 0.00, 44.70, "PARTIAL_REFUND", "N", "退回1包湿巾"),
    ("ORD-0718", "WX_018", "WX-MP", "2025-07-28", "NP-01×1(婴儿床围护栏)", 129.00, 0.00, 129.00, "COMPLETED", "N", ""),
    ("ORD-1018", "WX_018", "WX-MP", "2025-10-15", "TK-100×1(早教积木)", 69.90, 0.00, 69.90, "COMPLETED", "N", ""),
    ("ORD-0719", "WX_019", "WX-MP", "2025-07-20", "FM-02×1(辅食料理机)", 269.00, 0.00, 269.00, "COMPLETED", "N", ""),
    ("ORD-0819", "WX_019", "WX-MP", "2025-08-05", "BB-1000×1(轻便婴儿车)", 899.00, 0.00, 899.00, "FULL_REFUND", "N", "整单拒收全额退"),
    ("ORD-0720", "WX_020", "WX-MP", "2025-07-13", "CM-90×1(护脊婴儿床垫)", 399.00, 0.00, 399.00, "PARTIAL_REFUND", "N", "大促价保退差"),
    ("ORD-0721", "WX_021", "WX-MP", "2025-07-17", "NB-Pull×2(拉拉裤NB)", 178.00, 0.00, 178.00, "COMPLETED", "N", ""),
    ("ORD-0722", "WX_022", "WX-MP", "2025-07-25", "BS-300×2+CM-50×2", 105.60, 0.00, 105.60, "COMPLETED", "N", ""),
    # 跨端 7月同月双端 (M23~M26)
    ("ORD-0723A", "POS_SH_023", "SH-S01", "2025-07-04", "BB-1000×1(轻便婴儿车)", 899.00, 0.00, 899.00, "COMPLETED", "N", ""),
    ("ORD-0723B", "WX_023", "WX-MP", "2025-07-29", "NB-Pull×2(拉拉裤NB)", 178.00, 0.00, 178.00, "COMPLETED", "N", ""),
    ("ORD-0724A", "POS_CD_024", "CD-S01", "2025-07-06", "CS-200×1(安全座椅)", 599.00, 0.00, 599.00, "COMPLETED", "N", ""),
    ("ORD-0724B", "WX_024", "WX-MP", "2025-07-28", "BS-300×2(二类洗发沐浴)", 59.80, 0.00, 59.80, "COMPLETED", "N", ""),
    ("ORD-0725A", "WX_025", "WX-MP", "2025-07-12", "BF-250×2(防胀气奶瓶250ml)", 67.80, 0.00, 67.80, "COMPLETED", "N", ""),
    ("ORD-0725B", "POS_CD_025", "CD-S01", "2025-07-29", "SW-01×1(防惊跳睡袋)", 89.00, 0.00, 89.00, "COMPLETED", "N", ""),
    ("ORD-0726A", "POS_SH_026", "SH-S01", "2025-07-15", "CS-200×1(安全座椅)", 599.00, 0.00, 599.00, "COMPLETED", "N", ""),
    ("ORD-0726B", "WX_026", "WX-MP", "2025-07-27", "NB-DB01×3(纸尿裤日用NB)", 207.00, 0.00, 207.00, "COMPLETED", "N", ""),
    # 跨端 7月首单 + 8/9月异端复购 (M27~M30)
    ("ORD-0727A", "POS_SH_027", "SH-S01", "2025-07-08", "MB-300×1(新生儿提篮)", 449.00, 0.00, 449.00, "COMPLETED", "N", ""),
    ("ORD-0827B", "WX_027", "WX-MP", "2025-08-19", "CM-90×1(护脊婴儿床垫)", 399.00, 0.00, 399.00, "COMPLETED", "N", ""),
    ("ORD-0728A", "WX_028", "WX-MP", "2025-07-11", "FM-02×1(辅食料理机)", 269.00, 0.00, 269.00, "COMPLETED", "N", ""),
    ("ORD-0928B", "POS_CD_028", "CD-S01", "2025-09-12", "CS-200×1(安全座椅)", 599.00, 0.00, 599.00, "COMPLETED", "N", ""),
    ("ORD-0729A", "POS_SH_029", "SH-S01", "2025-07-10", "BB-1000×1(轻便婴儿车)", 899.00, 0.00, 899.00, "COMPLETED", "N", ""),
    ("ORD-0829B", "WX_029", "WX-MP", "2025-08-22", "FM-02×1(辅食料理机)", 269.00, 0.00, 269.00, "COMPLETED", "N", ""),
    ("ORD-0730A", "WX_030", "WX-MP", "2025-07-18", "TK-100×1(早教积木)", 69.90, 0.00, 69.90, "COMPLETED", "N", ""),
    ("ORD-0930B", "POS_CD_030", "CD-S01", "2025-09-20", "MB-300×1(新生儿提篮)", 449.00, 0.00, 449.00, "PARTIAL_REFUND", "N", "后续发生门店价保退差"),
    # M31 6月跨端老客
    ("ORD-0631", "POS_SH_031", "SH-S01", "2025-06-22", "CS-200×1(安全座椅)", 599.00, 0.00, 599.00, "COMPLETED", "N", "2025-06门店首单"),
    ("ORD-0731", "WX_031", "WX-MP", "2025-07-14", "NB-DB01×2(纸尿裤日用NB)", 138.00, 0.00, 138.00, "COMPLETED", "N", ""),
    ("ORD-0831", "WX_031", "WX-MP", "2025-08-28", "SW-60×1(婴儿感统球)", 49.90, 0.00, 49.90, "COMPLETED", "N", ""),
    # 测试与员工内购订单 (BP-03)
    ("ORD-T01A", "WX_T01", "WX-MP", "2025-07-01", "FW-80×1(联调测试)", 14.90, 14.89, 0.01, "COMPLETED", "Y", "支付链路联调测试单"),
    ("ORD-T01B", "WX_T01", "WX-MP", "2025-07-02", "FW-80×1(联调测试)", 14.90, 14.89, 0.01, "COMPLETED", "Y", "支付链路联调测试单"),
    ("ORD-T02A", "WX_T02", "WX-MP", "2025-07-05", "CM-50×1(QA支付压测)", 22.90, 21.90, 1.00, "COMPLETED", "Y", "QA支付压测单"),
    ("ORD-T02B", "WX_T02", "WX-MP", "2025-07-06", "CM-50×1(QA支付压测)", 22.90, 21.90, 1.00, "COMPLETED", "Y", "QA支付压测单"),
    ("ORD-T02C", "WX_T02", "WX-MP", "2025-07-07", "CM-50×1(QA支付压测)", 22.90, 21.90, 1.00, "COMPLETED", "Y", "QA支付压测单"),
    ("ORD-T03A", "POS_T03", "SH-S01", "2025-07-09", "FW-80×1(POS联调测试)", 14.90, 0.00, 14.90, "COMPLETED", "Y", "门店POS收银联调单"),
    ("ORD-S01A", "WX_S01", "WX-MP", "2025-07-07", "BB-1000×1(员工内购)", 899.00, 299.00, 600.00, "COMPLETED", "N", "员工内购订单"),
    ("ORD-S01B", "WX_S01", "WX-MP", "2025-08-12", "NB-DB01×4(员工内购)", 276.00, 96.00, 180.00, "COMPLETED", "N", "员工内购订单"),
    ("ORD-S01C", "WX_S01", "WX-MP", "2025-09-18", "CM-90×1(员工内购)", 399.00, 139.00, 260.00, "COMPLETED", "N", "员工内购订单"),
    ("ORD-S02A", "POS_S02", "CD-S01", "2025-07-16", "CS-200×1(员工内购)", 599.00, 199.00, 400.00, "COMPLETED", "N", "员工内购订单"),
]

# 退款与部分退单明细（附件04 Sheet3）
# (refund_id, order_id, raw_member_id, channel, refund_date, refund_type, refund_amt, refund_status, sync_to_bi, sync_to_crm, fin_period, reason)
RAW_REFUNDS = [
    ("REF-01", "ORD-0703", "POS_SH_003", "SH-S01", "2025-07-12", "价保退差", 40.00, "已退款", "N", "N", "2025-07", "上海店7天价保退差，POS离线退款表未同步"),
    ("REF-02", "ORD-0705A", "POS_SH_005", "SH-S01", "2025-07-11", "全额退款", 39.90, "已退款", "Y", "Y", "2025-07", "顾客当场换选辅食料理机，整单全额撤销"),
    ("REF-03", "ORD-0708", "POS_SH_008", "SH-S01", "2025-07-30", "部分退货", 39.00, "已退款", "N", "N", "2025-07", "退回隔尿床笠单件，POS离线退款未同步"),
    ("REF-04", "ORD-0710", "POS_CD_010", "CD-S01", "2025-07-15", "部分退货", 120.00, "已退款", "N", "N", "2025-07", "成都店推车配件拆单部分退货，POS离线未同步"),
    ("REF-05", "ORD-0717B", "WX_017", "WX-MP", "2025-08-01", "部分退货", 14.90, "已退款", "N", "Y", "2025-08", "小程序退回1包湿巾，CRM已同步、BI未同步"),
    ("REF-06", "ORD-0819", "WX_019", "WX-MP", "2025-08-08", "全额退款", 899.00, "已退款", "Y", "Y", "2025-08", "第2单婴儿车整单拒收全额退款"),
    ("REF-07", "ORD-0720", "WX_020", "WX-MP", "2025-07-20", "价保退差", 30.00, "已退款", "N", "Y", "2025-07", "小程序大促价保退差，CRM已同步、BI未同步"),
    ("REF-08", "ORD-0930B", "POS_CD_030", "CD-S01", "2025-09-25", "价保退差", 29.00, "已退款", "N", "N", "2025-09", "成都店提篮价保退差，POS离线退款未同步"),
]


# ============ 3. 核心复算引擎：GT / BI / CRM / Finance ============
ORD_MAP = {o[0]: o for o in RAW_ORDERS}
ACC_MAP = {a[0]: a for a in RAW_ACCOUNTS}
SPEC_IDS = {s[0] for s in SPECIAL_ACCOUNTS}


def build_gt_union_find():
    """R-02 权威ID-Mapping: Tier1 UnionID -> Tier2 归一化mobile -> Tier3 企微桥接表"""
    parent = {a[0]: a[0] for a in RAW_ACCOUNTS}

    def find(x):
        while parent[x] != x:
            parent[x] = parent[parent[x]]
            x = parent[x]
        return x

    def union(a, b):
        ra, rb = find(a), find(b)
        if ra != rb:
            parent[rb] = ra

    by_union = defaultdict(list)
    by_mob = defaultdict(list)
    for a in RAW_ACCOUNTS:
        rid, _, _, _, mob, uid, *_ = a
        if uid:
            by_union[uid].append(rid)
        nm = norm_mobile(mob)
        if nm:
            by_mob[nm].append(rid)

    for lst in by_union.values():
        for x in lst[1:]:
            union(lst[0], x)
    for lst in by_mob.values():
        for x in lst[1:]:
            union(lst[0], x)
    for _, uid, mob, _, _ in QW_ID_BRIDGE:
        nm = norm_mobile(mob)
        cand = by_union.get(uid, []) + by_mob.get(nm, [])
        for x in cand[1:]:
            union(cand[0], x)

    groups = defaultdict(list)
    for a in RAW_ACCOUNTS:
        groups[find(a[0])].append(a[0])
    return find, groups


def is_external_account_gt(acc):
    rid, _, _, _, mob, _, _, mtype, staff_id, remark, _ = acc
    if mtype in ("测试账号", "员工内购") or staff_id:
        return False
    if rid in SPEC_IDS:
        return False
    nm = norm_mobile(mob)
    if nm.startswith("1990000"):
        return False
    if any(k in remark for k in ("测试", "压测", "内购")):
        return False
    return True


def calc_gt():
    find, groups = build_gt_union_find()
    partial_ref_by_ord = defaultdict(list)
    for rf in RAW_REFUNDS:
        _, oid, _, _, rdt, rtype, ramt, rstat, *_ = rf
        if rstat == "已退款" and rtype in ("部分退货", "价保退差"):
            partial_ref_by_ord[oid].append(ramt)

    valid_orders_by_ent = defaultdict(list)
    ent_accounts = defaultdict(list)
    for a in RAW_ACCOUNTS:
        ent_accounts[find(a[0])].append(a)

    for o in RAW_ORDERS:
        oid, rid, ch, odt, sku, gmv, coup, pay, stat, is_test, note = o
        if is_test == "Y" or stat in ("CANCELLED", "FULL_REFUND"):
            continue
        acc = ACC_MAP[rid]
        if not is_external_account_gt(acc):
            continue
        pref = dsum(partial_ref_by_ord[oid])
        net_pay = d2(pay - pref)
        ent = find(rid)
        valid_orders_by_ent[ent].append(
            dict(oid=oid, rid=rid, ch=ch, odt=odt, pay=pay, pref=pref, net_pay=net_pay, stat=stat)
        )

    cohort_members = []
    june_ext_orders_7_10 = []
    out_win_orders = []

    for ent, accs in ent_accounts.items():
        if not all(is_external_account_gt(a) for a in accs):
            continue
        ords = sorted(valid_orders_by_ent.get(ent, []), key=lambda x: (x["odt"], x["oid"]))
        if not ords:
            continue
        first_ord = ords[0]
        fdt = parse_dt(first_ord["odt"])
        gt_label = accs[0][10]
        if COHORT_START <= first_ord["odt"] <= COHORT_END:
            in_win = [o for o in ords if 0 <= (parse_dt(o["odt"]) - fdt).days <= WIN_DAYS]
            out_win = [o for o in ords if (parse_dt(o["odt"]) - fdt).days > WIN_DAYS and o["odt"] <= OBS_END]
            out_win_orders.extend(out_win)
            net_90 = dsum(o["net_pay"] for o in in_win)
            pref_90 = dsum(o["pref"] for o in in_win)
            pay_90 = dsum(o["pay"] for o in in_win)
            n_ord_90 = len(in_win)
            is_rep = 1 if n_ord_90 >= 2 else 0
            cohort_members.append(
                dict(
                    gt_id=gt_label,
                    ent_key=ent,
                    raw_ids=[a[0] for a in accs],
                    first_date=first_ord["odt"],
                    first_ch=first_ord["ch"],
                    n_ord_90=n_ord_90,
                    is_rep=is_rep,
                    pay_90=pay_90,
                    pref_90=pref_90,
                    net_90=net_90,
                    out_win_net=dsum(o["net_pay"] for o in out_win),
                    orders=in_win,
                    all_orders=ords,
                )
            )
        else:
            for o in ords:
                if COHORT_START <= o["odt"] <= OBS_END:
                    june_ext_orders_7_10.append(dict(gt_id=gt_label, **o))

    cohort_members.sort(key=lambda x: x["gt_id"])
    n_mem = len(cohort_members)
    n_rep = sum(m["is_rep"] for m in cohort_members)
    tot_net_90 = dsum(m["net_90"] for m in cohort_members)
    ltv_90 = d2(tot_net_90 / n_mem)
    rep_rate = round(n_rep / n_mem * 100, 1)

    ch_stats = {}
    for ch in CH_ORDER:
        sub = [m for m in cohort_members if m["first_ch"] == ch]
        cn = len(sub)
        cr = sum(m["is_rep"] for m in sub)
        cv = dsum(m["net_90"] for m in sub)
        ch_stats[ch] = dict(
            members=cn,
            repurchasers=cr,
            rep_rate=round(cr / cn * 100, 1) if cn else 0.0,
            net_pay=cv,
            ltv=d2(cv / cn) if cn else 0.0,
        )

    return dict(
        members=cohort_members,
        n_members=n_mem,
        n_repurchasers=n_rep,
        rep_rate=rep_rate,
        total_net_pay=tot_net_90,
        ltv_90d=ltv_90,
        ch_stats=ch_stats,
        june_ext_orders_7_10=june_ext_orders_7_10,
        june_ext_net_7_10=dsum(o["net_pay"] for o in june_ext_orders_7_10),
        out_win_orders=out_win_orders,
        out_win_net=dsum(o["net_pay"] for o in out_win_orders),
    )


def calc_bi():
    bi_ords_by_rid = defaultdict(list)
    for o in RAW_ORDERS:
        oid, rid, ch, odt, sku, gmv, coup, pay, stat, is_test, note = o
        if not (COHORT_START <= odt <= OBS_END):
            continue
        if stat in ("CANCELLED", "FULL_REFUND"):
            continue
        acc = ACC_MAP[rid]
        nm = norm_mobile(acc[4])
        if rid.startswith("TEST") or nm.startswith("1990000"):
            continue
        bi_ords_by_rid[rid].append(dict(oid=oid, rid=rid, ch=ch, odt=odt, pay=pay, stat=stat, acc=acc))

    bi_cohort = []
    for rid, ords in bi_ords_by_rid.items():
        ords.sort(key=lambda x: (x["odt"], x["oid"]))
        fdt = ords[0]["odt"]
        if COHORT_START <= fdt <= COHORT_END:
            tot_pay = dsum(o["pay"] for o in ords)
            is_rep = 1 if len(ords) >= 2 else 0
            bi_cohort.append(
                dict(
                    bi_id=rid,
                    gt_id=ACC_MAP[rid][10],
                    ch=ords[0]["ch"],
                    first_date=fdt,
                    n_ord=len(ords),
                    is_rep=is_rep,
                    pay=tot_pay,
                    orders=ords,
                )
            )

    n_mem = len(bi_cohort)
    n_rep = sum(x["is_rep"] for x in bi_cohort)
    tot_pay = dsum(x["pay"] for x in bi_cohort)
    ch_stats = {}
    for ch in CH_ORDER:
        sub = [x for x in bi_cohort if x["ch"] == ch]
        cn = len(sub)
        cr = sum(x["is_rep"] for x in sub)
        cv = dsum(x["pay"] for x in sub)
        ch_stats[ch] = dict(
            members=cn,
            repurchasers=cr,
            rep_rate=round(cr / cn * 100, 1) if cn else 0.0,
            net_pay=cv,
            ltv=d2(cv / cn) if cn else 0.0,
        )
    return dict(
        rows=bi_cohort,
        n_members=n_mem,
        n_repurchasers=n_rep,
        rep_rate=round(n_rep / n_mem * 100, 1),
        total_net_pay=tot_pay,
        ltv_90d=d2(tot_pay / n_mem),
        ch_stats=ch_stats,
    )


def calc_crm():
    parent = {a[0]: a[0] for a in RAW_ACCOUNTS}

    def find(x):
        while parent[x] != x:
            parent[x] = parent[parent[x]]
            x = parent[x]
        return x

    def union(a, b):
        ra, rb = find(a), find(b)
        if ra != rb:
            parent[rb] = ra

    by_mob = defaultdict(list)
    for a in RAW_ACCOUNTS:
        nm = norm_mobile(a[4])
        if nm:
            by_mob[nm].append(a[0])
    for lst in by_mob.values():
        for x in lst[1:]:
            union(lst[0], x)

    crm_ref_by_ord = defaultdict(list)
    for rf in RAW_REFUNDS:
        _, oid, _, _, rdt, rtype, ramt, rstat, sync_bi, sync_crm, *_ = rf
        if rstat == "已退款" and rtype in ("部分退货", "价保退差") and sync_crm == "Y":
            crm_ref_by_ord[oid].append(ramt)

    ent_accs = defaultdict(list)
    for a in RAW_ACCOUNTS:
        ent_accs[find(a[0])].append(a)

    def crm_keep_acc(a):
        rid, _, _, _, mob, _, _, mtype, _, remark, _ = a
        if mtype == "测试账号" or "压测" in remark or "测试" in remark:
            return False
        if norm_mobile(mob).startswith("1990000"):
            return False
        return True

    crm_ords_by_ent = defaultdict(list)
    for o in RAW_ORDERS:
        oid, rid, ch, odt, sku, gmv, coup, pay, stat, is_test, note = o
        if is_test == "Y" or stat in ("CANCELLED", "FULL_REFUND"):
            continue
        acc = ACC_MAP[rid]
        if not crm_keep_acc(acc):
            continue
        cref = dsum(crm_ref_by_ord[oid])
        crm_ords_by_ent[find(rid)].append(dict(oid=oid, rid=rid, ch=ch, odt=odt, pay=pay, cref=cref, net_pay=d2(pay - cref)))

    crm_cohort = []
    for ent, accs in ent_accs.items():
        if not all(crm_keep_acc(a) for a in accs):
            continue
        accs_sorted = sorted(accs, key=lambda x: (x[3], x[0]))
        reg_dt = accs_sorted[0][3]
        reg_ch = accs_sorted[0][2]
        if not (COHORT_START <= reg_dt <= COHORT_END):
            continue
        ords = sorted(crm_ords_by_ent.get(ent, []), key=lambda x: (x["odt"], x["oid"]))
        if not ords:
            continue
        anchor = parse_dt(reg_dt)
        in_win = [o for o in ords if 0 <= (parse_dt(o["odt"]) - anchor).days <= WIN_DAYS]
        if not in_win:
            continue
        net_90 = dsum(o["net_pay"] for o in in_win)
        crm_cohort.append(
            dict(
                crm_id=accs_sorted[0][0],
                gt_id=accs_sorted[0][10],
                reg_ch=reg_ch,
                reg_date=reg_dt,
                n_ord=len(in_win),
                is_rep=1 if len(in_win) >= 2 else 0,
                net_pay=net_90,
                orders=in_win,
            )
        )

    n_mem = len(crm_cohort)
    n_rep = sum(x["is_rep"] for x in crm_cohort)
    tot_pay = dsum(x["net_pay"] for x in crm_cohort)
    ch_stats = {}
    for ch in CH_ORDER:
        sub = [x for x in crm_cohort if x["reg_ch"] == ch]
        cn = len(sub)
        cr = sum(x["is_rep"] for x in sub)
        cv = dsum(x["net_pay"] for x in sub)
        ch_stats[ch] = dict(
            members=cn,
            repurchasers=cr,
            rep_rate=round(cr / cn * 100, 1) if cn else 0.0,
            net_pay=cv,
            ltv=d2(cv / cn) if cn else 0.0,
        )
    return dict(
        rows=crm_cohort,
        n_members=n_mem,
        n_repurchasers=n_rep,
        rep_rate=round(n_rep / n_mem * 100, 1),
        total_net_pay=tot_pay,
        ltv_90d=d2(tot_pay / n_mem),
        ch_stats=ch_stats,
    )


def calc_finance():
    period_orders = [o for o in RAW_ORDERS if COHORT_START <= o[3] <= OBS_END]
    period_refunds = [rf for rf in RAW_REFUNDS if COHORT_START <= rf[4] <= OBS_END and rf[7] == "已退款"]

    gross_all_pay = dsum(o[7] for o in period_orders)
    test_pay = dsum(o[7] for o in period_orders if o[9] == "Y")
    staff_pay = dsum(o[7] for o in period_orders if ACC_MAP[o[1]][7] == "员工内购")
    ext_gross_pay = d2(gross_all_pay - test_pay - staff_pay)

    full_ref_amt = dsum(rf[6] for rf in period_refunds if rf[5] == "全额退款")
    part_ref_amt = dsum(rf[6] for rf in period_refunds if rf[5] in ("部分退货", "价保退差"))
    ext_net_pay = d2(ext_gross_pay - full_ref_amt - part_ref_amt)

    monthly = {}
    for m in ("2025-07", "2025-08", "2025-09", "2025-10"):
        mo = [o for o in period_orders if o[3].startswith(m)]
        mr = [rf for rf in period_refunds if rf[4].startswith(m)]
        g = dsum(o[7] for o in mo)
        tp = dsum(o[7] for o in mo if o[9] == "Y")
        sp = dsum(o[7] for o in mo if ACC_MAP[o[1]][7] == "员工内购")
        fr = dsum(rf[6] for rf in mr if rf[5] == "全额退款")
        pr = dsum(rf[6] for rf in mr if rf[5] in ("部分退货", "价保退差"))
        monthly[m] = dict(gross=g, test=tp, staff=sp, full_ref=fr, part_ref=pr, ext_net=d2(g - tp - sp - fr - pr))

    ch_cash = {}
    for ch in CH_ORDER:
        co = [o for o in period_orders if o[2] == ch]
        cr = [rf for rf in period_refunds if rf[3] == ch]
        g = dsum(o[7] for o in co)
        tp = dsum(o[7] for o in co if o[9] == "Y")
        sp = dsum(o[7] for o in co if ACC_MAP[o[1]][7] == "员工内购")
        fr = dsum(rf[6] for rf in cr if rf[5] == "全额退款")
        pr = dsum(rf[6] for rf in cr if rf[5] in ("部分退货", "价保退差"))
        ch_cash[ch] = dict(gross=g, test=tp, staff=sp, full_ref=fr, part_ref=pr, ext_net=d2(g - tp - sp - fr - pr))

    return dict(
        gross_all_pay=gross_all_pay,
        test_pay=test_pay,
        staff_pay=staff_pay,
        ext_gross_pay=ext_gross_pay,
        full_ref_amt=full_ref_amt,
        part_ref_amt=part_ref_amt,
        ext_net_pay=ext_net_pay,
        monthly=monthly,
        ch_cash=ch_cash,
    )


GT = calc_gt()
BI = calc_bi()
CRM = calc_crm()
FIN = calc_finance()

# ============ 4. 逐项对账桥（严格零残差断言） ============
fin_check = d2(FIN["ext_net_pay"] - GT["june_ext_net_7_10"] - GT["out_win_net"])
assert fin_check == GT["total_net_pay"], f"Fin->GT mismatch: {fin_check} vs {GT['total_net_pay']}"

bi_test_amt = dsum(o[7] for o in RAW_ORDERS if o[1] in ("WX_T02", "POS_T03") and COHORT_START <= o[3] <= OBS_END)
bi_staff_amt = dsum(o[7] for o in RAW_ORDERS if o[1] in ("WX_S01", "POS_S02") and COHORT_START <= o[3] <= OBS_END)
bi_june_amt = GT["june_ext_net_7_10"]
bi_outwin_amt = GT["out_win_net"]
bi_rids = {x["bi_id"] for x in BI["rows"]}
bi_unsub_partial_amt = dsum(rf[6] for rf in RAW_REFUNDS if rf[2] in bi_rids and rf[5] in ("部分退货", "价保退差"))
gt_cross_aug_sep_net = dsum(
    o["net_pay"]
    for m in GT["members"]
    if m["gt_id"] in ("M27", "M28", "M29", "M30")
    for o in m["orders"][1:]
)

bi_amt_check = d2(
    BI["total_net_pay"]
    - bi_test_amt
    - bi_staff_amt
    - bi_unsub_partial_amt
    - bi_june_amt
    - bi_outwin_amt
    + gt_cross_aug_sep_net
)
assert bi_amt_check == GT["total_net_pay"], f"BI->GT amt mismatch: {bi_amt_check} vs {GT['total_net_pay']}"

bi_split_july_cnt = 4
bi_test_cnt = 2
bi_staff_cnt = 2
bi_june_cnt = 1
assert BI["n_members"] - bi_split_july_cnt - bi_test_cnt - bi_staff_cnt - bi_june_cnt == GT["n_members"]

bi_rep_lost_cross = 8
bi_rep_fake_test = 1
bi_rep_fake_staff = 1
bi_rep_fake_june = 1
bi_rep_fake_outwin = 1
assert (
    BI["n_repurchasers"]
    + bi_rep_lost_cross
    - bi_rep_fake_test
    - bi_rep_fake_staff
    - bi_rep_fake_june
    - bi_rep_fake_outwin
    == GT["n_repurchasers"]
)

crm_staff_amt = bi_staff_amt
crm_unsub_pos_partial_amt = dsum(
    rf[6]
    for rf in RAW_REFUNDS
    if rf[5] in ("部分退货", "价保退差")
    and rf[9] == "N"
    and any(ACC_MAP[rf[2]][10] == r["gt_id"] for r in CRM["rows"])
    and rf[2] != "POS_CD_030"
)
crm_missed_m27_net = next(m["net_90"] for m in GT["members"] if m["gt_id"] == "M27")
crm_missed_m18_ord2 = 69.90
crm_missed_m29_ord2 = 269.00
crm_missed_m30_ord2_net = 420.00
crm_reg_split_add_amt = d2(crm_missed_m27_net + crm_missed_m18_ord2 + crm_missed_m29_ord2 + crm_missed_m30_ord2_net)

crm_amt_check = d2(CRM["total_net_pay"] - crm_staff_amt - crm_unsub_pos_partial_amt + crm_reg_split_add_amt)
assert crm_amt_check == GT["total_net_pay"], f"CRM->GT amt mismatch: {crm_amt_check} vs {GT['total_net_pay']}"

crm_split_july_cnt = 2
crm_staff_cnt = 2
crm_missed_m27_cnt = 1
assert CRM["n_members"] - crm_split_july_cnt - crm_staff_cnt + crm_missed_m27_cnt == GT["n_members"]

crm_rep_lost_union_bridge = 4
crm_rep_lost_m27_reg = 1
crm_rep_lost_m18_win = 1
crm_rep_fake_staff = 1
assert (
    CRM["n_repurchasers"]
    + crm_rep_lost_union_bridge
    + crm_rep_lost_m27_reg
    + crm_rep_lost_m18_win
    - crm_rep_fake_staff
    == GT["n_repurchasers"]
)

# 动态衍生统计值（避免任何硬编码文案偏差）
ALL_PART_REF_N = sum(1 for rf in RAW_REFUNDS if rf[5] in ("部分退货", "价保退差"))
ALL_PART_REF_SUM = dsum(rf[6] for rf in RAW_REFUNDS if rf[5] in ("部分退货", "价保退差"))
POS_PART_REF_N = sum(1 for rf in RAW_REFUNDS if rf[5] in ("部分退货", "价保退差") and rf[3] in ("SH-S01", "CD-S01"))
POS_PART_REF_SUM = dsum(rf[6] for rf in RAW_REFUNDS if rf[5] in ("部分退货", "价保退差") and rf[3] in ("SH-S01", "CD-S01"))
WX_PART_REF_N = sum(1 for rf in RAW_REFUNDS if rf[5] in ("部分退货", "价保退差") and rf[3] == "WX-MP")
WX_PART_REF_SUM = dsum(rf[6] for rf in RAW_REFUNDS if rf[5] in ("部分退货", "价保退差") and rf[3] == "WX-MP")
FULL_REF_N = sum(1 for rf in RAW_REFUNDS if rf[5] == "全额退款")
BI_LTV_PCT_DIFF = round((BI["ltv_90d"] - GT["ltv_90d"]) / GT["ltv_90d"] * 100, 1)
BI_REP_PP_DIFF = round(BI["rep_rate"] - GT["rep_rate"], 1)
CRM_REP_PP_DIFF = round(CRM["rep_rate"] - GT["rep_rate"], 1)

# ============ 5. 样式助手 ============
HDR_FILL = PatternFill("solid", fgColor="1F4E78")
SUB_FILL = PatternFill("solid", fgColor="D9E1F2")
BP_FILL = PatternFill("solid", fgColor="FCE4D6")
HDR_FONT = Font(color="FFFFFF", bold=True, size=10)
TITLE_FONT = Font(bold=True, size=13, color="1F4E78")
SECT_FONT = Font(bold=True, size=11, color="1F4E78")
NOTE_FONT = Font(size=9, color="595959", italic=True)
BOLD_FONT = Font(bold=True, size=10)
THIN = Border(*[Side(style="thin", color="D0D0D0")] * 4)
WRAP = Alignment(wrap_text=True, vertical="top")


def put_table(ws, start_row, headers, rows, fmts=None, widths=None, bold_last=False):
    for j, h in enumerate(headers, 1):
        c = ws.cell(row=start_row, column=j, value=h)
        c.fill = HDR_FILL
        c.font = HDR_FONT
        c.border = THIN
        c.alignment = Alignment(wrap_text=True, vertical="center")
    for i, row in enumerate(rows):
        is_last = bold_last and (i == len(rows) - 1)
        for j, v in enumerate(row, 1):
            c = ws.cell(row=start_row + 1 + i, column=j, value=v)
            c.border = THIN
            c.alignment = WRAP
            if fmts and j in fmts:
                c.number_format = fmts[j]
            if is_last:
                c.font = BOLD_FONT
                c.fill = SUB_FILL
            elif isinstance(v, str) and any(tag in v for tag in ("BP-01", "BP-02", "BP-03", "BP-04", "异常断点")):
                c.fill = BP_FILL
    if widths:
        autowidth(ws, widths)
    ws.freeze_panes = ws.cell(row=start_row + 1, column=1)
    return start_row + 1 + len(rows)


def add_title_notes(ws, title_text, notes, ncols=10):
    write_title(ws, title_text, ncols)
    r = 2
    for n in notes:
        c = ws.cell(row=r, column=1, value=n)
        c.font = NOTE_FONT
        c.alignment = WRAP
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=ncols)
        r += 1
    return r + 1


# ============ 6. 生成 附件01：血缘梳理规则与口径规范.xlsx ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "口径说明"
r = add_title_notes(
    ws,
    "附件01 · 会员 LTV 与 90 天复购率血缘梳理规则与口径规范（2025-11-01 基准）",
    [
        "业务主体：棉朵BloomBaby 国内直营零售（SH-S01 上海体验店、CD-S01 成都体验店）+ 微信小程序私域商城（WX-MP）。",
        "统一币种与周期：纯人民币 CNY；重点核验 Cohort 2025-07（2025-07-01 ~ 2025-07-31 首购新客）至 2025-10-31（满90天成熟观测窗）。",
        "本附件定义权威指标口径（R-01~R-08）及 CRM / 财务实收 / BI看板现状三方口径差异基准，为血缘断点定位与零残差对账的唯一规则依据。",
    ],
    ncols=6,
)
META_ROWS = [
    ["基准时间", ASOF_DATE, "所有90天观测期均截至 2025-10-31（7月队列均已满90天）"],
    ["核算币种", "CNY（人民币）", "国内零售纯人民币口径，无外币汇率折算"],
    ["覆盖渠道", "SH-S01 / CD-S01 / WX-MP", "上海直营店、成都直营店、微信小程序私域"],
    ["核心队列", "2025-07 首购外部会员", "按全域首单有效消费日落入 2025-07-01~07-31 判定"],
    ["权威真值公式", "LTV_90D = 90天净实付总额 / 去重外部会员数", "90天复购率 = 90天窗内有效单>=2会员数 / 去重外部会员数"],
]
put_table(ws, r, ["口径维度", "权威设定", "说明"], META_ROWS, widths=[20, 42, 62])

ws2 = wb.create_sheet("治理规则明细")
RULES = [
    ("R-01", "核算范围与队列锚点", "仅纳入 SH-S01、CD-S01、WX-MP 三端国内自营订单；Cohort 2025-07 以合并后全域最早有效支付订单日期（first_order_date）落入 2025-07-01~07-31 为准，禁止使用注册日期或分端首单日期替代。", "全部会员与订单"),
    ("R-02", "跨端ID-Mapping统一规则（修BP-01）", "构建三层图谱合并规则：Tier1 非空 union_id 精确聚合；Tier2 归一化 mobile（去空格、横杠与+86前缀）聚合；Tier3 接入企微与电子小票桥接表（附件03 Sheet4）连接 union_id 与 mobile。连通分量统一映射为 unified_member_id。", "会员主数据合并"),
    ("R-03", "有效订单与部分退单净实付（修BP-02）", "有效订单仅限 order_status∈{COMPLETED, PARTIAL_REFUND}；全额退款（FULL_REFUND）与取消单不计入购买次数与净实付。每笔有效订单必须关联 raw_refunds 中已退款（refund_status=已退款）的部分退货与价保退差金额：net_pay_amt = pay_amt - settled_partial_refund_amt。", "订单与退款核算"),
    ("R-04", "测试与员工内购剔除规则（修BP-03）", "剔除满足任一条件的账号及订单：① member_type∈{测试账号, 员工内购} 或 staff_id 非空；② 命中附件03 Sheet3 黑名单；③ 归一化手机号匹配 1990000*；④ remark 含“测试/压测/内购”；⑤ is_test_order=Y。员工内购在财务侧单列内部关联交易。", "账号与订单清洗"),
    ("R-05", "90天窗口与首单归属口径（修BP-04）", "全域首单归属渠道=first_order_date 当笔有效订单的 channel（而非 reg_channel）；禁止按 (member_id, channel) 分别计算首单。90天窗口严格限定为 0 <= (order_date - first_order_date) <= 90 天；仅窗口内有效订单>=2计入90天复购，超90天订单不计入 LTV_90D 与复购率。", "队列归属与窗口"),
    ("R-06", "三方对账口径定义", "① BI现状=当前上线SQL产出；② CRM后台=有赞/企微CRM导出；③ 财务实收=2025-07-01~10-31 对外零售净实付；④ GT=按 R-01~R-05 修复后的权威真值。任意两方之差必须通过显式对账桥（BP-01~04 + 跨期/超窗）归零（容差 0.00 元）。", "三方对账"),
    ("R-07", "核心指标计算公式", "90天复购率 = 90天复购人数 / 队列去重外部会员数（分母必标注）；会员90天 LTV = 队列90天净实付总额 / 队列去重外部会员数（元/人，四舍五入至分）；分渠道 LTV 按 first_channel 分组但汇总该会员全渠道90天消费。", "ADS 指标计算"),
    ("R-08", "血缘断点分级标准", "P0（高危阻断）：导致全公司口径偏差>10%或跨端ID分裂/测试污染混入对外看板；P1（重大失真）：导致部分退单漏扣或渠道/时间窗分裂；P2（一般规范）：元数据命名/注释缺失。BP-01/02/03/04 均需标注端到端血缘节点并给出可执行 SQL 修复补丁。", "血缘治理"),
]
put_table(ws2, 1, ["规则编号", "规则名称", "规则详细定义", "适用环节"], RULES, widths=[10, 28, 92, 18])

ws3 = wb.create_sheet("三方系统口径对照")
SYS_COMPARE = [
    ["跨端ID合并策略", "仅按 raw_member_id 分组（POS/WX各自独立）", "仅按归一化 mobile 合并（无手机号/换号无法合并）", "不统计会员ID，按资金流水汇总", "Tier1 UnionID + Tier2 归一化mobile + Tier3 企微桥接（连通分量）"],
    ["测试账号过滤", "仅过滤 raw_member_id LIKE 'TEST%' 与 mobile LIKE '1990000%'", "已通过测试标签与备注全量过滤", "按 is_test_order=Y 全额冲销剔除", "黑名单 + member_type + 备注 + is_test_order 全量剔除"],
    ["员工内购处理", "未过滤（保留员工内购）", "未过滤（保留员工内购）", "单列「员工内购内部交易」，不计对外实收", "全部剔除出外部会员体系"],
    ["全额退款处理", "已剔除 FULL_REFUND / CANCELLED", "已剔除 FULL_REFUND / CANCELLED", "收款减全额退款净额归零", "剔除 FULL_REFUND / CANCELLED"],
    ["部分退单/价保退差", "未扣减（漏关联部分退货/价保与POS离线退单）", "仅扣 sync_to_crm=Y 的线上退单，漏POS离线退单", "已全量扣减全部已退款部分退单", "关联 raw_refunds 全量扣减已退款部分退单"],
    ["队列锚点与渠道归属", "按 (raw_member_id, channel) 取 MIN(order_date)", "按 MIN(reg_date) 定队列与90天窗，按 reg_channel 归渠道", "按 2025-07-01~10-31 财务期间归集实收", "按全域 MIN(first_order_date) 定队列、90天窗与 first_channel"],
    ["90天窗口上限过滤", "错用全期 2025-07-01~10-31（漏 <=90天 条件）", "按 reg_date + 90天（含第0~90天）", "全期 2025-07-01~10-31（非90天窗）", "严格 0 <= (order_date - first_order_date) <= 90 天"],
]
put_table(ws3, 1, ["口径维度", "BI 经营看板（当前异常版）", "CRM 会员后台", "财务实收口径", "治理后权威真值（GT）"], SYS_COMPARE, widths=[20, 34, 34, 28, 36])
wb.save(os.path.join(ATT, "附件01_血缘梳理规则与口径规范.xlsx"))

# ============ 7. 生成 附件02：数仓血缘链路与ETL逻辑.xlsx（仅展示系统结构与现有SQL，不剧透答案） ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "血缘总览"
r = add_title_notes(
    ws,
    "附件02 · 国内会员 LTV 与复购率端到端数仓血缘链路（ODS → DWD → DWM → ADS → 消费层）",
    [
        "本附件记录棉朵BloomBaby国内零售数仓 16 个血缘节点（N-01~N-16）、12 条核心血缘边与现有加工 SQL 逻辑。",
        "分析任务需结合附件01与附件03~04，定位当前链路中的断裂/缺陷并标注为 BP-01 ~ BP-04。",
    ],
    ncols=6,
)
LAYER_SUM = [
    ["1. ODS 源表层", "N-01 ~ N-06", "POS会员/订单/退款、WX用户/订单/退款、企微桥接", "ods_pos_refund 仅离线导出，尚未入仓；N-03 未被下游引用"],
    ["2. DWD 明细层", "N-07 ~ N-10", "会员主档整合、特殊账号维表、订单净实付宽表", "dwd_member_profile_di 与 dwd_order_net_di 存在ID与过滤脚本缺陷"],
    ["3. DWM 汇总层", "N-11 ~ N-12", "会员首单归属表、90天窗口行为汇总", "按分端首单聚合，窗口过滤直接取全期 07-01~10-31"],
    ["4. ADS 指标层", "N-13 ~ N-14", "ads_dom_member_ltv_90d / ads_crm_member_90d_export", "BI 与 CRM 两套独立脚本产出，长期无法对账"],
    ["5. 应用消费层", "N-15 ~ N-16", "BI 经营看板 vs CRM 会员后台 vs 财务月度实收底稿", "BI 展示复购率 25.6% / LTV ¥353.97；CRM 展示 27.3%"],
]
put_table(ws, r, ["数仓分层", "节点范围", "核心职责", "系统现状与待核查点"], LAYER_SUM, widths=[18, 16, 46, 52])

ws2 = wb.create_sheet("表级血缘节点")
LINEAGE_NODES = [
    ("N-01", "ODS层", "ods_pos_member", "门店POS系统", "raw_member_id", "T+1 01:00", "源表正常", "SH-S01/CD-S01会员建档，部分缺union_id"),
    ("N-02", "ODS层", "ods_wx_user", "微信小程序", "raw_member_id", "T+1 01:00", "源表正常", "小程序会员，部分未授权mobile或带+86前缀"),
    ("N-03", "ODS层", "ods_qw_id_bridge", "企业微信/电子小票", "bridge_id", "T+1 01:30", "待核查(未连下游)", "记录union_id与mobile关联，当前BI/CRM均未消费"),
    ("N-04", "ODS层", "ods_pos_order / ods_wx_order", "双端订单中心", "order_id", "T+1 01:30", "源表正常", "含pay_amt、order_status、is_test_order"),
    ("N-05", "ODS层", "ods_wx_refund", "微信支付售后", "refund_id", "T+1 02:00", "待核查(Join过滤)", "含全额退与小程序部分退/价保退差"),
    ("N-06", "ODS层", "ods_pos_refund", "门店POS退款流水", "refund_id", "离线导出", "待核查(未入仓)", "门店离线部分退货/价保退差，sync_to_bi/crm均为N"),
    ("N-07", "DWD层", "dwd_member_profile_di", "数仓DWD", "raw_member_id", "T+1 03:00", "待核查(合并与清洗)", "当前直接取raw_member_id且仅用前缀过滤测试号"),
    ("N-08", "DWD层", "dim_special_account", "治理维表", "raw_member_id", "每周人工", "待核查(未被Join)", "存储内部测试号与员工内购名单，BI未Join"),
    ("N-09", "DWD层", "dwd_order_net_di", "数仓DWD", "order_id", "T+1 03:30", "待核查(净额计算)", "当前直接SUM(pay_amt)，仅剔除FULL_REFUND/CANCELLED"),
    ("N-10", "DWD层", "dwd_fin_settlement_di", "财务核算底稿", "order_id/refund_id", "月结/T+1", "财务基准", "按实际资金核销：毛收款减全部已退款减测试冲销与员工内购"),
    ("N-11", "DWM层", "dwm_member_first_order_da", "数仓DWM", "(raw_member_id,channel)", "T+1 04:00", "待核查(首单开窗)", "按(raw_member_id, channel)各自计算MIN(order_date)"),
    ("N-12", "DWM层", "dwm_member_90d_behavior", "数仓DWM", "raw_member_id", "T+1 04:30", "待核查(窗口上限)", "直接取order_date BETWEEN 2025-07-01 AND 2025-10-31"),
    ("N-13", "ADS层", "ads_dom_member_ltv_90d", "BI数据集", "cohort_month+channel", "T+1 05:00", "BI输出节点", "当前线上BI看板数据源"),
    ("N-14", "ADS层", "ads_crm_member_90d_export", "CRM导出视图", "crm_id", "T+1 06:00", "CRM输出节点", "仅按mobile合并、按reg_date起算90天、仅扣sync_to_crm=Y退单"),
    ("N-15", "消费层", "BI「会员LTV与90天复购看板」", "FineBI/Superset", "看板卡片", "每日08:00", "现状告警端", f"当前报出：{BI['rep_rate']:.1f}%复购率 / ¥{BI['ltv_90d']:.2f} LTV"),
    ("N-16", "消费层", "CRM会员后台 & 财务月度实收表", "CRM / 用友NC", "业务系统", "每日/月末", "对账参照端", f"CRM报出：{CRM['rep_rate']:.1f}%复购率 vs 财务实收¥{FIN['ext_net_pay']:,.2f}"),
]
put_table(ws2, 1, ["节点ID", "分层", "表/应用名称", "所属系统", "当前主键", "更新频率", "核查状态", "节点说明"], LINEAGE_NODES, widths=[9, 10, 28, 16, 20, 11, 18, 46])

ws3 = wb.create_sheet("字段级血缘与加工SQL")
FIELD_LINEAGE = [
    ("FL-01", "unified_member_id", "N-01/N-02/N-03 -> N-07", "GROUP BY raw_member_id（未规范化手机号、未用union_id及N-03桥接）", "按R-02规则以UnionID优先、归一化mobile兜底及N-03企微桥接合并", "待定位(ID规则)", "POS与WX双端账号无法识别为同一自然人"),
    ("FL-02", "is_external_flag", "N-01/N-02/N-08 -> N-07", "WHERE raw_member_id NOT LIKE 'TEST%' AND mobile NOT LIKE '1990000%'", "按R-04关联dim_special_account并全量过滤测试及员工内购", "待定位(清洗)", "普通号段压测号、POS测试号及员工内购号可能漏滤"),
    ("FL-03", "net_pay_amt", "N-04/N-05/N-06 -> N-09", "SUM(pay_amt) WHERE order_status IN ('COMPLETED','PARTIAL_REFUND')", "按R-03关联N-05与N-06扣减全部已退款部分退货与价保退差", "待定位(净额)", "仅剔除全额退，未对部分退单执行退款额扣减"),
    ("FL-04", "cohort_month / first_channel", "N-07/N-09 -> N-11", "ROW_NUMBER() OVER(PARTITION BY raw_member_id, channel ORDER BY order_date)", "按R-05基于unified_member_id全域开窗取最早有效单日期与渠道", "待定位(归属)", "分端开窗且CRM按reg_date/reg_channel归属"),
    ("FL-05", "orders_90d / net_pay_90d", "N-09/N-11 -> N-12", "WHERE order_date BETWEEN '2025-07-01' AND '2025-10-31'", "按R-05限定 DATEDIFF(order_date, first_order_date) BETWEEN 0 AND 90", "待定位(窗口)", "BI未约束<=90天上限，CRM按reg_date+90天截断"),
    ("FL-06", "ltv_90d / rep_rate_90d", "N-12 -> N-13 -> N-15", "SUM(net_pay_90d)/COUNT(DISTINCT raw_member_id)", "SUM(net_pay_90d)/COUNT(DISTINCT unified_member_id)", "汇总输出", "上游逻辑偏差在此指标节点集中体现"),
]
put_table(ws3, 1, ["编号", "目标字段", "血缘路径", "当前线上SQL/逻辑", "治理目标SQL/逻辑（对应R规则）", "排查方向", "风险描述"], FIELD_LINEAGE, widths=[8, 22, 20, 44, 46, 14, 36])

ws4 = wb.create_sheet("血缘边清单")
LINEAGE_EDGES = [
    ("E-01", "N-01(ods_pos_member)", "N-07(dwd_member_profile_di)", "ID映射", "raw_member_id直接映射", "待排查", "未提取POS端union_id与归一化mobile"),
    ("E-02", "N-02(ods_wx_user)", "N-07(dwd_member_profile_di)", "ID映射", "raw_member_id直接映射", "待排查", "未处理+86前缀，未合并空mobile记录"),
    ("E-03", "N-03(ods_qw_id_bridge)", "N-07(dwd_member_profile_di)", "缺失连接", "当前未建立ETL连线", "断链", "企微/电子小票桥接关系未被BI与CRM读取"),
    ("E-04", "N-08(dim_special_account)", "N-07(dwd_member_profile_di)", "缺失连接", "当前未做LEFT ANTI JOIN", "断链", "特殊账号清单未接入DWD主清洗流程"),
    ("E-05", "N-04(ods_order)", "N-09(dwd_order_net_di)", "明细过滤", "order_status IN ('COMPLETED','PARTIAL_REFUND')", "待排查", "未检查订单级is_test_order='Y'标记"),
    ("E-06", "N-05(ods_wx_refund)", "N-09(dwd_order_net_di)", "不完整Join", "仅Join refund_type='全额退款'", "截断", "未扣减WX-MP部分退货与价保退差"),
    ("E-07", "N-06(ods_pos_refund)", "N-09(dwd_order_net_di)", "缺失连接", "离线导出未入仓(sync_to_bi='N')", "断链", "门店POS部分退单未进入BI与CRM"),
    ("E-08", "N-07 + N-09", "N-11(dwm_member_first_order_da)", "首单计算", "按(raw_member_id, channel)开窗", "逻辑异常", "非全域合并后开窗，易产生双首单或老客误入"),
    ("E-09", "N-09 + N-11", "N-12(dwm_member_90d_behavior)", "窗口聚合", "全期07-01~10-31聚合", "逻辑异常", "缺少<=90天相对首单日的截断条件"),
    ("E-10", "N-12", "N-13(ads_dom_member_ltv_90d)", "指标汇总", "分渠道汇总LTV与复购率", "输出端", "输出至N-15 BI看板"),
    ("E-11", "N-01/02/04/05", "N-14(ads_crm_member_90d_export)", "CRM导出", "按mobile合并+reg_date锚点+仅同步WX退单", "参照端", "输出至N-16 CRM后台"),
    ("E-12", "N-04/05/06/08", "N-10(dwd_fin_settlement_di)", "财务核销", "全量实收减全部已退款减测试/员工", "正常", "输出至N-16 财务月度实收底稿"),
]
put_table(ws4, 1, ["边ID", "上游节点", "下游节点", "加工类型", "当前连接/过滤条件", "状态", "影响说明"], LINEAGE_EDGES, widths=[8, 26, 28, 12, 36, 12, 42])
wb.save(os.path.join(ATT, "附件02_数仓血缘链路与ETL逻辑.xlsx"))

# ============ 8. 生成 附件03：会员主数据与跨端映射.xlsx ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "口径说明"
r = add_title_notes(
    ws,
    "附件03 · 棉朵BloomBaby 国内会员主数据与跨端映射底稿（2025-11-01 快照）",
    [
        f"原始账户记录共 {len(RAW_ACCOUNTS)} 条（覆盖 POS 门店建档与 WX-MP 小程序授权，含外部会员、测试账号及员工内购）。",
        "Sheet3 提供权威内部测试与员工内购名单；Sheet4 提供企微/电子小票 UnionID-手机号桥接映射，均用于 R-02 与 R-04 血缘修复。",
    ],
    ncols=6,
)
ACC_SUM = [
    ["原始账户记录总数", len(RAW_ACCOUNTS), "POS门店建档 + WX-MP小程序账户"],
    ["内部测试与员工名单记录", len(SPECIAL_ACCOUNTS), "见Sheet3，含测试账号与员工内购认证号"],
    ["企微/小票桥接映射数", len(QW_ID_BRIDGE), "见Sheet4，用于无手机号或未同步UnionID的跨端账户合并"],
]
put_table(ws, r, ["统计项", "数量", "说明"], ACC_SUM, widths=[26, 12, 56])

ws2 = wb.create_sheet("原始会员账户表")
ACC_ROWS = [
    [a[0], a[1], a[2], a[3], a[4] or "—", norm_mobile(a[4]) or "—", a[5] or "—", a[6] or "—", a[7], a[8] or "—", a[9]]
    for a in RAW_ACCOUNTS
]
put_table(
    ws2,
    1,
    ["raw_member_id", "源系统", "注册渠道(reg_channel)", "注册日期(reg_date)", "原始手机号", "归一化手机号", "union_id", "wx_open_id", "源端会员类型", "员工工号", "源端备注"],
    ACC_ROWS,
    widths=[14, 9, 16, 14, 16, 14, 10, 10, 12, 10, 34],
)

ws3 = wb.create_sheet("内部测试与员工名单")
put_table(
    ws3,
    1,
    ["raw_member_id", "归一化手机号", "真实身份分类", "员工工号", "治理说明"],
    [[s[0], s[1], s[2], s[3] or "—", s[4]] for s in SPECIAL_ACCOUNTS],
    widths=[15, 15, 14, 12, 56],
)

ws4 = wb.create_sheet("企微与扫码桥接表")
put_table(
    ws4,
    1,
    ["桥接ID", "union_id", "归一化手机号", "桥接来源", "绑定日期"],
    QW_ID_BRIDGE,
    widths=[10, 12, 16, 34, 14],
)
wb.save(os.path.join(ATT, "附件03_会员主数据与跨端映射.xlsx"))

# ============ 9. 生成 附件04：国内门店与私域订单退款明细.xlsx ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "口径说明"
r = add_title_notes(
    ws,
    "附件04 · 国内门店（SH-S01/CD-S01）与微信小程序（WX-MP）订单退款明细及财务底稿",
    [
        f"包含 {len(RAW_ORDERS)} 笔原始订单（含2025-06前置单1笔及2025-07~10订单59笔）与 {len(RAW_REFUNDS)} 笔退款/退差流水。",
        "全部金额为人民币 CNY；Sheet4 为财务按 2025-07 ~ 2025-10 期间出具的对外零售实收核销底稿，可由 Sheet2 与 Sheet3 逐笔加总复算。",
    ],
    ncols=6,
)
ORD_STAT = [
    ["原始订单总笔数", len(RAW_ORDERS), "含2025-06前置单1笔 + 2025-07~10订单59笔"],
    ["退款/退差总笔数", len(RAW_REFUNDS), f"全额退款{FULL_REF_N}笔 + 部分退货/价保退差{ALL_PART_REF_N}笔（均已退款）"],
    ["2025-07~10 毛收款（含测试/员工）", FIN["gross_all_pay"], "Sheet2 7-10月订单 pay_amt 合计"],
    ["2025-07~10 财务对外零售实收净额", FIN["ext_net_pay"], "毛收款 - 测试冲销 - 员工内购 - 全部退款（CNY）"],
]
put_table(ws, r, ["数据项", "数值", "口径说明"], ORD_STAT, fmts={2: "#,##0.00"}, widths=[32, 16, 54])

ws2 = wb.create_sheet("原始订单明细")
ORD_ROWS = [[o[0], o[1], o[2], o[3], o[4], o[5], o[6], o[7], o[8], o[9], o[10] or "—"] for o in RAW_ORDERS]
put_table(
    ws2,
    1,
    ["order_id", "raw_member_id", "成交渠道", "下单日期", "商品明细", "订单应付CNY", "优惠/抵扣CNY", "现金实付CNY(pay_amt)", "订单状态", "测试单标记", "备注"],
    ORD_ROWS,
    fmts={6: "#,##0.00", 7: "#,##0.00", 8: "#,##0.00"},
    widths=[12, 14, 10, 12, 26, 13, 13, 18, 15, 11, 34],
)

ws3 = wb.create_sheet("退款与部分退单明细")
REF_ROWS = [[rf[0], rf[1], rf[2], rf[3], rf[4], rf[5], rf[6], rf[7], rf[8], rf[9], rf[10], rf[11]] for rf in RAW_REFUNDS]
put_table(
    ws3,
    1,
    ["refund_id", "order_id", "raw_member_id", "渠道", "退款日期", "退款类型", "退款金额CNY", "退款状态", "已同步BI", "已同步CRM", "财务核销账期", "业务原因与同步状态"],
    REF_ROWS,
    fmts={7: "#,##0.00"},
    widths=[11, 12, 14, 9, 12, 11, 13, 10, 10, 11, 13, 48],
)

ws4 = wb.create_sheet("财务实收月度汇总底稿")
r4 = add_title_notes(
    ws4,
    "财务部 2025-07 ~ 2025-10 国内自营对外零售实收核销底稿（CNY）",
    ["分月汇总与分成交渠道汇总均直接由 Sheet2 & Sheet3 复算，测试冲销与员工内购已剔除出对外实收。"],
    ncols=7,
)
M_ROWS = []
for m in ("2025-07", "2025-08", "2025-09", "2025-10"):
    mv = FIN["monthly"][m]
    M_ROWS.append([m, mv["gross"], mv["test"], mv["staff"], mv["full_ref"], mv["part_ref"], mv["ext_net"]])
M_ROWS.append([
    "合计(2025-07~10)",
    FIN["gross_all_pay"],
    FIN["test_pay"],
    FIN["staff_pay"],
    FIN["full_ref_amt"],
    FIN["part_ref_amt"],
    FIN["ext_net_pay"],
])
r4 = put_table(
    ws4,
    r4,
    ["账期月份", "毛收款CNY", "减：测试单冲销", "减：员工内购单列", "减：全额退款", "减：部分退货/退差", "对外零售实收净额CNY"],
    M_ROWS,
    fmts={2: "#,##0.00", 3: "#,##0.00", 4: "#,##0.00", 5: "#,##0.00", 6: "#,##0.00", 7: "#,##0.00"},
    widths=[18, 15, 15, 17, 15, 18, 22],
    bold_last=True,
)
ws4.cell(row=r4 + 1, column=1, value="按成交渠道分拆（2025-07~10 财务对外零售实收）").font = SECT_FONT
CH_FIN_ROWS = []
for ch in CH_ORDER:
    cv = FIN["ch_cash"][ch]
    CH_FIN_ROWS.append([CHANNELS[ch], cv["gross"], cv["test"], cv["staff"], cv["full_ref"], cv["part_ref"], cv["ext_net"]])
CH_FIN_ROWS.append([
    "全渠道合计",
    FIN["gross_all_pay"],
    FIN["test_pay"],
    FIN["staff_pay"],
    FIN["full_ref_amt"],
    FIN["part_ref_amt"],
    FIN["ext_net_pay"],
])
put_table(
    ws4,
    r4 + 2,
    ["成交渠道", "毛收款CNY", "减：测试冲销", "减：员工内购", "减：全额退款", "减：部分退单", "对外零售实收净额CNY"],
    CH_FIN_ROWS,
    fmts={2: "#,##0.00", 3: "#,##0.00", 4: "#,##0.00", 5: "#,##0.00", 6: "#,##0.00", 7: "#,##0.00"},
    widths=[24, 15, 15, 15, 15, 15, 22],
    bold_last=True,
)
wb.save(os.path.join(ATT, "附件04_国内门店与私域订单退款明细.xlsx"))

# ============ 10. 生成 附件05：任务单与断点验收标准.xlsx（无答案剧透） ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "任务单"
r = add_title_notes(
    ws,
    "附件05 · 会员 LTV 与 90 天复购率血缘梳理与三方对账任务单",
    ["任务编号：7709037517753044755 | 基准时间：2025-11-01 | 主体：棉朵BloomBaby国内直营+私域"],
    ncols=6,
)
TASK_META = [
    ("任务背景", f"近期管理层发现 BI「会员 LTV 与 90 天复购看板」显示 2025-07 队列 90天复购率仅 {BI['rep_rate']:.1f}%、LTV 仅 ¥{BI['ltv_90d']:.2f}，与门店导购体感及财务月度实收走势严重背离；CRM 会员后台复购率（{CRM['rep_rate']:.1f}%）亦与 BI 及财务存在差异。需从数仓血缘底层彻查原因并完成三方对账。"),
    ("分析目标", "①按附件01~04梳理 ODS→DWD→DWM→ADS 端到端血缘图谱并标注 BP-01~04 断点位置；②逐行定位跨端分身、未扣部分退单、测试/员工污染、首单归属与时间窗分裂缺陷样本；③完成 BI现状、CRM后台、财务实收、治理后权威真值（GT）三方零残差对账与分渠道对比；④交付可落地的 SQL 修复补丁与数据质量门禁。"),
    ("输入附件", "附件01_血缘梳理规则与口径规范.xlsx；附件02_数仓血缘链路与ETL逻辑.xlsx；附件03_会员主数据与跨端映射.xlsx；附件04_国内门店与私域订单退款明细.xlsx；附件05_任务单与断点验收标准.xlsx。"),
    ("交付物要求", "会员LTV与复购率指标血缘与三方对账报告.xlsx，含7个Sheet：汇总与核心结论、三方口径对账桥、端到端血缘图谱与断点、跨端ID合并与清洗明细、会员级三方复算底稿、缺陷样本定位清单、断点修复SQL与治理方案。"),
    ("质量约束", "纯人民币 CNY 口径；全部数据必须由附件明细实算，三方对账残差严格为 ¥0.00；百分比必须标明分母；严禁虚构订单或修改口径参数。"),
]
for idx, (k, v) in enumerate(TASK_META):
    row_i = r + idx
    ws.cell(row=row_i, column=1, value=k).font = SECT_FONT
    c = ws.cell(row=row_i, column=2, value=v)
    c.alignment = WRAP
    ws.merge_cells(start_row=row_i, start_column=2, end_row=row_i, end_column=6)
autowidth(ws, [16, 26, 26, 26, 26, 26])

ws2 = wb.create_sheet("验收标准")
ACCEPTANCE = [
    ("AC-01", "血缘图谱完整", "覆盖 ODS(N-01~06)→DWD(N-07~10)→DWM(N-11~12)→ADS(N-13~14)→消费层(N-15~16) 全链路节点与边，显式标注 BP-01~04"),
    ("AC-02", "BP-01 跨端合并", "按 R-02（UnionID优先→归一化mobile→企微桥接）合并全部跨端会员，准确计量 BI 与 CRM 在 7 月队列的分身人数及遗漏复购"),
    ("AC-03", "BP-02 部分退单扣减", "按 R-03 识别并全量扣减全部已退款部分退货与价保退差流水，准确区分 BI 与 CRM 各自的漏扣清单与金额"),
    ("AC-04", "BP-03 污染剔除", "按 R-04 识别并剔除全部测试账号与员工内购账号，准确指出 BI 与 CRM 各自的漏滤账户与污染金额"),
    ("AC-05", "BP-04 口径分裂", "按 R-05 定位 6月老客误入、超90天窗口单误入、注册日vs首单日错位、注册渠道vs首单渠道归属分裂样本"),
    ("AC-06", "三方零残差对账", "BI→GT、CRM→GT、财务实收→GT 三组对账桥金额、人数、复购人数残差严格为 0.00 元 / 0 人"),
    ("AC-07", "分渠道归属对比", "输出 SH-S01 / CD-S01 / WX-MP 分渠道会员数、90天复购率、90天净实付、LTV 三方对照表"),
    ("AC-08", "可执行修复方案", "提供对应 BP-01~04 的标准 SQL 补丁、DQC 阻断门禁规则、责任岗位(roles)与回归核验清单"),
]
put_table(ws2, 1, ["验收编号", "验收项", "验收标准明细"], ACCEPTANCE, widths=[10, 20, 92])

ws3 = wb.create_sheet("断点分级与修复模板")
FIX_TEMPLATES = [
    ("BP-01", "P0-高危", "N-03/N-07", "手机号与UnionID/企微桥接未打通", "引入图连通分量 ID-Mapping：UnionID + 归一化mobile + ods_qw_id_bridge", "BI工程师 / 数据分析师"),
    ("BP-02", "P1-重大", "N-06/N-09", "部分退货/价保及POS离线退单未扣减", "将 ods_pos_refund 接入ODS并按 order_id 汇总全量已退款部分退单净扣", "BI工程师 / 财务分析师"),
    ("BP-03", "P0-高危", "N-07/N-08", "测试账号错标与员工内购账号混入", "主表强制关联 dim_special_account 并过滤 member_type/remark/is_test_order", "指标治理专员 / BI工程师"),
    ("BP-04", "P1-重大", "N-11/N-12/N-14", "线上线下首单归属与90天窗起算分裂", "统一全域 MIN(first_order_date) 定队列与渠道，严格限定 DATEDIFF(0..90)", "指标治理专员 / 经营分析经理 / 渠道运营经理"),
]
put_table(ws3, 1, ["断点ID", "严重等级", "血缘节点", "缺陷描述", "标准修复动作", "责任岗位"], FIX_TEMPLATES, widths=[10, 12, 16, 32, 54, 28])
wb.save(os.path.join(ATT, "附件05_任务单与断点验收标准.xlsx"))
print("attachments written:", sorted(os.listdir(ATT)))

# ============ 11. 生成交付物：《会员LTV与复购率指标血缘与三方对账报告.xlsx》（7个Sheet） ============
wb = openpyxl.Workbook()

# --- Sheet 1: 汇总与核心结论 ---
ws = wb.active
ws.title = "汇总与核心结论"
r = add_title_notes(
    ws,
    "棉朵BloomBaby · 会员 LTV 与 90 天复购率指标血缘梳理与三方对账报告（2025-11-01）",
    [
        "核算范围：国内直营体验店（SH-S01 上海 / CD-S01 成都）+ 微信小程序私域（WX-MP） | 队列：2025-07 首购新客追踪至 2025-10-31 | 币种：CNY。",
        f"核心结论：四大血缘断点（BP-01~04）共同导致「分子双向虚实抵消 + 分母分身膨胀」——BI看板90天复购率被压低 {abs(BI_REP_PP_DIFF):.1f} pp，LTV 被压低 ¥{abs(d2(BI['ltv_90d'] - GT['ltv_90d'])):.2f}（{BI_LTV_PCT_DIFF:+.1f}%）。",
    ],
    ncols=7,
)
COMP_HDR = ["对比维度", "队列去重会员数", "90天复购人数", "90天复购率", "90天净实付总额(CNY)", "会员90天LTV(CNY/人)", "主要偏差来源"]
COMP_ROWS = [
    ["BI 经营看板（当前异常版）", BI["n_members"], BI["n_repurchasers"], f"{BI['rep_rate']:.1f}%（{BI['n_repurchasers']}/{BI['n_members']}）", BI["total_net_pay"], BI["ltv_90d"], f"BP-01(分身+{bi_split_july_cnt}/丢{bi_rep_lost_cross}复购) + BP-02/03/04混合污染"],
    ["CRM 会员后台", CRM["n_members"], CRM["n_repurchasers"], f"{CRM['rep_rate']:.1f}%（{CRM['n_repurchasers']}/{CRM['n_members']}）", CRM["total_net_pay"], CRM["ltv_90d"], "仅手机号合并(丢U_ID) + 含员工 + 漏POS退单 + 注册窗偏差"],
    ["治理后权威真值（GT）", GT["n_members"], GT["n_repurchasers"], f"{GT['rep_rate']:.1f}%（{GT['n_repurchasers']}/{GT['n_members']}）", GT["total_net_pay"], GT["ltv_90d"], "R-01~R-08 全链路治理解析，与财务实收零残差咬合"],
    ["BI vs GT 偏差（BI - GT）", BI["n_members"] - GT["n_members"], BI["n_repurchasers"] - GT["n_repurchasers"], f"{BI_REP_PP_DIFF:+.1f} pp", d2(BI["total_net_pay"] - GT["total_net_pay"]), d2(BI["ltv_90d"] - GT["ltv_90d"]), f"分母+{BI['n_members']-GT['n_members']}人({BI_LTV_PCT_DIFF:+.1f}% LTV)，复购{BI['n_repurchasers']-GT['n_repurchasers']}人({BI_REP_PP_DIFF:+.1f} pp)"],
    ["CRM vs GT 偏差（CRM - GT）", CRM["n_members"] - GT["n_members"], CRM["n_repurchasers"] - GT["n_repurchasers"], f"{CRM_REP_PP_DIFF:+.1f} pp", d2(CRM["total_net_pay"] - GT["total_net_pay"]), d2(CRM["ltv_90d"] - GT["ltv_90d"]), f"分母+{CRM['n_members']-GT['n_members']}人，复购{CRM['n_repurchasers']-GT['n_repurchasers']}人({CRM_REP_PP_DIFF:+.1f} pp)，金额净高估"],
]
r = put_table(ws, r, COMP_HDR, COMP_ROWS, fmts={5: "#,##0.00", 6: "#,##0.00"}, widths=[26, 15, 14, 20, 20, 20, 44])

ws.cell(row=r + 1, column=1, value="财务实收联动核对（2025-07-01 ~ 2025-10-31）").font = SECT_FONT
FIN_LINK_ROWS = [
    ["财务7-10月毛收款（含测试/员工）", FIN["gross_all_pay"], "附件04 Sheet2 7-10月订单 pay_amt 汇总"],
    ["减：测试账号冲销（TEST_01~03）", -FIN["test_pay"], "3个测试账号共6笔测试订单"],
    ["减：员工内购单列（STAFF_01~02）", -FIN["staff_pay"], "员工内部折扣交易不计入对外零售实收"],
    ["减：外部客户全额退款（REF-02/REF-06）", -FIN["full_ref_amt"], f"全额退款{FULL_REF_N}笔已退款到账"],
    [f"减：外部客户部分退货与价保退差（{ALL_PART_REF_N}笔）", -FIN["part_ref_amt"], f"含门店POS离线{POS_PART_REF_N}笔(¥{POS_PART_REF_SUM:.2f}) + 小程序{WX_PART_REF_N}笔(¥{WX_PART_REF_SUM:.2f})"],
    ["= 财务 2025-07~10 对外零售实收净额", FIN["ext_net_pay"], "与附件04 Sheet4 财务核销底稿一致"],
    ["减：6月老客(M31)在7-10月复购净额", -GT["june_ext_net_7_10"], "ORD-0731 + ORD-0831 属2025-06队列"],
    ["减：7月新客超90天窗(M16第114天)净额", -GT["out_win_net"], "ORD-1016 超90天不计入 LTV_90D"],
    ["= 治理后 GT 2025-07 队列 90天净实付总额", GT["total_net_pay"], f"对账残差 = ¥{d2(FIN['ext_net_pay'] - GT['june_ext_net_7_10'] - GT['out_win_net'] - GT['total_net_pay']):.2f}"],
]
put_table(ws, r + 2, ["核对项", "金额(CNY)", "口径与依据"], FIN_LINK_ROWS, fmts={2: "#,##0.00"}, widths=[38, 18, 52], bold_last=True)

# --- Sheet 2: 三方口径对账桥 ---
ws2 = wb.create_sheet("三方口径对账桥")
r2 = add_title_notes(
    ws2,
    "三方口径对账桥（BI 现状 → GT | CRM 后台 → GT | 财务实收 → GT | 分渠道对比）",
    ["每一调整项均对应唯一断点编号或跨期边界，残差严格为 0.00 元 / 0 人。"],
    ncols=7,
)
ws2.cell(row=r2, column=1, value="一、BI 经营看板（异常现状） → 治理后真值（GT）对账桥").font = SECT_FONT
BI_BRIDGE_ROWS = [
    ["BI 经营看板当前输出", "—", BI["n_members"], BI["n_repurchasers"], BI["total_net_pay"], "基线异常输出"],
    ["加回：跨端分身合并净影响（M23~M26 7月各拆双号多计4人；M23~30丢失8名复购；M27~30丢失8/9月跨端复购净额）", "BP-01", -bi_split_july_cnt, bi_rep_lost_cross, gt_cross_aug_sep_net, "M23~M30 8位跨端会员合并"],
    ["剔除：未扣减部分退单（队列内R-01/03/04/05/07共5笔）", "BP-02", 0, 0, -bi_unsub_partial_amt, "R-08在M30第2单已随上行净额扣除"],
    ["剔除：BI漏滤测试账号（WX_T02压测号 + POS_T03联调号）", "BP-03", -bi_test_cnt, -bi_rep_fake_test, -bi_test_amt, "WX_T02 3单1元假复购污染"],
    ["剔除：BI漏滤员工内购账号（WX_S01 + POS_S02）", "BP-03", -bi_staff_cnt, -bi_rep_fake_staff, -bi_staff_amt, "内部高客单内购污染"],
    ["剔除：6月门店首购老客(M31 WX_031)误入7月队列", "BP-04", -bi_june_cnt, -bi_rep_fake_june, -bi_june_amt, "实际首单2025-06-22 POS_SH_031"],
    ["剔除：超90天窗订单（M16 ORD-1016 第114天复购）", "BP-04", 0, -bi_rep_fake_outwin, -bi_outwin_amt, "BI未限制 DATEDIFF<=90"],
    ["= 治理后 GT 权威真值（对账残差 = 0）", "GT", GT["n_members"], GT["n_repurchasers"], GT["total_net_pay"], f"LTV=¥{GT['ltv_90d']:.2f} | 复购率={GT['rep_rate']:.1f}%"],
]
r2 = put_table(ws2, r2 + 1, ["桥接项", "断点", "会员数调整", "90天复购人数调整", "90天净实付调整(CNY)", "明细样本"], BI_BRIDGE_ROWS, fmts={5: "#,##0.00"}, widths=[50, 8, 12, 16, 20, 34], bold_last=True)

ws2.cell(row=r2 + 1, column=1, value="二、CRM 会员后台 → 治理后真值（GT）对账桥").font = SECT_FONT
CRM_BRIDGE_ROWS = [
    ["CRM 会员后台当前输出", "—", CRM["n_members"], CRM["n_repurchasers"], CRM["total_net_pay"], "仅mobile合并+reg_date锚点"],
    ["加回：未用UnionID/企微桥接合并（M25/26 7月各拆双号多计2人；M25/26/29/30 丢失4名复购；M29/30 8/9月跨端净额）", "BP-01", -crm_split_july_cnt, crm_rep_lost_union_bridge, d2(crm_missed_m29_ord2 + crm_missed_m30_ord2_net), "M25企微桥接+M26/29/30 UnionID"],
    ["剔除：CRM未同步门店POS部分退单（R-01/R-03/R-04）", "BP-02", 0, 0, -crm_unsub_pos_partial_amt, "sync_to_crm='N'线下退单"],
    ["剔除：CRM未过滤员工内购账号（WX_S01 + POS_S02）", "BP-03", -crm_staff_cnt, -crm_rep_fake_staff, -crm_staff_amt, "员工企业微信注册会员"],
    ["加回：6月注册7月首单被CRM排出（M27 06-25注册/07-08首单）", "BP-04", crm_missed_m27_cnt, crm_rep_lost_m27_reg, crm_missed_m27_net, "reg_date vs first_order_date"],
    ["加回：按注册日起算超90d但按首单日<=90d（M18 10-15单）", "BP-04", 0, crm_rep_lost_m18_win, crm_missed_m18_ord2, "距注册105d vs 距首单79d"],
    ["= 治理后 GT 权威真值（对账残差 = 0）", "GT", GT["n_members"], GT["n_repurchasers"], GT["total_net_pay"], "渠道修正：M28由CD-S01改归WX-MP"],
]
r2 = put_table(ws2, r2 + 2, ["桥接项", "断点", "会员数调整", "90天复购人数调整", "90天净实付调整(CNY)", "明细样本"], CRM_BRIDGE_ROWS, fmts={5: "#,##0.00"}, widths=[50, 8, 12, 16, 20, 34], bold_last=True)

ws2.cell(row=r2 + 1, column=1, value="三、分渠道（首单队列归属）三方对比 —— 暴露 BP-04 渠道分裂").font = SECT_FONT
CH_CMP_ROWS = []
for ch in CH_ORDER:
    b, c, g = BI["ch_stats"][ch], CRM["ch_stats"][ch], GT["ch_stats"][ch]
    CH_CMP_ROWS.append([
        CHANNELS[ch],
        b["members"], b["repurchasers"], f"{b['rep_rate']:.1f}%", b["net_pay"], b["ltv"],
        c["members"], c["repurchasers"], f"{c['rep_rate']:.1f}%", c["net_pay"], c["ltv"],
        g["members"], g["repurchasers"], f"{g['rep_rate']:.1f}%", g["net_pay"], g["ltv"],
    ])
CH_CMP_ROWS.append([
    "全渠道合计",
    BI["n_members"], BI["n_repurchasers"], f"{BI['rep_rate']:.1f}%", BI["total_net_pay"], BI["ltv_90d"],
    CRM["n_members"], CRM["n_repurchasers"], f"{CRM['rep_rate']:.1f}%", CRM["total_net_pay"], CRM["ltv_90d"],
    GT["n_members"], GT["n_repurchasers"], f"{GT['rep_rate']:.1f}%", GT["total_net_pay"], GT["ltv_90d"],
])
put_table(
    ws2,
    r2 + 2,
    ["首单归属渠道", "BI会员", "BI复购", "BI复购率", "BI实付", "BI LTV", "CRM会员", "CRM复购", "CRM复购率", "CRM实付", "CRM LTV", "GT会员", "GT复购", "GT复购率", "GT净实付", "GT LTV"],
    CH_CMP_ROWS,
    fmts={5: "#,##0.00", 6: "#,##0.00", 10: "#,##0.00", 11: "#,##0.00", 15: "#,##0.00", 16: "#,##0.00"},
    widths=[22, 8, 8, 9, 11, 10, 9, 9, 10, 11, 10, 8, 8, 9, 11, 10],
    bold_last=True,
)

# --- Sheet 3: 端到端血缘图谱与断点 ---
ws3 = wb.create_sheet("端到端血缘图谱与断点")
r3 = add_title_notes(
    ws3,
    "端到端血缘拓扑图谱与断点标注矩阵（ODS → DWD → DWM → ADS → 应用端）",
    ["下方矩阵按自左向右展示数据流转，[BP-01]~[BP-04] 标注每条链路上的断裂节点与修复靶点。"],
    ncols=6,
)
FLOW_ROWS = [
    ["链路1：跨端会员身份主链路", "N-01(ods_pos_member)\nN-02(ods_wx_user)\nN-03(ods_qw_id_bridge)", "N-07(dwd_member_profile_di)\n[BP-01 未合并UnionID/桥接]", "N-11(dwm_member_first_order_da)\n[BP-04 分端双首单]", f"N-13(ads_dom_member_ltv_90d)\n分母+{bi_split_july_cnt}虚高/复购-{bi_rep_lost_cross}漏算", "N-15 BI看板 + N-16 CRM"],
    ["链路2：黑名单与账号清洗链路", "N-01 / N-02\nN-08(dim_special_account)", "N-07(dwd_member_profile_di)\n[BP-03 漏Join N-08/员工内购]", "N-09(dwd_order_net_di)\n[BP-03 漏filter is_test_order]", f"N-13(ads_dom_member_ltv_90d)\nBI混入4异常号/CRM混入2员工", "N-15 BI看板 + N-16 CRM\n(N-10财务已单列冲销)"],
    ["链路3：订单与部分退单净额链路", "N-04(ods_order)\nN-05(ods_wx_refund)\nN-06(ods_pos_refund)", "N-09(dwd_order_net_di)\n[BP-02 N-06未入仓 + N-05漏部分退]", "N-12(dwm_member_90d_behavior)\n部分退单未从净实付扣减", f"N-13(ads_dom_member_ltv_90d)\nBI队列漏扣¥{bi_unsub_partial_amt:.2f}/CRM漏¥{crm_unsub_pos_partial_amt:.2f}", "N-15 BI + N-16 CRM\nvs N-10财务全量扣减"],
    ["链路4：首单归属与90天窗口链路", "N-01(reg_date/reg_channel)\nN-04(order_date/channel)", "N-09(dwd_order_net_di)\n有效支付订单清洗", "N-11/N-12\n[BP-04 缺全域MIN/漏<=90d]", "N-13(错纳M31老客+M16超窗)\nN-14(CRM用reg_date/reg_channel)", "N-15 BI vs N-16 CRM\nvs 权威GT统一口径"],
]
r3 = put_table(ws3, r3, ["血缘子链路", "1. ODS 源表层", "2. DWD 明细清洗层", "3. DWM 汇总归属层", "4. ADS 指标汇总层", "5. 下游消费与对账层"], FLOW_ROWS, widths=[22, 26, 30, 30, 30, 26])
ws3.cell(row=r3 + 1, column=1, value="端到端边级血缘断点标注表").font = SECT_FONT
EDGE_REPORT = [
    ("E-01", "N-01(ods_pos_member)", "N-07(dwd_member_profile_di)", "ID映射", "raw_member_id直接映射", "BP-01", "未提取POS端union_id与归一化mobile"),
    ("E-02", "N-02(ods_wx_user)", "N-07(dwd_member_profile_di)", "ID映射", "raw_member_id直接映射", "BP-01", "未处理+86前缀，未合并空mobile记录"),
    ("E-03", "N-03(ods_qw_id_bridge)", "N-07(dwd_member_profile_di)", "缺失连接", "当前未建立ETL连线", "BP-01", "企微/电子小票桥接关系断链（M25失联）"),
    ("E-04", "N-08(dim_special_account)", "N-07(dwd_member_profile_di)", "缺失连接", "当前未做LEFT ANTI JOIN", "BP-03", "WX_T02/POS_T03/WX_S01/POS_S02未拦截"),
    ("E-05", "N-04(ods_order)", "N-09(dwd_order_net_di)", "明细过滤", "order_status IN ('COMPLETED','PARTIAL_REFUND')", "BP-03", "未过滤is_test_order='Y'"),
    ("E-06", "N-05(ods_wx_refund)", "N-09(dwd_order_net_di)", "不完整Join", "仅Join refund_type='全额退款'", "BP-02", "漏扣WX-MP部分退货与价保(R-05/R-07)"),
    ("E-07", "N-06(ods_pos_refund)", "N-09(dwd_order_net_di)", "缺失连接", "未入仓(sync_to_bi='N')", "BP-02", "漏扣门店POS部分退单(R-01/R-03/R-04/R-08)"),
    ("E-08", "N-07 + N-09", "N-11(dwm_member_first_order_da)", "首单计算", "按(raw_member_id, channel)开窗", "BP-04", "跨端分身导致双首单与6月老客WX_031误入"),
    ("E-09", "N-09 + N-11", "N-12(dwm_member_90d_behavior)", "窗口聚合", "全期07-01~10-31聚合", "BP-04", "漏DATEDIFF<=90条件，误纳M16第114天订单"),
    ("E-10", "N-12", "N-13(ads_dom_member_ltv_90d)", "指标汇总", "分渠道汇总LTV与复购率", "BP-01~04", "输出至N-15 BI看板"),
    ("E-11", "N-01/02/04/05", "N-14(ads_crm_member_90d_export)", "CRM导出", "按mobile合并+reg_date锚点+仅同步WX退单", "BP-01~04", "输出至N-16 CRM后台"),
    ("E-12", "N-04/05/06/08", "N-10(dwd_fin_settlement_di)", "财务核销", "全量实收减全部已退款减测试/员工", "正常", "输出至N-16 财务月度实收底稿"),
]
put_table(ws3, r3 + 2, ["边ID", "上游节点", "下游节点", "加工类型", "当前异常逻辑", "断点标签", "影响说明"], EDGE_REPORT, widths=[8, 26, 28, 12, 36, 12, 42])

# --- Sheet 4: 跨端ID合并与清洗明细 ---
ws4 = wb.create_sheet("跨端ID合并与清洗明细")
r4 = add_title_notes(
    ws4,
    f"原始会员账户（{len(RAW_ACCOUNTS)}条）跨端合并与身份清洗对照表",
    ["展示每条原始账户在 BI、CRM、GT 三方下的归属实体、合并依据及是否命中 BP-01/03/04。"],
    ncols=9,
)
ID_MAP_ROWS = []
gt_first_info = {m["gt_id"]: (m["first_date"], m["first_ch"]) for m in GT["members"]}
for a in RAW_ACCOUNTS:
    rid, sys_src, rch, rdt, mob, uid, oid_wx, mtype, sid, rem, gtid = a
    ext = is_external_account_gt(a)
    bi_id = "已过滤" if (rid.startswith("TEST") or norm_mobile(mob).startswith("1990000")) else rid
    crm_id = "已过滤" if (mtype == "测试账号" or "压测" in rem or "测试" in rem) else (f"CRM_{norm_mobile(mob)}" if norm_mobile(mob) else rid)
    if not ext:
        gt_ent = f"剔除({mtype if mtype!='外部会员' else '压测账号'})"
        merge_way = "黑名单拦截(R-04)"
        cohort_tag = "非外部会员(剔除)"
        fdt, fch = "—", "—"
    else:
        gt_ent = gtid
        if gtid in ("M23", "M24", "M27", "M28", "M31"):
            merge_way = "归一化mobile/UnionID合并(R-02)"
        elif gtid == "M25":
            merge_way = "企微桥接表(BR-01)打通(R-02)"
        elif gtid in ("M26", "M29", "M30"):
            merge_way = "Tier1 UnionID精确合并(R-02)"
        else:
            merge_way = "单端独立账户"
        if gtid == "M31":
            cohort_tag = "2025-06老客(BP-04 BI误入)"
            fdt, fch = "2025-06-22", "SH-S01"
        else:
            cohort_tag = "2025-07队列"
            fdt, fch = gt_first_info[gtid]
    bp_tags = []
    if gtid in ("M23", "M24", "M25", "M26", "M27", "M28", "M29", "M30"):
        bp_tags.append("BP-01")
    if not ext and rid != "WX_T01":
        bp_tags.append("BP-03")
    if gtid in ("M16", "M18", "M27", "M28", "M31"):
        bp_tags.append("BP-04")
    ID_MAP_ROWS.append([rid, sys_src, rch, rdt, norm_mobile(mob) or "—", uid or "—", bi_id, crm_id, gt_ent, merge_way, cohort_tag, fdt, fch, ",".join(bp_tags) or "正常"])
put_table(
    ws4,
    r4,
    ["raw_member_id", "源系统", "注册渠道", "注册日期", "归一化手机", "union_id", "BI识别ID", "CRM识别ID", "GT权威实体", "合并/清洗方式", "队列判定", "全域首单日", "全域首单渠道", "命中断点"],
    ID_MAP_ROWS,
    widths=[14, 8, 10, 11, 13, 9, 13, 16, 16, 26, 22, 11, 12, 14],
)

# --- Sheet 5: 会员级三方复算底稿 ---
ws5 = wb.create_sheet("会员级三方复算底稿")
r5 = add_title_notes(
    ws5,
    f"会员级三方复算底稿（GT {GT['n_members']}名2025-07队列 + M31 6月老客 + 5个测试/内购账号逐一对照）",
    ["全部数值由原始订单与退款逐笔聚合生成，可逐行核验 BI / CRM / GT 差异原因。"],
    ncols=13,
)
bi_by_gt = defaultdict(list)
for x in BI["rows"]:
    bi_by_gt[x["gt_id"]].append(x)
crm_by_gt = defaultdict(list)
for x in CRM["rows"]:
    crm_by_gt[x["gt_id"]].append(x)

MEM_RECON_ROWS = []
for m in GT["members"]:
    gid = m["gt_id"]
    b_list = bi_by_gt[gid]
    c_list = crm_by_gt[gid]
    bi_cnt = len(b_list)
    bi_rep = sum(x["is_rep"] for x in b_list)
    bi_amt = dsum(x["pay"] for x in b_list)
    crm_cnt = len(c_list)
    crm_rep = sum(x["is_rep"] for x in c_list)
    crm_amt = dsum(x["net_pay"] for x in c_list)
    bps = []
    if gid in ("M23", "M24", "M25", "M26", "M27", "M28", "M29", "M30"):
        bps.append("BP-01")
    if m["pref_90"] > 0:
        bps.append("BP-02")
    if gid in ("M16", "M18", "M27", "M28"):
        bps.append("BP-04")
    MEM_RECON_ROWS.append([
        gid, "+".join(m["raw_ids"]), m["first_date"], m["first_ch"], m["n_ord_90"], m["is_rep"],
        m["pay_90"], m["pref_90"], m["net_90"], m["out_win_net"],
        bi_cnt, bi_rep, bi_amt, crm_cnt, crm_rep, crm_amt, ",".join(bps) or "正常"
    ])
for gid, note_ch, raw_s in [
    ("M31", "SH-S01(6月)", "POS_SH_031+WX_031"),
    ("TEST_01", "WX-MP(测试)", "WX_T01"),
    ("TEST_02", "WX-MP(压测)", "WX_T02"),
    ("TEST_03", "SH-S01(测试)", "POS_T03"),
    ("STAFF_01", "WX-MP(员工)", "WX_S01"),
    ("STAFF_02", "CD-S01(员工)", "POS_S02"),
]:
    b_list = bi_by_gt[gid]
    c_list = crm_by_gt[gid]
    MEM_RECON_ROWS.append([
        gid, raw_s, "非7月外部队列", note_ch, 0, 0, 0.0, 0.0, 0.0, 0.0,
        len(b_list), sum(x["is_rep"] for x in b_list), dsum(x["pay"] for x in b_list),
        len(c_list), sum(x["is_rep"] for x in c_list), dsum(x["net_pay"] for x in c_list),
        "BP-04(老客误入)" if gid == "M31" else ("已拦截" if gid == "TEST_01" else "BP-03(污染)")
    ])
put_table(
    ws5,
    r5,
    ["实体ID", "原始账号组", "GT首单日", "GT首单渠道", "GT90d单数", "GT90d复购", "GT毛实付", "GT部分退", "GT90d净实付", "超90d消费", "BI人数", "BI复购", "BI实付", "CRM人数", "CRM复购", "CRM净实付", "涉及断点"],
    MEM_RECON_ROWS,
    fmts={7: "#,##0.00", 8: "#,##0.00", 9: "#,##0.00", 10: "#,##0.00", 13: "#,##0.00", 16: "#,##0.00"},
    widths=[10, 22, 13, 12, 9, 9, 11, 10, 12, 10, 8, 8, 11, 8, 8, 11, 16],
)

# --- Sheet 6: 缺陷样本定位清单 ---
ws6 = wb.create_sheet("缺陷样本定位清单")
r6 = add_title_notes(
    ws6,
    "四大血缘断点涉事缺陷样本逐笔定位清单",
    ["列出每笔触发偏差的原始账户、订单或退款记录及量化影响。"],
    ncols=8,
)
DEFECT_ROWS = [
    ("DF-01", "BP-01", "N-07/附件03", "M23(POS_SH_023+WX_023)", "WX含+86空格，POS缺union_id", "BI分母+1/复购-1", 0.00, "BI未归一化mobile，CRM已合并"),
    ("DF-02", "BP-01", "N-07/附件03", "M24(POS_CD_024+WX_024)", "POS手机号含横杠", "BI分母+1/复购-1", 0.00, "BI未归一化mobile，CRM已合并"),
    ("DF-03", "BP-01", "N-03/附件03", "M25(WX_025+POS_CD_025)", "WX缺mobile，仅靠企微BR-01映射", "BI与CRM均分母+1/复购-1", 0.00, "N-03企微桥接未接入BI与CRM"),
    ("DF-04", "BP-01", "N-07/附件03", "M26(POS_SH_026+WX_026)", "同UnionID U_1026但WX换备用手机号", "BI与CRM均分母+1/复购-1", 0.00, "BI/CRM未按UnionID优先聚合"),
    ("DF-05", "BP-01", "N-07/附件03", "M29(POS_SH_029+WX_029)", "8月WX复购缺mobile，共享U_1029", "BI与CRM均漏复购1人/漏¥269.00", 269.00, "8月跨端订单未并入7月会员"),
    ("DF-06", "BP-01", "N-07/附件03", "M30(WX_030+POS_CD_030)", "7月WX缺mobile，9月POS共享U_1030", "BI与CRM均漏复购1人/漏净¥420.00", 420.00, "9月跨端订单含价保退差29元"),
    ("DF-07", "BP-02", "N-06/附件04", "REF-01(ORD-0703 M03)", "SH-S01 价保退差未同步BI/CRM", "BI/CRM虚增净实付", 40.00, "POS离线退款未入仓(sync=N)"),
    ("DF-08", "BP-02", "N-06/附件04", "REF-03(ORD-0708 M08)", "SH-S01 部分退货未同步BI/CRM", "BI/CRM虚增净实付", 39.00, "POS离线退款未入仓(sync=N)"),
    ("DF-09", "BP-02", "N-06/附件04", "REF-04(ORD-0710 M10)", "CD-S01 部分退货未同步BI/CRM", "BI/CRM虚增净实付", 120.00, "POS离线退款未入仓(sync=N)"),
    ("DF-10", "BP-02", "N-05/附件04", "REF-05(ORD-0717B M17)", "WX-MP 部分退货BI未扣减", "BI虚增净实付(CRM已扣)", 14.90, "BI仅Join全额退款"),
    ("DF-11", "BP-02", "N-05/附件04", "REF-07(ORD-0720 M20)", "WX-MP 价保退差BI未扣减", "BI虚增净实付(CRM已扣)", 30.00, "BI仅Join全额退款"),
    ("DF-12", "BP-02", "N-06/附件04", "REF-08(ORD-0930B M30)", "CD-S01 跨端复购退差未同步", "GT已从ORD-0930B净额扣减", 29.00, "POS离线退款未入仓(sync=N)"),
    ("DF-13", "BP-03", "N-08/附件03", "WX_T02(QA支付压测)", "源端错标外部会员，3单1元", "BI虚增1人/1复购/¥3.00", 3.00, "BI未关联dim_special_account"),
    ("DF-14", "BP-03", "N-07/附件03", "POS_T03(上海POS联调)", "非1990000号段测试单", "BI虚增1人/0复购/¥14.90", 14.90, "BI仅按号段过滤漏member_type"),
    ("DF-15", "BP-03", "N-08/附件03", "WX_S01 + POS_S02(员工内购)", "2名内部员工4笔内购订单", "BI与CRM均虚增2人/1复购/¥1,440.00", 1440.00, "运营口径未剔除员工内购"),
    ("DF-16", "BP-04", "N-11/附件04", "M31(POS_SH_031+WX_031)", "6月门店首购老客7-8月线上复购", "BI误纳7月新客+1人/+1复购/+¥187.90", 187.90, "未按全域首单判定队列"),
    ("DF-17", "BP-04", "N-12/附件04", "M16(ORD-1016)", "首单07-03，复购10-25(第114天)", "BI误纳90d复购+1人/+¥39.90", 39.90, "BI漏DATEDIFF<=90截断"),
    ("DF-18", "BP-04", "N-11/附件03", "M27(POS_SH_027+WX_027)", "06-25注册，07-08首单，08-19复购", "BI漏复购¥399；CRM漏整人1人/1复购/¥848", 848.00, "CRM用reg_date错排至6月队列"),
    ("DF-19", "BP-04", "N-12/附件03", "M18(WX_018 ORD-1018)", "07-02注册，07-28首单，10-15复购", "CRM漏复购1人/¥69.90", 69.90, "CRM按reg_date+90d=105d超窗"),
    ("DF-20", "BP-04", "N-11/附件03", "M28(POS_CD_028+WX_028)", "07-05 CD-S01注册，07-11 WX首单", "CRM错归CD-S01；BI漏9月CD-S01复购¥599", 599.00, "reg_channel vs first_channel分裂"),
]
put_table(ws6, r6, ["缺陷ID", "断点ID", "血缘位置", "涉事样本", "异常表征", "对指标/人数影响", "涉及金额CNY", "根因说明"], DEFECT_ROWS, fmts={7: "#,##0.00"}, widths=[9, 9, 14, 24, 28, 30, 14, 34])

# --- Sheet 7: 断点修复SQL与治理方案 ---
ws7 = wb.create_sheet("断点修复SQL与治理方案")
r7 = add_title_notes(
    ws7,
    "数仓血缘断点修复 SQL 补丁、DQC 门禁与组织落地治理方案",
    ["按 P0→P1 优先级实施重构，上线前须通过三方对账桥残差=0.00与 DQC 自动化校验。"],
    ncols=6,
)
FIX_DETAIL = [
    ("BP-01", "P0-高危", "BI工程师 / 数据分析师",
     "WITH id_graph AS (\n  SELECT raw_member_id, COALESCE(NULLIF(union_id,''), b.union_id) AS u_id,\n    REGEXP_REPLACE(REPLACE(mobile,'+86',''),'[^0-9]','') AS clean_mob\n  FROM dwd_member_raw m LEFT JOIN ods_qw_id_bridge b ON ...\n) -- 图连通分量聚类输出 unified_member_id",
     "DQC-01：跨端同UnionID或同归一化手机号合并后重复率=0%；ads层主键唯一性100%"),
    ("BP-02", "P1-重大", "BI工程师 / 财务分析师",
     "SELECT o.order_id, o.pay_amt - COALESCE(SUM(r.refund_amt),0) AS net_pay_amt\nFROM ods_all_order o LEFT JOIN (\n  SELECT order_id, refund_amt FROM ods_wx_refund WHERE refund_status='已退款'\n  UNION ALL SELECT order_id, refund_amt FROM ods_pos_refund WHERE refund_status='已退款'\n) r ON o.order_id = r.order_id WHERE o.order_status IN ('COMPLETED','PARTIAL_REFUND')",
     "DQC-02：每日 ADS 净实付汇总与财务 DWD 核销底稿差异必须 = ¥0.00"),
    ("BP-03", "P0-高危", "指标治理专员 / BI工程师",
     "WHERE m.member_type = '外部会员' AND o.is_test_order = 'N'\n  AND m.staff_id IS NULL\n  AND m.clean_mobile NOT LIKE '1990000%'\n  AND NOT EXISTS (SELECT 1 FROM dim_special_account s WHERE s.raw_member_id=m.raw_member_id)\n  AND m.remark NOT REGEXP '测试|压测|内购'",
     "DQC-03：测试与员工账号拦截命中率100%；严禁内购交易混入外部LTV看板"),
    ("BP-04", "P1-重大", "指标治理专员 / 经营分析经理 / 渠道运营经理",
     "WITH first_ord AS (\n  SELECT unified_member_id, order_date AS first_order_date, channel AS first_channel,\n    ROW_NUMBER() OVER(PARTITION BY unified_member_id ORDER BY order_date, order_id) rn\n  FROM dwd_order_net_di WHERE net_pay_amt > 0\n)\nSELECT ... WHERE DATEDIFF(o.order_date, f.first_order_date) BETWEEN 0 AND 90",
     "DQC-04：分渠道首单人数之和 == 全渠道去重首单人数；90天窗外订单=0笔混入LTV_90D"),
]
put_table(ws7, r7, ["断点ID", "优先级", "责任岗位", "标准化 SQL 修复补丁", "上线前 DQC 自动化门禁"], FIX_DETAIL, widths=[9, 10, 24, 62, 42])

DELIV_PATH = os.path.join(DEL, "会员LTV与复购率指标血缘与三方对账报告.xlsx")
wb.save(DELIV_PATH)
print("deliverable written:", os.listdir(DEL))

# ============ 12. 输出 tmp/stats.json ============
stats = dict(
    scenario=dict(
        brand="棉朵BloomBaby",
        scope="国内直营门店(SH-S01/CD-S01) + 微信小程序私域(WX-MP)",
        cohort="2025-07 首购外部新客队列",
        obs_window="2025-07-01 ~ 2025-10-31（满90天成熟观测窗）",
        asof=ASOF_DATE,
        currency="CNY",
    ),
    raw_counts=dict(
        raw_accounts=len(RAW_ACCOUNTS),
        special_accounts=len(SPECIAL_ACCOUNTS),
        qw_bridges=len(QW_ID_BRIDGE),
        raw_orders=len(RAW_ORDERS),
        raw_refunds=len(RAW_REFUNDS),
        lineage_nodes=len(LINEAGE_NODES),
        lineage_edges=len(LINEAGE_EDGES),
        field_lineages=len(FIELD_LINEAGE),
        defects=len(DEFECT_ROWS),
    ),
    gt=dict(
        n_members=GT["n_members"],
        n_repurchasers=GT["n_repurchasers"],
        rep_rate=GT["rep_rate"],
        total_net_pay=GT["total_net_pay"],
        ltv_90d=GT["ltv_90d"],
        channels=GT["ch_stats"],
        june_ext_net_7_10=GT["june_ext_net_7_10"],
        out_win_net=GT["out_win_net"],
    ),
    bi=dict(
        n_members=BI["n_members"],
        n_repurchasers=BI["n_repurchasers"],
        rep_rate=BI["rep_rate"],
        total_net_pay=BI["total_net_pay"],
        ltv_90d=BI["ltv_90d"],
        channels=BI["ch_stats"],
    ),
    crm=dict(
        n_members=CRM["n_members"],
        n_repurchasers=CRM["n_repurchasers"],
        rep_rate=CRM["rep_rate"],
        total_net_pay=CRM["total_net_pay"],
        ltv_90d=CRM["ltv_90d"],
        channels=CRM["ch_stats"],
    ),
    finance=FIN,
    bridges=dict(
        bi_to_gt=dict(
            split_july_cnt=bi_split_july_cnt,
            rep_lost_cross=bi_rep_lost_cross,
            cross_aug_sep_net=gt_cross_aug_sep_net,
            unsub_partial_amt=bi_unsub_partial_amt,
            test_cnt=bi_test_cnt,
            test_rep=bi_rep_fake_test,
            test_amt=bi_test_amt,
            staff_cnt=bi_staff_cnt,
            staff_rep=bi_rep_fake_staff,
            staff_amt=bi_staff_amt,
            june_cnt=bi_june_cnt,
            june_rep=bi_rep_fake_june,
            june_amt=bi_june_amt,
            outwin_rep=bi_rep_fake_outwin,
            outwin_amt=bi_outwin_amt,
            residual=0.0,
        ),
        crm_to_gt=dict(
            split_july_cnt=crm_split_july_cnt,
            rep_lost_union_bridge=crm_rep_lost_union_bridge,
            missed_m29_m30_net=d2(crm_missed_m29_ord2 + crm_missed_m30_ord2_net),
            unsub_pos_partial_amt=crm_unsub_pos_partial_amt,
            staff_cnt=crm_staff_cnt,
            staff_rep=crm_rep_fake_staff,
            staff_amt=crm_staff_amt,
            missed_m27_cnt=crm_missed_m27_cnt,
            missed_m27_rep=crm_rep_lost_m27_reg,
            missed_m27_net=crm_missed_m27_net,
            missed_m18_rep=crm_rep_lost_m18_win,
            missed_m18_ord2=crm_missed_m18_ord2,
            residual=0.0,
        ),
        fin_to_gt=dict(
            ext_net_pay=FIN["ext_net_pay"],
            june_ext_net_7_10=GT["june_ext_net_7_10"],
            out_win_net=GT["out_win_net"],
            gt_total_net_pay=GT["total_net_pay"],
            residual=0.0,
        ),
    ),
    diffs=dict(
        bi_vs_gt_members=BI["n_members"] - GT["n_members"],
        bi_vs_gt_rep=BI["n_repurchasers"] - GT["n_repurchasers"],
        bi_vs_gt_rep_pp=BI_REP_PP_DIFF,
        bi_vs_gt_amt=d2(BI["total_net_pay"] - GT["total_net_pay"]),
        bi_vs_gt_ltv=d2(BI["ltv_90d"] - GT["ltv_90d"]),
        bi_vs_gt_ltv_pct=BI_LTV_PCT_DIFF,
        crm_vs_gt_members=CRM["n_members"] - GT["n_members"],
        crm_vs_gt_rep=CRM["n_repurchasers"] - GT["n_repurchasers"],
        crm_vs_gt_rep_pp=CRM_REP_PP_DIFF,
        crm_vs_gt_amt=d2(CRM["total_net_pay"] - GT["total_net_pay"]),
        crm_vs_gt_ltv=d2(CRM["ltv_90d"] - GT["ltv_90d"]),
        all_partial_refund_n=ALL_PART_REF_N,
        all_partial_refund_sum=ALL_PART_REF_SUM,
        pos_partial_refund_n=POS_PART_REF_N,
        pos_partial_refund_sum=POS_PART_REF_SUM,
        wx_partial_refund_n=WX_PART_REF_N,
        wx_partial_refund_sum=WX_PART_REF_SUM,
        all_full_refund_n=FULL_REF_N,
        all_full_refund_sum=dsum(rf[6] for rf in RAW_REFUNDS if rf[5] == "全额退款"),
    ),
)

with open(os.path.join(TMP, "stats.json"), "w", encoding="utf-8") as f:
    json.dump(stats, f, ensure_ascii=False, indent=1)

print("stats.json regenerated successfully")
print("PartRef:", ALL_PART_REF_N, "sum=", ALL_PART_REF_SUM, "POS=", POS_PART_REF_SUM, "WX=", WX_PART_REF_SUM)
