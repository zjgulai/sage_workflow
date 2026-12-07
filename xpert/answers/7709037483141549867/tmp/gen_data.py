#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
wave_41 T3 (tid=7709037483141549867) 数据生成与多源支付状态核验重算引擎
品牌：棉朵BloomBaby（北美 Shopify独立站 / Amazon US / TikTok Shop US）
窗口：黑五网一周 2025-11-24 ~ 2025-11-30，核验快照 2025-12-01 10:00 PST
币种：USD 主口径 + USD/CNY=7.10 折算备查
"""
import json
import os
import sys
from collections import Counter, defaultdict
from datetime import datetime, timedelta
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill

ROOT = os.path.abspath(os.path.join(os.path.dirname(__file__), "..", "..", ".."))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))
from xlsx_common import HDR_FILL, HDR_FONT, TITLE_FONT, WRAP, autowidth, pct, style_header, wrap_all, write_title

PKG_DIR = os.path.abspath(os.path.join(os.path.dirname(__file__), ".."))
ATT_DIR = os.path.join(PKG_DIR, "attachments")
DLV_DIR = os.path.join(PKG_DIR, "deliverables")
TMP_DIR = os.path.join(PKG_DIR, "tmp")

SNAPSHOT_STR = "2025-12-01 10:00"
SNAPSHOT_DT = datetime.strptime(SNAPSHOT_STR, "%Y-%m-%d %H:%M")
FX_USD_CNY = 7.10
TOLERANCE_USD = 0.50

# 棉朵BloomBaby 北美核心SKU目录 (SKU, 品名, 单价USD)
SKUS = {
    "BB-1000": ("轻便折叠婴儿车", 289.00),
    "CS-200": ("提篮式安全座椅", 219.00),
    "MB-300": ("新生儿安全提篮", 149.00),
    "CM-90": ("护脊婴儿床垫", 139.00),
    "FM-02": ("智能恒温辅食机", 119.00),
    "BS-4": ("有机棉床品四件套", 89.00),
    "NB-DB01": ("云柔纸尿裤箱装", 54.00),
    "TK-100": ("早教木质积木礼盒", 46.00),
    "SW-60": ("感统触觉球礼盒", 42.00),
    "BF-150": ("防胀气奶瓶套装", 38.00),
    "MP-60": ("防水隔尿垫2条装", 35.00),
    "BS-300": ("温和洗发沐浴露", 32.00),
    "FW-80": ("纯水湿巾6包装", 29.00),
    "SC-250": ("重力吸管杯", 24.00),
}

# 渠道×网关预授权有效期(小时)与Pending容忍窗口(小时) — 对应附件05 R-02
AUTH_TTL_HOURS = {
    ("Shopify独立站", "Stripe"): 168,
    ("Shopify独立站", "Shop Pay"): 168,
    ("Shopify独立站", "PayPal"): 72,
    ("Amazon US", "Stripe"): 168,
    ("Amazon US", "PayPal"): 168,
    ("Amazon US", "Shop Pay"): 168,
    ("TikTok Shop US", "Stripe"): 72,
    ("TikTok Shop US", "PayPal"): 72,
    ("TikTok Shop US", "Shop Pay"): 72,
}
PENDING_LIMIT_HOURS = {
    "Shopify独立站": 24,
    "Amazon US": 24,
    "TikTok Shop US": 12,
}

# 网关手续费率口径（用于生成真实网关流水手续费列）
FEE_RATES = {
    "Stripe": (0.029, 0.30),
    "PayPal": (0.0349, 0.49),
    "Shop Pay": (0.026, 0.30),
}


def r2(v):
    return round(float(v) + 1e-9 if v >= 0 else float(v) - 1e-9, 2)


def fmt_dt(dt):
    return dt.strftime("%Y-%m-%d %H:%M")


def calc_fee(gw, amt):
    rate, fixed = FEE_RATES[gw]
    return r2(amt * rate + fixed)


def build_raw_dataset():
    """构建 62 笔北美 B2C 订单的原始四源数据（OMS / 网关流水 / 渠道快照 / 退款拒付）"""
    # 每条种子定义原始业务事实，随后展开为 4 张独立原始表，最终核验引擎只读取 4 张原始表重算
    # 字段: (idx, order_dt, channel, vip, sku, qty, disc, gw, scenario_tag)
    seeds = [
        # --- 1. 拒付争议 (3笔: 2 P0 + 1 P1) ---
        (1, "2025-11-24 09:15", "Shopify独立站", "普通", "BB-1000", 1, 0.00, "Stripe", "cb_p0_amt"),
        (2, "2025-11-25 14:20", "Amazon US", "普通", "FM-02", 1, 0.00, "PayPal", "cb_p0_ddl"),
        (3, "2025-11-26 11:05", "TikTok Shop US", "普通", "BS-4", 1, 0.00, "Stripe", "cb_p1"),

        # --- 2. 重复扣款 (4笔: 2 P0 + 2 P1) ---
        (4, "2025-11-28 00:18", "Shopify独立站", "普通", "CS-200", 1, 0.00, "Stripe", "dup_p0_amt"),
        (5, "2025-11-28 08:42", "Shopify独立站", "VIP", "BS-4", 1, 0.00, "Shop Pay", "dup_p0_vip"),
        (6, "2025-11-28 15:30", "Amazon US", "普通", "NB-DB01", 2, 8.00, "PayPal", "dup_p1_a"),
        (7, "2025-11-29 10:12", "TikTok Shop US", "普通", "TK-100", 2, 0.00, "Shop Pay", "dup_p1_b"),

        # --- 3. 退款冲突 (5笔: 2 P0 货款两空 + 3 P1) ---
        (8, "2025-11-24 18:40", "Shopify独立站", "VIP", "BB-1000", 1, 20.00, "PayPal", "ref_p0_shipped_a"),
        (9, "2025-11-25 16:10", "Amazon US", "普通", "MB-300", 1, 0.00, "Stripe", "ref_p0_shipped_b"),
        (10, "2025-11-27 13:25", "Shopify独立站", "普通", "CM-90", 1, 0.00, "Shop Pay", "ref_p1_full_unsync"),
        (11, "2025-11-28 11:50", "TikTok Shop US", "VIP", "FM-02", 1, 0.00, "PayPal", "ref_p1_partial_unsync"),
        (12, "2025-11-27 20:15", "Shopify独立站", "普通", "BS-4", 1, 0.00, "Stripe", "ref_p1_failed_rev"),

        # --- 4. 无流水虚标已付 (3笔: 2 P0 + 1 P1) ---
        (13, "2025-11-26 09:30", "Amazon US", "普通", "CM-90", 1, 0.00, "Stripe", "nogw_p0_shipped"),
        (14, "2025-11-28 19:05", "Shopify独立站", "VIP", "CS-200", 1, 0.00, "PayPal", "nogw_p0_amt"),
        (15, "2025-11-29 14:40", "TikTok Shop US", "普通", "NB-DB01", 2, 0.00, "Shop Pay", "nogw_p1"),

        # --- 5. 预授权过期 (4笔: 2 P1 + 2 P2) ---
        (16, "2025-11-24 08:00", "Shopify独立站", "普通", "MB-300", 1, 0.00, "Stripe", "auth_p1_amt"),
        (17, "2025-11-27 15:00", "Shopify独立站", "VIP", "BS-4", 1, 0.00, "PayPal", "auth_p1_vip_72h"),
        (18, "2025-11-28 06:30", "TikTok Shop US", "普通", "BF-150", 2, 0.00, "Shop Pay", "auth_p2_tt_72h"),
        (19, "2025-11-24 07:45", "Amazon US", "普通", "TK-100", 1, 0.00, "Stripe", "auth_p2_amz_168h"),

        # --- 6. 金额偏差 (3笔: 1 P1 + 2 P2) ---
        (20, "2025-11-28 09:20", "Shopify独立站", "普通", "CS-200", 1, 0.00, "Stripe", "diff_p1_short"),
        (21, "2025-11-28 16:45", "Amazon US", "普通", "BS-4", 1, 0.00, "PayPal", "diff_p2_short"),
        (22, "2025-11-29 12:10", "TikTok Shop US", "普通", "NB-DB01", 1, 0.00, "Shop Pay", "diff_p2_over"),

        # --- 7. 状态不同步/支付挂起 (4笔: 2 P1 + 2 P2) ---
        (23, "2025-11-28 21:00", "Shopify独立站", "VIP", "FM-02", 1, 0.00, "Shop Pay", "sync_p1_paid_unsync_a"),
        (24, "2025-11-29 08:30", "TikTok Shop US", "普通", "CM-90", 1, 0.00, "Stripe", "sync_p1_paid_unsync_b"),
        (25, "2025-11-29 22:00", "Amazon US", "普通", "BF-150", 2, 0.00, "PayPal", "sync_p2_amz_pend24"),
        (26, "2025-11-30 18:30", "TikTok Shop US", "普通", "FW-80", 2, 0.00, "PayPal", "sync_p2_tt_pend12"),

        # --- 8. 正常边界案例 (9笔: 重试成功3 + 尾差容忍2 + 正常退款一致2 + 正常预授权未到期2) ---
        (27, "2025-11-28 00:45", "Shopify独立站", "VIP", "BB-1000", 1, 10.00, "Stripe", "norm_retry_a"),
        (28, "2025-11-28 13:15", "Amazon US", "普通", "CS-200", 1, 0.00, "PayPal", "norm_retry_b"),
        (29, "2025-11-29 19:20", "TikTok Shop US", "普通", "FM-02", 1, 0.00, "Shop Pay", "norm_retry_c"),
        (30, "2025-11-27 11:30", "Shopify独立站", "普通", "MB-300", 1, 0.00, "Stripe", "norm_tol_over"),
        (31, "2025-11-28 17:50", "Amazon US", "普通", "CM-90", 1, 0.00, "PayPal", "norm_tol_under"),
        (32, "2025-11-25 10:00", "Shopify独立站", "普通", "BS-4", 1, 0.00, "Shop Pay", "norm_ref_aligned_a"),
        (33, "2025-11-26 15:40", "Amazon US", "VIP", "NB-DB01", 2, 0.00, "Stripe", "norm_ref_aligned_b"),
        (34, "2025-11-29 16:00", "Shopify独立站", "普通", "CS-200", 1, 0.00, "Stripe", "norm_auth_valid_a"),
        (35, "2025-11-30 14:00", "TikTok Shop US", "普通", "TK-100", 1, 0.00, "PayPal", "norm_auth_valid_b"),

        # --- 9. 标准正常已付订单 (27笔, 凑足 62 笔, 渠道与网关均衡分布) ---
        (36, "2025-11-24 10:20", "Shopify独立站", "VIP", "BB-1000", 1, 15.00, "Shop Pay", "norm_std"),
        (37, "2025-11-24 13:45", "Shopify独立站", "普通", "NB-DB01", 3, 12.00, "Stripe", "norm_std"),
        (38, "2025-11-24 19:10", "Amazon US", "普通", "BF-150", 2, 0.00, "Stripe", "norm_std"),
        (39, "2025-11-25 08:30", "TikTok Shop US", "普通", "FW-80", 3, 5.00, "PayPal", "norm_std"),
        (40, "2025-11-25 11:55", "Shopify独立站", "普通", "SW-60", 2, 0.00, "PayPal", "norm_std"),
        (41, "2025-11-25 17:20", "Amazon US", "VIP", "BB-1000", 1, 0.00, "Stripe", "norm_std"),
        (42, "2025-11-26 07:50", "TikTok Shop US", "普通", "SC-250", 3, 0.00, "Shop Pay", "norm_std"),
        (43, "2025-11-26 12:15", "Shopify独立站", "普通", "BS-300", 2, 0.00, "Shop Pay", "norm_std"),
        (44, "2025-11-26 18:05", "Amazon US", "普通", "MP-60", 2, 0.00, "PayPal", "norm_std"),
        (45, "2025-11-27 09:40", "Shopify独立站", "VIP", "CM-90", 1, 10.00, "Stripe", "norm_std"),
        (46, "2025-11-27 14:30", "TikTok Shop US", "普通", "BS-4", 1, 0.00, "Stripe", "norm_std"),
        (47, "2025-11-27 21:15", "Amazon US", "普通", "FM-02", 1, 0.00, "PayPal", "norm_std"),
        (48, "2025-11-28 01:05", "Shopify独立站", "VIP", "BB-1000", 2, 30.00, "Stripe", "norm_std"),
        (49, "2025-11-28 05:40", "Shopify独立站", "普通", "MB-300", 1, 0.00, "Shop Pay", "norm_std"),
        (50, "2025-11-28 10:25", "Amazon US", "普通", "NB-DB01", 2, 0.00, "Stripe", "norm_std"),
        (51, "2025-11-28 14:55", "TikTok Shop US", "VIP", "CS-200", 1, 15.00, "PayPal", "norm_std"),
        (52, "2025-11-28 20:30", "Shopify独立站", "普通", "TK-100", 2, 0.00, "PayPal", "norm_std"),
        (53, "2025-11-29 07:15", "Amazon US", "普通", "BS-300", 3, 6.00, "Stripe", "norm_std"),
        (54, "2025-11-29 11:40", "TikTok Shop US", "普通", "BF-150", 2, 0.00, "Shop Pay", "norm_std"),
        (55, "2025-11-29 15:25", "Shopify独立站", "普通", "FM-02", 1, 0.00, "Shop Pay", "norm_std"),
        (56, "2025-11-29 20:50", "Amazon US", "VIP", "MB-300", 1, 0.00, "PayPal", "norm_std"),
        (57, "2025-11-30 06:10", "Shopify独立站", "普通", "MP-60", 2, 0.00, "Stripe", "norm_std"),
        (58, "2025-11-30 09:35", "TikTok Shop US", "普通", "SW-60", 2, 0.00, "Stripe", "norm_std"),
        (59, "2025-11-30 11:20", "Amazon US", "普通", "FW-80", 2, 0.00, "Stripe", "norm_std"),
        (60, "2025-11-30 15:45", "Shopify独立站", "VIP", "CS-200", 1, 10.00, "Shop Pay", "norm_std"),
        (61, "2025-11-30 19:00", "TikTok Shop US", "普通", "NB-DB01", 1, 0.00, "Shop Pay", "norm_std"),
        (62, "2025-11-30 21:30", "Shopify独立站", "普通", "SC-250", 2, 0.00, "PayPal", "norm_std"),
    ]
    assert len(seeds) == 62

    oms_rows = []
    gw_rows = []
    ch_rows = []
    ref_rows = []

    gw_seq = 1001
    ref_seq = 1

    def next_gw_id(gw):
        nonlocal gw_seq
        prefix = {"Stripe": "ch_3QBF", "PayPal": "PP-9BF", "Shop Pay": "SP-7BF"}[gw]
        gid = f"{prefix}{gw_seq}"
        gw_seq += 1
        return gid

    def next_ref_id(rtype):
        nonlocal ref_seq
        prefix = "CB-25" if rtype == "Chargeback" else "RF-25"
        rid = f"{prefix}{ref_seq:03d}"
        ref_seq += 1
        return rid

    for idx, dt_str, ch, vip, sku, qty, disc, gw, tag in seeds:
        oid = f"ORD-BF-{2500 + idx}"
        cid = f"CUST-US-{4100 + idx}"
        ch_oid = (
            f"SHP-{88000 + idx}" if ch == "Shopify独立站"
            else (f"AMZ-114-{720000 + idx}" if ch == "Amazon US" else f"TTS-576{9000 + idx}")
        )
        sku_name, unit_p = SKUS[sku]
        order_amt = r2(unit_p * qty - disc)
        odt = datetime.strptime(dt_str, "%Y-%m-%d %H:%M")
        ttl_h = AUTH_TTL_HOURS[(ch, gw)]

        # 默认值（标准正常已付订单）
        oms_pay = "已支付"
        oms_ful = "已发货" if odt <= datetime(2025, 11, 29, 12, 0) else "待发货"
        oms_note = "黑五网一常规订单"
        ch_pay = "Paid"
        ch_amt = order_amt
        ch_settle = "Settled" if odt <= datetime(2025, 11, 27, 23, 59) else "In_Transit"
        ch_risk = "None"

        primary_gid = ""

        if tag == "cb_p0_amt":
            # 拒付争议 P0: 金额 $289 >= $150, 举证截止 2025-12-06
            gid = next_gw_id(gw)
            primary_gid = gid
            gw_rows.append([gid, oid, gw, "Charge", "disputed", order_amt, calc_fee(gw, order_amt), fmt_dt(odt + timedelta(minutes=2)), "-", f"IDEM-{oid}-1", "发卡行发起未授权拒付"])
            ch_pay, ch_settle, ch_risk = "Chargeback_Open", "On_Hold", "High"
            oms_ful = "已发货"
            oms_note = "客户签收后发卡行发起拒付"
            ref_rows.append([next_ref_id("Chargeback"), oid, "Chargeback", "发卡行", order_amt, "Open", "2025-11-30 16:00", "2025-12-06 23:59", "Fraudulent/Unrecognized", "金额≥$150高额拒付"])

        elif tag == "cb_p0_ddl":
            # 拒付争议 P0: 金额 $119 < $150，但举证截止 2025-12-03 18:00 (距快照 56h <= 72h!)
            gid = next_gw_id(gw)
            primary_gid = gid
            gw_rows.append([gid, oid, gw, "Charge", "disputed", order_amt, calc_fee(gw, order_amt), fmt_dt(odt + timedelta(minutes=3)), "-", f"IDEM-{oid}-1", "PayPal争议冻结"])
            ch_pay, ch_settle, ch_risk = "Chargeback_Open", "On_Hold", "High"
            oms_ful = "已发货"
            oms_note = "买方声称未收到货发起争议"
            ref_rows.append([next_ref_id("Chargeback"), oid, "Chargeback", "发卡行", order_amt, "Open", "2025-11-29 18:00", "2025-12-03 18:00", "Item_Not_Received", "距举证截止56h≤72h紧急"])

        elif tag == "cb_p1":
            # 拒付争议 P1: 金额 $89 < $150，举证截止 2025-12-08 23:59 (>72h)
            gid = next_gw_id(gw)
            primary_gid = gid
            gw_rows.append([gid, oid, gw, "Charge", "disputed", order_amt, calc_fee(gw, order_amt), fmt_dt(odt + timedelta(minutes=1)), "-", f"IDEM-{oid}-1", "商品描述争议"])
            ch_pay, ch_settle, ch_risk = "Chargeback_Open", "On_Hold", "Medium"
            oms_ful = "已发货"
            oms_note = "买家发起品质争议"
            ref_rows.append([next_ref_id("Chargeback"), oid, "Chargeback", "发卡行", order_amt, "Open", "2025-11-30 09:00", "2025-12-08 23:59", "Product_Not_As_Described", "常规拒付待举证"])

        elif tag in ("dup_p0_amt", "dup_p0_vip", "dup_p1_a", "dup_p1_b"):
            # 重复扣款: 2 笔 succeeded 扣款
            g1 = next_gw_id(gw)
            g2 = next_gw_id(gw)
            primary_gid = g1
            gw_rows.append([g1, oid, gw, "Charge", "succeeded", order_amt, calc_fee(gw, order_amt), fmt_dt(odt + timedelta(minutes=1)), "-", f"IDEM-{oid}-1", "首次扣款成功"])
            gw_rows.append([g2, oid, gw, "Charge", "succeeded", order_amt, calc_fee(gw, order_amt), fmt_dt(odt + timedelta(minutes=3)), "-", f"IDEM-{oid}-2", "幂等键变化导致重复扣款"])
            oms_note = "黑五高峰前端重复提交"
            ch_risk = "Medium"

        elif tag in ("ref_p0_shipped_a", "ref_p0_shipped_b"):
            # 退款冲突 P0: 退款已 Completed，但 OMS 仍为 已支付 + 已发货（货款两空）
            gid = next_gw_id(gw)
            primary_gid = gid
            gw_rows.append([gid, oid, gw, "Charge", "succeeded", order_amt, calc_fee(gw, order_amt), fmt_dt(odt + timedelta(minutes=2)), "-", f"IDEM-{oid}-1", "原扣款成功"])
            ch_pay, ch_settle = "Refunded", "Settled"
            oms_pay, oms_ful = "已支付", "已发货"
            oms_note = "渠道侧已全额退款，OMS未同步仍已发货"
            ref_rows.append([next_ref_id("Refund"), oid, "Refund", "渠道", order_amt, "Completed", fmt_dt(odt + timedelta(hours=18)), "-", "Customer_Cancel", "退款已到账但WMS已出库"])

        elif tag == "ref_p1_full_unsync":
            # 退款冲突 P1: 全额退款 Completed，OMS 仍 已支付 但 待发货（未出库）
            gid = next_gw_id(gw)
            primary_gid = gid
            gw_rows.append([gid, oid, gw, "Charge", "succeeded", order_amt, calc_fee(gw, order_amt), fmt_dt(odt + timedelta(minutes=2)), "-", f"IDEM-{oid}-1", "原扣款成功"])
            ch_pay, ch_settle = "Refunded", "Settled"
            oms_pay, oms_ful = "已支付", "待发货"
            oms_note = "渠道侧已退款，OMS状态未同步(尚在待发货)"
            ref_rows.append([next_ref_id("Refund"), oid, "Refund", "渠道", order_amt, "Completed", fmt_dt(odt + timedelta(hours=12)), "-", "Customer_Cancel", "需拦截出库并同步OMS"])

        elif tag == "ref_p1_partial_unsync":
            # 退款冲突 P1: 部分退款 $30.00 已 Completed，OMS 仍全额 已支付 待发货
            gid = next_gw_id(gw)
            primary_gid = gid
            part_ref = 30.00
            gw_rows.append([gid, oid, gw, "Charge", "succeeded", order_amt, calc_fee(gw, order_amt), fmt_dt(odt + timedelta(minutes=2)), "-", f"IDEM-{oid}-1", "原扣款成功"])
            ch_pay, ch_settle = "Partially_Refunded", "In_Transit"
            oms_pay, oms_ful = "已支付", "待发货"
            oms_note = "渠道价保部分退款未回写OMS"
            ref_rows.append([next_ref_id("Refund"), oid, "Refund", "渠道", part_ref, "Completed", fmt_dt(odt + timedelta(hours=20)), "-", "Price_Adjustment", "黑五价保退差$30未同步OMS"])

        elif tag == "ref_p1_failed_rev":
            # 退款冲突 P1 (逆向): OMS 标记 已退款，但网关退款 Failed!
            gid = next_gw_id(gw)
            primary_gid = gid
            gw_rows.append([gid, oid, gw, "Charge", "succeeded", order_amt, calc_fee(gw, order_amt), fmt_dt(odt + timedelta(minutes=2)), "-", f"IDEM-{oid}-1", "原扣款成功"])
            ch_pay, ch_settle = "Paid", "Settled"
            oms_pay, oms_ful = "已退款", "已取消"
            oms_note = "OMS已置已退款，但网关退款指令失败"
            ref_rows.append([next_ref_id("Refund"), oid, "Refund", "网关", order_amt, "Failed", fmt_dt(odt + timedelta(hours=16)), "-", "Insufficient_Balance_or_Bank_Reject", "原路退款失败需重推"])

        elif tag in ("nogw_p0_shipped", "nogw_p0_amt", "nogw_p1"):
            # 无流水虚标已付: OMS/渠道显示已付，但网关无任何 succeeded 流水
            primary_gid = "MISSING_GW_TXN"
            oms_pay = "已支付"
            oms_ful = "已发货" if tag == "nogw_p0_shipped" else "待发货"
            ch_pay, ch_amt, ch_settle, ch_risk = "Paid", order_amt, "Unsettled", "High"
            oms_note = "网关侧查无实扣流水，疑似回调异常"
            if tag == "nogw_p1":
                # 有一笔 failed 流水但无 succeeded
                g_fail = next_gw_id(gw)
                primary_gid = g_fail
                gw_rows.append([g_fail, oid, gw, "Charge", "failed", 0.00, 0.00, fmt_dt(odt + timedelta(minutes=1)), "-", f"IDEM-{oid}-1", "发卡行拒付Declined但OMS误置已付"])

        elif tag in ("auth_p1_amt", "auth_p1_vip_72h", "auth_p2_tt_72h", "auth_p2_amz_168h"):
            # 预授权过期: authorized 且到期时间 < 2025-12-01 10:00 PST
            gid = next_gw_id(gw)
            primary_gid = gid
            exp_dt = odt + timedelta(hours=ttl_h)
            assert exp_dt < SNAPSHOT_DT, f"{oid} auth should be expired: {exp_dt}"
            gw_status = "expired" if tag in ("auth_p1_amt", "auth_p2_amz_168h") else "authorized"
            gw_rows.append([gid, oid, gw, "Auth", gw_status, 0.00, 0.00, fmt_dt(odt + timedelta(minutes=1)), fmt_dt(exp_dt), f"IDEM-{oid}-1", f"预授权{ttl_h}h窗口已过未捕获"])
            oms_pay, oms_ful = "预授权中", "待发货"
            ch_pay, ch_amt, ch_settle = "Authorized", 0.00, "Unsettled"
            oms_note = f"预授权超{ttl_h}h未Capture"

        elif tag in ("diff_p1_short", "diff_p2_short", "diff_p2_over"):
            # 金额偏差: |净实收 - 订单应收| > $0.50
            gid = next_gw_id(gw)
            primary_gid = gid
            delta = -25.00 if tag == "diff_p1_short" else (-6.50 if tag == "diff_p2_short" else 4.80)
            actual_amt = r2(order_amt + delta)
            gw_rows.append([gid, oid, gw, "Charge", "succeeded", actual_amt, calc_fee(gw, actual_amt), fmt_dt(odt + timedelta(minutes=2)), "-", f"IDEM-{oid}-1", f"实扣与应收偏差{delta:+.2f}USD"])
            ch_amt = actual_amt
            oms_note = "黑五优惠券/税费折算不一致"

        elif tag in ("sync_p1_paid_unsync_a", "sync_p1_paid_unsync_b"):
            # 状态不同步 P1: 网关已 succeeded >24h，但 OMS 仍 待支付 导致漏发
            gid = next_gw_id(gw)
            primary_gid = gid
            gw_rows.append([gid, oid, gw, "Charge", "succeeded", order_amt, calc_fee(gw, order_amt), fmt_dt(odt + timedelta(minutes=2)), "-", f"IDEM-{oid}-1", "网关已扣款但回调OMS超时"])
            oms_pay, oms_ful = "待支付", "待发货"
            ch_pay, ch_amt, ch_settle = "Paid", order_amt, "In_Transit"
            oms_note = "Webhook延迟未回写OMS，漏发超24h"

        elif tag in ("sync_p2_amz_pend24", "sync_p2_tt_pend12"):
            # 支付挂起 P2: Pending 超过渠道容忍窗口 (Amazon 24h / TikTok 12h)
            gid = next_gw_id(gw)
            primary_gid = gid
            gw_rows.append([gid, oid, gw, "Charge", "pending", 0.00, 0.00, fmt_dt(odt + timedelta(minutes=2)), "-", f"IDEM-{oid}-1", "网关支付校验持续Pending"])
            oms_pay, oms_ful = "待支付", "待发货"
            ch_pay, ch_amt, ch_settle = "Pending", 0.00, "Unsettled"
            oms_note = f"{ch} Pending超{PENDING_LIMIT_HOURS[ch]}h容忍窗"

        elif tag in ("norm_retry_a", "norm_retry_b", "norm_retry_c"):
            # 正常边界: 1笔 failed + 1笔 succeeded (正常重试成功，不可判重复扣款)
            g_fail = next_gw_id(gw)
            g_ok = next_gw_id(gw)
            primary_gid = g_ok
            gw_rows.append([g_fail, oid, gw, "Charge", "failed", 0.00, 0.00, fmt_dt(odt + timedelta(minutes=1)), "-", f"IDEM-{oid}-1", "首次3DS验证失败"])
            gw_rows.append([g_ok, oid, gw, "Charge", "succeeded", order_amt, calc_fee(gw, order_amt), fmt_dt(odt + timedelta(minutes=4)), "-", f"IDEM-{oid}-2", "换卡重试扣款成功"])
            oms_note = "首次失败后客户重试支付成功"

        elif tag in ("norm_tol_over", "norm_tol_under"):
            # 正常边界: 尾差在 ±$0.50 内放行
            gid = next_gw_id(gw)
            primary_gid = gid
            delta = 0.35 if tag == "norm_tol_over" else -0.40
            actual_amt = r2(order_amt + delta)
            gw_rows.append([gid, oid, gw, "Charge", "succeeded", actual_amt, calc_fee(gw, actual_amt), fmt_dt(odt + timedelta(minutes=2)), "-", f"IDEM-{oid}-1", f"州税尾差{delta:+.2f}USD(≤$0.50容差)"])
            ch_amt = actual_amt
            oms_note = "州税四舍五入尾差在容差内"

        elif tag in ("norm_ref_aligned_a", "norm_ref_aligned_b"):
            # 正常边界: 已全额退款且四源一致
            gid = next_gw_id(gw)
            primary_gid = gid
            gw_rows.append([gid, oid, gw, "Charge", "succeeded", order_amt, calc_fee(gw, order_amt), fmt_dt(odt + timedelta(minutes=2)), "-", f"IDEM-{oid}-1", "原扣款成功"])
            ch_pay, ch_amt, ch_settle = "Refunded", order_amt, "Settled"
            oms_pay, oms_ful = "已退款", "已取消"
            oms_note = "发货前客户取消，四源退款一致"
            ref_rows.append([next_ref_id("Refund"), oid, "Refund", "渠道", order_amt, "Completed", fmt_dt(odt + timedelta(hours=6)), "-", "Customer_Cancel", "正常取消全额退款已闭环"])

        elif tag in ("norm_auth_valid_a", "norm_auth_valid_b"):
            # 正常边界: 预授权未到期 (到期时间 > 2025-12-01 10:00 PST)
            gid = next_gw_id(gw)
            primary_gid = gid
            exp_dt = odt + timedelta(hours=ttl_h)
            assert exp_dt > SNAPSHOT_DT, f"{oid} auth should still be valid: {exp_dt}"
            gw_rows.append([gid, oid, gw, "Auth", "authorized", 0.00, 0.00, fmt_dt(odt + timedelta(minutes=1)), fmt_dt(exp_dt), f"IDEM-{oid}-1", "预授权有效期内待捕获"])
            oms_pay, oms_ful = "预授权中", "待发货"
            ch_pay, ch_amt, ch_settle = "Authorized", 0.00, "Unsettled"
            oms_note = "预授权有效期内，待发货前Capture"

        else:
            # 标准正常已付订单
            gid = next_gw_id(gw)
            primary_gid = gid
            gw_rows.append([gid, oid, gw, "Charge", "succeeded", order_amt, calc_fee(gw, order_amt), fmt_dt(odt + timedelta(minutes=2)), "-", f"IDEM-{oid}-1", "正常扣款"])

        oms_rows.append([
            oid, dt_str, ch, cid, vip, sku, sku_name, qty, order_amt, "USD", gw, oms_pay, oms_ful, primary_gid, oms_note
        ])
        ch_rows.append([
            oid, ch, ch_oid, ch_pay, ch_amt, fmt_dt(odt + timedelta(minutes=5)), ch_settle, ch_risk
        ])

    return oms_rows, gw_rows, ch_rows, ref_rows


def reconcile_orders(oms_rows, gw_rows, ch_rows, ref_rows):
    """严格按照附件05 R-01~R-07 规则，仅从 4 张原始表逐单重算核验结果"""
    gw_by_oid = defaultdict(list)
    for r in gw_rows:
        gw_by_oid[r[1]].append(r)

    ch_by_oid = {r[0]: r for r in ch_rows}

    ref_by_oid = defaultdict(list)
    for r in ref_rows:
        ref_by_oid[r[1]].append(r)

    results = []
    for o in oms_rows:
        oid, dt_str, ch, cid, vip, sku, sku_name, qty, order_amt, ccy, gw, oms_pay, oms_ful, oms_gid, oms_note = o
        odt = datetime.strptime(dt_str, "%Y-%m-%d %H:%M")
        g_list = gw_by_oid.get(oid, [])
        ch_rec = ch_by_oid[oid]
        ch_pay, ch_amt, ch_settle, ch_risk = ch_rec[3], ch_rec[4], ch_rec[6], ch_rec[7]
        r_list = ref_by_oid.get(oid, [])

        # 网关统计
        succ_txns = [g for g in g_list if g[4] in ("succeeded", "disputed")]
        fail_txns = [g for g in g_list if g[4] == "failed"]
        auth_txns = [g for g in g_list if g[4] in ("authorized", "expired")]
        pend_txns = [g for g in g_list if g[4] == "pending"]

        gross_captured = r2(sum(g[5] for g in succ_txns))
        total_fee = r2(sum(g[6] for g in succ_txns))

        # 退款与拒付统计
        comp_refs = [x for x in r_list if x[2] == "Refund" and x[5] == "Completed"]
        fail_refs = [x for x in r_list if x[2] == "Refund" and x[5] == "Failed"]
        open_cbs = [x for x in r_list if x[2] == "Chargeback" and x[5] == "Open"]

        refunded_amt = r2(sum(x[4] for x in comp_refs))
        failed_ref_amt = r2(sum(x[4] for x in fail_refs))
        cb_amt = r2(sum(x[4] for x in open_cbs))
        net_received = r2(gross_captured - refunded_amt)

        # 判断全部命中的异常标签（按 R-04 优先级）
        tags = []
        rule_refs = []
        edge_tag = ""

        # 1. 拒付争议
        if open_cbs:
            tags.append("拒付争议")
            rule_refs.append("R-04(1)/R-05")

        # 2. 重复扣款 (仅 ≥2 笔 succeeded/disputed)
        if len(succ_txns) >= 2:
            tags.append("重复扣款")
            rule_refs.append("R-01/R-04(2)")
        elif len(succ_txns) == 1 and len(fail_txns) >= 1:
            edge_tag = "正常重试成功(排除重复扣款)"

        # 3. 退款冲突
        refund_conflict_reason = ""
        if comp_refs and oms_pay != "已退款":
            tags.append("退款冲突")
            rule_refs.append("R-04(3)")
            refund_conflict_reason = "退款已完成但OMS未同步" + ("(已发货货款两空)" if oms_ful == "已发货" else "(待发货需拦截)")
        elif oms_pay == "已退款" and (fail_refs or not comp_refs):
            tags.append("退款冲突")
            rule_refs.append("R-04(3)")
            refund_conflict_reason = "OMS标已退款但网关退款失败"
        elif comp_refs and oms_pay == "已退款" and ch_pay == "Refunded":
            edge_tag = "正常全额退款四源一致"

        # 4. 无流水虚标已付
        if (oms_pay == "已支付" or ch_pay == "Paid") and len(succ_txns) == 0 and not open_cbs:
            tags.append("无流水虚标已付")
            rule_refs.append("R-01/R-04(4)")

        # 5. 预授权过期
        if auth_txns and len(succ_txns) == 0:
            ttl_h = AUTH_TTL_HOURS[(ch, gw)]
            exp_dt = datetime.strptime(auth_txns[0][8], "%Y-%m-%d %H:%M")
            if auth_txns[0][4] == "expired" or exp_dt < SNAPSHOT_DT:
                tags.append("预授权过期")
                rule_refs.append(f"R-02({ttl_h}h)/R-04(5)")
            else:
                edge_tag = f"正常预授权有效期内(剩余{int((exp_dt - SNAPSHOT_DT).total_seconds()//3600)}h)"

        # 6. 金额偏差 (仅在已扣款且无1-5异常、且非正常全额退款单时判定)
        amt_diff = 0.0
        if len(succ_txns) == 1 and not tags and oms_pay != "已退款":
            amt_diff = r2(net_received - order_amt)
            if abs(amt_diff) > TOLERANCE_USD:
                tags.append("金额偏差")
                rule_refs.append("R-03/R-04(6)")
            elif abs(amt_diff) > 0:
                edge_tag = f"尾差容忍放行({amt_diff:+.2f}USD≤$0.50)"

        # 7. 状态不同步/支付挂起
        sync_sub = ""
        if not tags:
            if len(succ_txns) == 1 and oms_pay == "待支付":
                wait_h = (SNAPSHOT_DT - odt).total_seconds() / 3600.0
                if wait_h > 2.0:
                    tags.append("状态不同步/支付挂起")
                    rule_refs.append("R-02/R-04(7)")
                    sync_sub = f"已扣款未回写OMS({int(wait_h)}h)"
            elif pend_txns:
                pend_h = (SNAPSHOT_DT - odt).total_seconds() / 3600.0
                lim_h = PENDING_LIMIT_HOURS[ch]
                if pend_h > lim_h:
                    tags.append("状态不同步/支付挂起")
                    rule_refs.append(f"R-02(Pending>{lim_h}h)/R-04(7)")
                    sync_sub = f"Pending超窗({int(pend_h)}h>{lim_h}h)"

        primary_type = tags[0] if tags else "正常"

        # 计算风险敞口 USD (R-06)
        if primary_type == "拒付争议":
            exposure_usd = cb_amt
        elif primary_type == "重复扣款":
            exposure_usd = r2(gross_captured - order_amt)
        elif primary_type == "退款冲突":
            exposure_usd = refunded_amt if comp_refs else (failed_ref_amt if fail_refs else order_amt)
        elif primary_type == "无流水虚标已付":
            exposure_usd = order_amt
        elif primary_type == "预授权过期":
            exposure_usd = order_amt
        elif primary_type == "金额偏差":
            exposure_usd = r2(abs(amt_diff))
        elif primary_type == "状态不同步/支付挂起":
            exposure_usd = gross_captured if len(succ_txns) >= 1 else order_amt
        else:
            exposure_usd = 0.00

        # 判定严重度分级 (R-05)
        severity = "正常"
        sev_reason = "三源核验一致" if not edge_tag else edge_tag
        if primary_type != "正常":
            is_p0 = False
            p0_reasons = []
            if exposure_usd >= 300.0:
                is_p0 = True
                p0_reasons.append("风险敞口≥$300")
            if primary_type == "拒付争议":
                ddl_dt = datetime.strptime(open_cbs[0][7], "%Y-%m-%d %H:%M")
                rem_h = (ddl_dt - SNAPSHOT_DT).total_seconds() / 3600.0
                if cb_amt >= 150.0:
                    is_p0 = True
                    p0_reasons.append("拒付金额≥$150")
                if rem_h <= 72.0:
                    is_p0 = True
                    p0_reasons.append(f"距举证截止{int(rem_h)}h≤72h")
            elif primary_type == "无流水虚标已付":
                if oms_ful == "已发货":
                    is_p0 = True
                    p0_reasons.append("无款已发货")
                if order_amt >= 200.0:
                    is_p0 = True
                    p0_reasons.append("无流水金额≥$200")
            elif primary_type == "重复扣款":
                if exposure_usd >= 150.0:
                    is_p0 = True
                    p0_reasons.append("多扣金额≥$150")
                if vip == "VIP":
                    is_p0 = True
                    p0_reasons.append("VIP客户重复扣款")
            elif primary_type == "退款冲突":
                if comp_refs and oms_ful == "已发货":
                    is_p0 = True
                    p0_reasons.append("已退款且已发货(货款两空)")

            if is_p0:
                severity = "P0"
                sev_reason = "；".join(p0_reasons)
            else:
                is_p1 = False
                p1_reasons = []
                if primary_type in ("拒付争议", "重复扣款", "退款冲突", "无流水虚标已付"):
                    is_p1 = True
                    p1_reasons.append(f"核心资金异常({primary_type})")
                elif primary_type == "预授权过期" and (order_amt >= 100.0 or vip == "VIP"):
                    is_p1 = True
                    p1_reasons.append("预授权过期(≥$100或VIP)")
                elif primary_type == "金额偏差" and abs(amt_diff) >= 10.0:
                    is_p1 = True
                    p1_reasons.append(f"偏差|${abs(amt_diff):.2f}|≥$10")
                elif primary_type == "状态不同步/支付挂起" and len(succ_txns) >= 1 and (SNAPSHOT_DT - odt).total_seconds() / 3600.0 > 24.0:
                    is_p1 = True
                    p1_reasons.append("已扣款漏发超24h")

                if is_p1:
                    severity = "P1"
                    sev_reason = "；".join(p1_reasons)
                else:
                    severity = "P2"
                    sev_reason = sync_sub or (f"小额偏差({amt_diff:+.2f}USD)" if primary_type == "金额偏差" else "低额非VIP预授权过期")

        # 处置SLA、责任方与动作 (R-05 / R-07)
        sla_map = {"P0": "≤2h(立即升级)", "P1": "≤8h(当日处置)", "P2": "≤24h(例行跟进)", "正常": "无需处置"}
        owner_action_map = {
            "拒付争议": ("风控专员+支付运营", "锁定订单并收集物流签收/下单IP/商品快照，在举证截止前提交网关抗辩"),
            "重复扣款": ("支付运营+财务结算", "核对幂等键并原路退回多扣款项，主动发送致歉与退款凭证邮件"),
            "退款冲突": ("交易异常处理+客服/仓储", "已发货单立即联系物流拦截或追回货款；待发货单取消履约并同步OMS；退款失败单重推原路退款"),
            "无流水虚标已付": ("交易异常处理+技术/OMS", "立即挂起履约，核查支付回调伪造或渠道映射故障，严禁无款发货"),
            "预授权过期": ("跨境电商运营+支付运营", "发送重新付款链接或联系客户二次授权，释放超时占用的海外仓库存"),
            "金额偏差": ("财务结算+支付运营", "核对黑五折扣与州税折算逻辑，多扣退差、少扣补收或挂账核销"),
            "状态不同步/支付挂起": ("交易异常处理+技术支持", "已扣款单手工补推OMS支付状态放行发货；超时Pending单催付或按渠道规则关单"),
            "正常": ("无(自动放行)", "核验通过，按正常履约/归档流程执行"),
        }
        owner, action = owner_action_map[primary_type]

        # 网关汇总状态描述
        if not g_list:
            gw_summary = "无流水"
        else:
            gw_summary = "/".join(f"{g[4]}(${g[5]:.2f})" for g in g_list)

        results.append({
            "oid": oid,
            "order_dt": dt_str,
            "channel": ch,
            "vip": vip,
            "sku": sku,
            "sku_name": sku_name,
            "qty": qty,
            "order_amt_usd": order_amt,
            "gateway": gw,
            "oms_pay": oms_pay,
            "oms_ful": oms_ful,
            "ch_pay": ch_pay,
            "ch_amt_usd": ch_amt,
            "gw_txn_count": len(g_list),
            "gw_succ_count": len(succ_txns),
            "gw_summary": gw_summary,
            "gross_captured_usd": gross_captured,
            "refunded_usd": refunded_amt,
            "net_received_usd": net_received,
            "amt_diff_usd": amt_diff,
            "cb_amt_usd": cb_amt,
            "primary_type": primary_type,
            "all_tags": "、".join(tags) if tags else "正常",
            "severity": severity,
            "sev_reason": sev_reason,
            "exposure_usd": exposure_usd,
            "exposure_cny": r2(exposure_usd * FX_USD_CNY),
            "sla": sla_map[severity],
            "owner": owner,
            "action": action,
            "rule_ref": "、".join(rule_refs) if rule_refs else "R-01~R-03(通过)",
            "edge_tag": edge_tag,
            "refund_conflict_reason": refund_conflict_reason,
            "gateway_fee_usd": total_fee,
        })

    return results


def save_attachments(oms_rows, gw_rows, ch_rows, ref_rows):
    os.makedirs(ATT_DIR, exist_ok=True)

    # 附件01_OMS订单台账明细.xlsx
    wb = Workbook()
    ws = wb.active
    ws.title = "OMS订单台账"
    headers = [
        "订单号", "下单时间(PST)", "渠道", "客户ID", "客户等级", "SKU编码", "商品名称",
        "数量", "订单应收金额(USD)", "币种", "支付网关", "OMS支付状态", "OMS履约状态",
        "OMS记录网关流水号", "备注"
    ]
    write_title(ws, "棉朵BloomBaby 北美B2C黑五网一周 OMS订单台账明细（2025-11-24~11-30｜快照2025-12-01 10:00 PST）", len(headers))
    ws.append(headers)
    style_header(ws, 2, len(headers))
    for r in oms_rows:
        ws.append(r)
    wrap_all(ws, 2)
    autowidth(ws, [15, 18, 16, 15, 10, 11, 18, 8, 16, 8, 12, 12, 12, 18, 28])
    wb.save(os.path.join(ATT_DIR, "附件01_OMS订单台账明细.xlsx"))

    # 附件02_三方支付网关流水.xlsx
    wb = Workbook()
    ws = wb.active
    ws.title = "三方网关流水"
    headers = [
        "网关流水号", "关联订单号", "支付网关", "交易类型", "网关状态", "实扣金额(USD)",
        "网关手续费(USD)", "扣款/发起时间(PST)", "预授权到期时间(PST)", "幂等键", "异常备注"
    ]
    write_title(ws, "棉朵BloomBaby Stripe/PayPal/Shop Pay 三方支付网关流水明细（快照2025-12-01 10:00 PST）", len(headers))
    ws.append(headers)
    style_header(ws, 2, len(headers))
    for r in gw_rows:
        ws.append(r)
    wrap_all(ws, 2)
    autowidth(ws, [18, 15, 12, 10, 13, 14, 14, 18, 18, 20, 28])
    wb.save(os.path.join(ATT_DIR, "附件02_三方支付网关流水.xlsx"))

    # 附件03_渠道侧支付状态与对账快照.xlsx
    wb = Workbook()
    ws = wb.active
    ws.title = "渠道支付状态快照"
    headers = [
        "订单号", "渠道", "渠道订单号", "渠道支付状态", "渠道实收金额(USD)",
        "渠道确认时间(PST)", "结算状态", "渠道风控标记"
    ]
    write_title(ws, "棉朵BloomBaby 北美三渠道（Shopify/Amazon US/TikTok Shop US）支付状态快照（2025-12-01 10:00 PST）", len(headers))
    ws.append(headers)
    style_header(ws, 2, len(headers))
    for r in ch_rows:
        ws.append(r)
    wrap_all(ws, 2)
    autowidth(ws, [15, 16, 18, 18, 16, 18, 14, 14])
    wb.save(os.path.join(ATT_DIR, "附件03_渠道侧支付状态与对账快照.xlsx"))

    # 附件04_退款与拒付争议记录.xlsx
    wb = Workbook()
    ws = wb.active
    ws.title = "退款与拒付记录"
    headers = [
        "记录编号", "关联订单号", "记录类型", "发起方", "退款/争议金额(USD)",
        "状态", "发起时间(PST)", "举证截止时间(PST)", "原因代码", "备注"
    ]
    write_title(ws, "棉朵BloomBaby 北美黑五网一周 退款与拒付争议记录表（快照2025-12-01 10:00 PST）", len(headers))
    ws.append(headers)
    style_header(ws, 2, len(headers))
    for r in ref_rows:
        ws.append(r)
    wrap_all(ws, 2)
    autowidth(ws, [14, 15, 13, 12, 16, 12, 18, 18, 26, 28])
    wb.save(os.path.join(ATT_DIR, "附件04_退款与拒付争议记录.xlsx"))

    # 附件05_渠道支付规则与核验口径.xlsx (多Sheet明确所有规则、阈值、公式、SLA与验收标准)
    wb = Workbook()
    # Sheet1: 核验规则与渠道支付参数 (R-01~R-03)
    ws1 = wb.active
    ws1.title = "核验与渠道规则"
    write_title(ws1, "棉朵BloomBaby 北美支付状态核验规则与渠道参数（R-01~R-03｜基准2025-12-01 10:00 PST）", 5)
    h1 = ["规则编号", "规则名称", "适用范围", "判定公式与阈值", "特殊边界说明"]
    ws1.append(h1)
    style_header(ws1, 2, 5)
    rules_1 = [
        ["R-01", "多源权威优先级与净实收公式", "全部62笔北美B2C订单",
         "资金权威顺序：三方网关流水(附件02) > 退款与拒付记录(附件04) > 渠道状态快照(附件03) > OMS台账(附件01)。净实收(USD)=Σ网关succeeded/disputed实扣金额 - Σ状态为Completed的Refund金额；主口径USD(四舍五入至分位)，人民币备查=USD×7.10。",
         "同一订单存在1笔failed+1笔succeeded属于正常重试成功，严禁误判为重复扣款；仅当存在≥2笔succeeded/disputed扣款时判重复扣款。Open状态拒付不从实扣抵减，单独计入拒付风险敞口。"],
        ["R-02A", "Shopify独立站支付规则", "Shopify独立站 (Stripe/PayPal/Shop Pay)",
         "预授权有效期：Stripe=168h(7天)、Shop Pay=168h(7天)、PayPal=72h(3天)；Pending容忍窗口=24h；发货前提必须网关succeeded且无未解决拒付/重复扣款/退款冲突。",
         "PayPal大促预授权窗口仅72h，超72h未Capture即视为预授权过期；若到期时间晚于2025-12-01 10:00 PST则属正常预授权有效期内。"],
        ["R-02B", "Amazon US支付规则", "Amazon US (Stripe/PayPal结算通道)",
         "预授权有效期=168h(7天)；Pending支付校验容忍窗口=24h，下单后超过24h仍处于Pending即判「状态不同步/支付挂起」。",
         "Amazon侧结算状态为Unsettled但网关已succeeded属正常在途；若网关无succeeded流水而OMS/渠道标Paid，须判「无流水虚标已付」。"],
        ["R-02C", "TikTok Shop US支付规则", "TikTok Shop US (Stripe/PayPal/Shop Pay托管通道)",
         "预授权有效期=72h(3天)；Pending支付校验容忍窗口=12h；高并发延迟回调容忍≤2h，超2h且网关已succeeded而OMS仍待支付即判「状态不同步/支付挂起」。",
         "直播高峰偶发Webhook丢失导致已扣款漏发，若超24h未回写OMS须升级至P1处置。"],
        ["R-03", "金额偏差容差规则", "已成功扣款且非全额退款单",
         "金额偏差(USD)=网关净实收金额 - 订单应收金额。容差阈值：|金额偏差| ≤ $0.50 视为州税/折扣四舍五入尾差，正常放行不计异常；|金额偏差| > $0.50 判定为「金额偏差」异常。",
         "正偏差(>+$0.50)为多扣待退差，负偏差(<-$0.50)为少扣待补差/锁单；仅在排除拒付/重复扣款/退款冲突/无流水/预授权过期后判定。"],
    ]
    for r in rules_1:
        ws1.append(r)
    wrap_all(ws1, 2)
    autowidth(ws1, [10, 22, 24, 48, 44])

    # Sheet2: 异常分类优先级与严重度分级 (R-04~R-07)
    ws2 = wb.create_sheet("异常分级与处置SLA")
    write_title(ws2, "异常判定优先级(R-04)、严重度分级(R-05)、敞口口径(R-06)与处置映射(R-07)", 6)
    h2 = ["优先级/规则", "异常类型", "判定条件", "P0/P1/P2严重度判定规则(R-05)", "风险敞口口径(R-06, USD)", "责任方与标准处置动作(R-07)"]
    ws2.append(h2)
    style_header(ws2, 2, 6)
    rules_2 = [
        ["R-04(1)", "拒付争议", "附件04存在RecordType=Chargeback且Status=Open",
         "P0：争议金额≥$150 或 距举证截止≤72h 或 敞口≥$300；P1：其余Open拒付争议。",
         "争议金额(USD)", "风控专员+支付运营：锁定订单并收集物流签收/下单IP/商品快照，在举证截止前提交网关抗辩"],
        ["R-04(2)", "重复扣款", "附件02同一订单存在≥2笔succeeded/disputed扣款流水",
         "P0：多扣金额≥$150 或 客户等级=VIP 或 敞口≥$300；P1：其余非VIP且多扣<$150。",
         "多扣金额 = Σ实扣 - 订单应收", "支付运营+财务结算：核对幂等键并原路退回多扣款项，主动发送致歉与退款凭证邮件"],
        ["R-04(3)", "退款冲突", "①附件04有Completed退款但OMS仍非已退款；②OMS标已退款但附件04退款Failed或无成功退款",
         "P0：退款已Completed且OMS履约状态=已发货(货款两空) 或 敞口≥$300；P1：待发货未同步、部分退款未同步、OMS已退但网关退款Failed。",
         "已退未同步取已退金额；退款失败取应退未退金额", "交易异常处理+客服/仓储：已发货单立即联系物流拦截或追回货款；待发货单取消履约并同步OMS；退款失败单重推原路退款"],
        ["R-04(4)", "无流水虚标已付", "OMS=已支付 或 渠道=Paid，但附件02无任何succeeded/disputed流水",
         "P0：OMS已发货 或 订单金额≥$200 或 敞口≥$300；P1：待发货且金额<$200。",
         "订单应收金额(USD)", "交易异常处理+技术/OMS：立即挂起履约，核查支付回调伪造或渠道映射故障，严禁无款发货"],
        ["R-04(5)", "预授权过期", "附件02为authorized/expired且无succeeded，且预授权到期时间<2025-12-01 10:00 PST",
         "P1：订单金额≥$100 或 VIP客户；P2：金额<$100且非VIP。",
         "订单应收金额(USD)", "跨境电商运营+支付运营：发送重新付款链接或联系客户二次授权，释放超时占用的海外仓库存"],
        ["R-04(6)", "金额偏差", "单笔succeeded且无上述1-5异常、非全额退款单，但|净实收-订单应收|>$0.50",
         "P1：|偏差金额|≥$10.00；P2：$0.50<|偏差金额|<$10.00。",
         "|净实收 - 订单应收|", "财务结算+支付运营：核对黑五折扣与州税折算逻辑，多扣退差、少扣补收或挂账核销"],
        ["R-04(7)", "状态不同步/支付挂起", "①网关succeeded但OMS仍待支付超2h；②Pending超渠道容忍窗(Shopify/Amazon 24h, TikTok 12h)",
         "P1：网关已扣款但OMS未同步导致漏发超24h；P2：未扣款Pending超窗或已扣款同步延迟2~24h。",
         "已扣款取实扣金额；未扣款Pending取订单应收金额", "交易异常处理+技术支持：已扣款单手工补推OMS支付状态放行发货；超时Pending单催付或按渠道规则关单"],
        ["R-04(8)", "正常", "三源一致且无上述1-7异常（含正常重试成功、≤$0.50尾差、四源一致已退款、未到期预授权）",
         "正常：无需处置，自动放行/归档。",
         "$0.00", "无(自动放行)：核验通过，按正常履约/归档流程执行"],
    ]
    for r in rules_2:
        ws2.append(r)
    wrap_all(ws2, 2)
    autowidth(ws2, [12, 18, 34, 38, 24, 42])

    # Sheet3: SLA与交付验收标准
    ws3 = wb.create_sheet("SLA与验收标准")
    write_title(ws3, "处置SLA时限标准与交付物验收要求（AC-01~AC-06）", 4)
    h3 = ["编号", "类别", "标准要求", "核验方式"]
    ws3.append(h3)
    style_header(ws3, 2, 4)
    ac_rows = [
        ["SLA-P0", "严重度SLA", "P0 紧急止损：≤2小时内完成拦截/升级处置（风控+财务+支付运营联合介入）", "核对P0清单SLA列"],
        ["SLA-P1", "严重度SLA", "P1 高优处置：≤8小时（当日）完成对账/退款/补推状态处置", "核对P1清单SLA列"],
        ["SLA-P2", "严重度SLA", "P2 常规跟进：≤24小时内完成催付/尾差核销/关单清理", "核对逐单核验明细"],
        ["AC-01", "全量覆盖", "62笔订单逐单核验无遗漏，三源（OMS/渠道/网关）+退款拒付全部勾稽", "行数=62，订单号100%匹配附件01"],
        ["AC-02", "边界精准", "正确排除3笔正常重试成功、2笔≤$0.50尾差、2笔四源一致退款、2笔有效期内预授权，不误报异常", "抽查边界订单primary_type=正常"],
        ["AC-03", "专项识别", "精准识别全部重复扣款（4笔）与退款冲突（5笔，含2笔已发货货款两空P0与1笔退款失败逆向冲突）", "核对专项台账Sheet5"],
        ["AC-04", "分级与敞口", "P0/P1/P2分级严格按R-05执行，风险敞口USD与CNY(×7.10)汇总与逐单明细加总100%一致", "交叉复算汇总Sheet与明细Sheet"],
        ["AC-05", "交付结构", "交付物《订单支付状态核验报告.xlsx》须含6个Sheet：逐单核验明细/异常类型与严重度汇总/渠道与网关对账汇总/P0与P1高优处置清单/退款冲突与重复扣款专项台账/核心指标与口径说明", "检查Sheet数量与结构"],
    ]
    for r in ac_rows:
        ws3.append(r)
    wrap_all(ws3, 2)
    autowidth(ws3, [12, 16, 56, 32])

    wb.save(os.path.join(ATT_DIR, "附件05_渠道支付规则与核验口径.xlsx"))


def save_deliverable_and_stats(oms_rows, gw_rows, ch_rows, ref_rows, results):
    os.makedirs(DLV_DIR, exist_ok=True)
    wb = Workbook()

    # Sheet 1: 逐单核验明细 (62行)
    ws1 = wb.active
    ws1.title = "逐单核验明细"
    h1 = [
        "订单号", "下单时间(PST)", "渠道", "客户等级", "SKU", "订单应收(USD)", "支付网关",
        "OMS支付状态", "OMS履约状态", "渠道支付状态", "网关流水汇总", "网关实扣(USD)",
        "已完成退款(USD)", "净实收(USD)", "金额偏差(USD)", "核验主结论", "严重度",
        "风险敞口(USD)", "风险敞口(CNY备查)", "处置SLA", "责任方", "处置动作", "依据规则", "边界/分级说明"
    ]
    write_title(ws1, "棉朵BloomBaby 北美黑五网一周 62笔B2C订单支付状态逐单核验明细（快照2025-12-01 10:00 PST｜USD/CNY=7.10）", len(h1))
    ws1.append(h1)
    style_header(ws1, 2, len(h1))
    for r in results:
        ws1.append([
            r["oid"], r["order_dt"], r["channel"], r["vip"], r["sku"], r["order_amt_usd"], r["gateway"],
            r["oms_pay"], r["oms_ful"], r["ch_pay"], r["gw_summary"], r["gross_captured_usd"],
            r["refunded_usd"], r["net_received_usd"], r["amt_diff_usd"], r["primary_type"], r["severity"],
            r["exposure_usd"], r["exposure_cny"], r["sla"], r["owner"], r["action"], r["rule_ref"], r["sev_reason"]
        ])
    wrap_all(ws1, 2)
    autowidth(ws1, [14, 16, 15, 9, 10, 13, 10, 11, 10, 16, 26, 12, 13, 12, 12, 16, 8, 13, 15, 14, 18, 34, 18, 26])

    # Sheet 2: 异常类型与严重度汇总
    ws2 = wb.create_sheet("异常类型与严重度汇总")
    h2 = ["核验主结论/异常类型", "订单数", "占比", "P0数", "P1数", "P2数", "正常数", "风险敞口合计(USD)", "风险敞口合计(CNY备查)"]
    write_title(ws2, "异常类型 × 严重度分级汇总表（全量62笔）", len(h2))
    ws2.append(h2)
    style_header(ws2, 2, len(h2))
    type_order = ["拒付争议", "重复扣款", "退款冲突", "无流水虚标已付", "预授权过期", "金额偏差", "状态不同步/支付挂起", "正常"]
    type_stats = {}
    for t in type_order:
        sub = [x for x in results if x["primary_type"] == t]
        c_p0 = sum(1 for x in sub if x["severity"] == "P0")
        c_p1 = sum(1 for x in sub if x["severity"] == "P1")
        c_p2 = sum(1 for x in sub if x["severity"] == "P2")
        c_nm = sum(1 for x in sub if x["severity"] == "正常")
        exp_u = r2(sum(x["exposure_usd"] for x in sub))
        exp_c = r2(exp_u * FX_USD_CNY)
        type_stats[t] = {"count": len(sub), "P0": c_p0, "P1": c_p1, "P2": c_p2, "exposure_usd": exp_u, "exposure_cny": exp_c}
        ws2.append([t, len(sub), pct(len(sub), len(results)), c_p0, c_p1, c_p2, c_nm, exp_u, exp_c])
    tot_p0 = sum(1 for x in results if x["severity"] == "P0")
    tot_p1 = sum(1 for x in results if x["severity"] == "P1")
    tot_p2 = sum(1 for x in results if x["severity"] == "P2")
    tot_nm = sum(1 for x in results if x["severity"] == "正常")
    tot_exp_u = r2(sum(x["exposure_usd"] for x in results))
    tot_exp_c = r2(tot_exp_u * FX_USD_CNY)
    ws2.append(["合计", len(results), "100.0%", tot_p0, tot_p1, tot_p2, tot_nm, tot_exp_u, tot_exp_c])
    wrap_all(ws2, 2)
    autowidth(ws2, [22, 10, 14, 8, 8, 8, 8, 18, 20])

    # Sheet 3: 渠道与网关对账汇总
    ws3 = wb.create_sheet("渠道与网关对账汇总")
    h3 = ["维度", "分组名称", "订单数", "正常数", "异常数", "异常率", "订单应收合计(USD)", "网关实扣合计(USD)", "净实收合计(USD)", "风险敞口(USD)", "风险敞口(CNY备查)"]
    write_title(ws3, "分渠道 & 分支付网关多源对账汇总表", len(h3))
    ws3.append(h3)
    style_header(ws3, 2, len(h3))
    ch_stats = {}
    for ch in ["Shopify独立站", "Amazon US", "TikTok Shop US"]:
        sub = [x for x in results if x["channel"] == ch]
        abn = sum(1 for x in sub if x["primary_type"] != "正常")
        nrm = len(sub) - abn
        o_u = r2(sum(x["order_amt_usd"] for x in sub))
        g_u = r2(sum(x["gross_captured_usd"] for x in sub))
        n_u = r2(sum(x["net_received_usd"] for x in sub))
        e_u = r2(sum(x["exposure_usd"] for x in sub))
        e_c = r2(e_u * FX_USD_CNY)
        ch_stats[ch] = {"orders": len(sub), "normal": nrm, "anomaly": abn, "order_amt_usd": o_u, "gross_captured_usd": g_u, "net_received_usd": n_u, "exposure_usd": e_u, "exposure_cny": e_c}
        ws3.append(["渠道", ch, len(sub), nrm, abn, pct(abn, len(sub)), o_u, g_u, n_u, e_u, e_c])
    gw_stats = {}
    for gw in ["Stripe", "PayPal", "Shop Pay"]:
        sub = [x for x in results if x["gateway"] == gw]
        abn = sum(1 for x in sub if x["primary_type"] != "正常")
        nrm = len(sub) - abn
        o_u = r2(sum(x["order_amt_usd"] for x in sub))
        g_u = r2(sum(x["gross_captured_usd"] for x in sub))
        n_u = r2(sum(x["net_received_usd"] for x in sub))
        e_u = r2(sum(x["exposure_usd"] for x in sub))
        e_c = r2(e_u * FX_USD_CNY)
        gw_stats[gw] = {"orders": len(sub), "normal": nrm, "anomaly": abn, "order_amt_usd": o_u, "gross_captured_usd": g_u, "net_received_usd": n_u, "exposure_usd": e_u, "exposure_cny": e_c}
        ws3.append(["支付网关", gw, len(sub), nrm, abn, pct(abn, len(sub)), o_u, g_u, n_u, e_u, e_c])
    wrap_all(ws3, 2)
    autowidth(ws3, [12, 16, 10, 10, 10, 14, 16, 16, 16, 15, 18])

    # Sheet 4: P0与P1高优处置清单
    ws4 = wb.create_sheet("P0与P1高优处置清单")
    h4 = ["严重度", "订单号", "渠道", "支付网关", "客户等级", "异常类型", "OMS履约状态", "风险敞口(USD)", "风险敞口(CNY备查)", "触发原因", "处置SLA", "责任方", "具体处置动作"]
    write_title(ws4, "P0紧急止损与P1高优处置清单（按严重度与敞口降序）", len(h4))
    ws4.append(h4)
    style_header(ws4, 2, len(h4))
    p01 = [x for x in results if x["severity"] in ("P0", "P1")]
    p01.sort(key=lambda x: (0 if x["severity"] == "P0" else 1, -x["exposure_usd"], x["oid"]))
    for x in p01:
        ws4.append([
            x["severity"], x["oid"], x["channel"], x["gateway"], x["vip"], x["primary_type"],
            x["oms_ful"], x["exposure_usd"], x["exposure_cny"], x["sev_reason"], x["sla"], x["owner"], x["action"]
        ])
    wrap_all(ws4, 2)
    autowidth(ws4, [8, 14, 15, 11, 9, 16, 11, 14, 16, 26, 14, 18, 38])

    # Sheet 5: 退款冲突与重复扣款专项台账
    ws5 = wb.create_sheet("退款冲突与重复扣款专项台账")
    h5 = ["专项类别", "订单号", "渠道", "支付网关", "客户等级", "订单应收(USD)", "网关实扣(USD)", "已完成退款(USD)", "OMS状态/履约", "严重度", "风险敞口(USD)", "冲突/重复明细说明", "处置动作"]
    write_title(ws5, "退款冲突（5笔）与重复扣款（4笔）专项核验台账（附：已排除3笔正常重试与2笔一致退款）", len(h5))
    ws5.append(h5)
    style_header(ws5, 2, len(h5))
    special = [x for x in results if x["primary_type"] in ("重复扣款", "退款冲突")]
    for x in special:
        detail = f"实扣{x['gw_succ_count']}笔共${x['gross_captured_usd']:.2f}，多扣${x['exposure_usd']:.2f}" if x["primary_type"] == "重复扣款" else x["refund_conflict_reason"]
        ws5.append([
            x["primary_type"], x["oid"], x["channel"], x["gateway"], x["vip"], x["order_amt_usd"],
            x["gross_captured_usd"], x["refunded_usd"], f"{x['oms_pay']}/{x['oms_ful']}", x["severity"],
            x["exposure_usd"], detail, x["action"]
        ])
    wrap_all(ws5, 2)
    autowidth(ws5, [12, 14, 15, 11, 9, 13, 13, 14, 16, 8, 13, 30, 36])

    # Sheet 6: 核心指标与口径说明
    ws6 = wb.create_sheet("核心指标与口径说明")
    h6 = ["指标名称", "数值", "备注与复算口径"]
    write_title(ws6, "黑五网一周北美订单支付状态核验核心指标总览（快照2025-12-01 10:00 PST）", len(h6))
    ws6.append(h6)
    style_header(ws6, 2, len(h6))

    total_order_usd = r2(sum(x["order_amt_usd"] for x in results))
    total_gross_usd = r2(sum(x["gross_captured_usd"] for x in results))
    total_refund_usd = r2(sum(x["refunded_usd"] for x in results))
    total_net_usd = r2(sum(x["net_received_usd"] for x in results))
    total_fee_usd = r2(sum(x["gateway_fee_usd"] for x in results))
    abn_cnt = len(results) - tot_nm

    p0_exp_usd = r2(sum(x["exposure_usd"] for x in results if x["severity"] == "P0"))
    p1_exp_usd = r2(sum(x["exposure_usd"] for x in results if x["severity"] == "P1"))
    p2_exp_usd = r2(sum(x["exposure_usd"] for x in results if x["severity"] == "P2"))

    kpis = [
        ["核验订单总数", len(results), "2025-11-24 ~ 11-30 北美三渠道全量订单"],
        ["网关原始流水行数", len(gw_rows), "含重复扣款2笔流水及正常重试失败流水"],
        ["退款与拒付记录行数", len(ref_rows), f"含拒付Open {sum(1 for r in ref_rows if r[2]=='Chargeback')} 笔、退款记录 {sum(1 for r in ref_rows if r[2]=='Refund')} 笔"],
        ["核验正常订单数", tot_nm, f"占比 {tot_nm/len(results)*100:.1f}%（含重试成功3/尾差放行2/一致退款2/有效预授权2）"],
        ["识别异常订单总数", abn_cnt, f"异常率 {abn_cnt/len(results)*100:.1f}%（覆盖7类支付异常）"],
        ["严重度分布 (P0/P1/P2/正常)", f"P0={tot_p0} / P1={tot_p1} / P2={tot_p2} / 正常={tot_nm}", "P0≤2h、P1≤8h、P2≤24h"],
        ["订单应收总额(USD / CNY)", f"${total_order_usd:,.2f} / ¥{r2(total_order_usd*FX_USD_CNY):,.2f}", "汇率基准 USD/CNY = 7.10"],
        ["网关实扣总额(USD / CNY)", f"${total_gross_usd:,.2f} / ¥{r2(total_gross_usd*FX_USD_CNY):,.2f}", "附件02全部 succeeded/disputed 流水加总"],
        ["已完成退款总额(USD / CNY)", f"${total_refund_usd:,.2f} / ¥{r2(total_refund_usd*FX_USD_CNY):,.2f}", "附件04状态为 Completed 的退款加总"],
        ["净实收总额(USD / CNY)", f"${total_net_usd:,.2f} / ¥{r2(total_net_usd*FX_USD_CNY):,.2f}", "网关实扣总额 - 已完成退款总额"],
        ["网关手续费合计(USD)", f"${total_fee_usd:,.2f}", "按Stripe/PayPal/Shop Pay费率统计"],
        ["异常风险敞口总额(USD / CNY)", f"${tot_exp_u:,.2f} / ¥{tot_exp_c:,.2f}", f"P0=${p0_exp_usd:,.2f} / P1=${p1_exp_usd:,.2f} / P2=${p2_exp_usd:,.2f}"],
    ]
    for k in kpis:
        ws6.append(k)
    wrap_all(ws6, 2)
    autowidth(ws6, [28, 30, 52])

    dlv_path = os.path.join(DLV_DIR, "订单支付状态核验报告.xlsx")
    wb.save(dlv_path)

    # 输出 stats.json 作为全链路单一真值源
    stats = {
        "tid": "7709037483141549867",
        "snapshot_pst": SNAPSHOT_STR,
        "fx_usd_cny": FX_USD_CNY,
        "tolerance_usd": TOLERANCE_USD,
        "total_orders": len(results),
        "total_gw_rows": len(gw_rows),
        "total_ref_rows": len(ref_rows),
        "normal_count": tot_nm,
        "normal_pct": round(tot_nm / len(results) * 100, 1),
        "anomaly_count": abn_cnt,
        "anomaly_pct": round(abn_cnt / len(results) * 100, 1),
        "severity_counts": {"P0": tot_p0, "P1": tot_p1, "P2": tot_p2, "正常": tot_nm},
        "severity_exposure_usd": {"P0": p0_exp_usd, "P1": p1_exp_usd, "P2": p2_exp_usd, "total": tot_exp_u},
        "severity_exposure_cny": {
            "P0": r2(p0_exp_usd * FX_USD_CNY),
            "P1": r2(p1_exp_usd * FX_USD_CNY),
            "P2": r2(p2_exp_usd * FX_USD_CNY),
            "total": tot_exp_c,
        },
        "amounts_usd": {
            "order_total": total_order_usd,
            "gross_captured": total_gross_usd,
            "completed_refund": total_refund_usd,
            "net_received": total_net_usd,
            "gateway_fee": total_fee_usd,
            "total_exposure": tot_exp_u,
        },
        "amounts_cny": {
            "order_total": r2(total_order_usd * FX_USD_CNY),
            "gross_captured": r2(total_gross_usd * FX_USD_CNY),
            "completed_refund": r2(total_refund_usd * FX_USD_CNY),
            "net_received": r2(total_net_usd * FX_USD_CNY),
            "total_exposure": tot_exp_c,
        },
        "by_type": type_stats,
        "by_channel": ch_stats,
        "by_gateway": gw_stats,
        "p0_orders": [
            {"oid": x["oid"], "type": x["primary_type"], "channel": x["channel"], "gateway": x["gateway"], "vip": x["vip"], "exposure_usd": x["exposure_usd"], "exposure_cny": x["exposure_cny"], "reason": x["sev_reason"]}
            for x in p01 if x["severity"] == "P0"
        ],
        "p1_orders": [
            {"oid": x["oid"], "type": x["primary_type"], "channel": x["channel"], "gateway": x["gateway"], "vip": x["vip"], "exposure_usd": x["exposure_usd"], "exposure_cny": x["exposure_cny"], "reason": x["sev_reason"]}
            for x in p01 if x["severity"] == "P1"
        ],
        "p2_orders": [
            {"oid": x["oid"], "type": x["primary_type"], "channel": x["channel"], "gateway": x["gateway"], "exposure_usd": x["exposure_usd"], "exposure_cny": x["exposure_cny"], "reason": x["sev_reason"]}
            for x in results if x["severity"] == "P2"
        ],
        "edge_cases_normal": [
            {"oid": x["oid"], "channel": x["channel"], "gateway": x["gateway"], "order_amt_usd": x["order_amt_usd"], "net_received_usd": x["net_received_usd"], "edge_tag": x["edge_tag"]}
            for x in results if x["primary_type"] == "正常" and x["edge_tag"]
        ],
        "duplicate_charge_orders": [
            {"oid": x["oid"], "channel": x["channel"], "gateway": x["gateway"], "vip": x["vip"], "order_amt_usd": x["order_amt_usd"], "gross_captured_usd": x["gross_captured_usd"], "overcharge_usd": x["exposure_usd"], "severity": x["severity"]}
            for x in results if x["primary_type"] == "重复扣款"
        ],
        "refund_conflict_orders": [
            {"oid": x["oid"], "channel": x["channel"], "gateway": x["gateway"], "oms_pay": x["oms_pay"], "oms_ful": x["oms_ful"], "refunded_usd": x["refunded_usd"], "exposure_usd": x["exposure_usd"], "severity": x["severity"], "reason": x["refund_conflict_reason"]}
            for x in results if x["primary_type"] == "退款冲突"
        ],
    }

    with open(os.path.join(TMP_DIR, "stats.json"), "w", encoding="utf-8") as f:
        json.dump(stats, f, ensure_ascii=False, indent=2)

    print(f"Generated 5 attachments + 1 deliverable ({os.path.getsize(dlv_path)}B) + stats.json")
    print(f"Orders={len(results)} | Normal={tot_nm} | Anomaly={abn_cnt} (P0={tot_p0}, P1={tot_p1}, P2={tot_p2})")
    print(f"Exposure=${tot_exp_u:,.2f} (¥{tot_exp_c:,.2f})")


def main():
    oms_rows, gw_rows, ch_rows, ref_rows = build_raw_dataset()
    save_attachments(oms_rows, gw_rows, ch_rows, ref_rows)
    results = reconcile_orders(oms_rows, gw_rows, ch_rows, ref_rows)
    save_deliverable_and_stats(oms_rows, gw_rows, ch_rows, ref_rows, results)


if __name__ == "__main__":
    main()
