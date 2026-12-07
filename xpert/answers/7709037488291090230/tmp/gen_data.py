#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
wave_41 T7 (tid=7709037488291090230) 数据与交付物生成器
场景：棉朵BloomBaby 圣诞季（2025-12-18 ~ 2025-12-24）跨境多平台 60 笔疑似异常订单识别与分流
产出：
  - attachments/ 5 份原始输入工作簿 (.xlsx)
  - deliverables/圣诞季跨境订单异常类型识别与分流报告.xlsx (6 sheets)
  - tmp/stats.json (全部可复算汇总指标)
"""
import json
import os
import sys
from collections import Counter, defaultdict
from datetime import datetime, timedelta
import openpyxl

ROOT = os.path.abspath(os.path.join(os.path.dirname(__file__), "..", "..", ".."))
PKG_DIR = os.path.abspath(os.path.join(os.path.dirname(__file__), ".."))
ATT_DIR = os.path.join(PKG_DIR, "attachments")
DLV_DIR = os.path.join(PKG_DIR, "deliverables")
TMP_DIR = os.path.join(PKG_DIR, "tmp")

sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))
from xlsx_common import style_header, autowidth, write_title, pct, wrap_all  # noqa: E402

os.makedirs(ATT_DIR, exist_ok=True)
os.makedirs(DLV_DIR, exist_ok=True)

# 汇率锚点 (ANO-10)
FX_TO_CNY = {"USD": 7.10, "EUR": 7.80, "MXN": 0.41}
USD_CNY = 7.10


def to_usd(amount, currency):
    if currency == "USD":
        return round(float(amount), 2)
    return round(float(amount) * FX_TO_CNY[currency] / USD_CNY, 2)


# 棉朵BloomBaby 核心 SKU 档案
SKUS = [
    ("BB-1000", "棉朵轻便折叠婴儿车", "大件出行", 219.00, 7.8, "是"),
    ("CS-200", "棉朵提篮式安全座椅", "大件出行", 169.00, 5.4, "是"),
    ("MB-300", "棉朵新生儿安全提篮", "大件出行", 129.00, 3.6, "是"),
    ("NB-DB01", "棉朵亲肤纸尿裤(箱装)", "耗材护理", 42.00, 3.2, "否"),
    ("FW-80", "棉朵纯水婴儿湿巾(12包)", "耗材护理", 28.00, 4.1, "否"),
    ("BF-150", "棉朵防胀气奶瓶礼盒", "喂养器具", 36.00, 0.9, "否"),
    ("FM-02", "棉朵智能蒸煮辅食机", "喂养器具", 89.00, 2.5, "否"),
    ("BS-4", "棉朵有机棉婴儿床品四件套", "婴童家居", 68.00, 1.8, "否"),
    ("CM-90", "棉朵护脊透气婴儿床垫", "婴童家居", 115.00, 4.9, "是"),
    ("TK-100", "棉朵圣诞早教木质积木礼盒", "益智玩具", 48.00, 1.4, "否"),
]
SKU_MAP = {s[0]: s for s in SKUS}

WAREHOUSES = {
    "WH-FBA-US": "FBA美西仓",
    "WH-FBA-EU": "FBA欧洲仓(DE)",
    "WH-MX-01": "海外仓墨西哥",
    "WH-HZ-CB": "杭州跨境直邮仓",
}

CHANNELS = {
    "Amazon US": {"ccy": "USD", "country": "US", "pay": "Amazon Pay", "wh": "WH-FBA-US"},
    "Shopify独立站": {"ccy": "USD", "country": "US", "pay": "Stripe", "wh": "WH-FBA-US"},
    "TikTok Shop US": {"ccy": "USD", "country": "US", "pay": "TikTok Pay", "wh": "WH-FBA-US"},
    "TikTok Shop UK": {"ccy": "USD", "country": "UK", "pay": "TikTok Pay", "wh": "WH-HZ-CB"},
    "Amazon EU(DE)": {"ccy": "EUR", "country": "DE", "pay": "Amazon Pay", "wh": "WH-FBA-EU"},
    "Mercado Libre MX": {"ccy": "MXN", "country": "MX", "pay": "Mercado Pago", "wh": "WH-MX-01"},
}

ANOMALY_PRIORITY = [
    "E01_疑似欺诈/高危盗刷",
    "E02_支付状态冲突",
    "E03_重复下单",
    "E04_超卖缺货",
    "E05_清关税号缺失",
    "E06_地址/邮编不可达",
]

BASE_CONF = {
    "E01_疑似欺诈/高危盗刷": 85,
    "E02_支付状态冲突": 90,
    "E03_重复下单": 80,
    "E04_超卖缺货": 85,
    "E05_清关税号缺失": 85,
    "E06_地址/邮编不可达": 80,
}

TEAM_SLA_MANUAL = {
    "E01_疑似欺诈/高危盗刷": ("风控审核组", "2h"),
    "E02_支付状态冲突": ("财务结算组", "4h"),
    "E03_重复下单": ("客服运营组", "6h"),
    "E04_超卖缺货": ("供应链计划组", "8h"),
    "E05_清关税号缺失": ("关务合规组", "12h"),
    "E06_地址/邮编不可达": ("客服运营组", "12h"),
}

# 60 笔圣诞季疑似异常订单的设计蓝图（覆盖 12 误报 + 38 单一异常 + 10 复合异常 = 60）
# 字段: (idx, dt_str, channel, sku, qty, oms_tag, scenario_code, extra_cfg)
# scenario_code 决定原始输入字段的真实构造，后续全部由规则引擎从原始表重新推导！
ORDER_BLUEPRINTS = [
    # --- 12 笔正常误报订单 (FP01 ~ FP12) ---
    (1, "2025-12-18 09:12:00", "Amazon US", "BB-1000", 2, "E01_疑似欺诈/高危盗刷", "FP_HIGH_VALUE", {"risk": 76}),
    (2, "2025-12-18 11:25:00", "Shopify独立站", "CS-200", 2, "E01_疑似欺诈/高危盗刷", "FP_HIGH_VALUE", {"risk": 74}),
    (3, "2025-12-18 14:40:00", "TikTok Shop US", "TK-100", 3, "E01_疑似欺诈/高危盗刷", "FP_HIGH_VALUE", {"risk": 78}),
    (4, "2025-12-18 16:05:00", "Amazon US", "NB-DB01", 2, "E03_重复下单", "FP_DUP_CONFIRMED", {"gap": 12}),
    (5, "2025-12-19 08:30:00", "Shopify独立站", "TK-100", 2, "E03_重复下单", "FP_DUP_CONFIRMED", {"gap": 8}),
    (6, "2025-12-19 10:15:00", "TikTok Shop UK", "BF-150", 2, "E03_重复下单", "FP_DUP_CONFIRMED", {"gap": 22}),
    (7, "2025-12-24 14:20:00", "Amazon US", "FM-02", 2, "E04_超卖缺货", "FP_INBOUND_48H", {}),
    (8, "2025-12-19 17:45:00", "Amazon EU(DE)", "CM-90", 1, "E04_超卖缺货", "FP_INBOUND_48H", {}),
    (9, "2025-12-20 09:50:00", "Shopify独立站", "BS-4", 1, "E06_地址/邮编不可达", "FP_ADDR_MINOR", {"addr_status": "Corrected_Minor"}),
    (10, "2025-12-20 12:10:00", "TikTok Shop UK", "FW-80", 2, "E06_地址/邮编不可达", "FP_ADDR_REMOTE", {"addr_status": "Verified"}),
    (11, "2025-12-20 15:35:00", "Amazon EU(DE)", "MB-300", 1, "E05_清关税号缺失", "FP_TAX_FBA_EXEMPT", {}),
    (12, "2025-12-20 18:00:00", "Mercado Libre MX", "NB-DB01", 2, "E05_清关税号缺失", "FP_TAX_VALID_MX", {}),

    # --- E01 主异常：9 笔 (6 单一 + 3 复合: E01+E02, E01+E06, E01+E02+E06) ---
    (13, "2025-12-18 19:22:00", "Shopify独立站", "BB-1000", 3, "E01_疑似欺诈/高危盗刷", "E01_STRONG", {"risk": 94, "black": "是"}),
    (14, "2025-12-19 02:14:00", "Shopify独立站", "CS-200", 2, "E01_疑似欺诈/高危盗刷", "E01_STRONG", {"risk": 91, "black": "是"}),
    (15, "2025-12-19 21:08:00", "Amazon US", "BB-1000", 2, "E01_疑似欺诈/高危盗刷", "E01_IP_AVS", {"risk": 86}),
    (16, "2025-12-20 03:45:00", "TikTok Shop US", "FM-02", 4, "E01_疑似欺诈/高危盗刷", "E01_DEV_CVV", {"risk": 88}),
    (17, "2025-12-21 04:18:00", "Shopify独立站", "CM-90", 2, "E01_疑似欺诈/高危盗刷", "E01_BORDER", {"risk": 82}),
    (18, "2025-12-21 15:30:00", "TikTok Shop UK", "MB-300", 2, "E06_地址/邮编不可达", "E01_BORDER", {"risk": 81}),  # OMS标错 + 边界 => 中/低置信
    (19, "2025-12-22 01:12:00", "Shopify独立站", "BB-1000", 2, "E01_疑似欺诈/高危盗刷", "COMP_E01_E02", {"risk": 93, "gw": "Chargeback"}),
    (20, "2025-12-22 05:40:00", "TikTok Shop US", "CS-200", 2, "E01_疑似欺诈/高危盗刷", "COMP_E01_E06", {"risk": 89}),
    (21, "2025-12-23 02:05:00", "Shopify独立站", "BB-1000", 3, "E01_疑似欺诈/高危盗刷", "COMP_E01_E02_E06", {"risk": 96, "gw": "Failed"}),

    # --- E02 主异常：9 笔 (7 单一 + 2 复合: E02+E03, E02+E04) ---
    (22, "2025-12-18 22:10:00", "Amazon US", "CS-200", 1, "E02_支付状态冲突", "E02_FAILED", {}),
    (23, "2025-12-19 14:55:00", "Shopify独立站", "MB-300", 2, "E02_支付状态冲突", "E02_CHARGEBACK", {}),
    (24, "2025-12-20 08:20:00", "Amazon EU(DE)", "BB-1000", 1, "E02_支付状态冲突", "E02_REFUNDED", {}),
    (25, "2025-12-20 20:15:00", "Mercado Libre MX", "CS-200", 1, "E02_支付状态冲突", "E02_FAILED_AMT", {}),
    (26, "2025-12-21 09:40:00", "TikTok Shop US", "BS-4", 2, "E02_支付状态冲突", "E02_DUP_CAP", {}),
    (27, "2025-12-21 18:22:00", "Shopify独立站", "FM-02", 1, "E02_支付状态冲突", "E02_PENDING", {}),
    (28, "2025-12-22 11:05:00", "Amazon US", "TK-100", 2, "E03_重复下单", "E02_PENDING", {}),  # OMS标错 + Pending => 中置信
    (29, "2025-12-22 16:30:00", "TikTok Shop UK", "BF-150", 3, "E02_支付状态冲突", "COMP_E02_E03", {"gap": 6}),
    (30, "2025-12-23 10:15:00", "Amazon US", "FM-02", 2, "E02_支付状态冲突", "COMP_E02_E04", {"gw": "Failed"}),

    # --- E03 主异常：8 笔 (6 单一 + 2 复合: E03+E04, E03+E06) ---
    (31, "2025-12-18 15:10:00", "Amazon US", "NB-DB01", 2, "E03_重复下单", "E03_FAST", {"gap": 4}),
    (32, "2025-12-19 11:42:00", "TikTok Shop US", "TK-100", 2, "E03_重复下单", "E03_FAST", {"gap": 7}),
    (33, "2025-12-20 14:25:00", "Shopify独立站", "BF-150", 2, "E03_重复下单", "E03_FAST", {"gap": 11}),
    (34, "2025-12-21 12:18:00", "Amazon EU(DE)", "FW-80", 3, "E03_重复下单", "E03_SLOW", {"gap": 24}),
    (35, "2025-12-22 09:33:00", "Mercado Libre MX", "NB-DB01", 2, "E03_重复下单", "E03_SLOW", {"gap": 27}),
    (36, "2025-12-23 14:50:00", "TikTok Shop UK", "TK-100", 2, "E02_支付状态冲突", "E03_SLOW", {"gap": 29}),  # OMS标错 + 慢间隔 => 低置信65!
    (37, "2025-12-23 16:40:00", "Amazon US", "TK-100", 3, "E03_重复下单", "COMP_E03_E04", {"gap": 5}),
    (38, "2025-12-24 08:20:00", "TikTok Shop US", "BS-4", 1, "E03_重复下单", "COMP_E03_E06", {"gap": 9}),

    # --- E04 主异常：8 笔 (7 单一 + 1 复合: E04+E05) ---
    (39, "2025-12-23 18:05:00", "Amazon US", "TK-100", 4, "E04_超卖缺货", "E04_ZERO", {}),
    (40, "2025-12-24 09:45:00", "Shopify独立站", "BB-1000", 2, "E04_超卖缺货", "E04_ZERO", {}),
    (41, "2025-12-21 14:10:00", "Amazon EU(DE)", "CS-200", 2, "E04_超卖缺货", "E04_ZERO", {}),
    (42, "2025-12-24 12:20:00", "TikTok Shop US", "TK-100", 3, "E04_超卖缺货", "E04_ZERO", {}),
    (43, "2025-12-22 19:50:00", "Mercado Libre MX", "MB-300", 2, "E04_超卖缺货", "E04_PARTIAL", {}),
    (44, "2025-12-23 11:30:00", "Amazon US", "CM-90", 2, "E04_超卖缺货", "E04_PARTIAL", {}),
    (45, "2025-12-24 10:15:00", "TikTok Shop UK", "FM-02", 2, "E06_地址/邮编不可达", "E04_PARTIAL", {}),  # OMS标错 + 部分缺货 => 中置信70
    (46, "2025-12-24 11:40:00", "Mercado Libre MX", "BB-1000", 1, "E04_超卖缺货", "COMP_E04_E05", {}),

    # --- E05 主异常：7 笔 (5 单一 + 2 复合: E05+E06) ---
    (47, "2025-12-18 20:40:00", "Mercado Libre MX", "CS-200", 1, "E05_清关税号缺失", "E05_MISSING", {}),
    (48, "2025-12-19 23:15:00", "Mercado Libre MX", "FM-02", 2, "E05_清关税号缺失", "E05_MISSING", {}),
    (49, "2025-12-20 22:05:00", "Amazon EU(DE)", "TK-100", 2, "E05_清关税号缺失", "E05_EU_CB_MISSING", {}),
    (50, "2025-12-21 20:30:00", "Amazon EU(DE)", "BF-150", 3, "E05_清关税号缺失", "E05_EU_CB_INVALID", {}),
    (51, "2025-12-22 21:10:00", "Mercado Libre MX", "BS-4", 2, "E06_地址/邮编不可达", "E05_INVALID", {}),  # OMS标错 + 格式非法 => 中置信70
    (52, "2025-12-23 18:25:00", "Mercado Libre MX", "CM-90", 1, "E05_清关税号缺失", "COMP_E05_E06", {}),
    (53, "2025-12-24 13:05:00", "Amazon EU(DE)", "BS-4", 2, "E05_清关税号缺失", "COMP_E05_E06_EU", {}),

    # --- E06 主异常：7 笔 (7 单一) ---
    (54, "2025-12-18 17:30:00", "Amazon US", "MB-300", 1, "E06_地址/邮编不可达", "E06_BOTH", {}),
    (55, "2025-12-19 16:20:00", "TikTok Shop US", "NB-DB01", 3, "E06_地址/邮编不可达", "E06_POBOX", {}),
    (56, "2025-12-20 19:12:00", "Shopify独立站", "BF-150", 2, "E06_地址/邮编不可达", "E06_BOTH", {}),
    (57, "2025-12-21 16:50:00", "TikTok Shop UK", "BS-4", 2, "E06_地址/邮编不可达", "E06_NO_DOOR", {}),
    (58, "2025-12-22 14:40:00", "Amazon EU(DE)", "FW-80", 2, "E06_地址/邮编不可达", "E06_NO_DOOR", {}),
    (59, "2025-12-23 19:55:00", "Amazon US", "FW-80", 2, "E03_重复下单", "E06_NO_DOOR", {}),  # OMS标错 + 缺门牌 => 低置信65!
    (60, "2025-12-24 15:20:00", "TikTok Shop US", "BF-150", 2, "E06_地址/邮编不可达", "E06_ZIP_BAD", {}),
]

assert len(ORDER_BLUEPRINTS) == 60

# 按下单时间升序排列，分配正式订单号 ORD-XM-001 ~ ORD-XM-060
ORDER_BLUEPRINTS_SORTED = sorted(ORDER_BLUEPRINTS, key=lambda x: x[1])

NAMES = [
    "Emily Carter", "Liam Johnson", "Sophia Martinez", "Noah Williams", "Olivia Brown",
    "Lucas Garcia", "Mia Rodriguez", "Ethan Davis", "Ava Miller", "Mason Wilson",
    "Lukas Weber", "Hannah Mueller", "Carlos Hernandez", "Sofia Lopez", "Oliver Smith",
    "Amelia Taylor", "Mateo Sanchez", "Isabella Torres", "James Anderson", "Charlotte Thomas",
]

STREETS_OK = {
    "US": ("742 Evergreen Terrace, Austin, TX", "78701"),
    "UK": ("24 Baker Street, London", "NW1 6XE"),
    "DE": ("Friedrichstrasse 118, Berlin", "10117"),
    "MX": ("Av. Paseo de la Reforma 250, CDMX", "06600"),
}


def orig_amount_from_usd(usd_total, ccy):
    if ccy == "USD":
        return round(usd_total, 2)
    # 转为原币种（取整到 0.5 或整数便于真实感）
    cny = usd_total * USD_CNY
    raw = cny / FX_TO_CNY[ccy]
    if ccy == "MXN":
        return round(raw, 0)
    return round(raw, 2)


def build_raw_records():
    orders = []
    pay_rows = []
    dup_window_rows = []
    addr_rows = []
    tax_rows = []

    # 先构建订单、支付、重复窗、地址、税号五类原始记录
    for seq, bp in enumerate(ORDER_BLUEPRINTS_SORTED, 1):
        _, dt_str, ch, sku, qty, oms_tag, sc, cfg = bp
        oid = f"ORD-XM-{seq:03d}"
        ch_info = CHANNELS[ch]
        ccy = ch_info["ccy"]
        country = ch_info["country"]
        wh_code = ch_info["wh"]
        # 欧盟直邮清关测试单改走杭州跨境直邮仓
        if sc in ("E05_EU_CB_MISSING", "E05_EU_CB_INVALID", "COMP_E05_E06_EU"):
            wh_code = "WH-HZ-CB"
        wh_name = WAREHOUSES[wh_code]

        sku_info = SKU_MAP[sku]
        usd_unit = sku_info[3]
        orig_amt = orig_amount_from_usd(usd_unit * qty, ccy)

        buyer_id = f"BY-{country}-{1000 + seq}"
        recv_name = NAMES[(seq - 1) % len(NAMES)]
        street, zipcode = STREETS_OK[country]
        contact = f"buyer{seq:03d}@mail-demo.example"

        # 默认正常基线值
        oms_pay_status = "已支付"
        gw_status = "Succeeded"
        gw_amt = orig_amt
        avs = "Match"
        cvv = "Pass"
        tds = "Pass"
        risk_score = 18 + (seq * 7) % 35  # 正常 18~52
        dev_reuse = 1
        ip_country = country
        proxy_ip = "否"
        blacklist = "否"

        # 地址默认正常
        zip_valid = "合法"
        carrier_reach = "可达"
        addr_api = "Verified"
        addr_note = "标准住宅地址校验通过"

        # 税号默认
        fulfill_mode = "跨境直邮" if wh_code == "WH-HZ-CB" else "本地仓FBA或海外仓"
        if country == "MX":
            tax_required = "是"
            tax_type = "MX_RFC"
            tax_val = f"HECA900101{seq:02d}A"
            tax_valid = "有效"
            customs_chk = "放行"
        elif country == "DE" and fulfill_mode == "跨境直邮":
            tax_required = "是"
            tax_type = "EU_IOSS_VAT"
            tax_val = f"DE{280000000 + seq}"
            tax_valid = "有效"
            customs_chk = "放行"
        else:
            tax_required = "否"
            tax_type = "US_None" if country == "US" else ("UK_None" if country == "UK" else "EU_Local_FBA")
            tax_val = ""
            tax_valid = "无需"
            customs_chk = "放行"

        # 是否需要构造库存不足（供后续库存流水生成器使用）
        want_oos = None  # None / "ZERO" / "PARTIAL" / "INBOUND_48H"

        # 根据 scenario_code 注入真实原始信号
        if sc == "FP_HIGH_VALUE":
            risk_score = cfg["risk"]  # 74~78 (<80)
        elif sc == "FP_DUP_CONFIRMED":
            dup_window_rows.append({
                "oid": oid,
                "prev_oid": f"ORD-PRE-{seq:03d}",
                "gap": cfg["gap"],
                "same_all": "是",
                "buyer_confirm": "买家确认双份购买",
            })
        elif sc == "FP_INBOUND_48H":
            want_oos = "INBOUND_48H"
        elif sc == "FP_ADDR_MINOR":
            addr_api = "Corrected_Minor"
            addr_note = "街道缩写St→Street自动标准化，可正常派送"
        elif sc == "FP_ADDR_REMOTE":
            carrier_reach = "偏远附加费可达"
            addr_api = "Verified"
            addr_note = "苏格兰高地偏远邮编，承运商可派送(含附加费)"
        elif sc == "FP_TAX_FBA_EXEMPT":
            tax_required = "否"
            tax_val = ""
            tax_valid = "无需"
            customs_chk = "放行"
        elif sc == "FP_TAX_VALID_MX":
            tax_required = "是"
            tax_val = "LOPS880512MX9"
            tax_valid = "有效"
            customs_chk = "放行"

        # --- E01 类 ---
        elif sc == "E01_STRONG":
            risk_score = cfg["risk"]
            blacklist = cfg["black"]
            avs = "Fail"
            tds = "Challenge_Fail"
        elif sc == "E01_IP_AVS":
            risk_score = cfg["risk"]
            ip_country = "NG"
            proxy_ip = "是"
            avs = "Fail"
        elif sc == "E01_DEV_CVV":
            risk_score = cfg["risk"]
            dev_reuse = 4
            cvv = "Fail"
        elif sc == "E01_BORDER":
            risk_score = cfg["risk"]  # 81~82, blacklist=否 => 边界减分
            blacklist = "否"
            avs = "Partial"
        elif sc == "COMP_E01_E02":
            risk_score = cfg["risk"]
            blacklist = "是"
            gw_status = cfg["gw"]
            gw_amt = 0.0
        elif sc == "COMP_E01_E06":
            risk_score = cfg["risk"]
            ip_country = "RU"
            proxy_ip = "是"
            avs = "Fail"
            zipcode = "99999-XXX"
            zip_valid = "非法"
            carrier_reach = "不可达POBox或禁运区"
            addr_api = "Invalid_Unreachable"
            addr_note = "邮编非法且为禁运转发仓PO Box"
        elif sc == "COMP_E01_E02_E06":
            risk_score = cfg["risk"]
            blacklist = "是"
            ip_country = "UA"
            proxy_ip = "是"
            avs = "Fail"
            gw_status = cfg["gw"]
            gw_amt = 0.0
            zipcode = "00000"
            zip_valid = "非法"
            carrier_reach = "不可达POBox或禁运区"
            addr_api = "Invalid_Unreachable"
            addr_note = "高危盗刷单叠加支付失败与虚假邮编"

        # --- E02 类 ---
        elif sc == "E02_FAILED":
            gw_status = "Failed"
            gw_amt = 0.0
        elif sc == "E02_CHARGEBACK":
            gw_status = "Chargeback"
            gw_amt = 0.0
        elif sc == "E02_REFUNDED":
            gw_status = "Refunded"
            gw_amt = 0.0
        elif sc == "E02_FAILED_AMT":
            gw_status = "Failed"
            gw_amt = 0.0
        elif sc == "E02_DUP_CAP":
            gw_status = "Duplicate_Capture"
            gw_amt = round(orig_amt * 2, 2)
        elif sc == "E02_PENDING":
            gw_status = "Pending"
            gw_amt = orig_amt  # 仅 Pending 状态冲突，不叠加金额差
        elif sc == "COMP_E02_E03":
            gw_status = "Duplicate_Capture"
            gw_amt = round(orig_amt * 2, 2)
            dup_window_rows.append({
                "oid": oid,
                "prev_oid": f"ORD-PRE-{seq:03d}",
                "gap": cfg["gap"],
                "same_all": "是",
                "buyer_confirm": "未联系/无备注",
            })
        elif sc == "COMP_E02_E04":
            gw_status = cfg["gw"]
            gw_amt = 0.0
            want_oos = "ZERO"

        # --- E03 类 ---
        elif sc == "E03_FAST":
            dup_window_rows.append({
                "oid": oid,
                "prev_oid": f"ORD-PRE-{seq:03d}",
                "gap": cfg["gap"],
                "same_all": "是",
                "buyer_confirm": "未联系/无备注",
            })
        elif sc == "E03_SLOW":
            dup_window_rows.append({
                "oid": oid,
                "prev_oid": f"ORD-PRE-{seq:03d}",
                "gap": cfg["gap"],
                "same_all": "是",
                "buyer_confirm": "待客服外呼核实",
            })
        elif sc == "COMP_E03_E04":
            dup_window_rows.append({
                "oid": oid,
                "prev_oid": f"ORD-PRE-{seq:03d}",
                "gap": cfg["gap"],
                "same_all": "是",
                "buyer_confirm": "未联系/无备注",
            })
            want_oos = "ZERO"
        elif sc == "COMP_E03_E06":
            dup_window_rows.append({
                "oid": oid,
                "prev_oid": f"ORD-PRE-{seq:03d}",
                "gap": cfg["gap"],
                "same_all": "是",
                "buyer_confirm": "未联系/无备注",
            })
            zipcode = "8888X"
            zip_valid = "非法"
            carrier_reach = "不可达POBox或禁运区"
            addr_api = "Invalid_Unreachable"
            addr_note = "重复下单且邮编格式错误"

        # --- E04 类 ---
        elif sc == "E04_ZERO":
            want_oos = "ZERO"
        elif sc == "E04_PARTIAL":
            want_oos = "PARTIAL"
        elif sc == "COMP_E04_E05":
            want_oos = "ZERO"
            tax_val = ""
            tax_valid = "缺失"
            customs_chk = "扣关风险"

        # --- E05 类 ---
        elif sc == "E05_MISSING":
            tax_val = ""
            tax_valid = "缺失"
            customs_chk = "扣关风险"
        elif sc == "E05_EU_CB_MISSING":
            tax_val = ""
            tax_valid = "缺失"
            customs_chk = "扣关风险"
        elif sc == "E05_EU_CB_INVALID":
            tax_val = "DE-INVALID-99"
            tax_valid = "格式非法"
            customs_chk = "扣关风险"
        elif sc == "E05_INVALID":
            tax_val = "RFC12345"
            tax_valid = "格式非法"
            customs_chk = "扣关风险"
        elif sc == "COMP_E05_E06":
            tax_val = ""
            tax_valid = "缺失"
            customs_chk = "扣关风险"
            zipcode = "0000"
            zip_valid = "非法"
            carrier_reach = "不可达POBox或禁运区"
            addr_api = "Invalid_Unreachable"
            addr_note = "墨西哥邮编仅4位(非法)且无RFC税号"
        elif sc == "COMP_E05_E06_EU":
            tax_val = ""
            tax_valid = "缺失"
            customs_chk = "扣关风险"
            street = "Hauptstrasse (No House Number), Berlin"
            zip_valid = "合法"
            carrier_reach = "缺失门牌号"
            addr_api = "Invalid_Unreachable"
            addr_note = "缺失门牌号无法投递且缺少IOSS/VAT税号"

        # --- E06 类 ---
        elif sc == "E06_BOTH":
            zipcode = "999XX"
            zip_valid = "非法"
            carrier_reach = "不可达POBox或禁运区"
            addr_api = "Invalid_Unreachable"
            addr_note = "邮编格式非法且为PO Box大件拒收"
        elif sc == "E06_POBOX":
            street = "PO Box 4029, Miami, FL"
            zip_valid = "合法"
            carrier_reach = "不可达POBox或禁运区"
            addr_api = "Invalid_Unreachable"
            addr_note = "PO Box地址不接受大体积母婴箱装派送"
        elif sc == "E06_NO_DOOR":
            street = "High Street (Missing Door No.), Manchester" if country == "UK" else "Oak Ave (Missing No.), Dallas, TX"
            if country == "DE":
                street = "Berliner Allee (Ohne Hausnummer), Munich"
            zip_valid = "合法"
            carrier_reach = "缺失门牌号"
            addr_api = "Invalid_Unreachable"
            addr_note = "邮编合法但缺失具体门牌号，需联系买家补全"
        elif sc == "E06_ZIP_BAD":
            zipcode = "1001"
            zip_valid = "非法"
            carrier_reach = "可达"
            addr_api = "Invalid_Unreachable"
            addr_note = "美国邮编仅4位，格式校验不通过"
        else:
            raise ValueError(f"Unknown scenario {sc}")

        orders.append({
            "oid": oid,
            "dt": dt_str,
            "channel": ch,
            "country": country,
            "buyer_id": buyer_id,
            "recv_name": recv_name,
            "sku": sku,
            "sku_name": sku_info[1],
            "qty": qty,
            "ccy": ccy,
            "orig_amt": orig_amt,
            "oms_tag": oms_tag,
            "oms_status": "待审核(预警挂起)",
            "wh_code": wh_code,
            "wh_name": wh_name,
            "tax_val": tax_val,
            "street": street,
            "zipcode": zipcode,
            "contact": contact,
            "_want_oos": want_oos,
        })

        pay_rows.append({
            "oid": oid,
            "pay_channel": ch_info["pay"],
            "tx_id": f"TX-{seq:05d}-XM",
            "oms_pay_status": oms_pay_status,
            "gw_status": gw_status,
            "gw_amt": gw_amt,
            "avs": avs,
            "cvv": cvv,
            "tds": tds,
            "risk_score": risk_score,
            "dev_reuse": dev_reuse,
            "ip_country": ip_country,
            "recv_country": country,
            "proxy_ip": proxy_ip,
            "blacklist": blacklist,
        })

        addr_rows.append({
            "oid": oid,
            "channel": ch,
            "country": country,
            "zipcode": zipcode,
            "zip_valid": zip_valid,
            "carrier_reach": carrier_reach,
            "addr_api": addr_api,
            "addr_note": addr_note,
        })

        tax_rows.append({
            "oid": oid,
            "country": country,
            "fulfill_mode": fulfill_mode,
            "tax_required": tax_required,
            "tax_type": tax_type,
            "tax_val": tax_val if tax_val else "（空）",
            "tax_valid": tax_valid,
            "customs_chk": customs_chk,
        })

    # 构建多仓库存快照 + 严格按时间顺序扣减的库存占用明细
    # 先计算每个 (wh_code, sku) 在“首次触发超卖之前”所有正常锁库单的累计需求量
    pair_orders = defaultdict(list)
    for o in orders:
        pair_orders[(o["wh_code"], o["sku"])].append(o)

    init_atp = {}
    for wh_code in WAREHOUSES:
        for sku_row in SKUS:
            sku = sku_row[0]
            olist = pair_orders.get((wh_code, sku), [])
            # 找出最早的 want_oos 订单
            first_oos_idx = None
            for i, o in enumerate(olist):
                if o["_want_oos"] is not None:
                    first_oos_idx = i
                    break
            if first_oos_idx is None:
                # 全部可满足：初始 ATP = 总需求 + 15
                total_need = sum(o["qty"] for o in olist)
                init_atp[(wh_code, sku)] = total_need + 15
            else:
                # 满足 first_oos_idx 之前的所有单；如果后面还有正常单，确保这里不会冲突
                # 检查 first_oos_idx 之后是否还有正常单：若后面有非 oos 单且 qty <= residual，则 ok；
                # 为防止后序正常单被前面 oos 卡死，检查所有 want_oos 的位置
                pre_sum = sum(o["qty"] for o in olist[:first_oos_idx])
                first_oos_type = olist[first_oos_idx]["_want_oos"]
                if first_oos_type == "PARTIAL":
                    # 留 1 件余量（需求均 >= 2），使扣减前 ATP = 1 < qty
                    init_atp[(wh_code, sku)] = pre_sum + 1
                else:
                    # ZERO 或 INBOUND_48H：扣减前 ATP = 0
                    init_atp[(wh_code, sku)] = pre_sum
                # 验证 first_oos_idx 之后没有非 oos 单被误伤
                for o_after in olist[first_oos_idx + 1:]:
                    if o_after["_want_oos"] is None:
                        # 若存在后序正常单且余量不足，说明该 (wh, sku) 组合冲突
                        if (init_atp[(wh_code, sku)] - pre_sum) < o_after["qty"]:
                            raise RuntimeError(
                                f"Inventory conflict on {(wh_code, sku)} after {olist[first_oos_idx]['oid']}: {o_after['oid']}"
                            )

    # 生成附件03 Sheet1（分仓快照）与 Sheet2（逐单扣减明细）
    inv_snapshot_rows = []
    for wh_code, wh_name in WAREHOUSES.items():
        for sku_row in SKUS:
            sku, sku_name = sku_row[0], sku_row[1]
            atp = init_atp[(wh_code, sku)]
            locked = 6 + (abs(hash(wh_code + sku)) % 12)
            phys = atp + locked
            warn_flag = "低库存/超卖高风险" if atp <= 3 else "正常"
            inv_snapshot_rows.append({
                "wh_code": wh_code,
                "wh_name": wh_name,
                "sku": sku,
                "sku_name": sku_name,
                "phys": phys,
                "locked": locked,
                "atp": atp,
                "warn_flag": warn_flag,
            })

    running_atp = dict(init_atp)
    inv_alloc_rows = []
    for o in orders:
        key = (o["wh_code"], o["sku"])
        before = running_atp[key]
        qty = o["qty"]
        if before >= qty:
            res = "成功"
            after = before - qty
            running_atp[key] = after
            inbound_48h = "否"
        else:
            res = "库存不足"
            after = before  # 锁库失败不扣减
            inbound_48h = "是" if o["_want_oos"] == "INBOUND_48H" else "否"
        inv_alloc_rows.append({
            "oid": o["oid"],
            "dt": o["dt"],
            "wh_code": o["wh_code"],
            "wh_name": o["wh_name"],
            "sku": o["sku"],
            "qty": qty,
            "before_atp": before,
            "after_atp": after,
            "wms_res": res,
            "inbound_48h": inbound_48h,
        })

    return orders, pay_rows, dup_window_rows, inv_snapshot_rows, inv_alloc_rows, addr_rows, tax_rows


def write_attachments(orders, pay_rows, dup_window_rows, inv_snapshot_rows, inv_alloc_rows, addr_rows, tax_rows):
    # 附件01_圣诞季疑似异常订单明细.xlsx
    wb1 = openpyxl.Workbook()
    ws = wb1.active
    ws.title = "疑似异常订单池"
    cols1 = [
        "订单号", "下单时间(UTC)", "渠道站点", "国家/地区", "买家ID", "收货人姓名",
        "SKU编码", "品名", "购买数量", "原币种", "原币订单金额", "OMS初筛预警标签",
        "OMS订单状态", "物流履约仓", "税号字段(RFC/EORI/VAT)", "收货地址_街道与城市",
        "收货邮编", "收货联系邮箱"
    ]
    write_title(ws, "棉朵BloomBaby 圣诞季(2025-12-18~12-24) 60笔疑似异常订单明细（快照：2025-12-24 23:59 UTC）", len(cols1))
    ws.append(cols1)
    style_header(ws, 2, len(cols1))
    for o in orders:
        ws.append([
            o["oid"], o["dt"], o["channel"], o["country"], o["buyer_id"], o["recv_name"],
            o["sku"], o["sku_name"], o["qty"], o["ccy"], o["orig_amt"], o["oms_tag"],
            o["oms_status"], o["wh_name"], o["tax_val"] if o["tax_val"] else "（空）",
            o["street"], o["zipcode"], o["contact"]
        ])
    wrap_all(ws, 2)
    autowidth(ws, [13, 20, 18, 10, 14, 16, 10, 24, 9, 8, 13, 22, 16, 16, 18, 32, 12, 24])

    ws1b = wb1.create_sheet("SKU基础档案")
    cols1b = ["SKU编码", "品名", "一级类目", "参考售价(USD)", "单件毛重(kg)", "是否高客单大件"]
    write_title(ws1b, "棉朵BloomBaby 核心跨境SKU基础档案（10个SKU）", len(cols1b))
    ws1b.append(cols1b)
    style_header(ws1b, 2, len(cols1b))
    for s in SKUS:
        ws1b.append(list(s))
    wrap_all(ws1b, 2)
    autowidth(ws1b, [12, 26, 14, 14, 14, 14])
    wb1.save(os.path.join(ATT_DIR, "附件01_圣诞季疑似异常订单明细.xlsx"))

    # 附件02_支付网关与风控信号流水.xlsx
    wb2 = openpyxl.Workbook()
    ws2 = wb2.active
    ws2.title = "支付网关核验流水"
    cols2 = [
        "订单号", "支付通道", "网关交易流水号", "OMS记录支付状态", "网关实际状态",
        "网关实收金额(原币)", "AVS地址校验", "CVV校验", "3DS验证", "风控评分(0-100)",
        "设备指纹复用买家数", "下单IP国家", "收货国家", "是否代理或高危IP", "是否命中黑名单卡BIN或设备"
    ]
    write_title(ws2, "棉朵BloomBaby 圣诞季60笔订单支付网关核验与风控信号流水", len(cols2))
    ws2.append(cols2)
    style_header(ws2, 2, len(cols2))
    for p in pay_rows:
        ws2.append([
            p["oid"], p["pay_channel"], p["tx_id"], p["oms_pay_status"], p["gw_status"],
            p["gw_amt"], p["avs"], p["cvv"], p["tds"], p["risk_score"],
            p["dev_reuse"], p["ip_country"], p["recv_country"], p["proxy_ip"], p["blacklist"]
        ])
    wrap_all(ws2, 2)
    autowidth(ws2, [13, 15, 16, 15, 18, 16, 12, 10, 15, 14, 16, 12, 10, 15, 20])

    ws2b = wb2.create_sheet("同买家近24h历史订单窗")
    cols2b = ["订单号", "关联前置订单号", "时间间隔(分钟)", "同SKU同数量同地址", "买家备注/客服确认状态"]
    write_title(ws2b, "同买家近24h重复提交关联订单窗（用于ANO-03重复下单判定）", len(cols2b))
    ws2b.append(cols2b)
    style_header(ws2b, 2, len(cols2b))
    for d in dup_window_rows:
        ws2b.append([d["oid"], d["prev_oid"], d["gap"], d["same_all"], d["buyer_confirm"]])
    wrap_all(ws2b, 2)
    autowidth(ws2b, [14, 16, 15, 18, 24])
    wb2.save(os.path.join(ATT_DIR, "附件02_支付网关与风控信号流水.xlsx"))

    # 附件03_多仓可售库存与超卖核验表.xlsx
    wb3 = openpyxl.Workbook()
    ws3 = wb3.active
    ws3.title = "圣诞季分仓可用库存快照"
    cols3 = ["仓库编码", "仓库名称", "SKU编码", "品名", "快照物理库存", "已锁库在途占用", "净可售库存(ATP)", "超卖预警状态"]
    write_title(ws3, "棉朵BloomBaby 圣诞季四仓×10SKU期初可售库存(ATP)快照", len(cols3))
    ws3.append(cols3)
    style_header(ws3, 2, len(cols3))
    for r in inv_snapshot_rows:
        ws3.append([r["wh_code"], r["wh_name"], r["sku"], r["sku_name"], r["phys"], r["locked"], r["atp"], r["warn_flag"]])
    wrap_all(ws3, 2)
    autowidth(ws3, [12, 16, 10, 26, 14, 15, 15, 18])

    ws3b = wb3.create_sheet("订单级库存占用明细")
    cols3b = [
        "订单号", "下单时间(UTC)", "仓库编码", "仓库名称", "SKU编码",
        "申请锁库数量", "扣减前仓余ATP", "扣减后仓余ATP", "WMS锁库结果", "是否有在途调拨48h内补齐"
    ]
    write_title(ws3b, "60笔订单按时间顺序WMS锁库与ATP逐单扣减明细（锁库失败不扣减ATP）", len(cols3b))
    ws3b.append(cols3b)
    style_header(ws3b, 2, len(cols3b))
    for r in inv_alloc_rows:
        ws3b.append([
            r["oid"], r["dt"], r["wh_code"], r["wh_name"], r["sku"],
            r["qty"], r["before_atp"], r["after_atp"], r["wms_res"], r["inbound_48h"]
        ])
    wrap_all(ws3b, 2)
    autowidth(ws3b, [13, 20, 12, 16, 10, 13, 14, 14, 13, 22])
    wb3.save(os.path.join(ATT_DIR, "附件03_多仓可售库存与超卖核验表.xlsx"))

    # 附件04_跨境地址校验与清关税号核查表.xlsx
    wb4 = openpyxl.Workbook()
    ws4 = wb4.active
    ws4.title = "地址与邮编API校验结果"
    cols4 = ["订单号", "渠道站点", "国家/地区", "原始收货邮编", "邮编格式校验", "承运商网点可达性", "地址校验API状态", "备注说明"]
    write_title(ws4, "60笔跨境订单收货地址与邮编API校验明细", len(cols4))
    ws4.append(cols4)
    style_header(ws4, 2, len(cols4))
    for a in addr_rows:
        ws4.append([
            a["oid"], a["channel"], a["country"], a["zipcode"],
            a["zip_valid"], a["carrier_reach"], a["addr_api"], a["addr_note"]
        ])
    wrap_all(ws4, 2)
    autowidth(ws4, [13, 18, 10, 14, 13, 22, 20, 34])

    ws4b = wb4.create_sheet("清关税号与跨境合规核查")
    cols4b = ["订单号", "国家/地区", "履约模式", "是否强制清关税号", "要求税号类型", "订单填写税号", "税号格式校验", "海关预检结论"]
    write_title(ws4b, "60笔跨境订单清关税号(RFC/IOSS/VAT)与海关预检核查表", len(cols4b))
    ws4b.append(cols4b)
    style_header(ws4b, 2, len(cols4b))
    for t in tax_rows:
        ws4b.append([
            t["oid"], t["country"], t["fulfill_mode"], t["tax_required"],
            t["tax_type"], t["tax_val"], t["tax_valid"], t["customs_chk"]
        ])
    wrap_all(ws4b, 2)
    autowidth(ws4b, [13, 10, 18, 16, 15, 18, 13, 14])
    wb4.save(os.path.join(ATT_DIR, "附件04_跨境地址校验与清关税号核查表.xlsx"))

    # 附件05_异常识别规则引擎与判定口径.xlsx
    wb5 = openpyxl.Workbook()
    ws5 = wb5.active
    ws5.title = "异常类型定义与命中规则"
    cols5 = ["规则编号", "异常类型标签", "优先级序", "唯一判定条件（满足任一子条件即命中）", "豁免/误报排除条件", "权威数据来源"]
    write_title(ws5, "棉朵BloomBaby 交易异常识别规则引擎（ANO-01~ANO-06）", len(cols5))
    ws5.append(cols5)
    style_header(ws5, 2, len(cols5))
    rules_1 = [
        ["ANO-01", "E01_疑似欺诈/高危盗刷", 1,
         "满足任一：①风控评分≥80；②是否命中黑名单卡BIN或设备=是；③下单IP国家≠收货国家 且 是否代理或高危IP=是 且 AVS地址校验=Fail；④设备指纹复用买家数≥3 且 CVV校验=Fail",
         "风控评分<80且不满足②③④（如单纯高客单订单风控分70~79），判定为正常误报",
         "附件02《支付网关核验流水》"],
        ["ANO-02", "E02_支付状态冲突", 2,
         "满足任一：①OMS记录支付状态=已支付 且 网关实际状态∈{Failed, Pending, Chargeback, Refunded}；②网关实际状态=Duplicate_Capture(重复扣款)；③|网关实收金额-原币订单金额|>0.01",
         "OMS与网关均为已支付/Succeeded且实收金额误差≤0.01，不命中",
         "附件01《疑似异常订单池》+附件02《支付网关核验流水》"],
        ["ANO-03", "E03_重复下单", 3,
         "在《同买家近24h历史订单窗》存在关联前置订单，且 时间间隔(分钟)≤30 且 同SKU同数量同地址=是 且 买家备注/客服确认状态≠买家确认双份购买",
         "买家明确备注或客服回访确认为「买家确认双份购买」的圣诞礼盒单，豁免为正常误报",
         "附件02《同买家近24h历史订单窗》"],
        ["ANO-04", "E04_超卖缺货", 4,
         "在《订单级库存占用明细》中 WMS锁库结果=库存不足（扣减前仓余ATP<申请锁库数量）且 是否有在途调拨48h内补齐=否",
         "WMS锁库成功，或虽当前ATP不足但「是否有在途调拨48h内补齐=是」，豁免为正常误报",
         "附件03《圣诞季分仓可用库存快照》+《订单级库存占用明细》"],
        ["ANO-05", "E05_清关税号缺失", 5,
         "在《清关税号与跨境合规核查》中 是否强制清关税号=是（MX全量强制RFC；DE跨境直邮强制IOSS/VAT）且 税号格式校验∈{缺失, 格式非法}",
         "本地仓FBA发货不强制税号（是否强制=否），或已填有效税号（税号格式校验=有效），不命中",
         "附件04《清关税号与跨境合规核查》"],
        ["ANO-06", "E06_地址/邮编不可达", 6,
         "在《地址与邮编API校验结果》中 地址校验API状态=Invalid_Unreachable（即 邮编格式校验=非法 或 承运商网点可达性∈{不可达POBox或禁运区, 缺失门牌号}）",
         "API状态为Verified或Corrected_Minor（街道缩写微调）或偏远附加费可达，均属正常可达，不命中",
         "附件04《地址与邮编API校验结果》"],
    ]
    for r in rules_1:
        ws5.append(r)
    wrap_all(ws5, 2)
    autowidth(ws5, [10, 22, 10, 48, 36, 28])

    ws5b = wb5.create_sheet("复合判定与置信度分流")
    cols5b = ["规则编号", "模块名称", "精确规则与计算公式", "分档/分流口径与SLA"]
    write_title(ws5b, "复合异常主次判定、置信度评分模型与处置分流矩阵（ANO-07~ANO-09）", len(cols5b))
    ws5b.append(cols5b)
    style_header(ws5b, 2, len(cols5b))
    rules_2 = [
        ["ANO-07", "复合异常主次标签判定",
         "①0类命中：主异常=正常订单(误报)，次异常=无，异常形态=正常误报；②1类命中：主异常=该异常，次异常=无，异常形态=单一异常；③≥2类命中：主异常=优先级序最小(E01>E02>E03>E04>E05>E06)的异常，次异常=其余命中异常按优先级序以'+'拼接，异常形态=复合异常。",
         "受影响异常GMV按主异常汇总，避免复合异常重复计入总GMV；次异常随工单透传协同处置。"],
        ["ANO-08", "置信度评分与分档模型",
         "仅对真实异常订单计分（误报订单记0/N/A）。置信度=clamp(基础分+加分-减分, 50, 100)：\n• 基础分：E01=85 / E02=90 / E03=80 / E04=85 / E05=85 / E06=80；\n• 加分项：①复合异常(命中≥2类)+5；②主异常强信号≥2项+10（E01命中≥2条子条件；E02同时状态冲突且金额差>0.01；E03时间间隔≤15分钟；E04完全断货即扣减前ATP=0；E05税号完全缺失；E06邮编非法且网点不可达）；③OMS初筛标签与最终主异常一致+5；\n• 减分项（边界/待核实信号-15）：E01风控分80~84且未命中黑名单；E02网关为Pending；E03间隔16~30分钟；E04部分缺货(0<扣减前ATP<申请量)；E05税号格式非法(疑似录入笔误)；E06邮编合法仅缺失门牌号。",
         "置信度分档：\n• 高置信(≥85)\n• 中置信(70-84)\n• 低置信(<70)\n误报订单标记为「误报排除(自动放行)」。"],
        ["ANO-09", "处置分流与SLA矩阵",
         "①系统自动拦截：满足任一即自动拦截——(a)主异常=E01且高置信(≥85)，SLA 1h（风控审核组）；(b)主异常=E02且网关∈{Failed,Chargeback,Refunded}，SLA 2h（财务结算组）；(c)主异常=E04且高置信(≥85)，SLA 4h（供应链计划组）。\n②人工复核挂起：其余全部真实异常订单（中/低置信E01、Pending/Duplicate_Capture的E02、全部E03/E05/E06、中/低置信E04）。\n③自动放行(误报解除)：0类命中的正常误报订单，即时放行回流WMS履约。",
         "人工复核处理组与SLA：\n• E01：风控审核组 2h\n• E02：财务结算组 4h\n• E03：客服运营组 6h\n• E04：供应链计划组 8h\n• E05：关务合规组 12h\n• E06：客服运营组 12h\n• 自动放行：WMS自动放行 0h"],
    ]
    for r in rules_2:
        ws5b.append(r)
    wrap_all(ws5b, 2)
    autowidth(ws5b, [10, 22, 64, 38])

    ws5c = wb5.create_sheet("多币种汇率与统计口径")
    cols5c = ["口径编号", "口径项", "定义与公式", "备注"]
    write_title(ws5c, "多币种折算USD基准与核心统计指标口径（ANO-10）", len(cols5c))
    ws5c.append(cols5c)
    style_header(ws5c, 2, len(cols5c))
    rules_3 = [
        ["ANO-10A", "统一汇率锚点", "USD/CNY = 7.10；EUR/CNY = 7.80；MXN/CNY = 0.41", "棉朵BloomBaby 2025 Q4 统一结算基准；TikTok Shop UK 跨境账单以 USD 结算"],
        ["ANO-10B", "订单GMV折算USD公式", "GMV_USD = round(原币订单金额 × 原币对CNY汇率 / 7.10, 2)", "USD订单保持原值；EUR订单×7.80/7.10；MXN订单×0.41/7.10"],
        ["ANO-10C", "误报率与真实异常率", "真实异常率 = 真实异常单数 / 60；误报率 = 正常误报单数 / 60", "两项之和严格等于 100.0%"],
        ["ANO-10D", "复合异常占比", "复合异常占真实异常比 = 复合异常单数 / 真实异常单数", "分母为真实异常单数（不含正常误报）"],
        ["ANO-10E", "受影响异常GMV与误报释放GMV", "预警池总GMV(USD) = 受影响异常GMV(USD) + 误报释放GMV(USD)", "按主异常类型汇总的GMV之和严格等于受影响异常GMV(USD)"],
    ]
    for r in rules_3:
        ws5c.append(r)
    wrap_all(ws5c, 2)
    autowidth(ws5c, [12, 24, 52, 42])
    wb5.save(os.path.join(ATT_DIR, "附件05_异常识别规则引擎与判定口径.xlsx"))


def evaluate_all_orders(orders, pay_rows, dup_window_rows, inv_alloc_rows, addr_rows, tax_rows):
    """严格按附件05 ANO-01~ANO-10 规则，从原始表逐单程序化判定，零硬编码。"""
    pay_map = {r["oid"]: r for r in pay_rows}
    dup_map = {r["oid"]: r for r in dup_window_rows}
    inv_map = {r["oid"]: r for r in inv_alloc_rows}
    addr_map = {r["oid"]: r for r in addr_rows}
    tax_map = {r["oid"]: r for r in tax_rows}

    results = []
    for o in orders:
        oid = o["oid"]
        p = pay_map[oid]
        d = dup_map.get(oid)
        inv = inv_map[oid]
        a = addr_map[oid]
        t = tax_map[oid]

        gmv_usd = to_usd(o["orig_amt"], o["ccy"])

        hits = []
        evidences = []

        # ANO-01: E01_疑似欺诈/高危盗刷
        e01_sigs = []
        if p["risk_score"] >= 80:
            e01_sigs.append(f"风控分{p['risk_score']}≥80")
        if p["blacklist"] == "是":
            e01_sigs.append("命中黑名单卡BIN/设备")
        if p["ip_country"] != p["recv_country"] and p["proxy_ip"] == "是" and p["avs"] == "Fail":
            e01_sigs.append(f"IP({p['ip_country']})≠收货国({p['recv_country']})+高危代理+AVS失败")
        if p["dev_reuse"] >= 3 and p["cvv"] == "Fail":
            e01_sigs.append(f"设备复用{p['dev_reuse']}买家+CVV失败")
        e01_hit = len(e01_sigs) > 0
        if e01_hit:
            hits.append("E01_疑似欺诈/高危盗刷")
            evidences.append("E01:" + ";".join(e01_sigs))

        # ANO-02: E02_支付状态冲突
        e02_sigs = []
        if p["oms_pay_status"] == "已支付" and p["gw_status"] in ("Failed", "Pending", "Chargeback", "Refunded"):
            e02_sigs.append(f"OMS已支付但网关={p['gw_status']}")
        if p["gw_status"] == "Duplicate_Capture":
            e02_sigs.append("网关重复扣款Duplicate_Capture")
        if abs(p["gw_amt"] - o["orig_amt"]) > 0.01:
            e02_sigs.append(f"实收{p['gw_amt']}≠订单{o['orig_amt']}({o['ccy']})")
        e02_hit = len(e02_sigs) > 0
        if e02_hit:
            hits.append("E02_支付状态冲突")
            evidences.append("E02:" + ";".join(e02_sigs))

        # ANO-03: E03_重复下单
        e03_hit = False
        e03_gap = None
        if d is not None:
            if d["gap"] <= 30 and d["same_all"] == "是" and d["buyer_confirm"] != "买家确认双份购买":
                e03_hit = True
                e03_gap = d["gap"]
                hits.append("E03_重复下单")
                evidences.append(f"E03:关联{d['prev_oid']}间隔{d['gap']}分钟同品同址({d['buyer_confirm']})")

        # ANO-04: E04_超卖缺货
        e04_hit = False
        if inv["wms_res"] == "库存不足" and inv["inbound_48h"] == "否":
            e04_hit = True
            hits.append("E04_超卖缺货")
            evidences.append(f"E04:{inv['wh_name']}扣减前ATP={inv['before_atp']}<申请{inv['qty']}且无48h在途")

        # ANO-05: E05_清关税号缺失
        e05_hit = False
        if t["tax_required"] == "是" and t["tax_valid"] in ("缺失", "格式非法"):
            e05_hit = True
            hits.append("E05_清关税号缺失")
            evidences.append(f"E05:{t['tax_type']}校验={t['tax_valid']}(扣关风险)")

        # ANO-06: E06_地址/邮编不可达
        e06_hit = False
        if a["addr_api"] == "Invalid_Unreachable":
            e06_hit = True
            hits.append("E06_地址/邮编不可达")
            evidences.append(f"E06:邮编{a['zip_valid']}/网点{a['carrier_reach']}")

        # ANO-07: 主次异常判定
        hit_cnt = len(hits)
        if hit_cnt == 0:
            shape = "正常误报"
            primary = "正常订单(误报)"
            secondary = "无"
            conf_score = 0
            conf_tier = "误报排除(自动放行)"
            conf_detail = "0类异常命中，误报排除"
            disposition = "自动放行(误报解除)"
            team = "WMS自动放行"
            sla = "0h"
            # 记录误报豁免原因
            fp_reason = []
            if o["oms_tag"] == "E01_疑似欺诈/高危盗刷":
                fp_reason.append(f"高客单误报：风控分{p['risk_score']}<80且AVS/CVV/3DS全过")
            elif o["oms_tag"] == "E03_重复下单":
                fp_reason.append(f"重复豁免：关联{d['prev_oid']}间隔{d['gap']}分钟但买家已确认双份购买")
            elif o["oms_tag"] == "E04_超卖缺货":
                fp_reason.append(f"缺货豁免：ATP={inv['before_atp']}<{inv['qty']}但48h内有确定在途调拨补齐")
            elif o["oms_tag"] == "E06_地址/邮编不可达":
                fp_reason.append(f"地址豁免：API={a['addr_api']}/{a['carrier_reach']}，属可派送范围")
            elif o["oms_tag"] == "E05_清关税号缺失":
                fp_reason.append(f"税号豁免：强制={t['tax_required']}，校验={t['tax_valid']}，海关放行")
            evidence_str = "；".join(fp_reason)
        else:
            # 按优先级序排列
            hits_sorted = [h for h in ANOMALY_PRIORITY if h in hits]
            primary = hits_sorted[0]
            secondary = "+".join(hits_sorted[1:]) if len(hits_sorted) > 1 else "无"
            shape = "复合异常" if len(hits_sorted) >= 2 else "单一异常"

            # ANO-08: 置信度计算
            base = BASE_CONF[primary]
            bonus = 0
            penalty = 0
            c_parts = [f"基础{base}"]

            if shape == "复合异常":
                bonus += 5
                c_parts.append("复合+5")

            # 主异常强信号>=2项 (+10)
            strong2 = False
            if primary == "E01_疑似欺诈/高危盗刷" and len(e01_sigs) >= 2:
                strong2 = True
            elif primary == "E02_支付状态冲突" and len(e02_sigs) >= 2:
                strong2 = True
            elif primary == "E03_重复下单" and e03_gap <= 15:
                strong2 = True
            elif primary == "E04_超卖缺货" and inv["before_atp"] == 0:
                strong2 = True
            elif primary == "E05_清关税号缺失" and t["tax_valid"] == "缺失":
                strong2 = True
            elif primary == "E06_地址/邮编不可达" and a["zip_valid"] == "非法" and a["carrier_reach"] in ("不可达POBox或禁运区", "缺失门牌号"):
                strong2 = True

            if strong2:
                bonus += 10
                c_parts.append("强信号+10")

            if o["oms_tag"] == primary:
                bonus += 5
                c_parts.append("OMS一致+5")

            # 边界减分 (-15)
            border = False
            if primary == "E01_疑似欺诈/高危盗刷" and (80 <= p["risk_score"] <= 84) and p["blacklist"] == "否":
                border = True
            elif primary == "E02_支付状态冲突" and p["gw_status"] == "Pending":
                border = True
            elif primary == "E03_重复下单" and (16 <= e03_gap <= 30):
                border = True
            elif primary == "E04_超卖缺货" and (0 < inv["before_atp"] < inv["qty"]):
                border = True
            elif primary == "E05_清关税号缺失" and t["tax_valid"] == "格式非法":
                border = True
            elif primary == "E06_地址/邮编不可达" and a["zip_valid"] == "合法" and a["carrier_reach"] == "缺失门牌号":
                border = True

            if border:
                penalty += 15
                c_parts.append("边界-15")

            conf_score = max(50, min(100, base + bonus - penalty))
            if conf_score >= 85:
                conf_tier = "高置信(≥85)"
            elif conf_score >= 70:
                conf_tier = "中置信(70-84)"
            else:
                conf_tier = "低置信(<70)"
            conf_detail = f"{'+'.join(c_parts)}={conf_score}"

            # ANO-09: 处置分流与SLA
            if primary == "E01_疑似欺诈/高危盗刷" and conf_score >= 85:
                disposition = "系统自动拦截"
                team, sla = "风控审核组", "1h"
            elif primary == "E02_支付状态冲突" and p["gw_status"] in ("Failed", "Chargeback", "Refunded"):
                disposition = "系统自动拦截"
                team, sla = "财务结算组", "2h"
            elif primary == "E04_超卖缺货" and conf_score >= 85:
                disposition = "系统自动拦截"
                team, sla = "供应链计划组", "4h"
            else:
                disposition = "人工复核挂起"
                team, sla = TEAM_SLA_MANUAL[primary]

            evidence_str = " | ".join(evidences)

        results.append({
            "oid": oid,
            "dt": o["dt"],
            "channel": o["channel"],
            "country": o["country"],
            "sku": o["sku"],
            "qty": o["qty"],
            "ccy": o["ccy"],
            "orig_amt": o["orig_amt"],
            "gmv_usd": gmv_usd,
            "oms_tag": o["oms_tag"],
            "e01": "Y" if e01_hit else "",
            "e02": "Y" if e02_hit else "",
            "e03": "Y" if e03_hit else "",
            "e04": "Y" if e04_hit else "",
            "e05": "Y" if e05_hit else "",
            "e06": "Y" if e06_hit else "",
            "hit_cnt": hit_cnt,
            "shape": shape,
            "primary": primary,
            "secondary": secondary,
            "conf_score": conf_score,
            "conf_tier": conf_tier,
            "conf_detail": conf_detail,
            "disposition": disposition,
            "team": team,
            "sla": sla,
            "evidence": evidence_str,
        })
    return results


def compute_stats(results):
    total = len(results)
    true_anom = [r for r in results if r["hit_cnt"] > 0]
    false_pos = [r for r in results if r["hit_cnt"] == 0]
    single_anom = [r for r in true_anom if r["hit_cnt"] == 1]
    comp_anom = [r for r in true_anom if r["hit_cnt"] >= 2]
    triple_anom = [r for r in true_anom if r["hit_cnt"] >= 3]

    total_gmv = round(sum(r["gmv_usd"] for r in results), 2)
    anom_gmv = round(sum(r["gmv_usd"] for r in true_anom), 2)
    fp_gmv = round(sum(r["gmv_usd"] for r in false_pos), 2)
    comp_gmv = round(sum(r["gmv_usd"] for r in comp_anom), 2)

    # 按主异常汇总
    by_primary = {}
    for p in ANOMALY_PRIORITY:
        sub = [r for r in true_anom if r["primary"] == p]
        by_primary[p] = {
            "count": len(sub),
            "pct_of_anom": round(len(sub) / len(true_anom) * 100, 1),
            "gmv_usd": round(sum(r["gmv_usd"] for r in sub), 2),
            "auto_block": sum(1 for r in sub if r["disposition"] == "系统自动拦截"),
            "manual_review": sum(1 for r in sub if r["disposition"] == "人工复核挂起"),
        }

    # 按命中总频次（含复合次因）
    by_hit_freq = {
        "E01_疑似欺诈/高危盗刷": sum(1 for r in results if r["e01"] == "Y"),
        "E02_支付状态冲突": sum(1 for r in results if r["e02"] == "Y"),
        "E03_重复下单": sum(1 for r in results if r["e03"] == "Y"),
        "E04_超卖缺货": sum(1 for r in results if r["e04"] == "Y"),
        "E05_清关税号缺失": sum(1 for r in results if r["e05"] == "Y"),
        "E06_地址/邮编不可达": sum(1 for r in results if r["e06"] == "Y"),
    }

    # 按渠道汇总
    by_channel = {}
    for ch in CHANNELS:
        sub = [r for r in results if r["channel"] == ch]
        sub_anom = [r for r in sub if r["hit_cnt"] > 0]
        sub_fp = [r for r in sub if r["hit_cnt"] == 0]
        by_channel[ch] = {
            "total": len(sub),
            "true_anom": len(sub_anom),
            "false_pos": len(sub_fp),
            "total_gmv_usd": round(sum(r["gmv_usd"] for r in sub), 2),
            "anom_gmv_usd": round(sum(r["gmv_usd"] for r in sub_anom), 2),
        }

    # 按置信度分档
    by_conf = {}
    for tier in ["高置信(≥85)", "中置信(70-84)", "低置信(<70)", "误报排除(自动放行)"]:
        sub = [r for r in results if r["conf_tier"] == tier]
        by_conf[tier] = {
            "count": len(sub),
            "gmv_usd": round(sum(r["gmv_usd"] for r in sub), 2),
        }

    # 按处置分流
    by_disp = {}
    for disp in ["系统自动拦截", "人工复核挂起", "自动放行(误报解除)"]:
        sub = [r for r in results if r["disposition"] == disp]
        by_disp[disp] = {
            "count": len(sub),
            "pct_of_total": round(len(sub) / total * 100, 1),
            "gmv_usd": round(sum(r["gmv_usd"] for r in sub), 2),
        }

    # 按处理团队
    by_team = {}
    for r in results:
        t = r["team"]
        if t not in by_team:
            by_team[t] = {"count": 0, "gmv_usd": 0.0}
        by_team[t]["count"] += 1
        by_team[t]["gmv_usd"] = round(by_team[t]["gmv_usd"] + r["gmv_usd"], 2)

    # OMS 初筛准确率（初筛标签 == 最终主异常 的真实异常单 / 60）
    oms_exact_match = sum(1 for r in true_anom if r["oms_tag"] == r["primary"])
    oms_mismatch_in_anom = sum(1 for r in true_anom if r["oms_tag"] != r["primary"])

    stats = {
        "tid": "7709037488291090230",
        "window": "2025-12-18 ~ 2025-12-24",
        "fx_anchor": FX_TO_CNY,
        "total_orders": total,
        "true_anomaly_count": len(true_anom),
        "true_anomaly_rate_pct": round(len(true_anom) / total * 100, 1),
        "false_positive_count": len(false_pos),
        "false_positive_rate_pct": round(len(false_pos) / total * 100, 1),
        "single_anomaly_count": len(single_anom),
        "compound_anomaly_count": len(comp_anom),
        "triple_anomaly_count": len(triple_anom),
        "compound_share_of_anom_pct": round(len(comp_anom) / len(true_anom) * 100, 1),
        "total_gmv_usd": total_gmv,
        "affected_anomaly_gmv_usd": anom_gmv,
        "false_positive_released_gmv_usd": fp_gmv,
        "compound_gmv_usd": comp_gmv,
        "oms_exact_match_count": oms_exact_match,
        "oms_mismatch_in_anom_count": oms_mismatch_in_anom,
        "by_primary": by_primary,
        "by_hit_freq": by_hit_freq,
        "by_channel": by_channel,
        "by_confidence": by_conf,
        "by_disposition": by_disp,
        "by_team": by_team,
        "compound_orders": [
            {
                "oid": r["oid"],
                "channel": r["channel"],
                "gmv_usd": r["gmv_usd"],
                "primary": r["primary"],
                "secondary": r["secondary"],
                "conf_score": r["conf_score"],
                "conf_tier": r["conf_tier"],
                "disposition": r["disposition"],
            }
            for r in comp_anom
        ],
        "false_positive_orders": [
            {
                "oid": r["oid"],
                "channel": r["channel"],
                "gmv_usd": r["gmv_usd"],
                "oms_tag": r["oms_tag"],
                "evidence": r["evidence"],
            }
            for r in false_pos
        ],
        "low_conf_orders": [
            {
                "oid": r["oid"],
                "primary": r["primary"],
                "conf_score": r["conf_score"],
                "conf_detail": r["conf_detail"],
            }
            for r in true_anom if r["conf_score"] < 70
        ],
    }
    return stats


def write_deliverable(results, stats):
    wb = openpyxl.Workbook()

    # Sheet 1: 执行摘要与总览
    ws1 = wb.active
    ws1.title = "执行摘要与总览"
    write_title(ws1, "棉朵BloomBaby 圣诞季跨境多平台60笔疑似异常订单识别与分流执行摘要（USD口径）", 7)
    ws1.append(["核心指标", "数值", "占比/口径说明", "", "", "", ""])
    style_header(ws1, 2, 7)
    kpi_rows = [
        ["OMS预警池总订单数", stats["total_orders"], "2025-12-18~12-24 圣诞季跨境6站点"],
        ["真实异常订单数", stats["true_anomaly_count"], pct(stats["true_anomaly_count"], stats["total_orders"])],
        ["正常误报订单数", stats["false_positive_count"], f"误报率 {pct(stats['false_positive_count'], stats['total_orders'])}"],
        ["单一异常订单数", stats["single_anomaly_count"], pct(stats["single_anomaly_count"], stats["true_anomaly_count"]) + "（占真实异常）"],
        ["复合异常订单数（含三复合）", stats["compound_anomaly_count"], f"{pct(stats['compound_anomaly_count'], stats['true_anomaly_count'])}（其中三复合{stats['triple_anomaly_count']}笔）"],
        ["预警池总GMV (USD)", stats["total_gmv_usd"], "USD/CNY=7.10, EUR/CNY=7.80, MXN/CNY=0.41"],
        ["受影响异常GMV (USD)", stats["affected_anomaly_gmv_usd"], f"占总GMV {stats['affected_anomaly_gmv_usd']/stats['total_gmv_usd']*100:.1f}%"],
        ["误报释放GMV (USD)", stats["false_positive_released_gmv_usd"], f"占总GMV {stats['false_positive_released_gmv_usd']/stats['total_gmv_usd']*100:.1f}%"],
        ["系统自动拦截", stats["by_disposition"]["系统自动拦截"]["count"], f"涉及GMV ${stats['by_disposition']['系统自动拦截']['gmv_usd']:,.2f}"],
        ["人工复核挂起", stats["by_disposition"]["人工复核挂起"]["count"], f"涉及GMV ${stats['by_disposition']['人工复核挂起']['gmv_usd']:,.2f}"],
        ["自动放行(误报解除)", stats["by_disposition"]["自动放行(误报解除)"]["count"], f"释放GMV ${stats['by_disposition']['自动放行(误报解除)']['gmv_usd']:,.2f}"],
    ]
    for kr in kpi_rows:
        ws1.append(kr + ["", "", "", ""])

    ws1.append([])
    r_hdr2 = ws1.max_row + 1
    ws1.append(["主异常类型（按优先级序）", "主异常单数", "占真实异常比", "总命中频次(含次因)", "受影响GMV(USD)", "自动拦截数", "人工复核数"])
    style_header(ws1, r_hdr2, 7)
    for p in ANOMALY_PRIORITY:
        d = stats["by_primary"][p]
        ws1.append([p, d["count"], f"{d['pct_of_anom']:.1f}%", stats["by_hit_freq"][p], d["gmv_usd"], d["auto_block"], d["manual_review"]])
    ws1.append(["真实异常合计", stats["true_anomaly_count"], "100.0%", sum(stats["by_hit_freq"].values()), stats["affected_anomaly_gmv_usd"],
                stats["by_disposition"]["系统自动拦截"]["count"], stats["by_disposition"]["人工复核挂起"]["count"]])

    ws1.append([])
    r_hdr3 = ws1.max_row + 1
    ws1.append(["渠道站点", "预警总单数", "真实异常数", "正常误报数", "渠道误报率", "总GMV(USD)", "受影响异常GMV(USD)"])
    style_header(ws1, r_hdr3, 7)
    for ch, d in stats["by_channel"].items():
        ws1.append([ch, d["total"], d["true_anom"], d["false_pos"], f"{d['false_pos']/d['total']*100:.1f}%", d["total_gmv_usd"], d["anom_gmv_usd"]])

    ws1.append([])
    r_hdr4 = ws1.max_row + 1
    ws1.append(["置信度分档", "订单数", "占总预警池比", "涉及GMV(USD)", "", "", ""])
    style_header(ws1, r_hdr4, 7)
    for tier, d in stats["by_confidence"].items():
        ws1.append([tier, d["count"], f"{d['count']/stats['total_orders']*100:.1f}%", d["gmv_usd"], "", "", ""])

    wrap_all(ws1, 2)
    autowidth(ws1, [26, 14, 24, 18, 18, 14, 18])

    # Sheet 2: 60笔订单异常识别明细
    ws2 = wb.create_sheet("60笔订单异常识别明细")
    cols2 = [
        "订单号", "下单时间(UTC)", "渠道站点", "SKU", "数量", "原币种", "原币金额", "折算GMV(USD)",
        "OMS初筛标签", "E01", "E02", "E03", "E04", "E05", "E06", "命中数",
        "异常形态", "主异常类型", "次异常类型", "置信度", "置信度分档", "置信度计算过程",
        "处置分流", "处理团队", "SLA", "判定证据摘要"
    ]
    write_title(ws2, "60笔圣诞季疑似异常订单逐单识别、置信度评估与处置分流明细", len(cols2))
    ws2.append(cols2)
    style_header(ws2, 2, len(cols2))
    for r in results:
        ws2.append([
            r["oid"], r["dt"], r["channel"], r["sku"], r["qty"], r["ccy"], r["orig_amt"], r["gmv_usd"],
            r["oms_tag"], r["e01"], r["e02"], r["e03"], r["e04"], r["e05"], r["e06"], r["hit_cnt"],
            r["shape"], r["primary"], r["secondary"], r["conf_score"], r["conf_tier"], r["conf_detail"],
            r["disposition"], r["team"], r["sla"], r["evidence"]
        ])
    wrap_all(ws2, 2)
    autowidth(ws2, [13, 20, 17, 10, 6, 7, 11, 13, 21, 5, 5, 5, 5, 5, 5, 7, 10, 21, 24, 8, 15, 24, 16, 14, 7, 46])

    # Sheet 3: 复合异常与主次判定表
    ws3 = wb.create_sheet("复合异常与主次判定表")
    cols3 = [
        "订单号", "渠道站点", "折算GMV(USD)", "命中异常数", "主异常类型(优先级最高)",
        "次异常类型", "置信度", "置信度分档", "处置分流", "协同处置动作", "完整证据链"
    ]
    write_title(ws3, f"复合异常订单主次标签裁决与协同处置专表（共{stats['compound_anomaly_count']}笔，按E01>E02>E03>E04>E05>E06裁决）", len(cols3))
    ws3.append(cols3)
    style_header(ws3, 2, len(cols3))
    for r in results:
        if r["hit_cnt"] >= 2:
            action = f"主因由{r['team']}({r['sla']})牵头，同步抄送次因({r['secondary']})对应团队联动关单/改址/补税号"
            ws3.append([
                r["oid"], r["channel"], r["gmv_usd"], r["hit_cnt"], r["primary"],
                r["secondary"], r["conf_score"], r["conf_tier"], r["disposition"], action, r["evidence"]
            ])
    wrap_all(ws3, 2)
    autowidth(ws3, [13, 18, 14, 10, 22, 26, 8, 15, 15, 36, 48])

    # Sheet 4: 正常误报分析与规则优化
    ws4 = wb.create_sheet("正常误报分析与规则优化")
    cols4 = ["订单号", "渠道站点", "折算GMV(USD)", "OMS初筛误报标签", "多源核验豁免证据", "OMS规则优化建议"]
    write_title(ws4, f"正常误报订单明细与OMS初筛规则调优建议（共{stats['false_positive_count']}笔，释放GMV ${stats['false_positive_released_gmv_usd']:,.2f}）", len(cols4))
    ws4.append(cols4)
    style_header(ws4, 2, len(cols4))
    opt_map = {
        "E01_疑似欺诈/高危盗刷": "将大客单初筛阈值由风控分70上调至80，并联合AVS/3DS通过状态做白名单过滤",
        "E03_重复下单": "在重复下单规则中接入买家备注关键词与客服双份确认标记，避免礼盒复购误拦截",
        "E04_超卖缺货": "OMS库存预警接入WMS 48h确定在途调拨池，减少圣诞补货窗口期误挂起",
        "E06_地址/邮编不可达": "将地址API的Corrected_Minor与偏远附加费可达纳入自动放行白名单",
        "E05_清关税号缺失": "按履约仓区分本地FBA免税号逻辑，并对MX 13位有效RFC实时正则放行",
    }
    for r in results:
        if r["hit_cnt"] == 0:
            ws4.append([r["oid"], r["channel"], r["gmv_usd"], r["oms_tag"], r["evidence"], opt_map[r["oms_tag"]]])
    wrap_all(ws4, 2)
    autowidth(ws4, [13, 18, 14, 22, 42, 44])

    # Sheet 5: 处置分流队列与SLA排班
    ws5 = wb.create_sheet("处置分流队列与SLA排班")
    cols5 = ["排班序号", "处置分流", "SLA", "处理团队", "订单号", "渠道站点", "主异常类型", "次异常类型", "置信度", "折算GMV(USD)"]
    write_title(ws5, "60笔订单处置分流执行队列（按处置优先级→SLA小时数→GMV降序）", len(cols5))
    ws5.append(cols5)
    style_header(ws5, 2, len(cols5))
    disp_rank = {"系统自动拦截": 1, "人工复核挂起": 2, "自动放行(误报解除)": 3}
    sla_num = lambda s: int(s.replace("h", ""))
    sorted_q = sorted(results, key=lambda r: (disp_rank[r["disposition"]], sla_num(r["sla"]), -r["gmv_usd"]))
    for idx, r in enumerate(sorted_q, 1):
        ws5.append([
            idx, r["disposition"], r["sla"], r["team"], r["oid"],
            r["channel"], r["primary"], r["secondary"], r["conf_score"], r["gmv_usd"]
        ])
    wrap_all(ws5, 2)
    autowidth(ws5, [10, 18, 8, 15, 13, 18, 22, 24, 9, 14])

    # Sheet 6: 规则口径与数据血缘
    ws6 = wb.create_sheet("规则口径与数据血缘")
    cols6 = ["口径项", "定义/公式", "来源附件与工作表"]
    write_title(ws6, "规则口径与多源数据血缘审计表", len(cols6))
    ws6.append(cols6)
    style_header(ws6, 2, len(cols6))
    lineage = [
        ["样本范围", "棉朵BloomBaby 2025-12-18~12-24 圣诞季6站点共60笔OMS初筛疑似异常订单", "附件01《疑似异常订单池》"],
        ["汇率折算(ANO-10)", "USD/CNY=7.10, EUR/CNY=7.80, MXN/CNY=0.41；GMV_USD=round(原币×汇率/7.10, 2)", "附件05《多币种汇率与统计口径》"],
        ["E01~E06判定(ANO-01~06)", "严格按6类确定性规则与豁免条件逐单判定，0类命中即判为正常误报", "附件02/03/04 + 附件05《异常类型定义与命中规则》"],
        ["复合异常主次(ANO-07)", "命中≥2类时按 E01>E02>E03>E04>E05>E06 确定主异常，其余拼接为次异常", "附件05《复合判定与置信度分流》"],
        ["置信度模型(ANO-08)", "clamp(基础分+复合5+强信号10+OMS一致5-边界15, 50, 100)；≥85高/70-84中/<70低", "附件05《复合判定与置信度分流》"],
        ["处置分流(ANO-09)", "高置信E01/终态失败E02/高置信E04→系统自动拦截；其余真异常→人工复核；误报→自动放行", "附件05《复合判定与置信度分流》"],
    ]
    for row in lineage:
        ws6.append(row)
    wrap_all(ws6, 2)
    autowidth(ws6, [24, 62, 38])

    out_path = os.path.join(DLV_DIR, "圣诞季跨境订单异常类型识别与分流报告.xlsx")
    wb.save(out_path)
    return out_path


def main():
    orders, pay_rows, dup_window_rows, inv_snapshot_rows, inv_alloc_rows, addr_rows, tax_rows = build_raw_records()
    write_attachments(orders, pay_rows, dup_window_rows, inv_snapshot_rows, inv_alloc_rows, addr_rows, tax_rows)
    results = evaluate_all_orders(orders, pay_rows, dup_window_rows, inv_alloc_rows, addr_rows, tax_rows)
    stats = compute_stats(results)
    dlv_path = write_deliverable(results, stats)

    stats_path = os.path.join(TMP_DIR, "stats.json")
    with open(stats_path, "w", encoding="utf-8") as f:
        json.dump(stats, f, ensure_ascii=False, indent=2)

    print(f"Generated 5 attachments + 1 deliverable ({os.path.basename(dlv_path)}) + stats.json")
    print(f"Total={stats['total_orders']}, TrueAnom={stats['true_anomaly_count']} ({stats['true_anomaly_rate_pct']}%), "
          f"FP={stats['false_positive_count']} ({stats['false_positive_rate_pct']}%), "
          f"Compound={stats['compound_anomaly_count']} (Triple={stats['triple_anomaly_count']})")
    print(f"TotalGMV=${stats['total_gmv_usd']:,.2f}, AnomGMV=${stats['affected_anomaly_gmv_usd']:,.2f}, "
          f"FPReleasedGMV=${stats['false_positive_released_gmv_usd']:,.2f}")
    print("ByPrimary:", {k: (v["count"], v["gmv_usd"]) for k, v in stats["by_primary"].items()})
    print("ByConf:", stats["by_confidence"])
    print("ByDisp:", stats["by_disposition"])
    print("LowConf:", stats["low_conf_orders"])


if __name__ == "__main__":
    main()
