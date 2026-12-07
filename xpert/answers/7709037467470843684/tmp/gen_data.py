#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""wave_41 T5 (7709037467470843684): 记录订单异常原因
双12大促国内全渠道 54 笔异常订单原因标准化记录、三级根因编码、主次因拆分、
证据链完整性核验与责任方归属台账生成脚本。
"""
import json
import os
import sys
from collections import Counter, defaultdict

import openpyxl

ROOT = os.path.abspath(os.path.join(os.path.dirname(__file__), "..", "..", ".."))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))
import xlsx_common as xc  # noqa: E402

TID = "7709037467470843684"
PKG = os.path.join(ROOT, "answers", TID)
ATT_DIR = os.path.join(PKG, "attachments")
DLV_DIR = os.path.join(PKG, "deliverables")
TMP_DIR = os.path.join(PKG, "tmp")

os.makedirs(ATT_DIR, exist_ok=True)
os.makedirs(DLV_DIR, exist_ok=True)
os.makedirs(TMP_DIR, exist_ok=True)

# 1. 棉朵BloomBaby 国内核心 SKU 字典（CNY）
SKUS = {
    "BB-1000": ("轻便折叠婴儿车", "大件出行", 1899),
    "CS-200": ("提篮式安全座椅", "大件出行", 1299),
    "MB-300": ("便携安全提篮", "大件出行", 699),
    "NB-DB01": ("纸尿裤NB/S日夜组合装", "纸尿裤耗材", 258),
    "FW-80": ("婴儿手口湿巾80抽×12包", "纸尿裤耗材", 119),
    "BF-150": ("防胀气宽口径奶瓶礼盒", "喂养哺育", 189),
    "FM-02": ("智能辅食机", "喂养哺育", 459),
    "SC-250": ("重力球吸管杯", "喂养哺育", 99),
    "BS-4": ("婴儿有机棉床品四件套", "婴童家居", 399),
    "CM-90": ("护脊透气婴儿床垫", "婴童家居", 799),
    "MP-60": ("防水隔尿垫2条装", "婴童家居", 129),
    "BS-300": ("婴儿氨基酸洗发沐浴露", "洗护护肤", 139),
    "CM-50": ("舒缓护臀膏", "洗护护肤", 89),
    "TK-100": ("榉木早教积木套装", "早教玩具", 229),
    "SW-60": ("触觉感知软球礼盒", "早教玩具", 149),
}

# 2. 三级根因编码字典（5 大类 L1 × 15 个标准 L3 编码）
# (l3_code, l1_code, l1_name, l2_name, l3_name, resp_dept, resp_type, req_evidence, follow_owner)
CAUSE_DICT = [
    ("PAY-01-01", "PAY", "支付交易异常", "支付超时", "支付超时未付款（客户侧未完成支付）", "客户自因", "外部/客户自因", "支付网关日志", "客服运营组"),
    ("PAY-01-02", "PAY", "支付交易异常", "网关回调异常", "支付网关回调超时/失败（已扣未入账）", "技术研发部（支付网关组）", "内部责任", "支付网关日志+异常截屏", "支付技术值班组"),
    ("PAY-02-01", "PAY", "支付交易异常", "扣款冲突", "重复扣款/支付状态冲突", "技术研发部（支付网关组）", "内部责任", "支付网关日志+异常截屏", "支付技术值班组"),
    ("PAY-03-01", "PAY", "支付交易异常", "风控拦截", "大促风控规则拦截/误拦", "交易风控组", "内部责任", "支付网关日志+异常截屏", "交易风控值班组"),
    ("INV-01-01", "INV", "库存与锁库异常", "并发超卖", "大促并发超卖/可售库存不足", "供应链中心（库存计划组）", "内部责任", "OMS库存日志+仓储复核结论", "库存计划组"),
    ("INV-01-02", "INV", "库存与锁库异常", "锁库超时", "OMS锁库超时/接口同步延迟", "技术研发部（OMS中台组）", "内部责任", "OMS库存日志+仓储复核结论", "OMS中台值班组"),
    ("INV-02-01", "INV", "库存与锁库异常", "门店账实不符", "门店实物盘亏/同城仓账实不符", "零售门店运营部", "内部责任", "OMS库存日志+门店复核结论", "门店运营督导组"),
    ("ADR-01-01", "ADR", "收货地址与信息异常", "地址填写异常", "收货地址缺失/省市区不匹配", "客户自因", "外部/客户自因", "地址校验日志+客服沟通记录", "客服运营组"),
    ("ADR-01-02", "ADR", "收货地址与信息异常", "联系方式异常", "收货人手机号空号/无法联系", "客户自因", "外部/客户自因", "地址校验日志+客服沟通记录", "客服运营组"),
    ("ADR-02-01", "ADR", "收货地址与信息异常", "超区规则遗漏", "偏远/超区地址前端未配置拦截", "渠道运营中心", "内部责任", "地址校验日志+客服沟通记录", "渠道运营组"),
    ("LCL-01-01", "LCL", "同城达履约与运力异常", "同城运力不足", "同城达高峰运力熔断/骑手超时无人接单", "同城履约调度组", "内部责任", "同城运力日志+门店复核结论", "同城履约调度组"),
    ("LCL-01-02", "LCL", "同城达履约与运力异常", "门店拣货超时", "门店拣货打包超时导致同城达延误", "零售门店运营部", "内部责任", "同城运力日志+门店复核结论", "门店运营督导组"),
    ("LCL-02-01", "LCL", "同城达履约与运力异常", "超距规则遗漏", "同城达超距下单（>5.0km）前端未拦截", "渠道运营中心", "内部责任", "同城运力日志+门店复核结论", "渠道运营组"),
    ("PRM-01-01", "PRM", "促销价格与活动配置异常", "满减叠加错配", "双12满减/优惠券叠加配置错误致低价锁单", "渠道运营中心", "内部责任", "异常截屏+运营复核结论", "渠道运营组"),
    ("PRM-01-02", "PRM", "促销价格与活动配置异常", "赠品绑定异常", "赠品SKU缺货/错绑导致主单卡单", "商品运营中心", "内部责任", "异常截屏+运营复核结论", "商品运营组"),
]
CAUSE_MAP = {c[0]: {
    "l3_code": c[0], "l1_code": c[1], "l1_name": c[2], "l2_name": c[3],
    "l3_name": c[4], "resp_dept": c[5], "resp_type": c[6],
    "req_evidence": c[7], "follow_owner": c[8],
} for c in CAUSE_DICT}

# 3. 54 笔双12异常订单原始台账设计（全口径 CNY，2025-12-12 00:00~23:59）
# Tuple fields:
# (idx, channel, wh_store, order_hm, trig_hm, sku, qty, discount, vip_lvl,
#  init_code, true_l3, sec_l3, missing_ev_tag, init_role)
# missing_ev_tag: None (齐全) or one of:
#   "缺异常截屏", "缺OMS库存日志", "缺仓储复核结论", "缺门店复核结论", "缺客服沟通记录", "缺运营复核结论"
RAW_SPECS = [
    # --- PAY (13 orders: PAY-01-01 x4, PAY-01-02 x4, PAY-02-01 x3, PAY-03-01 x2) ---
    (1, "微信小程序商城", "HZ-W01", "00:08", "00:39", "NB-DB01", 2, 30, "普通", "PAY-01-01", "PAY-01-01", None, None, "一线客服"),
    (2, "天猫旗舰店", "HZ-W01", "00:14", "00:46", "BF-150", 2, 20, "银卡", "PAY-01-01", "PAY-01-01", None, None, "一线客服"),
    (3, "京东旗舰店", "HZ-W01", "01:05", "01:37", "FW-80", 3, 20, "普通", "PAY-01-01", "PAY-01-01", None, None, "一线客服"),
    (4, "微信小程序商城", "HZ-W01", "09:22", "09:54", "FM-02", 1, 30, "银卡", "PAY-01-01", "PAY-01-01", None, None, "一线客服"),

    (5, "天猫旗舰店", "HZ-W02", "00:03", "00:09", "BB-1000", 1, 100, "金卡", "PAY-01-02", "PAY-01-02", "INV-01-02", None, "交易值班员"),
    (6, "微信小程序商城", "HZ-W02", "00:05", "00:12", "CS-200", 2, 150, "金卡", "PAY-01-01", "PAY-01-02", None, None, "一线客服"),  # 责任转嫁误报
    (7, "京东旗舰店", "HZ-W01", "00:18", "00:25", "CM-90", 1, 50, "银卡", "PAY-01-02", "PAY-01-02", None, "缺异常截屏", "交易值班员"),  # 挂起1
    (8, "SH-S01同城达", "SH-S01", "11:10", "11:16", "BS-4", 2, 40, "金卡", "PAY-01-02", "PAY-01-02", "LCL-01-01", None, "门店店员"),

    (9, "天猫旗舰店", "HZ-W02", "00:06", "00:15", "BB-1000", 1, 120, "金卡", "PAY-01-02", "PAY-02-01", None, None, "一线客服"),  # 同大类错码
    (10, "微信小程序商城", "HZ-W01", "10:15", "10:22", "MB-300", 1, 40, "银卡", "PAY-02-01", "PAY-02-01", None, None, "交易值班员"),
    (11, "京东旗舰店", "HZ-W01", "20:04", "20:11", "NB-DB01", 4, 80, "金卡", "PAY-02-01", "PAY-02-01", None, "缺异常截屏", "交易值班员"),  # 挂起2

    (12, "天猫旗舰店", "HZ-W02", "00:11", "00:14", "CS-200", 2, 100, "普通", "PAY-03-01", "PAY-03-01", None, None, "风控专员"),
    (13, "微信小程序商城", "HZ-W02", "20:02", "20:06", "BB-1000", 1, 100, "普通", "PAY-03-01", "PAY-03-01", "ADR-01-01", None, "风控专员"),

    # --- INV (14 orders: INV-01-01 x6, INV-01-02 x4, INV-02-01 x4) ---
    (14, "天猫旗舰店", "HZ-W01", "00:02", "00:05", "NB-DB01", 6, 60, "金卡", "INV-01-01", "INV-01-01", None, None, "仓储专员"),
    (15, "京东旗舰店", "HZ-W01", "00:07", "00:11", "FM-02", 2, 50, "银卡", "INV-01-01", "INV-01-01", "ADR-01-01", None, "仓储专员"),
    (16, "微信小程序商城", "HZ-W01", "00:19", "00:23", "BS-4", 2, 40, "银卡", "INV-01-01", "INV-01-01", None, None, "仓储专员"),
    (17, "天猫旗舰店", "HZ-W02", "00:28", "00:34", "CM-90", 2, 80, "金卡", "INV-01-01", "INV-01-01", None, "缺仓储复核结论", "仓储专员"),  # 挂起3
    (18, "京东旗舰店", "HZ-W01", "12:05", "12:12", "TK-100", 3, 40, "普通", "INV-01-01", "INV-01-01", None, None, "仓储专员"),
    (19, "微信小程序商城", "HZ-W01", "20:15", "20:20", "BF-150", 3, 30, "银卡", "INV-01-01", "INV-01-01", None, None, "仓储专员"),

    (20, "天猫旗舰店", "HZ-W02", "00:04", "00:08", "BB-1000", 1, 100, "金卡", "INV-01-01", "INV-01-02", None, None, "仓储专员"),  # 同大类错码
    (21, "京东旗舰店", "HZ-W01", "00:09", "00:14", "MB-300", 2, 60, "银卡", "PAY-01-02", "INV-01-02", None, "缺仓储复核结论", "一线客服"),  # 跨大类误报 + 挂起4
    (22, "微信小程序商城", "HZ-W01", "20:01", "20:07", "NB-DB01", 4, 60, "金卡", "INV-01-02", "INV-01-02", "PRM-01-02", None, "OMS值班员"),
    (23, "天猫旗舰店", "HZ-W01", "20:03", "20:09", "CM-90", 1, 50, "普通", "INV-01-02", "INV-01-02", None, None, "OMS值班员"),

    (24, "SH-S01同城达", "SH-S01", "10:25", "10:38", "NB-DB01", 3, 40, "金卡", "INV-02-01", "INV-02-01", None, None, "门店店员"),
    (25, "SH-S01同城达", "SH-S01", "13:18", "13:30", "MB-300", 1, 30, "银卡", "PAY-01-01", "INV-02-01", None, None, "门店店员"),  # 责任转嫁误报
    (26, "CD-S01同城达", "CD-S01", "14:40", "14:55", "BS-300", 3, 20, "普通", "INV-02-01", "INV-02-01", "LCL-01-02", "缺门店复核结论", "门店店员"),  # 挂起5
    (27, "CD-S01同城达", "CD-S01", "16:12", "16:25", "FW-80", 4, 30, "银卡", "INV-02-01", "INV-02-01", None, None, "门店店员"),

    # --- ADR (10 orders: ADR-01-01 x4, ADR-01-02 x3, ADR-02-01 x3) ---
    (28, "天猫旗舰店", "HZ-W01", "08:30", "08:45", "BS-4", 1, 20, "普通", "ADR-01-01", "ADR-01-01", None, None, "一线客服"),
    (29, "京东旗舰店", "HZ-W01", "09:42", "09:58", "SC-250", 3, 15, "普通", "ADR-01-01", "ADR-01-01", None, None, "一线客服"),
    (30, "微信小程序商城", "HZ-W01", "11:20", "11:36", "MP-60", 2, 10, "银卡", "ADR-01-01", "ADR-01-01", None, None, "一线客服"),
    (31, "CD-S01同城达", "CD-S01", "15:05", "15:18", "CM-50", 3, 15, "普通", "ADR-01-01", "ADR-01-01", None, "缺客服沟通记录", "门店店员"),  # 挂起6

    (32, "天猫旗舰店", "HZ-W01", "10:50", "11:15", "TK-100", 2, 20, "普通", "ADR-01-02", "ADR-01-02", None, None, "一线客服"),
    (33, "京东旗舰店", "HZ-W01", "14:12", "14:40", "SW-60", 2, 15, "银卡", "ADR-01-02", "ADR-01-02", None, None, "一线客服"),
    (34, "微信小程序商城", "HZ-W01", "17:30", "17:52", "BF-150", 2, 20, "普通", "ADR-01-02", "ADR-01-02", "ADR-01-01", None, "一线客服"),

    (35, "天猫旗舰店", "HZ-W02", "13:05", "13:20", "BB-1000", 1, 100, "金卡", "ADR-01-01", "ADR-02-01", None, None, "一线客服"),  # 责任转嫁误报
    (36, "京东旗舰店", "HZ-W02", "15:40", "15:56", "CS-200", 1, 60, "银卡", "LCL-02-01", "ADR-02-01", None, None, "渠道运营"),  # 跨大类误报
    (37, "微信小程序商城", "HZ-W01", "19:10", "19:28", "CM-90", 1, 40, "银卡", "ADR-02-01", "ADR-02-01", None, "缺客服沟通记录", "一线客服"),  # 挂起7

    # --- LCL (10 orders: LCL-01-01 x4, LCL-01-02 x4, LCL-02-01 x2) ---
    (38, "SH-S01同城达", "SH-S01", "11:45", "12:22", "NB-DB01", 3, 40, "金卡", "LCL-01-01", "LCL-01-01", None, None, "同城调度员"),
    (39, "SH-S01同城达", "SH-S01", "12:08", "12:48", "FM-02", 1, 30, "银卡", "LCL-01-01", "LCL-01-01", None, None, "同城调度员"),
    (40, "CD-S01同城达", "CD-S01", "18:05", "18:42", "BS-4", 2, 40, "金卡", "LCL-01-01", "LCL-01-01", "ADR-01-02", None, "同城调度员"),
    (41, "CD-S01同城达", "CD-S01", "18:22", "19:01", "MB-300", 1, 30, "银卡", "LCL-01-01", "LCL-01-01", None, None, "同城调度员"),

    (42, "SH-S01同城达", "SH-S01", "12:15", "12:55", "CS-200", 1, 60, "金卡", "LCL-01-01", "LCL-01-02", "LCL-01-01", None, "门店店员"),  # 同大类错码
    (43, "SH-S01同城达", "SH-S01", "14:30", "15:10", "BF-150", 2, 20, "银卡", "INV-02-01", "LCL-01-02", None, None, "门店店员"),  # 跨大类误报
    (44, "CD-S01同城达", "CD-S01", "15:50", "16:32", "TK-100", 2, 20, "普通", "LCL-01-02", "LCL-01-02", None, None, "门店店员"),
    (45, "SH-S01同城达", "SH-S01", "19:15", "19:58", "NB-DB01", 4, 50, "金卡", "LCL-01-02", "LCL-01-02", None, None, "门店店员"),

    (46, "SH-S01同城达", "SH-S01", "16:20", "16:35", "CM-90", 1, 40, "银卡", "ADR-01-01", "LCL-02-01", None, "缺门店复核结论", "门店店员"),  # 责任转嫁误报 + 挂起8
    (47, "CD-S01同城达", "CD-S01", "20:30", "20:44", "BS-300", 4, 30, "普通", "LCL-02-01", "LCL-02-01", "LCL-01-01", None, "同城调度员"),

    # --- PRM (7 orders: PRM-01-01 x4, PRM-01-02 x3) ---
    (48, "天猫旗舰店", "HZ-W02", "00:01", "00:06", "BB-1000", 1, 350, "金卡", "PRM-01-01", "PRM-01-01", "PAY-03-01", None, "渠道运营"),
    (49, "微信小程序商城", "HZ-W02", "00:03", "00:09", "CS-200", 2, 420, "金卡", "PRM-01-01", "PRM-01-01", None, None, "渠道运营"),
    (50, "京东旗舰店", "HZ-W01", "00:12", "00:19", "FM-02", 2, 180, "银卡", "PRM-01-01", "PRM-01-01", None, None, "渠道运营"),
    (51, "天猫旗舰店", "HZ-W01", "20:05", "20:14", "NB-DB01", 6, 260, "金卡", "PRM-01-01", "PRM-01-01", None, None, "渠道运营"),

    (52, "天猫旗舰店", "HZ-W01", "00:25", "00:35", "BS-4", 2, 40, "银卡", "INV-01-01", "PRM-01-02", "INV-01-01", "缺运营复核结论", "仓储专员"),  # 跨大类误报 + 挂起9? wait let's check total pending!
    (53, "微信小程序商城", "HZ-W01", "11:40", "11:52", "BF-150", 3, 30, "普通", "PRM-01-02", "PRM-01-02", None, None, "商品运营"),
    (54, "京东旗舰店", "HZ-W01", "21:18", "21:30", "CM-90", 2, 80, "金卡", "PRM-01-02", "PRM-01-02", None, None, "商品运营"),
]

assert len(RAW_SPECS) == 54, f"Expected 54 orders, got {len(RAW_SPECS)}"

# Helper to build realistic deterministic raw fields for Attachments 01-03
PAY_CHANNEL_MAP = {
    "微信小程序商城": "微信支付",
    "天猫旗舰店": "支付宝",
    "京东旗舰店": "京东支付",
    "SH-S01同城达": "微信支付(门店小程序)",
    "CD-S01同城达": "微信支付(门店小程序)",
}

INIT_REASON_TEXT = {
    "PAY-01-01": "客户下单后超时未付款，系统自动关闭异常",
    "PAY-01-02": "客户反馈已扣款但订单仍显示待支付，疑似支付回调延迟",
    "PAY-02-01": "客户反馈同笔订单被重复扣款2次，支付状态异常",
    "PAY-03-01": "大促风控规则拦截订单，需核验是否正常交易",
    "INV-01-01": "大促抢购库存不足，WMS提示缺货无法配货",
    "INV-01-02": "OMS锁库接口超时导致订单卡在待锁库状态",
    "INV-02-01": "同城门店盘点发现货架实物缺货，无法履约",
    "ADR-01-01": "客户收货地址缺少门牌号或省市区不匹配",
    "ADR-01-02": "客户预留手机号空号/多次外呼无法接通",
    "ADR-02-01": "客户收货地址属偏远超区，常规快递无法派送",
    "LCL-01-01": "双12高峰同城运力紧张，骑手超时无人接单",
    "LCL-01-02": "同城门店拣货打包积压超时，触发履约预警",
    "LCL-02-01": "同城达收货地址超出门店5公里配送半径",
    "PRM-01-01": "双12跨店满减与店铺券异常叠加，实付价低于底价锁单",
    "PRM-01-02": "随单赠品SKU缺货/绑定错误，导致主订单卡单不出库",
}


def build_raw_records():
    """构建54笔订单的完整原始数据（附件01/02/03），再由独立规则引擎 REC-01~08 判定标准结果。"""
    records = []
    for row in RAW_SPECS:
        (idx, ch, wh, oh, th, sku, qty, disc, vip,
         init_code, true_l3, sec_l3, missing_ev, init_role) = row
        sku_name, sku_cat, unit_price = SKUS[sku]
        gmv = round(unit_price * qty - disc, 2)
        oid = f"EXC-D12-{idx:03d}"
        orig_oid = f"MB20251212{idx:04d}"
        order_ts = f"2025-12-12 {oh}:00"
        trig_ts = f"2025-12-12 {th}:00"

        # 1) 支付与风控/OMS 日志（客观信号）
        pay_ch = PAY_CHANNEL_MAP[ch]
        pay_status = "PAID_OK"
        pay_timeout_min = 0
        deduct_cnt = 1
        dup_amt = 0.0
        risk_flag = "否"
        risk_code = "-"
        oms_lock = "锁库成功"
        avail_snap = qty + 12
        api_code = "200"

        if true_l3 == "PAY-01-01":
            pay_status = "UNPAID_TIMEOUT"
            pay_timeout_min = 32
            deduct_cnt = 0
        elif true_l3 == "PAY-01-02":
            pay_status = "CALLBACK_TIMEOUT"
            api_code = "504"
        elif true_l3 == "PAY-02-01":
            pay_status = "DUPLICATE_CHARGE"
            deduct_cnt = 2
            dup_amt = gmv
        elif true_l3 == "PAY-03-01":
            pay_status = "RISK_HOLD"
            risk_flag = "是"
            risk_code = "RK-D12-HIGHFREQ"
        elif true_l3 == "INV-01-01":
            oms_lock = "库存不足/渠道超卖"
            avail_snap = max(0, qty - 2)
        elif true_l3 == "INV-01-02":
            oms_lock = "锁库超时"
            api_code = "504"
            avail_snap = qty + 18
        elif true_l3 == "INV-02-01":
            oms_lock = "锁库成功(系统虚高)"
            avail_snap = qty + 3

        # Secondary cause signals in logs
        if sec_l3 == "INV-01-02":
            oms_lock = "锁库超时"
        elif sec_l3 == "INV-01-01":
            avail_snap = max(0, qty - 1)
        elif sec_l3 == "PAY-03-01":
            risk_flag = "是"
            risk_code = "RK-D12-LOWPRICE"

        # 2) 地址与同城运力日志
        addr_check = "通过"
        phone_ok = "是"
        lcl_dist = 0.0 if wh.startswith("HZ") else round(1.8 + (idx % 5) * 0.6, 1)
        rider_status = "不适用" if wh.startswith("HZ") else "已接单"
        rider_wait = 0 if wh.startswith("HZ") else 6

        if true_l3 == "ADR-01-01" or sec_l3 == "ADR-01-01":
            addr_check = "门牌缺失/省市区不匹配"
        if true_l3 == "ADR-01-02" or sec_l3 == "ADR-01-02":
            phone_ok = "否"
        if true_l3 == "ADR-02-01":
            addr_check = "偏远超区(前端未拦截)"
        if true_l3 == "LCL-01-01" or sec_l3 == "LCL-01-01":
            rider_status = "超时无人接单/运力熔断"
            rider_wait = 38
        if true_l3 == "LCL-01-02" or sec_l3 == "LCL-01-02":
            rider_status = "门店拣货超时" if true_l3 == "LCL-01-02" else rider_status
            rider_wait = 42 if true_l3 == "LCL-01-02" else rider_wait
        if true_l3 == "LCL-02-01":
            lcl_dist = round(6.4 + (idx % 3) * 0.8, 1)
            rider_status = "超距拒单(前端未拦截)"

        # 3) 促销/赠品标记（写入日志备注以便复算）
        prm_flag = "无"
        if true_l3 == "PRM-01-01":
            prm_flag = "满减与店铺券违规叠加(低价锁单)"
        elif true_l3 == "PRM-01-02" or sec_l3 == "PRM-01-02":
            prm_flag = "赠品SKU缺货/错绑卡单"

        # 4) 异常截屏与证据项
        has_screenshot = "有"
        has_pay_log = "完整"
        has_oms_log = "完整"
        has_wh_review = "已复核"
        has_store_review = "已复核" if not wh.startswith("HZ") else "不适用"
        has_cs_log = "已留痕"
        has_ops_review = "已复核"

        if missing_ev == "缺异常截屏":
            has_screenshot = "无"
        elif missing_ev == "缺OMS库存日志":
            has_oms_log = "缺失"
        elif missing_ev == "缺仓储复核结论":
            has_wh_review = "未提交"
        elif missing_ev == "缺门店复核结论":
            has_store_review = "未提交"
        elif missing_ev == "缺客服沟通记录":
            has_cs_log = "未留痕"
        elif missing_ev == "缺运营复核结论":
            has_ops_review = "未提交"

        # 5) 核查部门与复核结论文本
        l1 = CAUSE_MAP[true_l3]["l1_code"]
        if l1 == "PAY":
            review_dept = "支付技术组/风控组" if true_l3 != "PAY-01-01" else "客服运营组"
            wh_conclusion = {
                "PAY-01-01": "支付网关日志确认客户32分钟未完成支付，接口200正常",
                "PAY-01-02": "支付网关返回504回调超时，已扣款未回写OMS，属支付网关故障",
                "PAY-02-01": "网关流水确认同单扣款2次，重复扣款金额等于实付GMV，属支付状态冲突",
                "PAY-03-01": "风控日志确认命中RK-D12-HIGHFREQ规则拦截，待人工复核放行",
            }[true_l3]
        elif l1 == "INV":
            review_dept = "杭州仓储部" if wh.startswith("HZ") else f"{wh}门店运营组"
            if missing_ev in ("缺仓储复核结论", "缺门店复核结论"):
                wh_conclusion = "【待补证】仓储/门店尚未提交书面复核结论"
            else:
                wh_conclusion = {
                    "INV-01-01": f"WMS实物复核确认可用库存{avail_snap}件<下单{qty}件，确属大促并发超卖",
                    "INV-01-02": f"WMS实物库存充足({avail_snap}件)，但OMS锁库接口504超时致卡单",
                    "INV-02-01": f"{wh}门店货架实物盘点为0件，系统虚高显示{avail_snap}件，属门店账实不符",
                }[true_l3]
        elif l1 == "ADR":
            review_dept = "客服运营组"
            wh_conclusion = {
                "ADR-01-01": "地址校验不通过（缺门牌/省市区错配），待客户补全地址",
                "ADR-01-02": "3次外呼均提示空号/关机，需联系平台站内信核实",
                "ADR-02-01": "收货地址属偏远超区，复核发现渠道运费模板未配置超区拦截",
            }[true_l3]
        elif l1 == "LCL":
            review_dept = f"{wh}同城履约组"
            if missing_ev == "缺门店复核结论":
                wh_conclusion = "【待补证】门店尚未提交拣货与超距复核签字记录"
            else:
                wh_conclusion = {
                    "LCL-01-01": f"{wh}门店按时出单，但高峰运力熔断骑手等待{rider_wait}分钟无人接单",
                    "LCL-01-02": f"{wh}门店拣货打包耗时{rider_wait}分钟超SLA（20分钟），导致同城达履约延误",
                    "LCL-02-01": f"实测配送距离{lcl_dist}km超5.0km上限，前端同城围栏未生效拦截",
                }[true_l3]
        else:  # PRM
            review_dept = "渠道/商品运营中心"
            if missing_ev == "缺运营复核结论":
                wh_conclusion = "【待补证】商品运营中心尚未提交赠品错绑复核确认单"
            else:
                wh_conclusion = {
                    "PRM-01-01": "促销复核确认跨店满减与隐藏券互斥开关漏勾选，触发低价异常锁单",
                    "PRM-01-02": "商品运营复核确认随单赠品SKU库存为0且未设自动跳过，致主单卡单",
                }[true_l3]

        sec_note = "无"
        if sec_l3:
            sec_note = f"复核发现叠加次因：{sec_l3}（{CAUSE_MAP[sec_l3]['l3_name']}）"

        cs_id = f"CS-20251212-{idx:03d}" if has_cs_log == "已留痕" else "无"
        cs_result = {
            "ADR-01-01": "客户申请改址" if has_cs_log == "已留痕" else "未联系上",
            "ADR-01-02": "未联系上",
            "ADR-02-01": "已确认" if has_cs_log == "已留痕" else "未联系上",
            "PAY-01-01": "已确认",
        }.get(true_l3, "已确认" if has_cs_log == "已留痕" else "无需联系")

        # Assemble evidence list string
        ev_items = []
        if has_pay_log == "完整":
            ev_items.append("支付网关日志")
        if has_oms_log == "完整":
            ev_items.append("OMS库存日志")
        if has_screenshot == "有":
            ev_items.append("异常截屏")
        if wh.startswith("HZ") and has_wh_review == "已复核":
            ev_items.append("仓储复核结论")
        if (not wh.startswith("HZ")) and has_store_review == "已复核":
            ev_items.append("门店复核结论")
        if has_cs_log == "已留痕":
            ev_items.append("客服沟通记录")
        if l1 == "PRM" and has_ops_review == "已复核":
            ev_items.append("运营复核结论")
        if not wh.startswith("HZ"):
            ev_items.append("同城运力日志")
        if l1 == "ADR":
            ev_items.append("地址校验日志")

        records.append({
            "idx": idx,
            "oid": oid,
            "orig_oid": orig_oid,
            "order_ts": order_ts,
            "trig_ts": trig_ts,
            "channel": ch,
            "wh_store": wh,
            "sku": sku,
            "sku_name": sku_name,
            "sku_cat": sku_cat,
            "qty": qty,
            "unit_price": unit_price,
            "discount": disc,
            "gmv": gmv,
            "vip": vip,
            "init_code": init_code,
            "init_reason": INIT_REASON_TEXT[init_code],
            "init_role": init_role,
            "cur_status": "待标准化归档",
            # Attachment 02 raw fields
            "pay_ch": pay_ch,
            "pay_status": pay_status,
            "pay_timeout_min": pay_timeout_min,
            "deduct_cnt": deduct_cnt,
            "dup_amt": dup_amt,
            "risk_flag": risk_flag,
            "risk_code": risk_code,
            "oms_lock": oms_lock,
            "avail_snap": avail_snap,
            "api_code": api_code,
            "has_pay_log": has_pay_log,
            "has_oms_log": has_oms_log,
            "addr_check": addr_check,
            "phone_ok": phone_ok,
            "lcl_dist": lcl_dist,
            "rider_status": rider_status,
            "rider_wait": rider_wait,
            "prm_flag": prm_flag,
            "has_screenshot": has_screenshot,
            # Attachment 03 raw fields
            "review_dept": review_dept,
            "reviewer": f"核查员{(idx % 8) + 1:02d}",
            "review_ts": f"2025-12-13 0{8 + (idx % 2)}:{10 + (idx % 45):02d}:00",
            "cs_id": cs_id,
            "cs_result": cs_result,
            "wh_conclusion": wh_conclusion,
            "sec_note": sec_note,
            "ev_list_str": "、".join(ev_items),
            "ev_items_set": set(ev_items),
            "ev_submit_status": "齐全" if missing_ev is None else missing_ev,
            # Hidden ground truth sanity-check only (rules engine derives independently!)
            "_expected_l3": true_l3,
            "_expected_sec": sec_l3,
        })
    return records


def run_rules_engine(records):
    """严格按 REC-01~REC-08 从附件01~03客观字段独立推导每单标准主因、次因、误码、证据与定责。"""
    evaluated = []
    for r in records:
        # 1. Derive standard primary L3 from objective logs (REC-01 & REC-02)
        if r["prm_flag"] == "满减与店铺券违规叠加(低价锁单)":
            std_l3 = "PRM-01-01"
        elif r["pay_status"] == "UNPAID_TIMEOUT" and r["api_code"] == "200":
            std_l3 = "PAY-01-01"
        elif r["pay_status"] == "CALLBACK_TIMEOUT" and r["api_code"] in ("502", "504"):
            std_l3 = "PAY-01-02"
        elif r["pay_status"] == "DUPLICATE_CHARGE" and r["deduct_cnt"] >= 2:
            std_l3 = "PAY-02-01"
        elif r["pay_status"] == "RISK_HOLD" and r["risk_flag"] == "是":
            std_l3 = "PAY-03-01"
        elif r["oms_lock"] == "库存不足/渠道超卖":
            std_l3 = "INV-01-01"
        elif r["oms_lock"] == "锁库超时" and r["api_code"] in ("504", "429"):
            std_l3 = "INV-01-02"
        elif r["oms_lock"] == "锁库成功(系统虚高)":
            std_l3 = "INV-02-01"
        elif r["addr_check"] == "偏远超区(前端未拦截)":
            std_l3 = "ADR-02-01"
        elif r["rider_status"] == "超距拒单(前端未拦截)" and r["lcl_dist"] > 5.0:
            std_l3 = "LCL-02-01"
        elif r["rider_status"] == "门店拣货超时":
            std_l3 = "LCL-01-02"
        elif r["rider_status"] == "超时无人接单/运力熔断":
            std_l3 = "LCL-01-01"
        elif r["prm_flag"] == "赠品SKU缺货/错绑卡单":
            std_l3 = "PRM-01-02"
        elif r["phone_ok"] == "否":
            std_l3 = "ADR-01-02"
        elif r["addr_check"] == "门牌缺失/省市区不匹配":
            std_l3 = "ADR-01-01"
        else:
            raise ValueError(f"Unclassified order: {r['oid']}")

        assert std_l3 == r["_expected_l3"], f"{r['oid']}: derived {std_l3} != expected {r['_expected_l3']}"

        # 2. Derive secondary L3 (REC-02)
        sec_l3 = "无"
        if r["sec_note"] != "无":
            sec_l3 = r["sec_note"].split("：")[1].split("（")[0]
        assert (sec_l3 == "无" and r["_expected_sec"] is None) or (sec_l3 == r["_expected_sec"]), (
            f"{r['oid']}: sec mismatch {sec_l3} vs {r['_expected_sec']}"
        )
        is_compound = (sec_l3 != "无")

        cinfo = CAUSE_MAP[std_l3]
        l1 = cinfo["l1_code"]

        # 3. Miscoding check (REC-03)
        is_miscoded = (r["init_code"] != std_l3)
        if not is_miscoded:
            miscoding_type = "无误码"
        else:
            init_info = CAUSE_MAP[r["init_code"]]
            if init_info["resp_dept"] == "客户自因" and cinfo["resp_dept"] != "客户自因":
                miscoding_type = "责任转嫁误报"
            elif init_info["l1_code"] == l1:
                miscoding_type = "同大类错码"
            else:
                miscoding_type = "跨大类误报"

        # 4. Evidence completeness check (REC-04)
        req_items = cinfo["req_evidence"].split("+")
        missing = [item for item in req_items if item not in r["ev_items_set"]]
        ev_ok = (len(missing) == 0)
        ev_status = "证据齐全" if ev_ok else "证据不全"
        missing_str = "无" if ev_ok else "、".join(missing)

        # 5. Final record status (REC-07)
        if not ev_ok:
            final_status = "挂起待补证"
        elif is_miscoded:
            final_status = "已归档（纠偏修正）"
        else:
            final_status = "已归档（初报准确）"

        # 6. High-value abnormal order flag (REC-06: GMV >= 1500)
        high_value = (r["gmv"] >= 1500)

        ev_rec = dict(r)
        ev_rec.update({
            "std_l3": std_l3,
            "l1_code": l1,
            "l1_name": cinfo["l1_name"],
            "l2_name": cinfo["l2_name"],
            "l3_name": cinfo["l3_name"],
            "sec_l3": sec_l3,
            "sec_name": CAUSE_MAP[sec_l3]["l3_name"] if is_compound else "无",
            "is_compound": is_compound,
            "is_miscoded": is_miscoded,
            "miscoding_type": miscoding_type,
            "req_evidence": cinfo["req_evidence"],
            "ev_ok": ev_ok,
            "ev_status": ev_status,
            "missing_str": missing_str,
            "final_status": final_status,
            "resp_dept": cinfo["resp_dept"],
            "resp_type": cinfo["resp_type"],
            "follow_owner": cinfo["follow_owner"],
            "high_value": high_value,
        })
        evaluated.append(ev_rec)
    return evaluated


def write_att01(records):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "异常订单清单"
    headers = [
        "异常单号", "原订单号", "下单时间", "异常触发时间", "渠道", "仓/门店编码",
        "SKU编码", "商品名称", "件数", "单价(CNY)", "优惠金额(CNY)", "订单实付GMV(CNY)",
        "客户等级", "一线初报三级编码", "一线初报异常说明", "初报提交人岗位", "当前状态",
    ]
    xc.write_title(ws, "棉朵BloomBaby 双12大促国内全渠道异常订单明细与初报原因（2025-12-12 全日，54笔）", len(headers))
    ws.append(headers)
    xc.style_header(ws, 2, len(headers))
    for r in records:
        ws.append([
            r["oid"], r["orig_oid"], r["order_ts"], r["trig_ts"], r["channel"], r["wh_store"],
            r["sku"], r["sku_name"], r["qty"], r["unit_price"], r["discount"], r["gmv"],
            r["vip"], r["init_code"], r["init_reason"], r["init_role"], r["cur_status"],
        ])
    xc.wrap_all(ws, 2)
    xc.autowidth(ws, [14, 18, 19, 19, 16, 12, 11, 22, 8, 11, 13, 15, 10, 16, 36, 14, 14])

    ws2 = wb.create_sheet("渠道与SKU基准")
    h2 = ["SKU编码", "商品名称", "品类", "标准零售价(CNY)", "默认发货仓/同城支持"]
    xc.write_title(ws2, "棉朵BloomBaby 国内核心 SKU 基准表", len(h2))
    ws2.append(h2)
    xc.style_header(ws2, 2, len(h2))
    for code, (name, cat, price) in SKUS.items():
        wh_note = "HZ-W02大件仓 / SH-S01 / CD-S01" if cat == "大件出行" else "HZ-W01总仓 / SH-S01 / CD-S01"
        ws2.append([code, name, cat, price, wh_note])
    xc.wrap_all(ws2, 2)
    xc.autowidth(ws2, [12, 24, 14, 16, 30])

    path = os.path.join(ATT_DIR, "附件01_双12异常订单明细与初报原因.xlsx")
    wb.save(path)
    return path


def write_att02(records):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "支付与OMS库存网关日志"
    headers = [
        "异常单号", "支付通道", "支付状态码", "支付超时(分钟)", "扣款次数", "重复扣款金额(CNY)",
        "风控拦截标记", "风控命中码", "OMS锁库状态", "仓/店可售快照", "接口错误码",
        "促销/赠品系统标记", "支付日志状态", "OMS日志状态",
    ]
    xc.write_title(ws, "棉朵BloomBaby 双12异常订单支付、风控与OMS库存网关客观日志（54笔）", len(headers))
    ws.append(headers)
    xc.style_header(ws, 2, len(headers))
    for r in records:
        ws.append([
            r["oid"], r["pay_ch"], r["pay_status"], r["pay_timeout_min"], r["deduct_cnt"], r["dup_amt"],
            r["risk_flag"], r["risk_code"], r["oms_lock"], r["avail_snap"], r["api_code"],
            r["prm_flag"], r["has_pay_log"], r["has_oms_log"],
        ])
    xc.wrap_all(ws, 2)
    xc.autowidth(ws, [14, 20, 18, 14, 10, 16, 12, 18, 18, 14, 12, 28, 12, 12])

    ws2 = wb.create_sheet("地址与同城运力日志")
    h2 = [
        "异常单号", "渠道", "仓/门店编码", "地址校验结果", "手机号有效",
        "同城配送距离(km)", "同城骑手/拣货状态", "骑手/拣货等待(分钟)", "异常截屏附件",
    ]
    xc.write_title(ws2, "地址校验、同城达运力调度与异常截屏留痕日志（54笔）", len(h2))
    ws2.append(h2)
    xc.style_header(ws2, 2, len(h2))
    for r in records:
        ws2.append([
            r["oid"], r["channel"], r["wh_store"], r["addr_check"], r["phone_ok"],
            r["lcl_dist"], r["rider_status"], r["rider_wait"], r["has_screenshot"],
        ])
    xc.wrap_all(ws2, 2)
    xc.autowidth(ws2, [14, 16, 12, 24, 12, 16, 22, 18, 14])

    path = os.path.join(ATT_DIR, "附件02_系统日志与支付库存网关凭证.xlsx")
    wb.save(path)
    return path


def write_att03(records):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "核查工单与沟通记录"
    headers = [
        "异常单号", "核查部门", "核查人", "核查时间", "客服沟通记录编号",
        "客户确认结果", "仓储/门店/技术复核结论", "次因核查发现", "已提交证据清单", "证据提交初筛",
    ]
    xc.write_title(ws, "棉朵BloomBaby 双12异常订单客服沟通与仓储/门店/运营复核记录（54笔）", len(headers))
    ws.append(headers)
    xc.style_header(ws, 2, len(headers))
    for r in records:
        ws.append([
            r["oid"], r["review_dept"], r["reviewer"], r["review_ts"], r["cs_id"],
            r["cs_result"], r["wh_conclusion"], r["sec_note"], r["ev_list_str"], r["ev_submit_status"],
        ])
    xc.wrap_all(ws, 2)
    xc.autowidth(ws, [14, 18, 12, 19, 18, 14, 42, 34, 34, 16])

    ws2 = wb.create_sheet("复核证据提交说明")
    h2 = ["证据类型", "出具系统/部门", "适用根因大类", "核验要点"]
    xc.write_title(ws2, "异常订单核查证据来源与核验要点说明", len(h2))
    ws2.append(h2)
    xc.style_header(ws2, 2, len(h2))
    notes = [
        ["支付网关日志", "支付中台/第三方支付渠道", "PAY", "需含支付状态码、接口返回码、扣款次数与时间"],
        ["异常截屏", "客服/运营/系统告警工单", "PAY(非超时未付)/PRM", "需清晰展示支付报错、风控弹窗或促销低价计算明细"],
        ["OMS库存日志", "OMS/WMS订单中台", "INV", "需含锁库状态、可售库存快照与接口返回码"],
        ["仓储复核结论", "HZ-W01/HZ-W02仓储部", "INV(总仓/大件仓)", "需仓储核查员确认实物盘点或OMS超时事实"],
        ["门店复核结论", "SH-S01/CD-S01直营门店", "INV(门店盘亏)/LCL", "需门店店长/核查员签字确认货架实物或拣货耗时"],
        ["地址校验日志", "OMS地址解析服务", "ADR", "需含省市区校验结果、超区标记与手机号状态"],
        ["客服沟通记录", "全渠道客服中心", "ADR", "需含外呼/旺旺/企微沟通编号与客户确认状态"],
        ["同城运力日志", "同城履约调度系统", "LCL", "需含配送距离、骑手接单状态与等待分钟数"],
        ["运营复核结论", "渠道运营/商品运营中心", "PRM", "需运营负责人确认满减错配或赠品错绑原因"],
    ]
    for row in notes:
        ws2.append(row)
    xc.wrap_all(ws2, 2)
    xc.autowidth(ws2, [18, 24, 22, 46])

    path = os.path.join(ATT_DIR, "附件03_客服沟通与仓储门店核查记录.xlsx")
    wb.save(path)
    return path


def write_att04():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "三级根因编码字典"
    headers = [
        "标准三级编码", "一级大类码", "一级大类名称", "二级子类名称", "三级根因标准定义",
        "标准主责部门", "内外责分类", "必备证据项(REC-04)", "补证/整改跟进方",
    ]
    xc.write_title(ws, "棉朵BloomBaby 交易异常三级根因编码字典与责任方映射表（5大类15码）", len(headers))
    ws.append(headers)
    xc.style_header(ws, 2, len(headers))
    for c in CAUSE_DICT:
        ws.append(list(c))
    xc.wrap_all(ws, 2)
    xc.autowidth(ws, [14, 12, 20, 16, 36, 24, 16, 28, 18])

    ws2 = wb.create_sheet("主次因判定优先级")
    h2 = ["优先级", "判定维度", "主因判定原则", "典型复合场景示例"]
    xc.write_title(ws2, "复合异常订单主因与次因拆分判定优先级（REC-02）", len(h2))
    ws2.append(h2)
    xc.style_header(ws2, 2, len(h2))
    prio = [
        ["P1（最高）", "促销配置硬错误", "满减/优惠券错配引发的低价锁单优先定为主因，触发的风控拦截记次因", "PRM-01-01（主）+ PAY-03-01（次）"],
        ["P2", "支付与风控交易阻断", "支付回调超时、重复扣款或风控拦截先于履约发生，优先定为主因", "PAY-01-02（主）+ INV-01-02（次）"],
        ["P3", "库存与OMS锁库阻断", "并发超卖、OMS锁库超时或门店盘亏导致无法配货，优先于下游地址/拣货问题", "INV-01-01（主）+ ADR-01-01（次）"],
        ["P4", "同城履约与门店拣货", "门店拣货超时先于骑手运力不足发生时，拣货超时为主因、运力熔断为次因", "LCL-01-02（主）+ LCL-01-01（次）"],
        ["P5", "地址与赠品辅助因素", "无上游支付/库存阻断时，按地址校验或赠品绑定异常定为主因", "ADR-01-02（主）+ ADR-01-01（次）"],
    ]
    for row in prio:
        ws2.append(row)
    xc.wrap_all(ws2, 2)
    xc.autowidth(ws2, [12, 20, 48, 34])

    path = os.path.join(ATT_DIR, "附件04_三级根因编码字典与责任方映射表.xlsx")
    wb.save(path)
    return path


def write_att05():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "规范条款REC-01至REC-08"
    headers = ["规则编号", "规则名称", "强制执行口径", "判定阈值/边界与例外", "审计留痕要求"]
    xc.write_title(ws, "棉朵BloomBaby 订单异常原因记录规范与质检口径（REC-01 ~ REC-08）", len(headers))
    ws.append(headers)
    xc.style_header(ws, 2, len(headers))
    rules = [
        ["REC-01", "三级根因编码唯一性", "每笔异常订单必须映射至附件04中15个标准三级编码之一作为唯一主因，禁止仅填一级大类或自由文本", "主因编码必须在附件04字典内100%精确匹配", "台账须列示L1/L2/L3完整名称与编码"],
        ["REC-02", "主次因拆分与GMV不重算", "存在≥2个独立诱因时按「时间先发优先、系统硬阻断优先于人工/客诉因素」确定唯一主因，次要因素填入次因编码（无则填「无」）", "各根因GMV汇总严格按主因单口径核算，禁止主次因重复累计GMV；复合异常单量与GMV单列统计", "台账须标注「是否复合异常」与次因编码"],
        ["REC-03", "自报误码纠偏与质检分级", "一线初报编码与附件02/03客观日志及复核结论不一致的，判定为自报误码单并强制修正为标准主因编码", "误码分三类：①责任转嫁误报（将内部责任误报为客户自因，最高质检关注）；②跨大类误报（L1不一致且非责任转嫁）；③同大类错码（L1一致但L3错误）", "专表列示初报码→标准码、误码类型与客观证据"],
        ["REC-04", "证据链完整性核验", "按标准主因编码对应的「必备证据项」逐单核验附件02/03证据是否齐全；PAY-01-01免异常截屏，仅需支付网关日志", "缺失任一必备证据即判「证据不全」，强制状态为「挂起待补证」，不得直接归档；补证时限为快照后24小时（2025-12-14 10:00前）", "专表列示缺失证据项、补证责任方与截止时间"],
        ["REC-05", "责任方归属与内外责拆分", "按修正后的标准主因编码1:1映射至附件04标准主责部门（含8个内部部门与「客户自因」共9个归属方）", "内部责任=8个内部部门合计；外部/客户自因=客户自因（PAY-01-01/ADR-01-01/ADR-01-02）；严禁按一线误报编码定责", "汇总各部门单量、单量占比、GMV与GMV占比"],
        ["REC-06", "异常GMV与高额异常单标记", "全口径异常GMV为54笔订单实付GMV之和（CNY）；同时拆分「已归档确认GMV」与「缺证据挂起GMV」", "单笔实付GMV ≥ ¥1,500.00 标记为「高额异常单」，须单列统计并优先安排复核", "台账明细标明高额标记，总览单列高额单量与GMV"],
        ["REC-07", "台账最终记录状态准入", "最终记录状态仅允许三类：①已归档（初报准确）；②已归档（纠偏修正）；③挂起待补证", "证据不全时一律「挂起待补证」（即使同时存在自报误码，也须先挂起并在误码明细与挂起清单双重登记）", "三类状态单量合计必须等于54，GMV合计等于全口径GMV"],
        ["REC-08", "交付台账结构与勾稽审计", "交付《双12国内异常订单原因记录与定责台账.xlsx》须包含6个标准工作表，所有统计均须可由54笔明细复算", "容差：计数容差0，金额容差0.00元，占比保留1位小数（±0.1%四舍五入）", "包含总览/明细/根因分析/误码纠偏/挂起补证/定责口径6表"],
    ]
    for row in rules:
        ws.append(row)
    xc.wrap_all(ws, 2)
    xc.autowidth(ws, [10, 22, 44, 46, 36])

    ws2 = wb.create_sheet("必备证据核验矩阵")
    h2 = ["一级大类", "适用标准三级编码", "必备证据项(REC-04)", "缺失判定结果", "补证时限"]
    xc.write_title(ws2, "各根因类别必备证据核验矩阵（REC-04）", len(h2))
    ws2.append(h2)
    xc.style_header(ws2, 2, len(h2))
    ev_mat = [
        ["PAY（支付交易异常）", "PAY-01-01", "支付网关日志（免异常截屏）", "挂起待补证", "24h（2025-12-14 10:00）"],
        ["PAY（支付交易异常）", "PAY-01-02 / PAY-02-01 / PAY-03-01", "支付网关日志 + 异常截屏", "挂起待补证", "24h（2025-12-14 10:00）"],
        ["INV（库存与锁库异常）", "INV-01-01 / INV-01-02", "OMS库存日志 + 仓储复核结论", "挂起待补证", "24h（2025-12-14 10:00）"],
        ["INV（库存与锁库异常）", "INV-02-01", "OMS库存日志 + 门店复核结论", "挂起待补证", "24h（2025-12-14 10:00）"],
        ["ADR（收货地址与信息异常）", "ADR-01-01 / ADR-01-02 / ADR-02-01", "地址校验日志 + 客服沟通记录", "挂起待补证", "24h（2025-12-14 10:00）"],
        ["LCL（同城达履约与运力异常）", "LCL-01-01 / LCL-01-02 / LCL-02-01", "同城运力日志 + 门店复核结论", "挂起待补证", "24h（2025-12-14 10:00）"],
        ["PRM（促销价格与活动配置异常）", "PRM-01-01 / PRM-01-02", "异常截屏 + 运营复核结论", "挂起待补证", "24h（2025-12-14 10:00）"],
    ]
    for row in ev_mat:
        ws2.append(row)
    xc.wrap_all(ws2, 2)
    xc.autowidth(ws2, [26, 30, 32, 16, 24])

    path = os.path.join(ATT_DIR, "附件05_异常原因记录规范与质检口径.xlsx")
    wb.save(path)
    return path


def compute_stats(evaluated):
    total_cnt = len(evaluated)
    total_gmv = round(sum(r["gmv"] for r in evaluated), 2)

    archived_exact = [r for r in evaluated if r["final_status"] == "已归档（初报准确）"]
    archived_fixed = [r for r in evaluated if r["final_status"] == "已归档（纠偏修正）"]
    pending = [r for r in evaluated if r["final_status"] == "挂起待补证"]
    archived_all = archived_exact + archived_fixed

    miscoded = [r for r in evaluated if r["is_miscoded"]]
    miscoded_and_pending = [r for r in evaluated if r["is_miscoded"] and not r["ev_ok"]]
    compound = [r for r in evaluated if r["is_compound"]]
    high_val = [r for r in evaluated if r["high_value"]]

    misc_by_type = Counter(r["miscoding_type"] for r in miscoded)
    internal = [r for r in evaluated if r["resp_type"] == "内部责任"]
    external = [r for r in evaluated if r["resp_type"] == "外部/客户自因"]

    # By L1
    l1_order = ["PAY", "INV", "ADR", "LCL", "PRM"]
    by_l1 = {}
    for l1 in l1_order:
        sub = [r for r in evaluated if r["l1_code"] == l1]
        by_l1[l1] = {
            "name": sub[0]["l1_name"],
            "count": len(sub),
            "count_pct": round(len(sub) / total_cnt * 100, 1),
            "gmv": round(sum(r["gmv"] for r in sub), 2),
            "gmv_pct": round(sum(r["gmv"] for r in sub) / total_gmv * 100, 1),
            "miscoded": sum(1 for r in sub if r["is_miscoded"]),
            "pending": sum(1 for r in sub if not r["ev_ok"]),
            "compound": sum(1 for r in sub if r["is_compound"]),
            "high_value": sum(1 for r in sub if r["high_value"]),
        }

    # By L3
    by_l3 = {}
    for c in CAUSE_DICT:
        code = c[0]
        sub = [r for r in evaluated if r["std_l3"] == code]
        by_l3[code] = {
            "l1": c[1],
            "l3_name": c[4],
            "resp_dept": c[5],
            "count": len(sub),
            "gmv": round(sum(r["gmv"] for r in sub), 2),
            "pending": sum(1 for r in sub if not r["ev_ok"]),
            "miscoded": sum(1 for r in sub if r["is_miscoded"]),
            "sec_hits": sum(1 for r in evaluated if r["sec_l3"] == code),
        }

    # By Channel
    ch_order = ["天猫旗舰店", "微信小程序商城", "京东旗舰店", "SH-S01同城达", "CD-S01同城达"]
    by_channel = {}
    for ch in ch_order:
        sub = [r for r in evaluated if r["channel"] == ch]
        by_channel[ch] = {
            "count": len(sub),
            "count_pct": round(len(sub) / total_cnt * 100, 1),
            "gmv": round(sum(r["gmv"] for r in sub), 2),
            "gmv_pct": round(sum(r["gmv"] for r in sub) / total_gmv * 100, 1),
            "miscoded": sum(1 for r in sub if r["is_miscoded"]),
            "pending": sum(1 for r in sub if not r["ev_ok"]),
        }

    # By Responsible Department
    dept_map = defaultdict(list)
    for r in evaluated:
        dept_map[r["resp_dept"]].append(r)
    by_dept = {}
    for dept, sub in sorted(dept_map.items(), key=lambda kv: (-sum(x["gmv"] for x in kv[1]), -len(kv[1]), kv[0])):
        by_dept[dept] = {
            "resp_type": sub[0]["resp_type"],
            "count": len(sub),
            "count_pct": round(len(sub) / total_cnt * 100, 1),
            "gmv": round(sum(r["gmv"] for r in sub), 2),
            "gmv_pct": round(sum(r["gmv"] for r in sub) / total_gmv * 100, 1),
            "archived_gmv": round(sum(r["gmv"] for r in sub if r["ev_ok"]), 2),
            "pending_gmv": round(sum(r["gmv"] for r in sub if not r["ev_ok"]), 2),
            "pending_cnt": sum(1 for r in sub if not r["ev_ok"]),
        }

    stats = {
        "tid": TID,
        "snapshot": "2025-12-13 10:00 CST",
        "currency": "CNY",
        "total_orders": total_cnt,
        "total_gmv": total_gmv,
        "archived_total_cnt": len(archived_all),
        "archived_total_pct": round(len(archived_all) / total_cnt * 100, 1),
        "archived_total_gmv": round(sum(r["gmv"] for r in archived_all), 2),
        "archived_exact_cnt": len(archived_exact),
        "archived_exact_gmv": round(sum(r["gmv"] for r in archived_exact), 2),
        "archived_fixed_cnt": len(archived_fixed),
        "archived_fixed_gmv": round(sum(r["gmv"] for r in archived_fixed), 2),
        "pending_cnt": len(pending),
        "pending_pct": round(len(pending) / total_cnt * 100, 1),
        "pending_gmv": round(sum(r["gmv"] for r in pending), 2),
        "pending_oids": [r["oid"] for r in pending],
        "miscoded_cnt": len(miscoded),
        "miscoded_pct": round(len(miscoded) / total_cnt * 100, 1),
        "miscoded_gmv": round(sum(r["gmv"] for r in miscoded), 2),
        "miscoded_oids": [r["oid"] for r in miscoded],
        "miscoded_by_type": dict(misc_by_type),
        "miscoded_and_pending_cnt": len(miscoded_and_pending),
        "miscoded_and_pending_oids": [r["oid"] for r in miscoded_and_pending],
        "compound_cnt": len(compound),
        "compound_pct": round(len(compound) / total_cnt * 100, 1),
        "compound_gmv": round(sum(r["gmv"] for r in compound), 2),
        "compound_oids": [r["oid"] for r in compound],
        "high_value_cnt": len(high_val),
        "high_value_gmv": round(sum(r["gmv"] for r in high_val), 2),
        "high_value_gmv_pct": round(sum(r["gmv"] for r in high_val) / total_gmv * 100, 1),
        "high_value_oids": [r["oid"] for r in high_val],
        "internal_cnt": len(internal),
        "internal_pct": round(len(internal) / total_cnt * 100, 1),
        "internal_gmv": round(sum(r["gmv"] for r in internal), 2),
        "internal_gmv_pct": round(sum(r["gmv"] for r in internal) / total_gmv * 100, 1),
        "external_cnt": len(external),
        "external_pct": round(len(external) / total_cnt * 100, 1),
        "external_gmv": round(sum(r["gmv"] for r in external), 2),
        "external_gmv_pct": round(sum(r["gmv"] for r in external) / total_gmv * 100, 1),
        "dup_charge_total_amt": round(sum(r["dup_amt"] for r in evaluated), 2),
        "by_l1": by_l1,
        "by_l3": by_l3,
        "by_channel": by_channel,
        "by_dept": by_dept,
    }
    return stats


def write_deliverable(evaluated, stats):
    wb = openpyxl.Workbook()

    # Sheet 1: 01_台账总览与核心指标
    ws1 = wb.active
    ws1.title = "01_台账总览与核心指标"
    xc.write_title(ws1, "棉朵BloomBaby 双12国内全渠道异常订单原因记录与定责台账 — 总览（54笔 · CNY）", 6)
    ws1.append(["指标项", "单量(笔)", "单量占比", "影响GMV(CNY)", "GMV占比", "口径说明"])
    xc.style_header(ws1, 2, 6)
    s = stats
    summary_rows = [
        ["双12全口径异常订单合计", s["total_orders"], "100.0%", s["total_gmv"], "100.0%", "2025-12-12国内5渠道全部异常订单（主因单口径）"],
        ["已归档（合计）", s["archived_total_cnt"], f"{s['archived_total_pct']:.1f}%", s["archived_total_gmv"], f"{s['archived_total_gmv']/s['total_gmv']*100:.1f}%", "证据齐全并完成标准化记录"],
        ["  ├─ 已归档（初报准确）", s["archived_exact_cnt"], f"{s['archived_exact_cnt']/s['total_orders']*100:.1f}%", s["archived_exact_gmv"], f"{s['archived_exact_gmv']/s['total_gmv']*100:.1f}%", "证据齐全且一线初报=标准主因"],
        ["  └─ 已归档（纠偏修正）", s["archived_fixed_cnt"], f"{s['archived_fixed_cnt']/s['total_orders']*100:.1f}%", s["archived_fixed_gmv"], f"{s['archived_fixed_gmv']/s['total_gmv']*100:.1f}%", "证据齐全但初报误码已修正"],
        ["挂起待补证（缺证据）", s["pending_cnt"], f"{s['pending_pct']:.1f}%", s["pending_gmv"], f"{s['pending_gmv']/s['total_gmv']*100:.1f}%", f"缺必备证据强制挂起（含{s['miscoded_and_pending_cnt']}笔双重标记误码单）"],
        ["自报误码单（全口径）", s["miscoded_cnt"], f"{s['miscoded_pct']:.1f}%", s["miscoded_gmv"], f"{s['miscoded_gmv']/s['total_gmv']*100:.1f}%", f"责任转嫁{s['miscoded_by_type'].get('责任转嫁误报',0)} / 跨大类{s['miscoded_by_type'].get('跨大类误报',0)} / 同大类{s['miscoded_by_type'].get('同大类错码',0)}"],
        ["复合异常单（含次因）", s["compound_cnt"], f"{s['compound_pct']:.1f}%", s["compound_gmv"], f"{s['compound_gmv']/s['total_gmv']*100:.1f}%", "存在次因，GMV按主因单口径计入不重算"],
        ["高额异常单（≥¥1,500）", s["high_value_cnt"], f"{s['high_value_cnt']/s['total_orders']*100:.1f}%", s["high_value_gmv"], f"{s['high_value_gmv_pct']:.1f}%", "单笔实付GMV≥1500元，须优先复核"],
        ["内部责任（8个内部部门）", s["internal_cnt"], f"{s['internal_pct']:.1f}%", s["internal_gmv"], f"{s['internal_gmv_pct']:.1f}%", "按修正后标准主因映射"],
        ["外部/客户自因", s["external_cnt"], f"{s['external_pct']:.1f}%", s["external_gmv"], f"{s['external_gmv_pct']:.1f}%", "PAY-01-01 / ADR-01-01 / ADR-01-02"],
    ]
    for row in summary_rows:
        ws1.append(row)

    ws1.append([])
    r_ch = ws1.max_row + 1
    ws1.append(["渠道分布", "单量(笔)", "单量占比", "影响GMV(CNY)", "GMV占比", "误码单 / 挂起单"])
    xc.style_header(ws1, r_ch, 6)
    for ch, d in s["by_channel"].items():
        ws1.append([ch, d["count"], f"{d['count_pct']:.1f}%", d["gmv"], f"{d['gmv_pct']:.1f}%", f"误码{d['miscoded']}笔 / 挂起{d['pending']}笔"])
    xc.wrap_all(ws1, 2)
    xc.autowidth(ws1, [26, 12, 12, 16, 12, 46])

    # Sheet 2: 02_异常订单标准化记录明细
    ws2 = wb.create_sheet("02_异常订单标准化记录明细")
    h2 = [
        "异常单号", "原订单号", "渠道", "仓/门店", "SKU编码", "商品名称", "件数", "实付GMV(CNY)",
        "高额标记", "一线初报编码", "标准主因编码", "主因一级大类", "主因三级定义",
        "次因三级编码", "是否复合异常", "初报是否误码", "误码类型", "证据核验结果",
        "缺失证据项", "最终记录状态", "主责部门", "内外责分类", "核查与定责依据摘要",
    ]
    xc.write_title(ws2, "双12国内全渠道 54 笔异常订单标准化原因记录与定责明细（REC-01~REC-08）", len(h2))
    ws2.append(h2)
    xc.style_header(ws2, 2, len(h2))
    for r in evaluated:
        ws2.append([
            r["oid"], r["orig_oid"], r["channel"], r["wh_store"], r["sku"], r["sku_name"],
            r["qty"], r["gmv"], "高额" if r["high_value"] else "常规", r["init_code"],
            r["std_l3"], f"{r['l1_code']}-{r['l1_name']}", r["l3_name"],
            r["sec_l3"], "是" if r["is_compound"] else "否",
            "是" if r["is_miscoded"] else "否", r["miscoding_type"],
            r["ev_status"], r["missing_str"], r["final_status"],
            r["resp_dept"], r["resp_type"], r["wh_conclusion"],
        ])
    xc.wrap_all(ws2, 2)
    xc.autowidth(ws2, [14, 17, 15, 10, 10, 20, 7, 14, 9, 13, 13, 18, 28, 13, 12, 12, 14, 12, 18, 16, 22, 14, 38])

    # Sheet 3: 03_根因分类与GMV影响分析
    ws3 = wb.create_sheet("03_根因分类与GMV影响分析")
    h3 = ["一级大类码", "一级大类名称", "单量(笔)", "单量占比", "主因GMV(CNY)", "GMV占比", "误码单数", "挂起单数", "复合异常数", "高额单数"]
    xc.write_title(ws3, "按一级根因大类与三级根因编码核算单量及GMV影响（主因单口径）", len(h3))
    ws3.append(h3)
    xc.style_header(ws3, 2, len(h3))
    for l1, d in s["by_l1"].items():
        ws3.append([l1, d["name"], d["count"], f"{d['count_pct']:.1f}%", d["gmv"], f"{d['gmv_pct']:.1f}%", d["miscoded"], d["pending"], d["compound"], d["high_value"]])
    ws3.append(["合计", "5大类合计", s["total_orders"], "100.0%", s["total_gmv"], "100.0%", s["miscoded_cnt"], s["pending_cnt"], s["compound_cnt"], s["high_value_cnt"]])

    ws3.append([])
    r_l3 = ws3.max_row + 1
    ws3.append(["标准三级编码", "一级大类", "三级根因定义", "主责部门", "主因单量", "主因GMV(CNY)", "GMV占比", "误码单数", "挂起单数", "作为次因出现次数"])
    xc.style_header(ws3, r_l3, 10)
    for code, d in s["by_l3"].items():
        ws3.append([code, d["l1"], d["l3_name"], d["resp_dept"], d["count"], d["gmv"], f"{d['gmv']/s['total_gmv']*100:.1f}%", d["miscoded"], d["pending"], d["sec_hits"]])
    xc.wrap_all(ws3, 2)
    xc.autowidth(ws3, [14, 20, 32, 24, 10, 15, 10, 10, 10, 16])

    # Sheet 4: 04_自报误码纠偏与质检明细
    ws4 = wb.create_sheet("04_自报误码纠偏与质检明细")
    h4 = [
        "异常单号", "渠道", "实付GMV(CNY)", "初报提交人岗位", "一线初报编码", "标准主因编码",
        "误码类型", "原初报对应责任方", "修正后主责部门", "最终记录状态", "纠偏客观依据",
    ]
    xc.write_title(ws4, f"一线自报误码纠偏与质检台账（共{s['miscoded_cnt']}笔，误码率{s['miscoded_pct']:.1f}%）", len(h4))
    ws4.append(h4)
    xc.style_header(ws4, 2, len(h4))
    for r in evaluated:
        if r["is_miscoded"]:
            ws4.append([
                r["oid"], r["channel"], r["gmv"], r["init_role"], r["init_code"], r["std_l3"],
                r["miscoding_type"], CAUSE_MAP[r["init_code"]]["resp_dept"], r["resp_dept"],
                r["final_status"], r["wh_conclusion"],
            ])
    xc.wrap_all(ws4, 2)
    xc.autowidth(ws4, [14, 16, 14, 14, 14, 14, 14, 20, 24, 16, 42])

    # Sheet 5: 05_缺证据挂起与补证清单
    ws5 = wb.create_sheet("05_缺证据挂起与补证清单")
    h5 = [
        "异常单号", "渠道", "仓/门店", "实付GMV(CNY)", "暂定标准主因编码", "主因大类",
        "是否同时误码", "必备证据项(REC-04)", "缺失证据项", "补证责任方", "补证截止时间",
    ]
    xc.write_title(ws5, f"缺证据挂起待补证订单清单（共{s['pending_cnt']}笔，涉及GMV ¥{s['pending_gmv']:,.2f}）", len(h5))
    ws5.append(h5)
    xc.style_header(ws5, 2, len(h5))
    for r in evaluated:
        if not r["ev_ok"]:
            ws5.append([
                r["oid"], r["channel"], r["wh_store"], r["gmv"], r["std_l3"], r["l1_name"],
                "是（双重标记）" if r["is_miscoded"] else "否", r["req_evidence"],
                r["missing_str"], r["follow_owner"], "2025-12-14 10:00 CST",
            ])
    xc.wrap_all(ws5, 2)
    xc.autowidth(ws5, [14, 16, 11, 14, 16, 20, 15, 28, 18, 18, 22])

    # Sheet 6: 06_责任方归属与口径说明
    ws6 = wb.create_sheet("06_责任方归属与口径说明")
    h6 = ["责任归属部门", "内外责分类", "单量(笔)", "单量占比", "总影响GMV(CNY)", "GMV占比", "已归档GMV(CNY)", "挂起GMV(CNY)", "挂起单数"]
    xc.write_title(ws6, "责任方归属汇总（按修正后标准主因映射，9个责任归属方）与口径说明", len(h6))
    ws6.append(h6)
    xc.style_header(ws6, 2, len(h6))
    for dept, d in s["by_dept"].items():
        ws6.append([dept, d["resp_type"], d["count"], f"{d['count_pct']:.1f}%", d["gmv"], f"{d['gmv_pct']:.1f}%", d["archived_gmv"], d["pending_gmv"], d["pending_cnt"]])
    ws6.append(["合计", "全口径", s["total_orders"], "100.0%", s["total_gmv"], "100.0%", s["archived_total_gmv"], s["pending_gmv"], s["pending_cnt"]])

    ws6.append([])
    r_m = ws6.max_row + 1
    ws6.append(["口径项", "说明", "", "", "", "", "", "", ""])
    xc.style_header(ws6, r_m, 9)
    notes = [
        ["数据范围", "2025-12-12 00:00~23:59 双12大促首日棉朵BloomBaby国内5渠道（天猫/微信小程序/京东/SH-S01同城达/CD-S01同城达）全部54笔异常订单，统一CNY口径，复盘快照时间2025-12-13 10:00 CST。"],
        ["编码与主次因（REC-01/02）", "严格使用附件04的5大类15个标准三级编码；复合异常按时间先发与系统硬阻断优先定唯一主因，GMV按主因单口径核算不重算。"],
        ["误码与挂起（REC-03/04/07）", "以附件02/03客观日志与复核结论纠偏一线初报误码；缺失必备证据一律强制「挂起待补证」（24h内补齐），若同时误码则双重登记。"],
        ["责任归属与高额标记（REC-05/06）", "严禁按一线初报定责，必须按修正后标准主因映射至8个内部部门与「客户自因」；单笔实付GMV≥¥1,500标为「高额异常单」。"],
    ]
    for k, v in notes:
        ws6.append([k, v])
        ws6.merge_cells(start_row=ws6.max_row, start_column=2, end_row=ws6.max_row, end_column=9)
    xc.wrap_all(ws6, 2)
    xc.autowidth(ws6, [26, 16, 10, 10, 16, 10, 16, 15, 10])

    path = os.path.join(DLV_DIR, "双12国内异常订单原因记录与定责台账.xlsx")
    wb.save(path)
    return path


def main():
    raw = build_raw_records()
    evaluated = run_rules_engine(raw)
    stats = compute_stats(evaluated)

    p1 = write_att01(raw)
    p2 = write_att02(raw)
    p3 = write_att03(raw)
    p4 = write_att04()
    p5 = write_att05()
    pd = write_deliverable(evaluated, stats)

    stats_path = os.path.join(TMP_DIR, "stats.json")
    with open(stats_path, "w", encoding="utf-8") as f:
        json.dump(stats, f, ensure_ascii=False, indent=2)

    for p in [p1, p2, p3, p4, p5, pd]:
        sz = os.path.getsize(p)
        print(f"OK {os.path.basename(p)}: {sz} bytes")
        assert sz >= 3000, f"File too small: {p} ({sz}B)"
    print(f"OK stats.json -> total={stats['total_orders']} GMV={stats['total_gmv']} "
          f"archived={stats['archived_total_cnt']} (exact={stats['archived_exact_cnt']}, fixed={stats['archived_fixed_cnt']}) "
          f"pending={stats['pending_cnt']} miscoded={stats['miscoded_cnt']} "
          f"misc_and_pend={stats['miscoded_and_pending_cnt']} compound={stats['compound_cnt']} "
          f"high_val={stats['high_value_cnt']}")


if __name__ == "__main__":
    main()
