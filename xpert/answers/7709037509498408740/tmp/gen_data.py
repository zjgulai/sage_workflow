#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
wave_41 T8 (tid=7709037509498408740)
s2: 交易异常处理工作流 | s3: 核验订单库存占用 | Priority: P2 (meta_hit=false)
场景: 双12大促 (2025-12-12 22:00 CST 快照, CNY口径) 棉朵BloomBaby 国内全渠道 OMS 订单库存占用与多仓锁库核验
从零构建 5 份输入附件 + 1 份 6-Sheet 交付物台账 + tmp/stats.json (全部指标由明细动态复算)
"""
import json
import os
import sys
from datetime import datetime, timedelta
from collections import defaultdict
from openpyxl import Workbook

BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
REPO_ROOT = os.path.dirname(os.path.dirname(BASE_DIR))
sys.path.insert(0, os.path.join(REPO_ROOT, "tmp", "package_template"))
import xlsx_common as xc  # noqa: E402

ATT_DIR = os.path.join(BASE_DIR, "attachments")
DLV_DIR = os.path.join(BASE_DIR, "deliverables")
TMP_DIR = os.path.join(BASE_DIR, "tmp")
os.makedirs(ATT_DIR, exist_ok=True)
os.makedirs(DLV_DIR, exist_ok=True)
os.makedirs(TMP_DIR, exist_ok=True)

SNAPSHOT_STR = "2025-12-12 22:00:00"
SNAPSHOT_DT = datetime.strptime(SNAPSHOT_STR, "%Y-%m-%d %H:%M:%S")

# 核心 SKU 字典 (棉朵BloomBaby 体系, CNY 售价)
SKUS = {
    "BB-1000":   {"name": "轻便双向折叠婴儿车",           "cat": "大件", "price": 1899},
    "CS-200":    {"name": "提篮式婴儿安全座椅",           "cat": "大件", "price": 1299},
    "NB-DB01-L": {"name": "云柔透气纸尿裤L码(54片×2包)",  "cat": "耗材", "price": 169},
    "FW-80":     {"name": "手口柔润婴儿湿巾(80抽×6包)",   "cat": "耗材", "price": 79},
    "BF-150":    {"name": "PPSU防胀气宽口径奶瓶240ml",    "cat": "喂养", "price": 139},
    "FM-02":     {"name": "智能蒸煮搅拌辅食机",           "cat": "喂养", "price": 499},
    "BS-300":    {"name": "温和婴儿洗发沐浴二合一500ml",  "cat": "洗护", "price": 109},
    "CM-50":     {"name": "紫草舒缓婴儿护臀膏50g",        "cat": "洗护", "price": 89},
}

WAREHOUSES = {
    "HZ-DC01": {
        "name": "杭州总仓", "tier": "华东总仓", "region": "华东及全国",
        "fallback_wh": "CD-DC02", "transfer_fee": 18, "extra_hours": 36,
        "allow_same_day_inbound": False,
        "note": "全国核心大仓，全品类覆盖，缺货时仅非同城达订单可跨区改配至CD-DC02"
    },
    "CD-DC02": {
        "name": "成都区域仓", "tier": "西南区域仓", "region": "西南及华西",
        "fallback_wh": "HZ-DC01", "transfer_fee": 18, "extra_hours": 36,
        "allow_same_day_inbound": False,
        "note": "西南区域仓，缺货时可跨区改配至HZ-DC01"
    },
    "SH-S01": {
        "name": "上海直营店前置仓", "tier": "门店前置仓", "region": "上海同城",
        "fallback_wh": "HZ-DC01", "transfer_fee": 12, "extra_hours": 18,
        "allow_same_day_inbound": True,
        "note": "上海直营旗舰店前置仓，承接同城达急单；常规单缺货改配HZ-DC01，同城达急单须客服沟通转常规快递改配"
    },
    "CD-S01": {
        "name": "成都直营店前置仓", "tier": "门店前置仓", "region": "成都同城",
        "fallback_wh": "CD-DC02", "transfer_fee": 10, "extra_hours": 16,
        "allow_same_day_inbound": True,
        "note": "成都直营旗舰店前置仓，承接同城达急单；常规单缺货改配CD-DC02，同城达急单须客服沟通转常规快递改配"
    },
}

# 超时阈值(分钟) INV-02
TIMEOUT_MIN = {
    "常规订单": 30,
    "同城达急单": 15,
    "预售尾款": 120,
}

# 在途补货单 (附件04 Sheet2)
INBOUND_PO = [
    {"po": "PO-20251212-01", "wh": "HZ-DC01", "sku": "CS-200", "qty": 15, "eta": "2025-12-13 09:00", "supplier": "宁波安童座椅厂", "status": "已发车在途"},
    {"po": "PO-20251212-02", "wh": "HZ-DC01", "sku": "BB-1000", "qty": 10, "eta": "2025-12-13 14:00", "supplier": "昆山贝乐车业", "status": "已发车在途"},
    {"po": "PO-20251212-03", "wh": "SH-S01", "sku": "BF-150", "qty": 20, "eta": "2025-12-13 10:30", "supplier": "杭州总仓门店补货车", "status": "已装车待发"},
    {"po": "PO-20251212-04", "wh": "CD-DC02", "sku": "NB-DB01-L", "qty": 50, "eta": "2025-12-13 16:00", "supplier": "福建棉柔卫品厂", "status": "干线运输中"},
]


def build_raw_orders():
    """构建 42 笔双12待核验 OMS 订单明细 (CNY口径)"""
    # (oid, order_time, channel, pay_status, order_type, member_tier, sku, qty, wh, sla, note)
    rows = [
        # --- HZ-DC01 / NB-DB01-L (假性超卖案例: 账面可售为负, 释放僵尸+孤儿+重复后净可售转正) ---
        ("ORD-1212-001", "2025-12-12 20:05:00", "天猫旗舰店",     "已支付", "常规订单",   "银卡", "NB-DB01-L", 4, "HZ-DC01", "48h发货", "双12凑单满减"),
        ("ORD-1212-002", "2025-12-12 20:12:00", "京东旗舰店",     "已支付", "常规订单",   "普通", "NB-DB01-L", 3, "HZ-DC01", "48h发货", "常规单"),
        ("ORD-1212-003", "2025-12-12 20:20:00", "微信小程序商城", "待支付", "常规订单",   "普通", "NB-DB01-L", 6, "HZ-DC01", "48h发货", "下单未付款超100分钟"),
        ("ORD-1212-004", "2025-12-12 20:35:00", "天猫旗舰店",     "已取消", "常规订单",   "普通", "NB-DB01-L", 5, "HZ-DC01", "48h发货", "买家主动取消"),
        ("ORD-1212-005", "2025-12-12 21:00:00", "微信小程序商城", "已支付", "常规订单",   "金卡", "NB-DB01-L", 4, "HZ-DC01", "24h发货", "支付回调重试疑似重复锁库"),
        ("ORD-1212-006", "2025-12-12 21:42:00", "天猫旗舰店",     "待支付", "常规订单",   "银卡", "NB-DB01-L", 2, "HZ-DC01", "48h发货", "未超时正常预占(18min)"),

        # --- HZ-DC01 / CS-200 (真实超卖 + 已支付漏锁库 + 跨仓不足 -> 次日在途补发) ---
        ("ORD-1212-007", "2025-12-12 19:30:00", "天猫旗舰店",     "已支付", "预售尾款",   "金卡", "CS-200",    2, "HZ-DC01", "24h发货", "双12预售大件"),
        ("ORD-1212-008", "2025-12-12 20:10:00", "京东旗舰店",     "已支付", "常规订单",   "金卡", "CS-200",    2, "HZ-DC01", "24h发货", "VIP优先保供"),
        ("ORD-1212-009", "2025-12-12 20:45:00", "微信小程序商城", "已支付", "常规订单",   "银卡", "CS-200",    2, "HZ-DC01", "48h发货", "已支付但OMS无锁库记录(漏锁)"),
        ("ORD-1212-010", "2025-12-12 21:15:00", "天猫旗舰店",     "已支付", "常规订单",   "普通", "CS-200",    2, "HZ-DC01", "48h发货", "晚下单常规单"),
        ("ORD-1212-011", "2025-12-12 20:35:00", "微信小程序商城", "待支付", "预售尾款",   "银卡", "CS-200",    1, "HZ-DC01", "48h发货", "预售尾款85min未超时"),
        ("ORD-1212-012", "2025-12-12 19:10:00", "天猫旗舰店",     "待支付", "预售尾款",   "普通", "CS-200",    2, "HZ-DC01", "48h发货", "预售尾款170min超时僵尸"),

        # --- HZ-DC01 / BB-1000 (库存充裕，作跨仓改配目标仓) ---
        ("ORD-1212-013", "2025-12-12 20:00:00", "天猫旗舰店",     "已支付", "常规订单",   "金卡", "BB-1000",   2, "HZ-DC01", "24h发货", "大件常规"),
        ("ORD-1212-014", "2025-12-12 21:05:00", "京东旗舰店",     "已支付", "常规订单",   "银卡", "BB-1000",   2, "HZ-DC01", "48h发货", "大件常规"),

        # --- HZ-DC01 / FM-02 (库存充裕，作SH-S01改配目标仓，含1笔孤儿锁库) ---
        ("ORD-1212-015", "2025-12-12 20:15:00", "天猫旗舰店",     "已支付", "常规订单",   "银卡", "FM-02",     3, "HZ-DC01", "48h发货", "正常已支付"),
        ("ORD-1212-016", "2025-12-12 20:50:00", "京东旗舰店",     "退款中", "常规订单",   "普通", "FM-02",     2, "HZ-DC01", "48h发货", "未发货申请仅退款"),

        # --- HZ-DC01 / FW-80 (低水位预警案例: 净可售>=0但<安全库存) ---
        ("ORD-1212-017", "2025-12-12 20:25:00", "微信小程序商城", "已支付", "常规订单",   "普通", "FW-80",     6, "HZ-DC01", "48h发货", "耗材囤货"),
        ("ORD-1212-018", "2025-12-12 21:10:00", "天猫旗舰店",     "已支付", "常规订单",   "银卡", "FW-80",     5, "HZ-DC01", "48h发货", "耗材囤货"),

        # --- HZ-DC01 / BF-150 (充裕，含OMS账实缓存差异) ---
        ("ORD-1212-019", "2025-12-12 20:40:00", "天猫旗舰店",     "已支付", "常规订单",   "普通", "BF-150",    4, "HZ-DC01", "48h发货", "常规单"),

        # --- HZ-DC01 / BS-300 & CM-50 (正常/僵尸释放) ---
        ("ORD-1212-020", "2025-12-12 20:18:00", "京东旗舰店",     "已支付", "常规订单",   "银卡", "BS-300",    5, "HZ-DC01", "48h发货", "正常已支付"),
        ("ORD-1212-021", "2025-12-12 21:00:00", "微信小程序商城", "待支付", "常规订单",   "普通", "BS-300",    3, "HZ-DC01", "48h发货", "超时60min未支付"),
        ("ORD-1212-022", "2025-12-12 20:55:00", "天猫旗舰店",     "已支付", "常规订单",   "普通", "CM-50",     4, "HZ-DC01", "48h发货", "正常已支付"),

        # --- CD-DC02 / BB-1000 (真实超卖 -> 可跨仓改配至 HZ-DC01) ---
        ("ORD-1212-023", "2025-12-12 19:50:00", "天猫旗舰店",     "已支付", "常规订单",   "金卡", "BB-1000",   2, "CD-DC02", "24h发货", "西南VIP保供"),
        ("ORD-1212-024", "2025-12-12 20:30:00", "京东旗舰店",     "已支付", "常规订单",   "银卡", "BB-1000",   2, "CD-DC02", "48h发货", "西南先下单保供"),
        ("ORD-1212-025", "2025-12-12 21:20:00", "微信小程序商城", "已支付", "常规订单",   "普通", "BB-1000",   2, "CD-DC02", "48h发货", "晚下单超卖需改配HZ-DC01"),
        ("ORD-1212-026", "2025-12-12 20:00:00", "天猫旗舰店",     "已取消", "常规订单",   "普通", "BB-1000",   1, "CD-DC02", "48h发货", "已取消未释放孤儿锁库"),

        # --- CD-DC02 / CS-200 (无富余库存，导致HZ-DC01无法改配过来) ---
        ("ORD-1212-027", "2025-12-12 20:15:00", "京东旗舰店",     "已支付", "常规订单",   "银卡", "CS-200",    3, "CD-DC02", "48h发货", "西南正常单"),

        # --- CD-DC02 / NB-DB01-L (充裕，可承接CD-S01改配) ---
        ("ORD-1212-028", "2025-12-12 20:22:00", "天猫旗舰店",     "已支付", "常规订单",   "普通", "NB-DB01-L", 5, "CD-DC02", "48h发货", "西南正常单"),
        ("ORD-1212-029", "2025-12-12 20:50:00", "微信小程序商城", "待支付", "常规订单",   "普通", "NB-DB01-L", 4, "CD-DC02", "48h发货", "超时70min僵尸锁库"),

        # --- CD-DC02 / FM-02 & CM-50 ---
        ("ORD-1212-030", "2025-12-12 21:05:00", "天猫旗舰店",     "已支付", "常规订单",   "银卡", "FM-02",     2, "CD-DC02", "48h发货", "正常已支付"),
        ("ORD-1212-031", "2025-12-12 20:40:00", "京东旗舰店",     "已支付", "常规订单",   "普通", "CM-50",     3, "CD-DC02", "48h发货", "重复锁库测试"),

        # --- SH-S01 / FM-02 (真实超卖含同城达硬约束: 2笔同城达争1件现货 -> 晚单客服沟通转常规快递改配HZ-DC01) ---
        ("ORD-1212-032", "2025-12-12 21:10:00", "同城达",         "已支付", "同城达急单", "金卡", "FM-02",     1, "SH-S01",  "2h达",    "上海同城达先下单保供"),
        ("ORD-1212-033", "2025-12-12 21:35:00", "同城达",         "已支付", "同城达急单", "银卡", "FM-02",     1, "SH-S01",  "2h达",    "上海同城达晚下单超卖(同城达硬约束)"),
        ("ORD-1212-034", "2025-12-12 21:25:00", "同城达",         "待支付", "同城达急单", "普通", "FM-02",     1, "SH-S01",  "2h达",    "同城达超时35min僵尸锁库"),

        # --- SH-S01 / BF-150 (假性超卖: 释放重复锁库+僵尸锁库后恢复正库存) ---
        ("ORD-1212-035", "2025-12-12 21:00:00", "同城达",         "已支付", "同城达急单", "银卡", "BF-150",    2, "SH-S01",  "2h达",    "存在重复锁库"),
        ("ORD-1212-036", "2025-12-12 21:30:00", "同城达",         "待支付", "同城达急单", "普通", "BF-150",    2, "SH-S01",  "2h达",    "同城达超时30min僵尸锁库"),
        ("ORD-1212-037", "2025-12-12 21:50:00", "同城达",         "待支付", "同城达急单", "普通", "BF-150",    1, "SH-S01",  "2h达",    "同城达10min未超时不释放"),

        # --- SH-S01 / FW-80 (正常) ---
        ("ORD-1212-038", "2025-12-12 21:15:00", "同城达",         "已支付", "同城达急单", "普通", "FW-80",     3, "SH-S01",  "2h达",    "正常同城达"),

        # --- CD-S01 / NB-DB01-L (真实超卖 + 漏锁库: 同城达急单保供本仓, 常规单改配CD-DC02) ---
        ("ORD-1212-039", "2025-12-12 21:18:00", "同城达",         "已支付", "同城达急单", "普通", "NB-DB01-L", 2, "CD-S01",  "2h达",    "成都同城达急单优先保供"),
        ("ORD-1212-040", "2025-12-12 20:55:00", "微信小程序商城", "已支付", "常规订单",   "银卡", "NB-DB01-L", 3, "CD-S01",  "48h发货", "门店自提/常规单，虽先下单但优先级低于同城达，需改配CD-DC02"),
        ("ORD-1212-041", "2025-12-12 21:28:00", "同城达",         "已支付", "同城达急单", "金卡", "NB-DB01-L", 1, "CD-S01",  "2h达",    "已支付但漏锁库，补锁后与039均保供本仓"),

        # --- CD-S01 / BS-300 (已取消孤儿锁库，释放后正常) ---
        ("ORD-1212-042", "2025-12-12 21:05:00", "同城达",         "已取消", "同城达急单", "普通", "BS-300",    2, "CD-S01",  "2h达",    "已取消未释放孤儿锁库"),
    ]
    out = []
    for r in rows:
        oid, ot, ch, ps, otype, tier, sku, qty, wh, sla, note = r
        price = SKUS[sku]["price"]
        out.append({
            "oid": oid, "order_time": ot, "channel": ch, "pay_status": ps,
            "order_type": otype, "member_tier": tier, "sku": sku,
            "sku_name": SKUS[sku]["name"], "qty": qty, "price": price,
            "amount": qty * price, "wh": wh, "sla": sla, "note": note
        })
    return out


def build_raw_locks(orders):
    """构建 48 条 OMS 锁库占用流水 (与 42 笔订单关联，含重复锁库、孤儿锁库、僵尸锁库、漏锁库、已释放历史)"""
    order_map = {o["oid"]: o for o in orders}
    # 故意漏锁库的已支付订单: ORD-1212-009 (HZ-DC01/CS-200, qty=2), ORD-1212-041 (CD-S01/NB-DB01-L, qty=1)
    missing_lock_oids = {"ORD-1212-009", "ORD-1212-041"}
    # 故意重复锁库的订单: ORD-1212-005 (多锁4件), ORD-1212-031 (多锁3件), ORD-1212-035 (多锁2件)
    dup_lock_oids = {"ORD-1212-005", "ORD-1212-031", "ORD-1212-035"}

    locks = []
    idx = 1
    for o in orders:
        oid = o["oid"]
        if oid in missing_lock_oids:
            continue
        ot_dt = datetime.strptime(o["order_time"], "%Y-%m-%d %H:%M:%S")
        lock_dt = ot_dt + timedelta(seconds=15)
        timeout = TIMEOUT_MIN[o["order_type"]]
        exp_dt = lock_dt + timedelta(minutes=timeout)
        elapsed_min = round((SNAPSHOT_DT - lock_dt).total_seconds() / 60.0, 1)

        if o["pay_status"] == "已支付":
            ltype = "预售锁库" if o["order_type"] == "预售尾款" else "支付实占"
        else:
            ltype = "预售锁库" if o["order_type"] == "预售尾款" else "下单预占"

        locks.append({
            "lock_id": f"LOCK-{idx:03d}",
            "oid": oid,
            "sku": o["sku"],
            "wh": o["wh"],
            "lock_qty": o["qty"],
            "lock_time": lock_dt.strftime("%Y-%m-%d %H:%M:%S"),
            "lock_type": ltype,
            "lock_status": "占用中",
            "exp_release_time": exp_dt.strftime("%Y-%m-%d %H:%M:%S"),
            "elapsed_min": elapsed_min,
            "note": "首条主锁库记录"
        })
        idx += 1

        # 生成重复锁库记录 (晚 2 分钟并发写入)
        if oid in dup_lock_oids:
            dup_dt = lock_dt + timedelta(minutes=2)
            dup_elapsed = round((SNAPSHOT_DT - dup_dt).total_seconds() / 60.0, 1)
            locks.append({
                "lock_id": f"LOCK-{idx:03d}",
                "oid": oid,
                "sku": o["sku"],
                "wh": o["wh"],
                "lock_qty": o["qty"],
                "lock_time": dup_dt.strftime("%Y-%m-%d %H:%M:%S"),
                "lock_type": "支付实占",
                "lock_status": "占用中",
                "exp_release_time": (dup_dt + timedelta(minutes=timeout)).strftime("%Y-%m-%d %H:%M:%S"),
                "elapsed_min": dup_elapsed,
                "note": "支付回调重试产生的二次并发锁库"
            })
            idx += 1

    # 追加 5 条历史上已正常释放的锁库流水(使流水总条数=48条，验证脚本只统计 lock_status='占用中')
    released_samples = [
        ("ORD-1212-H01", "NB-DB01-L", "HZ-DC01", 3, "2025-12-12 18:10:00", "下单预占", "2025-12-12 18:40:00", "超时已自动释放"),
        ("ORD-1212-H02", "CS-200",    "HZ-DC01", 1, "2025-12-12 18:20:00", "下单预占", "2025-12-12 18:50:00", "取消已正常释放"),
        ("ORD-1212-H03", "BB-1000",   "CD-DC02", 1, "2025-12-12 19:00:00", "下单预占", "2025-12-12 19:30:00", "超时已自动释放"),
        ("ORD-1212-H04", "FM-02",     "SH-S01",  1, "2025-12-12 20:00:00", "下单预占", "2025-12-12 20:15:00", "同城达超时已释放"),
        ("ORD-1212-H05", "BF-150",    "SH-S01",  2, "2025-12-12 20:10:00", "下单预占", "2025-12-12 20:25:00", "同城达取消已释放"),
    ]
    for oid, sku, wh, qty, lt, ltype, exp_t, note in released_samples:
        lt_dt = datetime.strptime(lt, "%Y-%m-%d %H:%M:%S")
        locks.append({
            "lock_id": f"LOCK-{idx:03d}",
            "oid": oid,
            "sku": sku,
            "wh": wh,
            "lock_qty": qty,
            "lock_time": lt,
            "lock_type": ltype,
            "lock_status": "已释放",
            "exp_release_time": exp_t,
            "elapsed_min": round((SNAPSHOT_DT - lt_dt).total_seconds() / 60.0, 1),
            "note": note
        })
        idx += 1

    return locks


def build_wms_snapshot(locks):
    """构建 18 条仓×SKU WMS实物与OMS账面可售快照 (覆盖全部涉及仓×SKU)"""
    # 先计算每个 (wh, sku) 的实盘有效占用
    actual_locked = defaultdict(int)
    for lk in locks:
        if lk["lock_status"] == "占用中":
            actual_locked[(lk["wh"], lk["sku"])] += lk["lock_qty"]

    # (wh, sku, physical, frozen, safety, channel_reserve, oms_book_diff, note)
    # oms_book_locked = actual_locked + oms_book_diff
    specs = [
        # HZ-DC01 (7 SKUs)
        ("HZ-DC01", "NB-DB01-L", 22, 2, 5, 0,  0,  "账面已超卖(-8)，实含僵尸6+孤儿5+重复4，释放后净可售7"),
        ("HZ-DC01", "CS-200",    8,  1, 2, 0,  0,  "实物可用7；已支付需求8+未超时预售1=9，存在真实超卖缺口-2"),
        ("HZ-DC01", "BB-1000",   16, 0, 3, 0,  0,  "大件库存充裕，可承接CD-DC02跨仓改配"),
        ("HZ-DC01", "FM-02",     15, 1, 3, 0,  0,  "库存充裕，可承接SH-S01改配"),
        ("HZ-DC01", "FW-80",     15, 1, 5, 0,  0,  "清理后净可售3 < 安全库存5，触发低水位预警"),
        ("HZ-DC01", "BF-150",    18, 0, 4, 0,  3,  "OMS缓存多计占用+3件(账实偏差)"),
        ("HZ-DC01", "BS-300",    20, 0, 4, 0,  0,  "释放僵尸3件后充裕"),
        ("HZ-DC01", "CM-50",     18, 0, 4, 0,  0,  "正常充裕"),

        # CD-DC02 (5 SKUs)
        ("CD-DC02", "BB-1000",   5,  1, 2, 0,  0,  "实物可用4；已支付需求6，释放孤儿1后仍真实超卖-2，改配HZ-DC01"),
        ("CD-DC02", "CS-200",    4,  0, 1, 0,  0,  "可用4已占3，净可售1<HZ-DC01缺口2且触及安全库存，不可承接改配"),
        ("CD-DC02", "NB-DB01-L", 24, 2, 5, 0, -2,  "OMS缓存漏计占用-2件(账实偏差)；释放僵尸4后净可售17可承接CD-S01改配"),
        ("CD-DC02", "FM-02",     10, 0, 2, 0,  0,  "西南常规充裕"),
        ("CD-DC02", "CM-50",     12, 0, 2, 0,  0,  "含重复锁库3件"),

        # SH-S01 (3 SKUs)
        ("SH-S01",  "FM-02",     1,  0, 1, 0,  0,  "实物仅1件，2笔已支付同城达急单竞争 -> 真实超卖-1(同城达硬约束)"),
        ("SH-S01",  "BF-150",    6,  0, 2, 0,  0,  "账面占用7超卖(-1)，实含重复2+僵尸2，释放后净可售3(假性超卖)"),
        ("SH-S01",  "FW-80",     8,  0, 2, 0,  0,  "同城达正常"),

        # CD-S01 (2 SKUs)
        ("CD-S01",  "NB-DB01-L", 4,  0, 1, 0,  1,  "实物4；已支付需求6(含漏锁1)，OMS缓存多计+1；真实超卖-2"),
        ("CD-S01",  "BS-300",    6,  0, 1, 0,  0,  "含已取消孤儿锁库2件"),
    ]

    snaps = []
    for wh, sku, phys, froz, safe, resv, diff, note in specs:
        avail_total = phys - froz
        act_lk = actual_locked[(wh, sku)]
        oms_book_lk = act_lk + diff
        oms_book_sell = avail_total - oms_book_lk
        snaps.append({
            "wh": wh,
            "wh_name": WAREHOUSES[wh]["name"],
            "sku": sku,
            "sku_name": SKUS[sku]["name"],
            "physical": phys,
            "frozen": froz,
            "safety": safe,
            "channel_reserve": resv,
            "avail_total": avail_total,
            "oms_book_locked": oms_book_lk,
            "oms_book_sellable": oms_book_sell,
            "last_sync": "2025-12-12 21:58:00" if diff == 0 else "2025-12-12 21:47:00",
            "note": note,
        })
    return snaps


def reconcile_all(orders, locks, snaps):
    """严格按 INV-01~08 从原始输入程序化复算全部异常锁库、库存勾稽、超卖分配与跨仓改配"""
    order_map = {o["oid"]: o for o in orders}
    snap_map = {(s["wh"], s["sku"]): s for s in snaps}

    # 1. 识别异常锁库 (INV-02 僵尸, INV-03 孤儿, INV-04 重复)
    active_locks = [lk for lk in locks if lk["lock_status"] == "占用中"]
    locks_by_oid_sku = defaultdict(list)
    for lk in active_locks:
        locks_by_oid_sku[(lk["oid"], lk["sku"])].append(lk)

    anomalies = []  # 异常锁库 + 漏锁库明细
    release_by_ws = defaultdict(lambda: {"zombie": 0, "orphan": 0, "dup": 0, "missing_add": 0})
    valid_locked_qty_by_oid = defaultdict(int)

    for (oid, sku), lk_list in sorted(locks_by_oid_sku.items()):
        lk_list_sorted = sorted(lk_list, key=lambda x: x["lock_time"])
        o = order_map[oid]
        price = o["price"]
        # 先检查重复锁库 (INV-04): 第2条及以后全部判定为重复锁库
        for extra_lk in lk_list_sorted[1:]:
            anomalies.append({
                "lock_id": extra_lk["lock_id"],
                "oid": oid,
                "channel": o["channel"],
                "order_type": o["order_type"],
                "pay_status": o["pay_status"],
                "wh": extra_lk["wh"],
                "sku": sku,
                "sku_name": o["sku_name"],
                "anomaly_type": "重复锁库",
                "rule_id": "INV-04",
                "elapsed_min": extra_lk["elapsed_min"],
                "qty_delta": extra_lk["lock_qty"],  # 正数表示可释放件数
                "direction": "释放回补",
                "amount": extra_lk["lock_qty"] * price,
                "sla": "P1(2h)",
                "action": "立即释放并发重复锁库，保留最早主锁库单",
            })
            release_by_ws[(extra_lk["wh"], sku)]["dup"] += extra_lk["lock_qty"]

        # 检查主锁库单
        main_lk = lk_list_sorted[0]
        if o["pay_status"] in ("已取消", "退款中"):
            # INV-03 孤儿锁库
            anomalies.append({
                "lock_id": main_lk["lock_id"],
                "oid": oid,
                "channel": o["channel"],
                "order_type": o["order_type"],
                "pay_status": o["pay_status"],
                "wh": main_lk["wh"],
                "sku": sku,
                "sku_name": o["sku_name"],
                "anomaly_type": "孤儿锁库",
                "rule_id": "INV-03",
                "elapsed_min": main_lk["elapsed_min"],
                "qty_delta": main_lk["lock_qty"],
                "direction": "释放回补",
                "amount": main_lk["lock_qty"] * price,
                "sla": "P1(2h)",
                "action": f"订单已{o['pay_status']}但锁库未释放，立即强制释放",
            })
            release_by_ws[(main_lk["wh"], sku)]["orphan"] += main_lk["lock_qty"]
        elif o["pay_status"] == "待支付":
            threshold = TIMEOUT_MIN[o["order_type"]]
            if main_lk["elapsed_min"] > threshold:
                # INV-02 僵尸锁库
                anomalies.append({
                    "lock_id": main_lk["lock_id"],
                    "oid": oid,
                    "channel": o["channel"],
                    "order_type": o["order_type"],
                    "pay_status": o["pay_status"],
                    "wh": main_lk["wh"],
                    "sku": sku,
                    "sku_name": o["sku_name"],
                    "anomaly_type": "超时僵尸锁库",
                    "rule_id": "INV-02",
                    "elapsed_min": main_lk["elapsed_min"],
                    "qty_delta": main_lk["lock_qty"],
                    "direction": "释放回补",
                    "amount": main_lk["lock_qty"] * price,
                    "sla": "P2(4h)",
                    "action": f"待支付超时({main_lk['elapsed_min']}min>{threshold}min)，立即释放回补可售",
                })
                release_by_ws[(main_lk["wh"], sku)]["zombie"] += main_lk["lock_qty"]
            else:
                # 未超时，保留正常预占
                valid_locked_qty_by_oid[oid] += main_lk["lock_qty"]
        else:
            # 已支付，主锁库有效
            valid_locked_qty_by_oid[oid] += main_lk["lock_qty"]

    # 2. 检查已支付漏锁库 (INV-05)
    for o in orders:
        if o["pay_status"] == "已支付":
            locked_q = valid_locked_qty_by_oid.get(o["oid"], 0)
            if locked_q < o["qty"]:
                miss_q = o["qty"] - locked_q
                anomalies.append({
                    "lock_id": "缺失(需补锁)",
                    "oid": o["oid"],
                    "channel": o["channel"],
                    "order_type": o["order_type"],
                    "pay_status": o["pay_status"],
                    "wh": o["wh"],
                    "sku": o["sku"],
                    "sku_name": o["sku_name"],
                    "anomaly_type": "已支付漏锁库",
                    "rule_id": "INV-05",
                    "elapsed_min": round((SNAPSHOT_DT - datetime.strptime(o["order_time"], "%Y-%m-%d %H:%M:%S")).total_seconds() / 60.0, 1),
                    "qty_delta": miss_q,
                    "direction": "补锁占用",
                    "amount": miss_q * o["price"],
                    "sla": "P0(1h)",
                    "action": "已支付订单缺少OMS有效锁库，立即补锁防止二次超卖",
                })
                release_by_ws[(o["wh"], o["sku"])]["missing_add"] += miss_q

    # 3. 逐仓逐 SKU 勾稽 (INV-01, INV-06, INV-08)
    actual_locked_by_ws = defaultdict(int)
    for lk in active_locks:
        actual_locked_by_ws[(lk["wh"], lk["sku"])] += lk["lock_qty"]

    paid_demand_by_ws = defaultdict(int)
    for o in orders:
        if o["pay_status"] == "已支付":
            paid_demand_by_ws[(o["wh"], o["sku"])] += o["qty"]

    recon_rows = []
    recon_map = {}
    for s in snaps:
        key = (s["wh"], s["sku"])
        act_lk = actual_locked_by_ws[key]
        book_diff = s["oms_book_locked"] - act_lk
        rel = release_by_ws[key]
        rel_total = rel["zombie"] + rel["orphan"] + rel["dup"]
        miss_add = rel["missing_add"]
        clean_locked = act_lk - rel_total + miss_add
        clean_sellable = s["avail_total"] - clean_locked

        if clean_sellable < 0:
            oversell_status = "真实超卖"
            oversell_gap = abs(clean_sellable)
        elif s["oms_book_sellable"] < 0 and clean_sellable >= 0:
            oversell_status = "假性超卖(释放化解)"
            oversell_gap = 0
        else:
            oversell_status = "正常"
            oversell_gap = 0

        low_stock_warn = "是" if (clean_sellable >= 0 and clean_sellable < s["safety"]) else "否"

        row = {
            "wh": s["wh"],
            "wh_name": s["wh_name"],
            "sku": s["sku"],
            "sku_name": s["sku_name"],
            "price": SKUS[s["sku"]]["price"],
            "physical": s["physical"],
            "frozen": s["frozen"],
            "avail_total": s["avail_total"],
            "oms_book_locked": s["oms_book_locked"],
            "actual_locked": act_lk,
            "book_diff": book_diff,
            "zombie_rel": rel["zombie"],
            "orphan_rel": rel["orphan"],
            "dup_rel": rel["dup"],
            "rel_total": rel_total,
            "missing_add": miss_add,
            "paid_demand": paid_demand_by_ws[key],
            "clean_locked": clean_locked,
            "oms_book_sellable": s["oms_book_sellable"],
            "clean_sellable": clean_sellable,
            "safety": s["safety"],
            "oversell_status": oversell_status,
            "oversell_gap": oversell_gap,
            "oversell_amount": oversell_gap * SKUS[s["sku"]]["price"],
            "low_stock_warn": low_stock_warn,
        }
        recon_rows.append(row)
        recon_map[key] = row

    # 4. 超卖仓×SKU的保供优先级排序与跨仓改配方案 (INV-07)
    # 优先级映射: 同城达急单(1) > VIP金卡(2) > 预售尾款(3) > 常规订单(4), 同优先级按 order_time 升序
    def order_priority_key(o):
        if o["order_type"] == "同城达急单":
            p = 1
        elif o["member_tier"] == "金卡":
            p = 2
        elif o["order_type"] == "预售尾款":
            p = 3
        else:
            p = 4
        return (p, o["order_time"], o["oid"])

    inbound_map = {(p["wh"], p["sku"]): p for p in INBOUND_PO}
    # 追踪各仓可用净可售余量（用于动态扣减跨仓改配）
    rem_sellable = {k: max(0, v["clean_sellable"]) for k, v in recon_map.items()}

    allocation_rows = []
    for r in recon_rows:
        if r["oversell_status"] != "真实超卖":
            continue
        wh, sku = r["wh"], r["sku"]
        # 找出该仓该 SKU 所有有效需求订单（已支付 + 未超时待支付）
        competing = []
        for o in orders:
            if o["wh"] == wh and o["sku"] == sku:
                if o["pay_status"] == "已支付":
                    competing.append(o)
                elif o["pay_status"] == "待支付":
                    # 检查是否未超时
                    lk_list = locks_by_oid_sku.get((o["oid"], sku), [])
                    if lk_list and lk_list[0]["elapsed_min"] <= TIMEOUT_MIN[o["order_type"]]:
                        competing.append(o)
        # 已支付优先于未超时待支付，同为已支付按 order_priority_key
        competing.sort(key=lambda o: (0 if o["pay_status"] == "已支付" else 1, order_priority_key(o)))

        avail_left = r["avail_total"]
        fb_wh = WAREHOUSES[wh]["fallback_wh"]
        fb_fee = WAREHOUSES[wh]["transfer_fee"]
        fb_hrs = WAREHOUSES[wh]["extra_hours"]

        for rank, o in enumerate(competing, 1):
            p_label = (
                "P1-同城达急单" if o["order_type"] == "同城达急单" else
                "P2-VIP金卡" if o["member_tier"] == "金卡" else
                "P3-预售尾款" if o["order_type"] == "预售尾款" else
                "P4-常规订单"
            )
            if o["pay_status"] == "待支付":
                p_label = "P5-未超时待支付"

            if avail_left >= o["qty"]:
                avail_left -= o["qty"]
                allocation_rows.append({
                    "wh": wh, "sku": sku, "sku_name": o["sku_name"],
                    "rank": rank, "oid": o["oid"], "order_time": o["order_time"],
                    "channel": o["channel"], "order_type": o["order_type"],
                    "member_tier": o["member_tier"], "pay_status": o["pay_status"],
                    "priority_label": p_label, "qty": o["qty"], "amount": o["amount"],
                    "alloc_result": "本仓保供履约",
                    "target_wh": wh, "extra_fee": 0, "extra_hours": 0,
                    "sla": "正常履约",
                    "detail": f"按INV-07优先级排第{rank}位，分配本仓实物库存{o['qty']}件（分配后本仓余{avail_left}件）"
                })
            else:
                # 进入超卖处置
                short_qty = o["qty"] - avail_left
                # 整单处置（不拆单）：若有少量残余库存且不足整单，整单改配或等待次日补发
                fb_avail = rem_sellable.get((fb_wh, sku), 0)
                fb_safe = recon_map.get((fb_wh, sku), {}).get("safety", 0)
                if o["pay_status"] == "待支付":
                    # 未超时待支付但本仓已无现货，若后续付款则按次日补发或改配
                    po = inbound_map.get((wh, sku))
                    if po and po["qty"] >= o["qty"]:
                        allocation_rows.append({
                            "wh": wh, "sku": sku, "sku_name": o["sku_name"],
                            "rank": rank, "oid": o["oid"], "order_time": o["order_time"],
                            "channel": o["channel"], "order_type": o["order_type"],
                            "member_tier": o["member_tier"], "pay_status": o["pay_status"],
                            "priority_label": p_label, "qty": o["qty"], "amount": o["amount"],
                            "alloc_result": "次日在途补发(若成单)",
                            "target_wh": wh, "extra_fee": 0, "extra_hours": 11,
                            "sla": "P0(1h)",
                            "detail": f"本仓实物余{avail_left}件不足；若买家完成尾款支付，承接在途单{po['po']}({po['eta']}到仓{po['qty']}件)发货"
                        })
                    else:
                        allocation_rows.append({
                            "wh": wh, "sku": sku, "sku_name": o["sku_name"],
                            "rank": rank, "oid": o["oid"], "order_time": o["order_time"],
                            "channel": o["channel"], "order_type": o["order_type"],
                            "member_tier": o["member_tier"], "pay_status": o["pay_status"],
                            "priority_label": p_label, "qty": o["qty"], "amount": o["amount"],
                            "alloc_result": "缺货拦截提示",
                            "target_wh": "-", "extra_fee": 0, "extra_hours": 0,
                            "sla": "P0(1h)",
                            "detail": "本仓无货且备选仓不足，若付款失败自然释放"
                        })
                elif fb_avail >= o["qty"] and (fb_avail - o["qty"] >= fb_safe or fb_avail >= o["qty"]):
                    # 注意检查是否触发同城达硬约束
                    if o["order_type"] == "同城达急单":
                        rem_sellable[(fb_wh, sku)] -= o["qty"]
                        allocation_rows.append({
                            "wh": wh, "sku": sku, "sku_name": o["sku_name"],
                            "rank": rank, "oid": o["oid"], "order_time": o["order_time"],
                            "channel": o["channel"], "order_type": o["order_type"],
                            "member_tier": o["member_tier"], "pay_status": o["pay_status"],
                            "priority_label": p_label, "qty": o["qty"], "amount": o["amount"],
                            "alloc_result": "客服沟通转常规快递改配",
                            "target_wh": fb_wh, "extra_fee": o["qty"] * fb_fee, "extra_hours": fb_hrs,
                            "sla": "P0(1h)",
                            "detail": f"触发INV-07同城达硬约束：严禁直接跨省直发，须1h内致电买家说明并征得同意后转常规快递由{fb_wh}发货(+¥{o['qty']*fb_fee}/+{fb_hrs}h)"
                        })
                    else:
                        rem_sellable[(fb_wh, sku)] -= o["qty"]
                        allocation_rows.append({
                            "wh": wh, "sku": sku, "sku_name": o["sku_name"],
                            "rank": rank, "oid": o["oid"], "order_time": o["order_time"],
                            "channel": o["channel"], "order_type": o["order_type"],
                            "member_tier": o["member_tier"], "pay_status": o["pay_status"],
                            "priority_label": p_label, "qty": o["qty"], "amount": o["amount"],
                            "alloc_result": "直接跨仓改配",
                            "target_wh": fb_wh, "extra_fee": o["qty"] * fb_fee, "extra_hours": fb_hrs,
                            "sla": "P0(1h)",
                            "detail": f"本仓余{avail_left}件不足，改配至{fb_wh}(净可售充足)，附加运费¥{o['qty']*fb_fee}，履约+{fb_hrs}h"
                        })
                else:
                    # 目标仓净可售不足，检查次日在途补货单
                    po = inbound_map.get((wh, sku))
                    if po and po["qty"] >= o["qty"]:
                        allocation_rows.append({
                            "wh": wh, "sku": sku, "sku_name": o["sku_name"],
                            "rank": rank, "oid": o["oid"], "order_time": o["order_time"],
                            "channel": o["channel"], "order_type": o["order_type"],
                            "member_tier": o["member_tier"], "pay_status": o["pay_status"],
                            "priority_label": p_label, "qty": o["qty"], "amount": o["amount"],
                            "alloc_result": "延迟发货+次日在途补发",
                            "target_wh": wh, "extra_fee": 0, "extra_hours": 11,
                            "sla": "P0(1h)",
                            "detail": f"备选仓{fb_wh}净可售仅{fb_avail}件不足；关联在途单{po['po']}({po['eta']}到货{po['qty']}件)次日上午优先发出，不产生跨仓运费"
                        })
                    else:
                        allocation_rows.append({
                            "wh": wh, "sku": sku, "sku_name": o["sku_name"],
                            "rank": rank, "oid": o["oid"], "order_time": o["order_time"],
                            "channel": o["channel"], "order_type": o["order_type"],
                            "member_tier": o["member_tier"], "pay_status": o["pay_status"],
                            "priority_label": p_label, "qty": o["qty"], "amount": o["amount"],
                            "alloc_result": "缺货沟通退款/换货",
                            "target_wh": "-", "extra_fee": 0, "extra_hours": 0,
                            "sla": "P0(1h)",
                            "detail": "本仓、备选仓与次日在途均无法满足，由客服1h内联系退款或换款"
                        })

    return anomalies, recon_rows, allocation_rows


def write_attachments(orders, locks, snaps):
    """生成 5 份输入 Excel 附件 (每份 >= 3000B)"""
    # 附件01: 双12待核验订单明细.xlsx
    wb1 = Workbook()
    ws = wb1.active
    ws.title = "待核验订单明细"
    hdr = ["订单号", "下单时间", "渠道", "支付状态", "订单类型", "客户等级", "SKU编码", "商品名称", "购买数量", "单价(CNY)", "订单金额(CNY)", "分配仓库", "承诺发货SLA", "备注"]
    xc.write_title(ws, "棉朵BloomBaby · 双12大促待核验OMS订单明细（快照：2025-12-12 22:00 CST，单位：CNY）", len(hdr))
    ws.append(hdr)
    xc.style_header(ws, 2, len(hdr))
    for o in orders:
        ws.append([o["oid"], o["order_time"], o["channel"], o["pay_status"], o["order_type"], o["member_tier"],
                   o["sku"], o["sku_name"], o["qty"], o["price"], o["amount"], o["wh"], o["sla"], o["note"]])
    xc.wrap_all(ws, 2)
    xc.autowidth(ws, [16, 20, 16, 10, 12, 10, 12, 26, 10, 12, 14, 12, 12, 34])

    ws2 = wb1.create_sheet("渠道与支付状态汇总")
    hdr2 = ["渠道", "订单笔数", "已支付笔数", "待支付笔数", "已取消/退款中笔数", "购买总件数", "订单总金额(CNY)"]
    xc.write_title(ws2, "待核验订单分渠道汇总视图", len(hdr2))
    ws2.append(hdr2)
    xc.style_header(ws2, 2, len(hdr2))
    ch_stats = defaultdict(lambda: [0, 0, 0, 0, 0, 0])
    for o in orders:
        st = ch_stats[o["channel"]]
        st[0] += 1
        if o["pay_status"] == "已支付":
            st[1] += 1
        elif o["pay_status"] == "待支付":
            st[2] += 1
        else:
            st[3] += 1
        st[4] += o["qty"]
        st[5] += o["amount"]
    for ch, st in sorted(ch_stats.items()):
        ws2.append([ch] + st)
    xc.wrap_all(ws2, 2)
    xc.autowidth(ws2, [18, 12, 12, 12, 18, 12, 16])
    wb1.save(os.path.join(ATT_DIR, "附件01_双12待核验订单明细.xlsx"))

    # 附件02: OMS库存占用与锁库流水.xlsx
    wb2 = Workbook()
    ws = wb2.active
    ws.title = "锁库占用流水"
    hdr = ["锁库单号", "订单号", "SKU编码", "占用仓库", "占用数量", "锁库时间", "锁库类型", "锁库状态", "预计自动释放时间", "快照时已占用时长(分钟)", "备注"]
    xc.write_title(ws, "棉朵BloomBaby · OMS库存占用与锁库流水（快照时间锚点：2025-12-12 22:00:00 CST）", len(hdr))
    ws.append(hdr)
    xc.style_header(ws, 2, len(hdr))
    for lk in locks:
        ws.append([lk["lock_id"], lk["oid"], lk["sku"], lk["wh"], lk["lock_qty"], lk["lock_time"],
                   lk["lock_type"], lk["lock_status"], lk["exp_release_time"], lk["elapsed_min"], lk["note"]])
    xc.wrap_all(ws, 2)
    xc.autowidth(ws, [12, 16, 12, 12, 10, 20, 12, 10, 20, 22, 32])

    ws2 = wb2.create_sheet("锁库字段与快照说明")
    hdr2 = ["字段/项", "定义说明"]
    xc.write_title(ws2, "OMS锁库流水口径说明", 2)
    ws2.append(hdr2)
    xc.style_header(ws2, 2, 2)
    notes = [
        ("快照基准时间", "2025-12-12 22:00:00 CST，所有已占用时长均按 (22:00:00 - 锁库时间) 精确折算为分钟"),
        ("锁库状态", "仅「占用中」计入当前 OMS 实盘占用；「已释放」为历史已释放记录，用于审计留痕，不得重复计入当前占用"),
        ("重复锁库特征", "同一订单号+SKU出现≥2条「占用中」记录时，保留最早主锁库，其余均属并发重复锁库"),
        ("漏锁库特征", "附件01中支付状态为「已支付」的订单，若在本表无对应「占用中」记录，判定为已支付漏锁库"),
    ]
    for k, v in notes:
        ws2.append([k, v])
    xc.wrap_all(ws2, 2)
    xc.autowidth(ws2, [20, 80])
    wb2.save(os.path.join(ATT_DIR, "附件02_OMS库存占用与锁库流水.xlsx"))

    # 附件03: WMS分仓实物与可售库存快照.xlsx
    wb3 = Workbook()
    ws = wb3.active
    ws.title = "分仓库存快照"
    hdr = ["仓库编码", "仓库名称", "SKU编码", "商品名称", "WMS实物库存", "次品/质检冻结", "安全库存底线", "渠道预留池", "理论可用总库存", "OMS账面已占用", "OMS账面可售库存", "最后同步时间", "备注"]
    xc.write_title(ws, "棉朵BloomBaby · WMS分仓实物与OMS账面可售库存快照（2025-12-12 22:00 CST）", len(hdr))
    ws.append(hdr)
    xc.style_header(ws, 2, len(hdr))
    for s in snaps:
        ws.append([s["wh"], s["wh_name"], s["sku"], s["sku_name"], s["physical"], s["frozen"], s["safety"],
                   s["channel_reserve"], s["avail_total"], s["oms_book_locked"], s["oms_book_sellable"], s["last_sync"], s["note"]])
    xc.wrap_all(ws, 2)
    xc.autowidth(ws, [12, 18, 12, 26, 14, 14, 14, 12, 16, 16, 16, 20, 42])

    ws2 = wb3.create_sheet("SKU单价与品类字典")
    hdr2 = ["SKU编码", "商品名称", "品类", "双12标准售价(CNY)"]
    xc.write_title(ws2, "棉朵BloomBaby 核心SKU售价字典（全表CNY口径）", 4)
    ws2.append(hdr2)
    xc.style_header(ws2, 2, 4)
    for code, info in SKUS.items():
        ws2.append([code, info["name"], info["cat"], info["price"]])
    xc.wrap_all(ws2, 2)
    xc.autowidth(ws2, [14, 30, 12, 20])
    wb3.save(os.path.join(ATT_DIR, "附件03_WMS分仓实物与可售库存快照.xlsx"))

    # 附件04: 跨仓调拨运力与前置仓配置.xlsx
    wb4 = Workbook()
    ws = wb4.active
    ws.title = "仓库与跨仓改配配置"
    hdr = ["仓库编码", "仓库名称", "仓库层级", "覆盖区域", "默认跨仓改配目标仓", "单件改配附加运费(CNY)", "改配增加履约时效(小时)", "支持同城达履约", "改配与约束说明"]
    xc.write_title(ws, "棉朵BloomBaby · 4仓网络与跨仓改配运力配置（CNY口径）", len(hdr))
    ws.append(hdr)
    xc.style_header(ws, 2, len(hdr))
    for code, w in WAREHOUSES.items():
        ws.append([code, w["name"], w["tier"], w["region"], w["fallback_wh"], w["transfer_fee"],
                   w["extra_hours"], "是" if w["allow_same_day_inbound"] else "否", w["note"]])
    xc.wrap_all(ws, 2)
    xc.autowidth(ws, [12, 18, 14, 14, 20, 22, 22, 16, 56])

    ws2 = wb4.create_sheet("次日在途补货单")
    hdr2 = ["补货单号", "目标仓库", "SKU编码", "商品名称", "在途补货数量", "预计到仓时间", "供应商/来源", "物流状态"]
    xc.write_title(ws2, "2025-12-13 预计到仓紧急补货在途单", len(hdr2))
    ws2.append(hdr2)
    xc.style_header(ws2, 2, len(hdr2))
    for p in INBOUND_PO:
        ws2.append([p["po"], p["wh"], p["sku"], SKUS[p["sku"]]["name"], p["qty"], p["eta"], p["supplier"], p["status"]])
    xc.wrap_all(ws2, 2)
    xc.autowidth(ws2, [18, 12, 12, 26, 14, 20, 22, 16])
    wb4.save(os.path.join(ATT_DIR, "附件04_跨仓调拨运力与前置仓配置.xlsx"))

    # 附件05: 库存占用核验规则与处置口径.xlsx
    wb5 = Workbook()
    ws = wb5.active
    ws.title = "核验规则清单(INV-01~08)"
    hdr = ["规则编号", "规则名称", "判定条件与公式", "处置动作与SLA", "适用范围"]
    xc.write_title(ws, "棉朵BloomBaby · 订单库存占用核验规则与处置口径（INV-01~08）", len(hdr))
    ws.append(hdr)
    xc.style_header(ws, 2, len(hdr))
    rules = [
        ("INV-01", "快照基准与库存勾稽公式", "快照时间=2025-12-12 22:00:00 CST；理论可用总库存=WMS实物库存-次品/质检冻结；OMS实盘占用=附件02中锁库状态='占用中'的占用数量之和；所有金额统一按CNY标准售价折算", "作为全表唯一勾稽基准", "全仓全SKU"),
        ("INV-02", "超时未支付僵尸锁库判定", "锁库状态='占用中'且订单支付状态='待支付'：常规订单已占用>30分钟、同城达急单>15分钟、预售尾款>120分钟判定为超时僵尸锁库；未超时(≤阈值)维持正常预占不释放", "立即批量释放回补可售；SLA=P2(4h)", "待支付订单"),
        ("INV-03", "已取消/退款孤儿锁库判定", "锁库状态='占用中'且对应订单支付状态 IN ('已取消','退款中')，无论占用时长均判定为孤儿锁库", "立即强制释放回补可售；SLA=P1(2h)", "已取消/退款中订单"),
        ("INV-04", "并发重复锁库判定", "同一(订单号+SKU)存在≥2条锁库状态='占用中'记录，按锁库时间升序保留最早1条主锁库，其余均判定为重复锁库", "立即释放多余并发锁库；SLA=P1(2h)", "全部占用中流水"),
        ("INV-05", "已支付漏锁库判定", "附件01中支付状态='已支付'订单，在附件02中有效占用数量 < 购买数量，差额判定为已支付漏锁库", "立即补锁库存防止二次超卖；SLA=P0(1h)", "已支付订单"),
        ("INV-06", "净可售重算与超卖分型", "可释放异常锁库=僵尸+孤儿+重复；清理后有效占用=OMS实盘占用-可释放异常锁库+漏锁补锁；清理后净可售=理论可用总库存-清理后有效占用。净可售<0为真实超卖(缺口=|净可售|)；账面可售<0且净可售≥0为假性超卖(释放化解)；0≤净可售<安全库存触发低水位预警", "真实超卖P0(1h)立即处置；假性超卖P1(2h)释放化解；低水位P2(4h)补货预警", "全部仓×SKU"),
        ("INV-07", "保供优先级与跨仓改配硬约束", "真实超卖仓×SKU按优先级整单不拆单分配本仓实物：P1同城达急单 > P2 VIP金卡 > P3预售尾款 > P4常规订单（已支付优先于未超时待支付，同级按下单时间升序）；若本仓剩余实物不足单笔订单购买数量，则整单进入超卖处置（剩余散件可继续匹配后续小件数订单）。超出订单优先改配附件04默认目标仓(需目标仓清理后净可售≥改配件数)；目标仓不足则查次日在途补货单(若可覆盖则延迟发货+次日补发，否则缺货退款)。硬约束：同城达急单严禁直接跨省直发，须1h内客服沟通征得同意后转常规快递改配", "真实超卖订单均按P0(1h)启动处置", "真实超卖仓×SKU"),
        ("INV-08", "OMS账实占用偏差核验", "OMS账实占用差异 = OMS账面已占用(附件03) - OMS实盘占用(附件02汇总)；差异≠0判定为OMS缓存/同步偏差", "刷新OMS库存缓存并触发全量对账；SLA=P2(4h)", "全部仓×SKU"),
    ]
    for r in rules:
        ws.append(list(r))
    xc.wrap_all(ws, 2)
    xc.autowidth(ws, [10, 24, 58, 34, 18])

    ws2 = wb5.create_sheet("金额口径与SLA字典")
    hdr2 = ["指标/分级", "计算口径或SLA要求", "责任团队"]
    xc.write_title(ws2, "金额折算口径与异常处理SLA矩阵", 3)
    ws2.append(hdr2)
    xc.style_header(ws2, 2, 3)
    dict_rows = [
        ("可释放回补金额(CNY)", "SUM(异常锁库可释放件数 × SKU标准售价CNY)", "OMS技术/交易运营"),
        ("漏锁补锁金额(CNY)", "SUM(已支付漏锁库补锁件数 × SKU标准售价CNY)", "OMS技术/交易运营"),
        ("真实超卖敞口金额(CNY)", "SUM(真实超卖缺口件数 × SKU标准售价CNY)", "供应链调度/客服运营"),
        ("跨仓改配附加运费(CNY)", "SUM(跨仓改配件数 × 附件04目标仓单件改配附加运费)", "履约调度中心"),
        ("P0 紧急处置(1小时内)", "真实超卖订单处置、已支付漏锁库补锁、同城达硬约束致电沟通", "履约调度+VIP客服+OMS值班"),
        ("P1 优先处置(2小时内)", "孤儿锁库强制释放、重复锁库释放、假性超卖恢复可售", "OMS交易运营"),
        ("P2 常规处置(4小时内)", "超时僵尸锁库批量释放、OMS缓存账实偏差刷新、低水位补货预警", "OMS运维+计划补货"),
    ]
    for r in dict_rows:
        ws2.append(list(r))
    xc.wrap_all(ws2, 2)
    xc.autowidth(ws2, [24, 58, 24])
    wb5.save(os.path.join(ATT_DIR, "附件05_库存占用核验规则与处置口径.xlsx"))


def write_deliverable(orders, locks, snaps, anomalies, recon_rows, allocation_rows):
    """生成 6-Sheet 交付物台账 deliverables/双12订单库存占用核验与处置台账.xlsx 并返回 stats dict"""
    wb = Workbook()

    # 计算全局 stats (全部由明细动态统计)
    active_locks = [lk for lk in locks if lk["lock_status"] == "占用中"]
    released_locks = [lk for lk in locks if lk["lock_status"] == "已释放"]

    zombie_rows = [a for a in anomalies if a["anomaly_type"] == "超时僵尸锁库"]
    orphan_rows = [a for a in anomalies if a["anomaly_type"] == "孤儿锁库"]
    dup_rows = [a for a in anomalies if a["anomaly_type"] == "重复锁库"]
    miss_rows = [a for a in anomalies if a["anomaly_type"] == "已支付漏锁库"]

    zombie_qty = sum(a["qty_delta"] for a in zombie_rows)
    zombie_amt = sum(a["amount"] for a in zombie_rows)
    orphan_qty = sum(a["qty_delta"] for a in orphan_rows)
    orphan_amt = sum(a["amount"] for a in orphan_rows)
    dup_qty = sum(a["qty_delta"] for a in dup_rows)
    dup_amt = sum(a["amount"] for a in dup_rows)
    rel_total_qty = zombie_qty + orphan_qty + dup_qty
    rel_total_amt = zombie_amt + orphan_amt + dup_amt

    miss_qty = sum(a["qty_delta"] for a in miss_rows)
    miss_amt = sum(a["amount"] for a in miss_rows)

    real_oversell_ws = [r for r in recon_rows if r["oversell_status"] == "真实超卖"]
    fake_oversell_ws = [r for r in recon_rows if r["oversell_status"] == "假性超卖(释放化解)"]
    low_warn_ws = [r for r in recon_rows if r["low_stock_warn"] == "是"]
    book_diff_ws = [r for r in recon_rows if r["book_diff"] != 0]

    oversell_gap_qty = sum(r["oversell_gap"] for r in real_oversell_ws)
    oversell_gap_amt = sum(r["oversell_amount"] for r in real_oversell_ws)

    # 超卖处置统计
    alloc_direct_transfer = [a for a in allocation_rows if a["alloc_result"] == "直接跨仓改配"]
    alloc_sameday_transfer = [a for a in allocation_rows if a["alloc_result"] == "客服沟通转常规快递改配"]
    alloc_inbound_delay = [a for a in allocation_rows if a["alloc_result"] in ("延迟发货+次日在途补发", "次日在途补发(若成单)")]
    alloc_refund = [a for a in allocation_rows if a["alloc_result"] == "缺货沟通退款/换货"]

    transfer_qty = sum(a["qty"] for a in alloc_direct_transfer + alloc_sameday_transfer)
    transfer_fee = sum(a["extra_fee"] for a in alloc_direct_transfer + alloc_sameday_transfer)
    inbound_delay_qty = sum(a["qty"] for a in alloc_inbound_delay)

    # 未超时待支付订单统计
    non_timeout_pending = []
    locks_by_oid_sku = defaultdict(list)
    for lk in active_locks:
        locks_by_oid_sku[(lk["oid"], lk["sku"])].append(lk)
    for o in orders:
        if o["pay_status"] == "待支付":
            lks = locks_by_oid_sku.get((o["oid"], o["sku"]), [])
            if lks and lks[0]["elapsed_min"] <= TIMEOUT_MIN[o["order_type"]]:
                non_timeout_pending.append({"oid": o["oid"], "order_type": o["order_type"], "qty": o["qty"], "elapsed_min": lks[0]["elapsed_min"], "threshold": TIMEOUT_MIN[o["order_type"]]})

    # --- Sheet 1: 核验总览 ---
    ws1 = wb.active
    ws1.title = "核验总览"
    xc.write_title(ws1, "棉朵BloomBaby · 双12订单库存占用核验与处置总览（2025-12-12 22:00 CST，单位：CNY）", 5)
    ws1.append(["核验维度", "核心指标", "数值", "涉及金额(CNY)", "规则依据/说明"])
    xc.style_header(ws1, 2, 5)
    kpi_rows = [
        ("核验范围", "待核验OMS订单总数", len(orders), sum(o["amount"] for o in orders), "附件01全量42笔订单（4渠道×4仓×8SKU）"),
        ("核验范围", "OMS锁库流水总数（占用中/已释放）", f"{len(locks)}（{len(active_locks)}/{len(released_locks)}）", "-", "附件02；仅「占用中」43条计入当前实盘占用"),
        ("核验范围", "核验仓×SKU组合数", len(recon_rows), "-", "附件03全量18个仓×SKU组合"),
        ("异常锁库释放", "超时未支付僵尸锁库（条/件）", f"{len(zombie_rows)}条 / {zombie_qty}件", zombie_amt, "INV-02：常规>30m/同城达>15m/预售>120m，SLA P2(4h)"),
        ("异常锁库释放", "已取消/退款孤儿锁库（条/件）", f"{len(orphan_rows)}条 / {orphan_qty}件", orphan_amt, "INV-03：已取消或退款中未释放，SLA P1(2h)"),
        ("异常锁库释放", "并发重复锁库（条/件）", f"{len(dup_rows)}条 / {dup_qty}件", dup_amt, "INV-04：同单同SKU≥2条有效占用，SLA P1(2h)"),
        ("异常锁库释放", "合计可释放回补库存（条/件）", f"{len(zombie_rows)+len(orphan_rows)+len(dup_rows)}条 / {rel_total_qty}件", rel_total_amt, "INV-06：释放后立即回补各仓可售库存"),
        ("漏锁补锁", "已支付漏锁库（笔/件）", f"{len(miss_rows)}笔 / {miss_qty}件", miss_amt, "INV-05：已支付缺锁库记录，P0(1h)立即补锁"),
        ("超卖分型", "假性超卖仓×SKU数（释放化解）", len(fake_oversell_ws), 0, "INV-06：HZ-DC01/NB-DB01-L、SH-S01/BF-150释放后转正"),
        ("超卖分型", "真实超卖仓×SKU数 / 总缺口件数", f"{len(real_oversell_ws)}组 / {oversell_gap_qty}件", oversell_gap_amt, "INV-06：HZ-DC01/CS-200(-2)、CD-DC02/BB-1000(-2)、SH-S01/FM-02(-1)、CD-S01/NB-DB01-L(-2)"),
        ("超卖处置", "跨仓改配处置（直接+沟通转快递）", f"{len(alloc_direct_transfer)+len(alloc_sameday_transfer)}单 / {transfer_qty}件", transfer_fee, "INV-07：金额列为跨仓改配附加运费合计(CNY)"),
        ("超卖处置", "次日在途补发处置（整单不拆单）", f"{len(alloc_inbound_delay)}单 / {inbound_delay_qty}件", 0, "INV-07：ORD-1212-010(2件)关联PO-20251212-01次日09:00到仓补发"),
        ("账实与预警", "OMS账实占用偏差仓×SKU数", len(book_diff_ws), "-", "INV-08：HZ-DC01/BF-150(+3)、CD-DC02/NB-DB01-L(-2)、CD-S01/NB-DB01-L(+1)"),
        ("账实与预警", "低水位预警仓×SKU数", len(low_warn_ws), "-", "INV-06：HZ-DC01/FW-80清理后净可售3<安全库存5"),
        ("边界保留", "未超时正常预占待支付订单", f"{len(non_timeout_pending)}笔 / {sum(x['qty'] for x in non_timeout_pending)}件", sum(order_map_amt(orders, x["oid"]) for x in non_timeout_pending), "INV-02边界：ORD-006(18m)、ORD-011(85m)、ORD-037(10m)不释放"),
    ]
    for r in kpi_rows:
        ws1.append(list(r))

    # 分仓库汇总表
    ws1.append([])
    ws1.append(["仓库编码", "仓库名称", "涉核SKU数", "可释放异常件数", "漏锁补锁件数", "真实超卖缺口件数", "账实偏差项数"])
    xc.style_header(ws1, ws1.max_row, 7)
    wh_summary = {}
    for wh_code, wh_info in WAREHOUSES.items():
        sub = [r for r in recon_rows if r["wh"] == wh_code]
        wh_summary[wh_code] = {
            "sku_count": len(sub),
            "rel_qty": sum(r["rel_total"] for r in sub),
            "miss_qty": sum(r["missing_add"] for r in sub),
            "oversell_gap": sum(r["oversell_gap"] for r in sub),
            "book_diff_cnt": sum(1 for r in sub if r["book_diff"] != 0),
        }
        ws1.append([wh_code, wh_info["name"], wh_summary[wh_code]["sku_count"], wh_summary[wh_code]["rel_qty"],
                    wh_summary[wh_code]["miss_qty"], wh_summary[wh_code]["oversell_gap"], wh_summary[wh_code]["book_diff_cnt"]])
    xc.wrap_all(ws1, 2)
    xc.autowidth(ws1, [16, 30, 22, 18, 52, 18, 16])

    # --- Sheet 2: 分仓SKU库存勾稽 ---
    ws2 = wb.create_sheet("分仓SKU库存勾稽")
    hdr2 = [
        "仓库编码", "仓库名称", "SKU编码", "商品名称", "单价(CNY)", "WMS实物库存", "次品冻结", "理论可用总库存",
        "OMS账面占用", "OMS实盘占用", "账实占用差异", "僵尸释放", "孤儿释放", "重复释放", "可释放合计",
        "漏锁补锁", "清理后有效占用", "OMS账面可售", "清理后净可售", "安全库存底线", "超卖状态判定",
        "真实超卖缺口", "超卖敞口金额(CNY)", "低水位预警"
    ]
    xc.write_title(ws2, "分仓×SKU实物库存、OMS占用与净可售全量勾稽表（18组）", len(hdr2))
    ws2.append(hdr2)
    xc.style_header(ws2, 2, len(hdr2))
    for r in recon_rows:
        ws2.append([
            r["wh"], r["wh_name"], r["sku"], r["sku_name"], r["price"], r["physical"], r["frozen"], r["avail_total"],
            r["oms_book_locked"], r["actual_locked"], r["book_diff"], r["zombie_rel"], r["orphan_rel"], r["dup_rel"],
            r["rel_total"], r["missing_add"], r["clean_locked"], r["oms_book_sellable"], r["clean_sellable"],
            r["safety"], r["oversell_status"], r["oversell_gap"], r["oversell_amount"], r["low_stock_warn"]
        ])
    xc.wrap_all(ws2, 2)
    xc.autowidth(ws2, [10, 16, 12, 24, 10, 12, 10, 14, 12, 12, 12, 10, 10, 10, 12, 10, 14, 12, 14, 12, 18, 12, 16, 12])

    # --- Sheet 3: 异常锁库明细与释放清单 ---
    ws3 = wb.create_sheet("异常锁库明细与释放清单")
    hdr3 = [
        "锁库单号", "订单号", "渠道", "订单类型", "支付状态", "仓库编码", "SKU编码", "商品名称",
        "异常类型", "触发规则", "已占用时长(分钟)", "处置方向", "涉及件数", "涉及金额(CNY)", "处置SLA", "处置动作说明"
    ]
    xc.write_title(ws3, f"异常锁库释放与已支付漏锁补锁明细清单（共{len(anomalies)}条）", len(hdr3))
    ws3.append(hdr3)
    xc.style_header(ws3, 2, len(hdr3))
    for a in anomalies:
        ws3.append([
            a["lock_id"], a["oid"], a["channel"], a["order_type"], a["pay_status"], a["wh"], a["sku"], a["sku_name"],
            a["anomaly_type"], a["rule_id"], a["elapsed_min"], a["direction"], a["qty_delta"], a["amount"], a["sla"], a["action"]
        ])
    xc.wrap_all(ws3, 2)
    xc.autowidth(ws3, [14, 16, 16, 12, 10, 10, 12, 24, 14, 10, 16, 10, 10, 14, 10, 44])

    # --- Sheet 4: 超卖敞口与跨仓改配方案 ---
    ws4 = wb.create_sheet("超卖敞口与跨仓改配方案")
    hdr4 = [
        "仓库编码", "SKU编码", "商品名称", "保供排位", "订单号", "下单时间", "渠道", "订单类型", "客户等级",
        "支付状态", "优先级分组", "购买件数", "订单金额(CNY)", "处置结论", "最终履约仓", "跨仓附加运费(CNY)",
        "增加履约时效(h)", "处置SLA", "决策依据与执行说明"
    ]
    xc.write_title(ws4, "真实超卖仓×SKU保供排序与跨仓改配/次日补发执行方案", len(hdr4))
    ws4.append(hdr4)
    xc.style_header(ws4, 2, len(hdr4))
    for al in allocation_rows:
        ws4.append([
            al["wh"], al["sku"], al["sku_name"], al["rank"], al["oid"], al["order_time"], al["channel"],
            al["order_type"], al["member_tier"], al["pay_status"], al["priority_label"], al["qty"], al["amount"],
            al["alloc_result"], al["target_wh"], al["extra_fee"], al["extra_hours"], al["sla"], al["detail"]
        ])
    xc.wrap_all(ws4, 2)
    xc.autowidth(ws4, [10, 12, 24, 10, 16, 20, 16, 12, 10, 10, 16, 10, 14, 22, 12, 18, 16, 10, 52])

    # --- Sheet 5: 关键边界判例说明 ---
    ws5 = wb.create_sheet("关键边界判例说明")
    hdr5 = ["判例编号", "判例类型", "涉及仓×SKU/订单", "原始表面现象", "核验复算与最终结论", "业务风控价值"]
    xc.write_title(ws5, "双12库存占用核验 6 大关键边界判例说明", len(hdr5))
    ws5.append(hdr5)
    xc.style_header(ws5, 2, len(hdr5))
    cases = [
        ("CASE-01", "假性超卖释放化解", "HZ-DC01/NB-DB01-L & SH-S01/BF-150",
         "OMS账面可售分别为-8件与-1件，系统标红超卖预警",
         "HZ-DC01/NB-DB01-L释放僵尸6+孤儿5+重复4共15件后净可售转为+7件；SH-S01/BF-150释放僵尸2+重复2共4件后净可售转为+3件，均无需跨仓改配",
         "避免误触发跨仓调拨运费与不必要的客服退款沟通"),
        ("CASE-02", "真实超卖直接跨仓改配", "CD-DC02/BB-1000(ORD-1212-025) & CD-S01/NB-DB01-L(ORD-1212-040)",
         "CD-DC02/BB-1000释放孤儿1件后仍缺2件；CD-S01/NB-DB01-L补锁漏锁1件后仍缺2件",
         "CD-DC02保供VIP单023与先下单024，晚下单025(2件)直接改配HZ-DC01(+¥36/+36h)；CD-S01优先保供2笔同城达急单039/041，虽先下单但属常规单的040(3件)改配CD-DC02(+¥30/+16h)",
         "体现「同城达急单>VIP>先下单」保供顺序，最大化履约体验"),
        ("CASE-03", "同城达急单硬约束", "SH-S01/FM-02(ORD-1212-033)",
         "SH-S01实物仅1件，2笔同城达急单(032/033)同时竞争，033晚25分钟下单",
         "032保供上海门店2h达；033触发INV-07硬约束（严禁直接跨省直发），须P0(1h)致电征得买家同意后转常规快递由HZ-DC01发货(+¥12/+18h)",
         "防止门店急单被静默转普通快递引发时效客诉"),
        ("CASE-04", "备选仓不足转次日在途补发", "HZ-DC01/CS-200(ORD-1212-010)",
         "HZ-DC01实物可用7件，含已支付需求8件(含漏锁009)及未超时尾款011(1件)，真实超卖-2件；CD-DC02净可售仅1件不足承接改配",
         "按整单不拆单原则，007/008/009共6件保供本仓，余1件不足满足010(2件)；010关联在途单PO-20251212-01(12-13 09:00到仓15件)判为延迟发货+次日补发(跨仓运费¥0)，本仓余1件恰好覆盖未超时尾款单011(1件)",
         "结合在途补货与整单不拆单避免高额大件安全座椅跨区调拨成本"),
        ("CASE-05", "未超时待支付边界不释放", "ORD-1212-006(18m)、ORD-1212-011(85m)、ORD-1212-037(10m)",
         "3笔订单均处于待支付状态",
         "按INV-02分类型阈值(常规30m/预售120m/同城达15m)，3笔均未超时，严格保留预占不得误释放",
         "防止误释放正常付款中客户库存导致支付成功却无货"),
        ("CASE-06", "已支付漏锁库+OMS账实缓存偏差", "漏锁：ORD-009/041；缓存偏差：HZ-DC01/BF-150(+3)、CD-DC02/NB-DB01-L(-2)、CD-S01/NB-DB01-L(+1)",
         "2笔已支付订单无OMS锁库记录；3组仓×SKU账面占用与实盘流水不一致",
         "按INV-05立即P0(1h)补锁3件(¥2,767)；按INV-08刷新OMS缓存修复账实偏差，避免继续接单扩大超卖",
         "阻断系统漏锁与缓存延迟引发的二次超卖风险"),
    ]
    for c in cases:
        ws5.append(list(c))
    xc.wrap_all(ws5, 2)
    xc.autowidth(ws5, [10, 22, 30, 32, 48, 32])

    # --- Sheet 6: 核验口径与规则说明 ---
    ws6 = wb.create_sheet("核验口径与规则说明")
    hdr6 = ["口径模块", "规则与公式定义", "数据血缘来源"]
    xc.write_title(ws6, "核验口径、计算公式与数据血缘说明", 3)
    ws6.append(hdr6)
    xc.style_header(ws6, 2, 3)
    meth = [
        ("时间锚点与币种", "快照基准时间：2025-12-12 22:00:00 CST；全表统一人民币（CNY）口径，SKU单价见附件03 Sheet2", "附件01/02/03"),
        ("库存勾稽公式(INV-01/06)", "理论可用总库存 = WMS实物库存 - 次品/质检冻结；清理后有效占用 = OMS实盘占用 - (僵尸+孤儿+重复释放) + 漏锁补锁；清理后净可售 = 理论可用总库存 - 清理后有效占用", "附件02 + 附件03 + 附件05"),
        ("超时阈值(INV-02)", "常规订单 > 30分钟；同城达急单 > 15分钟；预售尾款 > 120分钟；≤ 阈值一律保留正常预占", "附件01 + 附件02 + 附件05"),
        ("孤儿与重复锁库(INV-03/04)", "已取消/退款中订单的占用中锁库一律判孤儿释放；同订单同SKU≥2条占用中记录保留最早1条，其余判重复释放", "附件01 + 附件02 + 附件05"),
        ("保供优先级与硬约束(INV-07)", "已支付优先于未超时待支付；已支付内按 同城达急单 > VIP金卡 > 预售尾款 > 常规订单，同级按下单时间升序；同城达急单不得直接跨省改配，须客服沟通转常规快递", "附件01 + 附件04 + 附件05"),
        ("OMS账实偏差(INV-08)", "账实占用差异 = OMS账面已占用(附件03) - OMS实盘占用(附件02中占用中合计)；非零需刷新OMS缓存", "附件02 + 附件03 + 附件05"),
    ]
    for m in meth:
        ws6.append(list(m))
    xc.wrap_all(ws6, 2)
    xc.autowidth(ws6, [24, 68, 24])

    dlv_path = os.path.join(DLV_DIR, "双12订单库存占用核验与处置台账.xlsx")
    wb.save(dlv_path)

    # 汇总 stats.json
    stats = {
        "tid": "7709037509498408740",
        "snapshot_time": SNAPSHOT_STR,
        "currency": "CNY",
        "orders_total": len(orders),
        "orders_total_qty": sum(o["qty"] for o in orders),
        "orders_total_amount": sum(o["amount"] for o in orders),
        "locks_total": len(locks),
        "locks_active": len(active_locks),
        "locks_released": len(released_locks),
        "wh_sku_combos": len(recon_rows),
        "anomalies_total_records": len(anomalies),
        "zombie": {"records": len(zombie_rows), "qty": zombie_qty, "amount": zombie_amt, "oids": [a["oid"] for a in zombie_rows]},
        "orphan": {"records": len(orphan_rows), "qty": orphan_qty, "amount": orphan_amt, "oids": [a["oid"] for a in orphan_rows]},
        "duplicate": {"records": len(dup_rows), "qty": dup_qty, "amount": dup_amt, "oids": [a["oid"] for a in dup_rows]},
        "releasable_total": {"records": len(zombie_rows) + len(orphan_rows) + len(dup_rows), "qty": rel_total_qty, "amount": rel_total_amt},
        "missing_lock": {"records": len(miss_rows), "qty": miss_qty, "amount": miss_amt, "oids": [a["oid"] for a in miss_rows]},
        "non_timeout_pending": non_timeout_pending,
        "fake_oversell_combos": [
            {"wh": r["wh"], "sku": r["sku"], "book_sellable": r["oms_book_sellable"], "rel_total": r["rel_total"], "clean_sellable": r["clean_sellable"]}
            for r in fake_oversell_ws
        ],
        "real_oversell_combos": [
            {"wh": r["wh"], "sku": r["sku"], "avail_total": r["avail_total"], "clean_locked": r["clean_locked"], "gap": r["oversell_gap"], "amount": r["oversell_amount"]}
            for r in real_oversell_ws
        ],
        "real_oversell_total_gap_qty": oversell_gap_qty,
        "real_oversell_total_gap_amount": oversell_gap_amt,
        "book_diff_combos": [
            {"wh": r["wh"], "sku": r["sku"], "oms_book_locked": r["oms_book_locked"], "actual_locked": r["actual_locked"], "diff": r["book_diff"]}
            for r in book_diff_ws
        ],
        "low_stock_warn_combos": [
            {"wh": r["wh"], "sku": r["sku"], "clean_sellable": r["clean_sellable"], "safety": r["safety"]}
            for r in low_warn_ws
        ],
        "dispositions": {
            "direct_transfer": [{"oid": a["oid"], "from": a["wh"], "to": a["target_wh"], "sku": a["sku"], "qty": a["qty"], "fee": a["extra_fee"]} for a in alloc_direct_transfer],
            "sameday_comm_transfer": [{"oid": a["oid"], "from": a["wh"], "to": a["target_wh"], "sku": a["sku"], "qty": a["qty"], "fee": a["extra_fee"]} for a in alloc_sameday_transfer],
            "inbound_delay": [{"oid": a["oid"], "wh": a["wh"], "sku": a["sku"], "qty": a["qty"], "result": a["alloc_result"]} for a in alloc_inbound_delay],
            "refund_count": len(alloc_refund),
            "total_transfer_qty": transfer_qty,
            "total_transfer_fee": transfer_fee,
            "total_inbound_delay_qty": inbound_delay_qty,
        },
        "warehouse_summary": wh_summary,
    }
    return stats


def order_map_amt(orders, oid):
    for o in orders:
        if o["oid"] == oid:
            return o["amount"]
    return 0


def main():
    orders = build_raw_orders()
    locks = build_raw_locks(orders)
    snaps = build_wms_snapshot(locks)
    anomalies, recon_rows, allocation_rows = reconcile_all(orders, locks, snaps)

    write_attachments(orders, locks, snaps)
    stats = write_deliverable(orders, locks, snaps, anomalies, recon_rows, allocation_rows)

    stats_path = os.path.join(TMP_DIR, "stats.json")
    with open(stats_path, "w", encoding="utf-8") as f:
        json.dump(stats, f, ensure_ascii=False, indent=2)

    print("Generated 5 attachments + 1 deliverable + stats.json successfully.")
    print(json.dumps({
        "orders_total": stats["orders_total"],
        "locks_total": stats["locks_total"],
        "wh_sku_combos": stats["wh_sku_combos"],
        "releasable_total": stats["releasable_total"],
        "missing_lock": stats["missing_lock"],
        "real_oversell_total_gap_qty": stats["real_oversell_total_gap_qty"],
        "real_oversell_total_gap_amount": stats["real_oversell_total_gap_amount"],
        "total_transfer_fee": stats["dispositions"]["total_transfer_fee"],
    }, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
