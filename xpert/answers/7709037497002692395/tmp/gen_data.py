#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037497002692395 指标体系与经营看板工作流 > 梳理经营指标血缘（P1，meta_hit=true）
场景：棉朵BloomBaby 2025 黑五网一跨境全渠道“净退货率与售后净额”财务结算月报 vs 运营 BI 看板指标血缘对账。
  与同 s3 姊妹题 T6（7709037517753044755 国内直营门店+小程序私域会员 LTV 与复购率 CNY 口径）彻底区隔：
  - 渠道：Shopify US / Shopify EU / Amazon US / Amazon EU / TikTok Shop US / TikTok Shop UK / Mercado Libre MX
  - 币种与汇率：USD 主口径 + EUR/CNY=7.80、MXN/CNY=0.41、USD/CNY=7.10 逐单折 USD，CNY 同步展示
  - 四大血缘断点：BP-01 退款时点差（10月尾单11月入账 vs 11月黑五订单12月初入账）、
    BP-02 在途退货与拒付争议（在途未入仓备抵 + 仲裁申诉中 Chargeback）、
    BP-03 二次销售折损扣减（A级15%折损/85%回收、B级45%折损/55%回收、C级100%折损）、
    BP-04 刷单剔除（16笔确认刷单分母剔除 + 4笔刷单关联退款分子剔除）
  - 两项数仓 ETL 数据质量缺陷：DQ-01 订单状态枚举漏过滤中文'已取消'(2笔)、
    DQ-02 售后汇总多包裹关联未去重(1笔)及已胜诉撤诉拒付未过滤(1笔)
输出：attachments/ 5份 xlsx + deliverables/ 黑五网一跨境指标血缘与对账报告.xlsx + tmp/stats.json
全部关键数值由本脚本从贴源明细逐单计算并校验零残差闭合，禁止硬编码。
"""
import json
import os
import random
import sys
from datetime import date, timedelta
from decimal import Decimal, ROUND_HALF_UP

ROOT = os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", ".."))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from xlsx_common import HDR_FILL, HDR_FONT, TITLE_FONT, WRAP, autowidth, style_header

TID = "7709037497002692395"
BASE = os.path.join(ROOT, "answers", TID)
ATT = os.path.join(BASE, "attachments")
DEL = os.path.join(BASE, "deliverables")
TMP = os.path.join(BASE, "tmp")
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

# ============ 样式助手 ============
SECT_FONT = Font(bold=True, size=10, color="1F4E78")
NOTE_FONT = Font(italic=True, size=9, color="595959")
TOTAL_FILL = PatternFill("solid", fgColor="FFF2CC")
WARN_FILL = PatternFill("solid", fgColor="FCE4D6")
OK_FILL = PatternFill("solid", fgColor="E2EFDA")
THIN = Side(style="thin", color="D9D9D9")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)


def r2(val):
    return Decimal(str(val)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def r4(val):
    return Decimal(str(val)).quantize(Decimal("0.0001"), rounding=ROUND_HALF_UP)


def f2(val):
    return float(r2(val))


def f4(val):
    return float(r4(val))


# ============ 核心汇率与业务常量（镜像写入附件04/05） ============
FX_TO_CNY = {
    "USD": Decimal("7.10"),
    "EUR": Decimal("7.80"),
    "MXN": Decimal("0.41"),
}
USD_CNY = Decimal("7.10")

CHANNELS = [
    ("Shopify US", "独立站", "北美", "USD", "SHOPIFY_US"),
    ("Shopify EU", "独立站", "欧洲", "EUR", "SHOPIFY_EU"),
    ("Amazon US", "平台电商", "北美", "USD", "AMZ_US"),
    ("Amazon EU", "平台电商", "欧洲", "EUR", "AMZ_DE"),
    ("TikTok Shop US", "内容电商", "北美", "USD", "TTS_US"),
    ("TikTok Shop UK", "内容电商", "欧洲(USD跨境结算)", "USD", "TTS_UK"),
    ("Mercado Libre MX", "拉美平台", "拉美", "MXN", "MELI_MX"),
]
CH_CURR = {c[0]: c[3] for c in CHANNELS}
CH_NAMES = [c[0] for c in CHANNELS]

# 二次销售折损率与可回收残值率（附件04）
# salvage_rate = 运营BI扣减的二次销售可回收残值比例
# loss_rate    = 1 - salvage_rate = 运营BI保留的净折损比例
SALVAGE_RATES = {
    "A-可原价二次销售": (Decimal("0.85"), Decimal("0.15"), "海外仓换标质检完好，按原价85%重售回收，计提15%翻新检测折损"),
    "B-微瑕7折清仓": (Decimal("0.55"), Decimal("0.45"), "外箱压痕或微瑕，7折清仓扣除运营费后净回收55%，计提45%折损"),
    "C-破损报废": (Decimal("0.00"), Decimal("1.00"), "功能损坏/卫生耗材拆封不可重售，残值0%，全额100%折损"),
    "NA-无需退货或未入仓": (Decimal("0.00"), Decimal("1.00"), "仅退款/在途未入仓/拒付争议无入库可重售商品，回收0%"),
}

# 棉朵BloomBaby 真实 SKU 池（对齐 BRAND_BIBLE & SKU总表 USD 零售价）
SKUS = [
    ("BB-1000", "轻便婴儿车", "出行", Decimal("199.00")),
    ("BB-1100", "双人折叠婴儿车", "出行", Decimal("289.00")),
    ("CS-200", "提篮式安全座椅", "出行", Decimal("139.00")),
    ("MB-300", "新生儿提篮", "出行", Decimal("119.00")),
    ("CM-90", "护脊婴儿床垫90×190", "家居", Decimal("99.00")),
    ("FM-02", "辅食料理机", "喂养", Decimal("69.00")),
    ("NP-01", "婴儿床围护栏", "家居", Decimal("44.90")),
    ("BS-4P", "婴儿床品4件套", "家居", Decimal("39.90")),
    ("HT-01", "婴儿背带", "出行", Decimal("34.90")),
    ("PT-03", "恒温水壶1.5L", "喂养", Decimal("32.90")),
    ("TP-02", "婴儿体温计额温枪", "健康", Decimal("29.90")),
    ("SW-01", "防惊跳睡袋", "家居", Decimal("27.90")),
    ("TK-100", "早教积木100pcs", "玩具", Decimal("24.90")),
    ("CM-Winter", "加厚连体睡衣NB", "服饰", Decimal("22.90")),
    ("SW-60", "婴儿感统球60cm", "玩具", Decimal("19.90")),
    ("BB-Rain", "婴儿车雨罩", "配件", Decimal("14.90")),
    ("NB-Pull", "拉拉裤NB", "消耗品", Decimal("12.90")),
    ("SC-250", "吸管杯250ml", "喂养", Decimal("12.90")),
    ("NB-DB02", "纸尿裤夜用NB+", "消耗品", Decimal("11.90")),
    ("MP-60", "隔尿床笠60×80", "家居", Decimal("10.90")),
    ("NB-DB01", "纸尿裤日用NB", "消耗品", Decimal("9.90")),
    ("BF-250", "防胀气奶瓶250ml", "喂养", Decimal("9.90")),
    ("BF-150", "防胀气奶瓶150ml", "喂养", Decimal("8.90")),
    ("BS-300", "二类婴儿洗发沐浴", "洗护", Decimal("8.90")),
    ("CM-50", "护臀膏50ml", "洗护", Decimal("7.90")),
]


def to_usd(orig_amt: Decimal, currency: str) -> Decimal:
    """统一折算规则：ROUND_HALF_UP(原币金额 * 原币对CNY汇率 / 7.10, 2)"""
    return (orig_amt * FX_TO_CNY[currency] / USD_CNY).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def from_usd_to_orig(usd_amt: Decimal, currency: str) -> Decimal:
    """生成贴源原币金额（使原币金额真实自然）"""
    if currency == "USD":
        return r2(usd_amt)
    return (usd_amt * USD_CNY / FX_TO_CNY[currency]).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def make_orders():
    rng = random.Random(20251128)
    orders = []

    # 渠道订单权重（总计300笔2025-11订单）
    ch_counts_nov = {
        "Shopify US": 44,
        "Shopify EU": 32,
        "Amazon US": 68,
        "Amazon EU": 42,
        "TikTok Shop US": 50,
        "TikTok Shop UK": 28,
        "Mercado Libre MX": 36,
    }
    assert sum(ch_counts_nov.values()) == 300

    # 1) 20笔 2025-10 尾单（仅用于产生 BP-01a 跨期11月入账退款及背景）
    oct_channels = [
        "Amazon US", "Amazon US", "Amazon US", "Amazon US", "Amazon US",
        "Shopify US", "Shopify US", "Shopify US",
        "Amazon EU", "Amazon EU", "Amazon EU",
        "Shopify EU", "Shopify EU",
        "TikTok Shop US", "TikTok Shop US", "TikTok Shop US",
        "TikTok Shop UK", "TikTok Shop UK",
        "Mercado Libre MX", "Mercado Libre MX",
    ]
    for i, ch in enumerate(oct_channels, 1):
        curr = CH_CURR[ch]
        sku, sname, cat, usd_p = rng.choice(SKUS[:16])
        qty = rng.choice([1, 1, 2])
        disc = Decimal(str(rng.choice(["0.85", "0.90", "0.95", "1.00"])))
        orig_amt = from_usd_to_orig(usd_p * qty * disc, curr)
        pdate = date(2025, 10, 22) + timedelta(days=rng.randint(0, 9))
        orders.append({
            "order_id": f"CB-202510-{i:04d}",
            "channel": ch,
            "sku": sku,
            "sku_name": sname,
            "category": cat,
            "qty": qty,
            "currency": curr,
            "order_amt_orig": orig_amt,
            "order_paid_date": pdate.isoformat(),
            "order_paid_month": "2025-10",
            "order_status": "已完成",
            "is_brush_flag": 0,
            "brush_audit_status": "正常",
            "order_note": "10月尾单",
        })

    # 2) 300笔 2025-11 订单
    # 指定特殊订单索引（各渠道内部序号从0起）
    # 已取消订单(6笔):
    #   4笔英文 'CANCELLED': Shopify US #2, #18; Amazon US #5; Mercado Libre MX #4
    #   2笔中文 '已取消' (DQ-01泄漏给BI): Amazon EU #7; TikTok Shop US #11
    # 确认刷单订单(16笔):
    #   TikTok Shop US: #1, #6, #14, #21, #33, #42 (6笔)
    #   TikTok Shop UK: #2, #9, #19 (3笔)
    #   Amazon US: #3, #17, #29, #48 (4笔)
    #   Amazon EU: #4, #24 (2笔)
    #   Shopify US: #8 (1笔)
    # 待复核可疑订单(2笔，不剔除): TikTok Shop US #27; Amazon US #55
    cancel_en = {("Shopify US", 2), ("Shopify US", 18), ("Amazon US", 5), ("Mercado Libre MX", 4)}
    cancel_cn = {("Amazon EU", 7), ("TikTok Shop US", 11)}
    brush_confirmed = {
        ("TikTok Shop US", 1), ("TikTok Shop US", 6), ("TikTok Shop US", 14),
        ("TikTok Shop US", 21), ("TikTok Shop US", 33), ("TikTok Shop US", 42),
        ("TikTok Shop UK", 2), ("TikTok Shop UK", 9), ("TikTok Shop UK", 19),
        ("Amazon US", 3), ("Amazon US", 17), ("Amazon US", 29), ("Amazon US", 48),
        ("Amazon EU", 4), ("Amazon EU", 24),
        ("Shopify US", 8),
    }
    brush_pending = {("TikTok Shop US", 27), ("Amazon US", 55)}

    nov_idx = 0
    for ch in CH_NAMES:
        cnt = ch_counts_nov[ch]
        curr = CH_CURR[ch]
        for j in range(cnt):
            nov_idx += 1
            key = (ch, j)
            # 黑五期间（11-26~11-30）订单比重提高
            if j % 3 == 0:
                pdate = date(2025, 11, 26) + timedelta(days=rng.randint(0, 4))
            else:
                pdate = date(2025, 11, 1) + timedelta(days=rng.randint(0, 25))

            if key in cancel_en or key in cancel_cn:
                sku, sname, cat, usd_p = rng.choice(SKUS[:14])
                qty = 1
                disc = Decimal("0.90")
            elif key in brush_confirmed:
                # 刷单多集中在高转化爆款或中高客单价引流款
                sku, sname, cat, usd_p = rng.choice(SKUS[:12])
                qty = rng.choice([1, 1, 2])
                disc = Decimal("0.85")
            else:
                sku, sname, cat, usd_p = rng.choice(SKUS)
                qty = rng.choice([1, 1, 1, 2, 2, 3]) if usd_p < Decimal("40") else rng.choice([1, 1, 2])
                disc = Decimal(str(rng.choice(["0.80", "0.85", "0.90", "0.95", "1.00"])))

            orig_amt = from_usd_to_orig(usd_p * qty * disc, curr)

            if key in cancel_en:
                status = "CANCELLED"
                bflag, baudit = 0, "正常"
                note = "渠道API自动同步取消"
            elif key in cancel_cn:
                status = "已取消"
                bflag, baudit = 0, "正常"
                note = "ERP手工同步取消"
            elif key in brush_confirmed:
                status = "已完成"
                bflag, baudit = 1, "确认刷单"
                note = "风控终审确认刷单/测评单"
            elif key in brush_pending:
                status = "已完成"
                bflag, baudit = 1, "待复核"
                note = "风控标记待复核"
            else:
                status = "已发货" if pdate >= date(2025, 11, 28) else "已完成"
                bflag, baudit = 0, "正常"
                note = "黑五促销正常订单" if pdate >= date(2025, 11, 26) else "常规促销正常订单"

            orders.append({
                "order_id": f"CB-202511-{nov_idx:04d}",
                "channel": ch,
                "sku": sku,
                "sku_name": sname,
                "category": cat,
                "qty": qty,
                "currency": curr,
                "order_amt_orig": orig_amt,
                "order_paid_date": pdate.isoformat(),
                "order_paid_month": "2025-11",
                "order_status": status,
                "is_brush_flag": bflag,
                "brush_audit_status": baudit,
                "order_note": note,
            })

    return orders


def make_rmas(orders):
    """基于订单构建 77 条 100% MECE 售后单 + 刷单风控审计日志"""
    rng = random.Random(20251205)
    by_ch_nov = {ch: [] for ch in CH_NAMES}
    oct_norm = []
    brush_orders = []

    for o in orders:
        if o["order_paid_month"] == "2025-10":
            oct_norm.append(o)
        elif o["order_status"] in ("已完成", "已发货") and o["brush_audit_status"] == "正常":
            by_ch_nov[o["channel"]].append(o)
        elif o["brush_audit_status"] == "确认刷单":
            brush_orders.append(o)

    rmas = []
    rma_seq = 0
    used_orders = set()

    def add_rma(order, as_type, apply_d, settled_d, log_st, qc_g, disp_st, ratio_str, bucket_tag, note):
        nonlocal rma_seq
        rma_seq += 1
        used_orders.add(order["order_id"])
        ratio = Decimal(ratio_str)
        ref_orig = r2(order["order_amt_orig"] * ratio)
        ret_qty = order["qty"] if ratio == Decimal("1.00") else 1
        if as_type == "仅退款" and ratio < Decimal("1.00"):
            ret_qty = 0
        elif log_st == "无需退货(仅退款)":
            ret_qty = 0
        rmas.append({
            "rma_id": f"RMA-2025-{rma_seq:03d}",
            "order_id": order["order_id"],
            "channel": order["channel"],
            "sku": order["sku"],
            "currency": order["currency"],
            "order_paid_month": order["order_paid_month"],
            "as_type": as_type,
            "apply_date": apply_d,
            "settled_date": settled_d,
            "refund_amt_orig": ref_orig,
            "return_qty": ret_qty,
            "logistics_status": log_st,
            "qc_grade": qc_g,
            "dispute_status": disp_st,
            "bucket_tag": bucket_tag,
            "rma_note": note,
        })

    def pick_from_ch(ch, n, order_by=None):
        pool = [o for o in by_ch_nov[ch] if o["order_id"] not in used_orders]
        assert len(pool) >= n, f"{ch} pool {len(pool)} < {n}"
        if order_by == "desc":
            pool = sorted(pool, key=lambda x: to_usd(x["order_amt_orig"], x["currency"]), reverse=True)
        elif order_by == "asc":
            pool = sorted(pool, key=lambda x: to_usd(x["order_amt_orig"], x["currency"]))
        elif order_by == "mid":
            pool = sorted(pool, key=lambda x: abs(to_usd(x["order_amt_orig"], x["currency"]) - Decimal("65.00")))
        return pool[:n]

    # --- Bucket 0: 双边一致已结售后 (20笔: 18笔11月仅退款 + 2笔已判败诉拒付) ---
    base_plan = [
        ("Shopify US", 3, "仅退款", "NA", "mid"),
        ("Shopify EU", 2, "仅退款", "NA", "mid"),
        ("Amazon US", 4, "仅退款", "NA", "mid"),
        ("Amazon EU", 3, "仅退款", "NA", "mid"),
        ("TikTok Shop US", 3, "仅退款", "NA", "mid"),
        ("TikTok Shop UK", 2, "仅退款", "NA", "mid"),
        ("Mercado Libre MX", 1, "仅退款", "NA", "mid"),
        ("Amazon US", 1, "拒付争议Chargeback", "已判败诉", "mid"),
        ("Mercado Libre MX", 1, "拒付争议Chargeback", "已判败诉", "mid"),
    ]
    for ch, cnt, astype, disp, ob in base_plan:
        for o in pick_from_ch(ch, cnt, order_by=ob):
            p_d = date.fromisoformat(o["order_paid_date"])
            app_d = min(p_d + timedelta(days=2), date(2025, 11, 27))
            set_d = min(app_d + timedelta(days=2), date(2025, 11, 29))
            if astype == "仅退款":
                ratio = "1.00" if (ch == "Shopify US" and rma_seq == 0) else rng.choice(["0.30", "0.50", "1.00"])
                log_st = "无需退货(仅退款)"
                note = "11月内完成仅退款"
            else:
                ratio = "1.00"
                log_st = "争议待裁决" if disp == "仲裁申诉中" else "无需退货(仅退款)"
                note = "拒付已判败诉并于11月扣款"
            add_rma(o, astype, app_d.isoformat(), set_d.isoformat(), log_st,
                    "NA-无需退货或未入仓", disp, ratio, "BASELINE_AGREED", note)

    # --- Bucket 4 (BP-03): 11月已入仓质检退货退款 (24笔: A=12, B=8, C=4) ---
    bp03_plan = [
        ("Shopify US", "A-可原价二次销售", 2, "asc"),
        ("Shopify US", "B-微瑕7折清仓", 1, "mid"),
        ("Shopify EU", "A-可原价二次销售", 2, "mid"),
        ("Shopify EU", "B-微瑕7折清仓", 1, "mid"),
        ("Amazon US", "A-可原价二次销售", 3, "mid"),
        ("Amazon US", "B-微瑕7折清仓", 2, "mid"),
        ("Amazon US", "C-破损报废", 1, "mid"),
        ("Amazon EU", "A-可原价二次销售", 3, "mid"),
        ("Amazon EU", "B-微瑕7折清仓", 2, "mid"),
        ("Amazon EU", "C-破损报废", 1, "mid"),
        ("TikTok Shop US", "A-可原价二次销售", 1, "mid"),
        ("TikTok Shop US", "B-微瑕7折清仓", 1, "mid"),
        ("TikTok Shop US", "C-破损报废", 1, "mid"),
        ("TikTok Shop UK", "A-可原价二次销售", 1, "mid"),
        ("Mercado Libre MX", "B-微瑕7折清仓", 1, "mid"),
        ("Mercado Libre MX", "C-破损报废", 1, "mid"),
    ]
    for ch, qc, cnt, ob in bp03_plan:
        for o in pick_from_ch(ch, cnt, order_by=ob):
            p_d = min(date.fromisoformat(o["order_paid_date"]), date(2025, 11, 20))
            app_d = p_d + timedelta(days=3)
            set_d = min(app_d + timedelta(days=4), date(2025, 11, 30))
            add_rma(o, "退货退款", app_d.isoformat(), set_d.isoformat(), "已入仓质检",
                    qc, "NA", "1.00", "BP03_RESALE", f"11月入仓退货({qc})")

    # --- Bucket 2a (BP-01a): 10月订单在11月完成财务退款结算 (6笔, 仅退款, 选较小额10月尾单) ---
    oct_sorted = sorted(oct_norm, key=lambda x: to_usd(x["order_amt_orig"], x["currency"]))
    oct_picks = oct_sorted[4:10]
    for idx, o in enumerate(oct_picks):
        app_d = date(2025, 10, 30) + timedelta(days=idx % 3)
        set_d = date(2025, 11, 3) + timedelta(days=idx)
        add_rma(o, "仅退款", app_d.isoformat(), set_d.isoformat(), "无需退货(仅退款)",
                "NA-无需退货或未入仓", "NA", "1.00", "BP01_TIMING_OCT_IN_NOV",
                "10月尾单在11月完成退款入账")

    # --- Bucket 2b (BP-01b): 11月黑五网一订单在12-01~12-05结算退款 (8笔, 仅退款, 较大额黑五单) ---
    bp01b_chs = [
        ("Shopify US", 1), ("Shopify EU", 1), ("Amazon US", 2), ("Amazon EU", 1),
        ("TikTok Shop US", 1), ("TikTok Shop UK", 1), ("Mercado Libre MX", 1),
    ]
    for idx, (ch, cnt) in enumerate(bp01b_chs):
        for o in pick_from_ch(ch, cnt, order_by="mid"):
            app_d = date(2025, 11, 29) + timedelta(days=idx % 3)
            set_d = date(2025, 12, 1) + timedelta(days=idx % 5)
            add_rma(o, "仅退款", app_d.isoformat(), set_d.isoformat(), "无需退货(仅退款)",
                    "NA-无需退货或未入仓", "NA", "1.00", "BP01_TIMING_NOV_IN_DEC",
                    "11月黑五订单在12月初完成退款入账")

    # --- Bucket 3a (BP-02a): 11月在途退货未入仓 (9笔) ---
    bp02a_chs = [
        ("Mercado Libre MX", 3), ("Amazon EU", 2), ("Shopify EU", 1),
        ("Amazon US", 1), ("TikTok Shop UK", 1), ("Shopify US", 1),
    ]
    for ch, cnt in bp02a_chs:
        for o in pick_from_ch(ch, cnt, order_by="asc" if ch == "Shopify US" else "mid"):
            app_d = date(2025, 11, 25) + timedelta(days=rng.randint(0, 5))
            add_rma(o, "在途退货", app_d.isoformat(), "未入账", "在途未入仓",
                    "NA-无需退货或未入仓", "NA", "1.00", "BP02_IN_TRANSIT",
                    "买家已寄出退货仍在海外物流在途尚未入仓")

    # --- Bucket 3b (BP-02b): 11月拒付争议仲裁申诉中 (5笔) ---
    bp02b_chs = [
        ("Mercado Libre MX", 2), ("Shopify US", 1), ("TikTok Shop US", 1), ("Amazon US", 1),
    ]
    for ch, cnt in bp02b_chs:
        for o in pick_from_ch(ch, cnt, order_by="asc" if ch == "Shopify US" else "mid"):
            app_d = date(2025, 11, 22) + timedelta(days=rng.randint(0, 7))
            add_rma(o, "拒付争议Chargeback", app_d.isoformat(), "未入账", "争议待裁决",
                    "NA-无需退货或未入仓", "仲裁申诉中", "1.00", "BP02_CHARGEBACK",
                    "支付网关Chargeback冻结资金仲裁申诉中")

    # --- Bucket 1 (DQ-02 胜诉撤诉样本): 1笔已胜诉撤诉拒付 ---
    win_o = pick_from_ch("Amazon US", 1)[0]
    add_rma(win_o, "拒付争议Chargeback", "2025-11-18", "未入账", "无需退货(仅退款)",
            "NA-无需退货或未入仓", "已胜诉撤诉", "1.00", "DQ02_WON_CB",
            "拒付争议已胜诉撤诉，资金已解冻返还")

    # --- Bucket 5 (BP-04): 16笔确认刷单中的4笔虚假退款 (TikTok US×2, TikTok UK×1, Amazon US×1) ---
    brush_rma_targets = [
        [o for o in brush_orders if o["channel"] == "TikTok Shop US"][0],
        [o for o in brush_orders if o["channel"] == "TikTok Shop US"][1],
        [o for o in brush_orders if o["channel"] == "TikTok Shop UK"][0],
        [o for o in brush_orders if o["channel"] == "Amazon US"][0],
    ]
    for o in brush_rma_targets:
        p_d = min(date.fromisoformat(o["order_paid_date"]), date(2025, 11, 22))
        app_d = p_d + timedelta(days=2)
        set_d = min(app_d + timedelta(days=2), date(2025, 11, 29))
        add_rma(o, "仅退款", app_d.isoformat(), set_d.isoformat(), "无需退货(仅退款)",
                "NA-无需退货或未入仓", "NA", "1.00", "BP04_BRUSH_REFUND",
                "测评返现订单关联仅退款")

    # 刷单风控审计日志（覆盖全部16笔确认刷单 + 2笔待复核 + 2笔中文已取消说明）
    risk_logs = []
    for o in brush_orders:
        has_ref = any(r["order_id"] == o["order_id"] for r in rmas)
        reason = "同设备指纹高频下单+达人返现标记" if "TikTok" in o["channel"] else "关联测评中介白名单账号+集中收货地址"
        risk_logs.append({
            "order_id": o["order_id"],
            "channel": o["channel"],
            "currency": o["currency"],
            "order_amt_orig": o["order_amt_orig"],
            "brush_audit_status": o["brush_audit_status"],
            "risk_reason": reason,
            "has_fake_refund": "是" if has_ref else "否",
            "fin_action": "分母与分子同步剔除" if has_ref else "从有效GMV分母剔除",
        })
    for o in orders:
        if o["brush_audit_status"] == "待复核":
            risk_logs.append({
                "order_id": o["order_id"],
                "channel": o["channel"],
                "currency": o["currency"],
                "order_amt_orig": o["order_amt_orig"],
                "brush_audit_status": o["brush_audit_status"],
                "risk_reason": "疑似跨店复购大单，尚待渠道核实收货证明",
                "has_fake_refund": "否",
                "fin_action": "暂保留正常口径(待下月终审)",
            })

    return rmas, risk_logs


def build_excel_helper(ws, title_text, note_text, headers, rows, widths, num_fmts=None):
    ncol = len(headers)
    ws.cell(row=1, column=1, value=title_text).font = TITLE_FONT
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=ncol)
    start_row = 2
    if note_text:
        ws.cell(row=2, column=1, value=note_text).font = NOTE_FONT
        ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=ncol)
        start_row = 3
    for c_idx, h in enumerate(headers, 1):
        cell = ws.cell(row=start_row, column=c_idx, value=h)
        cell.border = BORDER
    style_header(ws, start_row, ncol)
    for r_offset, row_vals in enumerate(rows, 1):
        rr = start_row + r_offset
        is_total = bool(row_vals and str(row_vals[0]) in ("合计", "汇总", "总计", "财务结算口径（目标）", "运营BI导出（起点）"))
        for c_idx, val in enumerate(row_vals, 1):
            cell = ws.cell(row=rr, column=c_idx, value=val)
            cell.border = BORDER
            cell.alignment = WRAP
            if is_total:
                cell.font = HDR_FONT
                cell.fill = TOTAL_FILL
            if num_fmts and c_idx in num_fmts and isinstance(val, (int, float)):
                cell.number_format = num_fmts[c_idx]
    autowidth(ws, widths)
    ws.freeze_panes = f"A{start_row + 1}"


def main():
    orders = make_orders()
    rmas, risk_logs = make_rmas(orders)
    order_map = {o["order_id"]: o for o in orders}

    # 为每个订单与售后单预先用统一公式计算原币->USD（不写入贴源表以保证贴源真实性，供核算引擎与交付物核对）
    for o in orders:
        o["amt_usd"] = to_usd(o["order_amt_orig"], o["currency"])
    for r in rmas:
        r["refund_usd"] = to_usd(r["refund_amt_orig"], r["currency"])
        s_rate, l_rate, _ = SALVAGE_RATES[r["qc_grade"]]
        r["salvage_usd"] = r2(r["refund_usd"] * s_rate)
        r["net_loss_usd"] = r["refund_usd"] - r["salvage_usd"]
        r["is_brush"] = 1 if order_map[r["order_id"]]["brush_audit_status"] == "确认刷单" else 0

    # ============ 1. 严格按口径规则从贴源表复算 BI导出 / BI清洗 / 财务结算 ============
    # 确认 DQ-02 目标单号
    dup_rma_id = "RMA-2025-001"
    won_cb_id = [r["rma_id"] for r in rmas if r["bucket_tag"] == "DQ02_WON_CB"][0]
    assert order_map[[r for r in rmas if r["rma_id"] == dup_rma_id][0]["order_id"]]["channel"] == "Shopify US"

    ch_stats = {}
    for ch in CH_NAMES:
        ch_orders_nov = [o for o in orders if o["channel"] == ch and o["order_paid_month"] == "2025-11"]
        ch_rmas = [r for r in rmas if r["channel"] == ch]

        # --- 分母 GMV ---
        # BI 导出 GMV：仅过滤英文 'CANCELLED'，未剔除中文 '已取消'(DQ-01) 与确认刷单(BP-04)
        bi_exp_gmv_orders = [o for o in ch_orders_nov if o["order_status"] != "CANCELLED"]
        dq01_orders = [o for o in ch_orders_nov if o["order_status"] == "已取消"]
        bi_clean_gmv_orders = [o for o in ch_orders_nov if o["order_status"] not in ("CANCELLED", "已取消")]
        bp04_gmv_orders = [o for o in bi_clean_gmv_orders if o["brush_audit_status"] == "确认刷单"]
        fin_gmv_orders = [o for o in bi_clean_gmv_orders if o["brush_audit_status"] != "确认刷单"]

        bi_exp_gmv = sum((o["amt_usd"] for o in bi_exp_gmv_orders), Decimal("0.00"))
        dq01_gmv = sum((o["amt_usd"] for o in dq01_orders), Decimal("0.00"))
        bi_clean_gmv = sum((o["amt_usd"] for o in bi_clean_gmv_orders), Decimal("0.00"))
        bp04_gmv = sum((o["amt_usd"] for o in bp04_gmv_orders), Decimal("0.00"))
        fin_gmv = sum((o["amt_usd"] for o in fin_gmv_orders), Decimal("0.00"))
        assert bi_exp_gmv - dq01_gmv == bi_clean_gmv
        assert bi_clean_gmv - bp04_gmv == fin_gmv

        # --- 分子 售后净额 ---
        # Clean BI 售后清单：
        #   order_paid_month == '2025-11' 且 apply_date <= '2025-12-05'
        #   且 ((as_type in ('退货退款','仅退款') and logistics_status in ('已入仓质检','无需退货(仅退款)'))
        #       or (as_type == '拒付争议Chargeback' and dispute_status == '已判败诉'))
        #   金额取 net_loss_usd（对已入仓退货扣减二次销售可回收残值）
        clean_bi_rmas = [
            r for r in ch_rmas
            if r["order_paid_month"] == "2025-11"
            and r["apply_date"] <= "2025-12-05"
            and (
                (r["as_type"] in ("退货退款", "仅退款") and r["logistics_status"] in ("已入仓质检", "无需退货(仅退款)"))
                or (r["as_type"] == "拒付争议Chargeback" and r["dispute_status"] == "已判败诉")
            )
        ]
        # DQ-02 缺陷加回：重复计数 dup_rma_id + 漏过滤 won_cb_id
        dq02_dup_rmas = [r for r in clean_bi_rmas if r["rma_id"] == dup_rma_id]
        dq02_won_rmas = [r for r in ch_rmas if r["rma_id"] == won_cb_id]

        bi_clean_gross = sum((r["refund_usd"] for r in clean_bi_rmas), Decimal("0.00"))
        bi_clean_salvage = sum((r["salvage_usd"] for r in clean_bi_rmas), Decimal("0.00"))
        bi_clean_net = sum((r["net_loss_usd"] for r in clean_bi_rmas), Decimal("0.00"))
        assert bi_clean_gross - bi_clean_salvage == bi_clean_net

        dq02_dup_amt = sum((r["net_loss_usd"] for r in dq02_dup_rmas), Decimal("0.00"))
        dq02_won_amt = sum((r["refund_usd"] for r in dq02_won_rmas), Decimal("0.00"))
        dq02_total = dq02_dup_amt + dq02_won_amt

        bi_exp_gross = bi_clean_gross + dq02_total
        bi_exp_salvage = bi_clean_salvage
        bi_exp_net = bi_clean_net + dq02_total

        # 财务口径 售后清单：
        #   剔除确认刷单订单关联售后(is_brush==0) 且剔除已胜诉撤诉(dispute_status != '已胜诉撤诉')
        #   且 (settled_date in [2025-11-01, 2025-11-30]
        #       or logistics_status == '在途未入仓'
        #       or dispute_status == '仲裁申诉中')
        #   金额取全额 refund_usd（不扣减二次销售回收残值）
        fin_rmas = [
            r for r in ch_rmas
            if r["is_brush"] == 0
            and r["dispute_status"] != "已胜诉撤诉"
            and (
                ("2025-11-01" <= r["settled_date"] <= "2025-11-30")
                or r["logistics_status"] == "在途未入仓"
                or r["dispute_status"] == "仲裁申诉中"
            )
        ]
        fin_net = sum((r["refund_usd"] for r in fin_rmas), Decimal("0.00"))

        # --- 四大断点精确分解 (均定义方向为：财务 - Clean BI) ---
        bp01_oct_in_nov = sum((r["refund_usd"] for r in ch_rmas if r["bucket_tag"] == "BP01_TIMING_OCT_IN_NOV"), Decimal("0.00"))
        bp01_nov_in_dec = sum((r["refund_usd"] for r in ch_rmas if r["bucket_tag"] == "BP01_TIMING_NOV_IN_DEC"), Decimal("0.00"))
        bp01_net = bp01_oct_in_nov - bp01_nov_in_dec

        bp02_transit = sum((r["refund_usd"] for r in ch_rmas if r["bucket_tag"] == "BP02_IN_TRANSIT"), Decimal("0.00"))
        bp02_cb = sum((r["refund_usd"] for r in ch_rmas if r["bucket_tag"] == "BP02_CHARGEBACK"), Decimal("0.00"))
        bp02_net = bp02_transit + bp02_cb

        bp03_salvage = sum((r["salvage_usd"] for r in ch_rmas if r["bucket_tag"] == "BP03_RESALE"), Decimal("0.00"))
        assert bp03_salvage == bi_clean_salvage

        bp04_brush_ref = sum((r["refund_usd"] for r in ch_rmas if r["bucket_tag"] == "BP04_BRUSH_REFUND"), Decimal("0.00"))
        bp04_net = -bp04_brush_ref

        # 断言 0 残差闭合！
        assert bi_clean_net + bp01_net + bp02_net + bp03_salvage + bp04_net == fin_net, (
            f"Mismatch on {ch}: {bi_clean_net} + {bp01_net} + {bp02_net} + {bp03_salvage} + {bp04_net} != {fin_net}"
        )
        assert bi_exp_net - dq02_total + bp01_net + bp02_net + bp03_salvage + bp04_net == fin_net

        ch_stats[ch] = {
            "currency": CH_CURR[ch],
            "bi_exp_orders": len(bi_exp_gmv_orders),
            "bi_clean_orders": len(bi_clean_gmv_orders),
            "fin_orders": len(fin_gmv_orders),
            "dq01_cnt": len(dq01_orders),
            "bp04_order_cnt": len(bp04_gmv_orders),
            "bi_exp_gmv": bi_exp_gmv,
            "dq01_gmv": dq01_gmv,
            "bi_clean_gmv": bi_clean_gmv,
            "bp04_gmv": bp04_gmv,
            "fin_gmv": fin_gmv,
            "bi_exp_gross": bi_exp_gross,
            "bi_exp_salvage": bi_exp_salvage,
            "bi_exp_net": bi_exp_net,
            "dq02_dup_amt": dq02_dup_amt,
            "dq02_won_amt": dq02_won_amt,
            "dq02_total": dq02_total,
            "bi_clean_gross": bi_clean_gross,
            "bi_clean_salvage": bi_clean_salvage,
            "bi_clean_net": bi_clean_net,
            "bp01_oct_in_nov": bp01_oct_in_nov,
            "bp01_nov_in_dec": bp01_nov_in_dec,
            "bp01_net": bp01_net,
            "bp02_transit": bp02_transit,
            "bp02_cb": bp02_cb,
            "bp02_net": bp02_net,
            "bp03_salvage": bp03_salvage,
            "bp04_brush_ref": bp04_brush_ref,
            "bp04_net": bp04_net,
            "fin_net": fin_net,
            "fin_settled_rmas": len([r for r in fin_rmas if "2025-11-01" <= r["settled_date"] <= "2025-11-30"]),
            "fin_provision_rmas": len([r for r in fin_rmas if r["logistics_status"] == "在途未入仓" or r["dispute_status"] == "仲裁申诉中"]),
        }

    # 全渠道汇总
    def sum_field(k):
        return sum((ch_stats[ch][k] for ch in CH_NAMES), Decimal("0.00")) if isinstance(ch_stats[CH_NAMES[0]][k], Decimal) else sum(ch_stats[ch][k] for ch in CH_NAMES)

    T = {k: sum_field(k) for k in ch_stats[CH_NAMES[0]] if k != "currency"}
    assert T["bi_exp_gmv"] - T["dq01_gmv"] == T["bi_clean_gmv"]
    assert T["bi_clean_gmv"] - T["bp04_gmv"] == T["fin_gmv"]
    assert T["bi_exp_net"] - T["dq02_total"] == T["bi_clean_net"]
    assert T["bi_clean_net"] + T["bp01_net"] + T["bp02_net"] + T["bp03_salvage"] + T["bp04_net"] == T["fin_net"]

    # 计算净退货率与逐步瀑布分解 (精确到 0.0001 即 0.01% = 1bp，展示百分比)
    def rate(num, den):
        return (num / den) if den else Decimal("0")

    r_bi_exp = rate(T["bi_exp_net"], T["bi_exp_gmv"])
    r_bi_clean = rate(T["bi_clean_net"], T["bi_clean_gmv"])
    r_after_bp01 = rate(T["bi_clean_net"] + T["bp01_net"], T["bi_clean_gmv"])
    r_after_bp02 = rate(T["bi_clean_net"] + T["bp01_net"] + T["bp02_net"], T["bi_clean_gmv"])
    r_after_bp03 = rate(T["bi_clean_net"] + T["bp01_net"] + T["bp02_net"] + T["bp03_salvage"], T["bi_clean_gmv"])
    r_fin = rate(T["fin_net"], T["fin_gmv"])
    # 拆细 BP-04 分子 vs 分母对净退货率贡献
    r_after_bp04_num = rate(T["fin_net"], T["bi_clean_gmv"])

    wf_steps = [
        ("运营BI导出（起点）", T["bi_exp_net"], T["bi_exp_gmv"], r_bi_exp, Decimal("0")),
        ("DQ修复（DQ-01/DQ-02）", -T["dq02_total"], -T["dq01_gmv"], r_bi_clean, r_bi_clean - r_bi_exp),
        ("BP-01 退款时点差", T["bp01_net"], Decimal("0.00"), r_after_bp01, r_after_bp01 - r_bi_clean),
        ("BP-02 在途退货与拒付争议", T["bp02_net"], Decimal("0.00"), r_after_bp02, r_after_bp02 - r_after_bp01),
        ("BP-03 二次销售折损扣减还原", T["bp03_salvage"], Decimal("0.00"), r_after_bp03, r_after_bp03 - r_after_bp02),
        ("BP-04 刷单双剔除（分子+分母）", T["bp04_net"], -T["bp04_gmv"], r_fin, r_fin - r_after_bp03),
        ("财务结算口径（目标）", T["fin_net"], T["fin_gmv"], r_fin, r_fin - r_bi_exp),
    ]
    assert sum(x[4] for x in wf_steps[1:-1]) == r_fin - r_bi_exp

    # ============ 2. 写附件01：贴源层订单与售后明细.xlsx ============
    wb1 = openpyxl.Workbook()
    ws1 = wb1.active
    ws1.title = "ods_cb_order_detail"
    build_excel_helper(
        ws1,
        "附件01 · Sheet1 贴源层跨境订单明细 (ods_cb_order_detail, 共320笔: 2025-10尾单20笔 + 2025-11黑五网一300笔)",
        "贴源层保留原始币种与未过滤状态；汇率按附件04折算（USD/CNY=7.10、EUR/CNY=7.80、MXN/CNY=0.41）。",
        ["订单号", "渠道站点", "SKU编码", "商品名称", "一级类目", "购买件数", "原币币种", "订单实付原币金额",
         "付款日期", "付款月份", "订单状态", "风控刷单标记", "风控终审状态", "订单备注"],
        [[o["order_id"], o["channel"], o["sku"], o["sku_name"], o["category"], o["qty"], o["currency"],
          float(o["order_amt_orig"]), o["order_paid_date"], o["order_paid_month"], o["order_status"],
          o["is_brush_flag"], o["brush_audit_status"], o["order_note"]] for o in orders],
        [18, 18, 12, 22, 10, 10, 10, 18, 13, 11, 13, 13, 14, 34],
        num_fmts={8: "#,##0.00"},
    )

    ws1b = wb1.create_sheet("ods_cb_after_sales_rma")
    build_excel_helper(
        ws1b,
        f"附件01 · Sheet2 贴源层售后退货/退款/拒付流水 (ods_cb_after_sales_rma, 共{len(rmas)}条)",
        "含退货退款、仅退款、在途退货与Chargeback拒付；入仓质检分级及退货折损率见附件04。",
        ["售后单号", "关联订单号", "渠道站点", "SKU编码", "原币币种", "订单付款月份", "售后类型",
         "申请日期", "财务退款结算入账日", "退款/争议原币金额", "退货件数", "物流与入仓状态", "入仓质检等级", "拒付裁决状态", "售后备注"],
        [[r["rma_id"], r["order_id"], r["channel"], r["sku"], r["currency"], r["order_paid_month"],
          r["as_type"], r["apply_date"], r["settled_date"], float(r["refund_amt_orig"]), r["return_qty"],
          r["logistics_status"], r["qc_grade"], r["dispute_status"], r["rma_note"]] for r in rmas],
        [15, 18, 18, 12, 10, 13, 20, 13, 18, 18, 10, 18, 20, 15, 38],
        num_fmts={10: "#,##0.00"},
    )

    ws1c = wb1.create_sheet("ods_cb_risk_brush_log")
    build_excel_helper(
        ws1c,
        f"附件01 · Sheet3 风控刷单审计日志 (ods_cb_risk_brush_log, 共{len(risk_logs)}条)",
        "风控部对 is_brush_flag=1 订单的终审台账；财务仅剔除 brush_audit_status='确认刷单' 的单据。",
        ["订单号", "渠道站点", "原币币种", "订单原币金额", "风控终审状态", "判定依据", "是否伴随虚假退款", "财务处置动作"],
        [[x["order_id"], x["channel"], x["currency"], float(x["order_amt_orig"]),
          x["brush_audit_status"], x["risk_reason"], x["has_fake_refund"], x["fin_action"]] for x in risk_logs],
        [18, 18, 10, 16, 15, 36, 16, 24],
        num_fmts={4: "#,##0.00"},
    )
    wb1.save(os.path.join(ATT, "附件01_贴源层订单与售后明细.xlsx"))

    # ============ 3. 写附件02：数仓ETL加工链路与表血缘清单.xlsx ============
    wb2 = openpyxl.Workbook()
    ws2 = wb2.active
    ws2.title = "数仓分层与表清单"
    layers = [
        ["L0 贴源层(ODS)", "ods_cb_order_detail", "订单中台/各渠道API", "order_id", "T+1 日全量快照", "双边共源", "原始订单主表(含2025-10/11与未过滤取消/刷单)"],
        ["L0 贴源层(ODS)", "ods_cb_after_sales_rma", "售后工单/支付网关CB", "rma_id", "T+1 日增量合并", "双边共源", "售后退货/仅退款/在途退货/拒付流水"],
        ["L0 贴源层(ODS)", "ods_cb_risk_brush_log", "风控审计平台", "order_id", "周终审/月关账冻结", "仅财务侧接入", "刷单终审日志（确认刷单/待复核），BI未接入该维表"],
        ["L0 参数维表", "dim_cb_fx_salvage_param", "财务主数据", "currency / qc_grade", "月度锁定", "部分差异引用", "汇率7.10/7.80/0.41一致；二次销售残值率仅BI扣减"],
        ["L1 明细层(DWD)", "dwd_ops_order_d", "ODS订单清洗", "order_id", "T+1 日批", "运营BI链路", "尝试过滤已取消单(SQL枚举仅写英文CANCELLED，漏中文'已取消')"],
        ["L1 明细层(DWD)", "dwd_ops_rma_d", "ODS售后清洗", "rma_id", "T+1 日批", "运营BI链路", "筛选order_paid_month=2025-11且已入仓/已退款/败诉；漏滤已胜诉撤诉"],
        ["L1 明细层(DWD)", "dwd_fin_settlement_d", "ODS订单+风控终审", "order_id", "月结关账冻结", "财务链路", "剔除全部已取消(中英文)及确认刷单(BP-04)；仅留2025-11订单"],
        ["L1 明细层(DWD)", "dwd_fin_rma_recon_d", "ODS售后+风控终审", "rma_id", "月结关账冻结", "财务链路", "按settled_date∈2025-11+在途+仲裁拒付归集；剔除刷单退款与胜诉撤诉"],
        ["L2 汇总层(DWS)", "dws_ops_channel_return_m", "dwd_ops_order_d+rma_d", "channel+month", "T+1/12-06快照", "运营BI链路", "关联物流包裹维表时未按rma_id去重导致多包裹单重复；扣减二次销售回收"],
        ["L2 汇总层(DWS)", "dws_fin_channel_close_m", "dwd_fin_settlement_d+rma_recon_d", "channel+month", "月结关账冻结", "财务链路", "按渠道汇总净GMV、全额退款+在途/拒付备抵，不预扣二次销售残值"],
        ["L3 应用层(ADS/RPT)", "ads_ops_return_dash", "dws_ops_channel_return_m", "channel", "管理看板日刷", "运营BI看板", "对外发布《黑五网一运营退货看板》(附件03 Sheet1)"],
        ["L3 应用层(ADS/RPT)", "fin_monthly_close_202511", "dws_fin_channel_close_m", "channel", "月度关账锁定", "财务结算月报", "对外发布《2025-11财务结算月报》(附件03 Sheet2)"],
    ]
    build_excel_helper(
        ws2,
        "附件02 · Sheet1 跨境指标数仓分层与表清单 (ODS → DWD → DWS → ADS/FIN)",
        "梳理订单与售后从贴源层到运营BI看板及财务结算月报的全部物理表依赖关系。",
        ["数仓层级", "表名", "上游来源", "主键粒度", "更新机制", "链路归属", "加工逻辑与关键特征说明"],
        layers,
        [18, 26, 22, 18, 16, 15, 52],
    )

    ws2b = wb2.create_sheet("字段级血缘映射")
    lineage_fields = [
        ["有效GMV_BI", "ods_cb_order_detail.order_amt_orig", "dwd_ops_order_d.amt_usd", "ads_ops_return_dash.bi_valid_gmv_usd",
         "WHERE order_paid_month='2025-11' AND order_status NOT IN ('CANCELLED','VOID')；按汇率折USD", "运营BI链路", "DQ-01 / BP-04(未剔刷单)"],
        ["有效GMV_FIN", "ods_cb_order_detail.order_amt_orig + ods_cb_risk_brush_log", "dwd_fin_settlement_d.amt_usd", "fin_monthly_close_202511.fin_valid_gmv_usd",
         "WHERE order_paid_month='2025-11' AND order_status NOT IN ('CANCELLED','已取消') AND brush_audit_status!='确认刷单'", "财务结算链路", "基准无缺陷(剔取消与确认刷单)"],
        ["售后净额_BI", "ods_cb_after_sales_rma.refund_amt_orig, qc_grade", "dws_ops_channel_return_m.net_loss_usd", "ads_ops_return_dash.bi_net_after_sales_usd",
         "order_paid_month='2025-11' AND apply_date<='2025-12-05'；退货/仅退款需已入仓或无需退货；乘(1-残值回收率)；JOIN物流表缺DISTINCT", "运营BI链路", "DQ-02 / BP-01 / BP-02 / BP-03 / BP-04"],
        ["售后净额_FIN", "ods_cb_after_sales_rma.refund_amt_orig + logistics_status + dispute_status", "dws_fin_channel_close_m.fin_net_loss_usd", "fin_monthly_close_202511.fin_net_after_sales_usd",
         "剔除确认刷单关联售后与已胜诉撤诉；取settled_date∈2025-11全额退款 + 在途未入仓 + 仲裁申诉中Chargeback，100%全额计提", "财务结算链路", "BP-01 / BP-02 / BP-03 / BP-04"],
        ["入账时间窗", "ods_cb_after_sales_rma.apply_date / settled_date", "dwd_ops_rma_d vs dwd_fin_rma_recon_d", "时间过滤谓词",
         "BI用订单付款月2025-11+apply_date<=12-05；财务用settled_date∈[2025-11-01,2025-11-30]", "双边分叉", "BP-01 退款时点差"],
        ["在途与拒付", "ods_cb_after_sales_rma.logistics_status, dispute_status", "dwd_fin_rma_recon_d.provision_flag", "fin_monthly_close_202511.provision_usd",
         "BI排除在途未入仓与仲裁申诉中(仅计已判败诉)；财务全额计提在途与仲裁备抵", "双边分叉", "BP-02 在途退货与拒付争议"],
        ["二次销售折损", "ods_cb_after_sales_rma.qc_grade + dim_cb_fx_salvage_param", "dws_ops_channel_return_m.salvage_deduct_usd", "ads_ops_return_dash.salvage_usd",
         "BI按A级扣85%/B级扣55%/C级扣0%冲减售后额；财务按谨慎性原则0扣减(全额计入)", "双边分叉", "BP-03 二次销售折损扣减"],
        ["刷单风控剔除", "ods_cb_order_detail.is_brush_flag + ods_cb_risk_brush_log.brush_audit_status", "dwd_fin_settlement_d", "fin_valid_gmv / fin_net_after_sales",
         "BI未JOIN风控终审表(保留全部刷单GMV及4笔假退款)；财务分子分母双剔除16笔确认刷单", "双边分叉", "BP-04 刷单剔除"],
        ["净退货率", "有效GMV + 售后净额", "ads_ops_return_dash / fin_monthly_close_202511", "net_return_rate",
         "净退货率 = 售后净额(USD) / 有效GMV(USD) × 100%", "双边派生", "综合受分子分母影响"],
    ]
    build_excel_helper(
        ws2b,
        "附件02 · Sheet2 指标字段级血缘映射表 (Source → Transform → Target)",
        "逐项记录指标核心字段从ODS到ADS/财务报表的加工表达式及断点映射关系。",
        ["指标域", "源表及源字段", "中间DWD/DWS字段", "目标表字段", "核心加工转换逻辑/SQL谓词", "所属链路", "关联断点编号"],
        lineage_fields,
        [14, 34, 28, 30, 56, 14, 26],
    )

    ws2c = wb2.create_sheet("BI与财务SQL口径对比")
    sql_comp = [
        ["STEP-01 订单有效GMV层",
         "-- 运营BI dwd_ops_order_d\nSELECT order_id, channel, ROUND(order_amt_orig * fx_cny / 7.10, 2) AS amt_usd\nFROM ods_cb_order_detail o\nJOIN dim_cb_fx_salvage_param p ON o.currency = p.currency\nWHERE o.order_paid_month = '2025-11'\n  AND o.order_status NOT IN ('CANCELLED', 'VOID');\n-- 注: 未过滤中文'已取消'，未JOIN风控刷单表",
         "-- 财务 dwd_fin_settlement_d\nSELECT o.order_id, o.channel, ROUND(o.order_amt_orig * fx_cny / 7.10, 2) AS amt_usd\nFROM ods_cb_order_detail o\nLEFT JOIN ods_cb_risk_brush_log r ON o.order_id = r.order_id\nJOIN dim_cb_fx_salvage_param p ON o.currency = p.currency\nWHERE o.order_paid_month = '2025-11'\n  AND o.order_status NOT IN ('CANCELLED', '已取消', 'VOID')\n  AND COALESCE(r.brush_audit_status, '正常') <> '确认刷单';",
         "1) DQ-01: BI漏过滤中文'已取消'；\n2) BP-04: BI未剔除确认刷单订单分母。"],
        ["STEP-02 售后明细过滤层",
         "-- 运营BI dwd_ops_rma_d\nSELECT r.*, ROUND(r.refund_amt_orig * fx_cny / 7.10, 2) AS refund_usd,\n  ROUND(refund_usd * p.salvage_rate, 2) AS salvage_usd,\n  refund_usd - ROUND(refund_usd * p.salvage_rate, 2) AS net_loss_usd\nFROM ods_cb_after_sales_rma r\nJOIN dim_cb_fx_salvage_param p ON r.currency = p.currency AND r.qc_grade = p.qc_grade\nWHERE r.order_paid_month = '2025-11'\n  AND r.apply_date <= '2025-12-05'\n  AND ( (r.as_type IN ('退货退款','仅退款') AND r.logistics_status IN ('已入仓质检','无需退货(仅退款)'))\n     OR (r.as_type = '拒付争议Chargeback') ); -- 未限定 dispute_status='已判败诉'",
         "-- 财务 dwd_fin_rma_recon_d\nSELECT r.*, ROUND(r.refund_amt_orig * fx_cny / 7.10, 2) AS fin_loss_usd\nFROM ods_cb_after_sales_rma r\nLEFT JOIN ods_cb_risk_brush_log b ON r.order_id = b.order_id\nJOIN dim_cb_fx_salvage_param p ON r.currency = p.currency\nWHERE COALESCE(b.brush_audit_status, '正常') <> '确认刷单'\n  AND r.dispute_status <> '已胜诉撤诉'\n  AND ( (r.settled_date BETWEEN '2025-11-01' AND '2025-11-30')\n     OR r.logistics_status = '在途未入仓'\n     OR r.dispute_status = '仲裁申诉中' );",
         "1) BI过滤Chargeback未限定'已判败诉'且误放行'已胜诉撤诉'；\n2) BP-01: 订单月vs结算月；\n3) BP-02: 在途/仲裁；\n4) BP-03: 残值扣减；\n5) BP-04: 刷单退款剔除。"],
        ["STEP-03 渠道汇总聚合层",
         "-- 运营BI dws_ops_channel_return_m\n-- 缺陷提示: LEFT JOIN dwd_parcel_track pt ON r.order_id = pt.order_id 未按 rma_id 去重\n-- 可能造成多包裹拆单的售后单重复累计！\nSELECT channel, SUM(net_loss_usd) AS bi_net_after_sales_usd\nFROM dwd_ops_rma_d r LEFT JOIN dwd_parcel_track pt ON r.order_id=pt.order_id\nWHERE r.dispute_status <> '仲裁申诉中'\nGROUP BY channel;",
         "-- 财务 dws_fin_channel_close_m\nSELECT channel,\n  SUM(fin_loss_usd) AS fin_net_after_sales_usd,\n  SUM(CASE WHEN logistics_status='在途未入仓' OR dispute_status='仲裁申诉中' THEN fin_loss_usd ELSE 0 END) AS provision_usd\nFROM (SELECT DISTINCT rma_id, * FROM dwd_fin_rma_recon_d) t\nGROUP BY channel;",
         "DQ-02b: BI在DWS关联物流包裹表未按rma_id去重，且WHERE过滤仅排除了'仲裁申诉中'而放行了'已胜诉撤诉'！"],
    ]
    build_excel_helper(
        ws2c,
        "附件02 · Sheet3 运营BI与财务结算加工SQL/ETL逻辑对比",
        "请对照附件01贴源表与附件03导出结果，逐行审计以下SQL逻辑以定位数据质量缺陷(DQ)与业务口径断点(BP)。",
        ["加工阶段", "运营BI侧 ETL SQL（含待审计逻辑）", "财务结算侧 ETL SQL（审定口径）", "差异与审计线索"],
        sql_comp,
        [20, 62, 62, 42],
    )
    wb2.save(os.path.join(ATT, "附件02_数仓ETL加工链路与表血缘清单.xlsx"))

    # ============ 4. 写附件03：BI看板导出与财务结算月报.xlsx ============
    wb3 = openpyxl.Workbook()
    ws3a = wb3.active
    ws3a.title = "ads_ops_return_dash"
    bi_rows = []
    for ch in CH_NAMES:
        s = ch_stats[ch]
        r_bi = f2(rate(s["bi_exp_net"], s["bi_exp_gmv"]) * 100)
        bi_rows.append([
            ch, s["currency"], s["bi_exp_orders"],
            f2(s["bi_exp_gmv"]), f2(s["bi_exp_gross"]), f2(s["bi_exp_salvage"]),
            f2(s["bi_exp_net"]), f2(s["bi_exp_net"] * USD_CNY), round(r_bi, 2),
        ])
    bi_rows.append([
        "合计", "USD主口径", T["bi_exp_orders"],
        f2(T["bi_exp_gmv"]), f2(T["bi_exp_gross"]), f2(T["bi_exp_salvage"]),
        f2(T["bi_exp_net"]), f2(T["bi_exp_net"] * USD_CNY), round(float(r_bi_exp * 100), 2),
    ])
    build_excel_helper(
        ws3a,
        "附件03 · Sheet1 运营BI看板导出 (ads_ops_return_dash, 快照2025-12-06)",
        "口径说明(BI-OPS-V2.4)：取2025-11付款订单(不含已取消)，按order_paid_month归集截至12-05售后，扣除二次销售残值回收，按USD主口径及7.10折CNY展示。",
        ["渠道站点", "原币币种", "看板订单数", "看板有效GMV(USD)", "毛退货退款额(USD)", "二次销售回收扣减(USD)",
         "BI售后净额(USD)", "BI售后净额(CNY)", "BI净退货率(%)"],
        bi_rows,
        [18, 12, 12, 18, 18, 22, 18, 18, 16],
        num_fmts={4: "#,##0.00", 5: "#,##0.00", 6: "#,##0.00", 7: "#,##0.00", 8: "#,##0.00", 9: "0.00"},
    )

    ws3b = wb3.create_sheet("fin_monthly_close_202511")
    fin_rows = []
    for ch in CH_NAMES:
        s = ch_stats[ch]
        r_f = f2(rate(s["fin_net"], s["fin_gmv"]) * 100)
        settled_usd = s["fin_net"] - s["bp02_net"]
        prov_usd = s["bp02_net"]
        fin_rows.append([
            ch, s["currency"], s["fin_orders"],
            f2(s["fin_gmv"]), f2(settled_usd), f2(prov_usd),
            f2(s["fin_net"]), f2(s["fin_net"] * USD_CNY), round(r_f, 2),
        ])
    fin_settled_all = T["fin_net"] - T["bp02_net"]
    fin_rows.append([
        "合计", "USD主口径", T["fin_orders"],
        f2(T["fin_gmv"]), f2(fin_settled_all), f2(T["bp02_net"]),
        f2(T["fin_net"]), f2(T["fin_net"] * USD_CNY), round(float(r_fin * 100), 2),
    ])
    build_excel_helper(
        ws3b,
        "附件03 · Sheet2 财务结算月报 (fin_monthly_close_202511, 关账基准2025-11-30)",
        "口径说明(FIN-CLOSE-2025.11)：剔除全部已取消及确认刷单；售后按11月实结退款+在途退货与仲裁拒付备抵全额确认，不预扣二次销售残值。",
        ["渠道站点", "原币币种", "财务有效订单数", "财务有效GMV(USD)", "11月实结退款(USD)", "在途与拒付备抵(USD)",
         "财务售后净额(USD)", "财务售后净额(CNY)", "财务净退货率(%)"],
        fin_rows,
        [18, 12, 14, 18, 18, 20, 18, 18, 16],
        num_fmts={4: "#,##0.00", 5: "#,##0.00", 6: "#,##0.00", 7: "#,##0.00", 8: "#,##0.00", 9: "0.00"},
    )

    ws3c = wb3.create_sheet("表间差异初览")
    diff_rows = []
    for ch in CH_NAMES:
        s = ch_stats[ch]
        r_b = rate(s["bi_exp_net"], s["bi_exp_gmv"]) * 100
        r_f = rate(s["fin_net"], s["fin_gmv"]) * 100
        diff_rows.append([
            ch,
            f2(s["bi_exp_gmv"]), f2(s["fin_gmv"]), f2(s["fin_gmv"] - s["bi_exp_gmv"]),
            f2(s["bi_exp_net"]), f2(s["fin_net"]), f2(s["fin_net"] - s["bi_exp_net"]),
            round(float(r_b), 2), round(float(r_f), 2), round(float(r_f - r_b), 2),
        ])
    diff_rows.append([
        "合计",
        f2(T["bi_exp_gmv"]), f2(T["fin_gmv"]), f2(T["fin_gmv"] - T["bi_exp_gmv"]),
        f2(T["bi_exp_net"]), f2(T["fin_net"]), f2(T["fin_net"] - T["bi_exp_net"]),
        round(float(r_bi_exp * 100), 2), round(float(r_fin * 100), 2), round(float((r_fin - r_bi_exp) * 100), 2),
    ])
    build_excel_helper(
        ws3c,
        "附件03 · Sheet3 BI看板导出 vs 财务月报差异初览（待血缘拆解）",
        "差异方向均定义为「财务结算值 − BI导出值」；具体差异根因须结合附件01/02/04/05复算拆解。",
        ["渠道站点", "BI有效GMV", "财务有效GMV", "GMV差异(财-BI)", "BI售后净额", "财务售后净额", "售后净额差异(财-BI)",
         "BI净退货率(%)", "财务净退货率(%)", "净退货率差(pp)"],
        diff_rows,
        [18, 15, 15, 16, 15, 15, 18, 15, 15, 15],
        num_fmts={2: "#,##0.00", 3: "#,##0.00", 4: "#,##0.00", 5: "#,##0.00", 6: "#,##0.00", 7: "#,##0.00", 8: "0.00", 9: "0.00", 10: "+0.00;-0.00;0.00"},
    )
    wb3.save(os.path.join(ATT, "附件03_BI看板导出与财务结算月报.xlsx"))

    # ============ 5. 写附件04：汇率与二次销售折损参数表.xlsx ============
    wb4 = openpyxl.Workbook()
    ws4a = wb4.active
    ws4a.title = "汇率基准参数"
    fx_rows = [
        ["USD", "美元", 7.10, 1.000000, "主报表口径；USD/CNY=7.10"],
        ["EUR", "欧元", 7.80, round(7.80 / 7.10, 6), "USD折算公式：ROUND_HALF_UP(EUR金额 × 7.80 ÷ 7.10, 2)"],
        ["MXN", "墨西哥比索", 0.41, round(0.41 / 7.10, 6), "USD折算公式：ROUND_HALF_UP(MXN金额 × 0.41 ÷ 7.10, 2)"],
    ]
    build_excel_helper(
        ws4a,
        "附件04 · Sheet1 2025年11月跨境全渠道统一汇率基准表",
        "双边（财务结算与运营BI）均使用下表月度固定结算基准汇率，逐单折USD并保留2位小数（ROUND_HALF_UP），避免汇率源本身引入额外干扰。",
        ["币种代码", "币种名称", "对CNY基准汇率", "折合USD系数(参考)", "逐单折算与舍入规则"],
        fx_rows,
        [12, 14, 16, 18, 56],
        num_fmts={3: "0.00", 4: "0.000000"},
    )

    ws4b = wb4.create_sheet("二次销售折损率表")
    salv_rows = [
        [k, float(v[0] * 100), float(v[1] * 100), v[2], "BI扣减残值=ROUND_HALF_UP(退款USD×残值率,2)，保留净折损=退款USD−残值；财务100%确认不预扣"]
        for k, v in SALVAGE_RATES.items()
    ]
    build_excel_helper(
        ws4b,
        "附件04 · Sheet2 退货入仓质检二次销售折损与残值回收参数",
        "适用于已入仓质检退货（logistics_status='已入仓质检'）；仅退款/在途/拒付无实物入库残值。",
        ["质检等级(qc_grade)", "可回收残值率(%)", "二次销售折损率(%)", "业务判定标准", "财务vsBI口径处理差异"],
        salv_rows,
        [24, 16, 18, 48, 48],
        num_fmts={2: "0.0", 3: "0.0"},
    )

    ws4c = wb4.create_sheet("渠道结算与拒付规则")
    ch_rule_rows = [
        [c[0], c[1], c[2], c[3], c[4],
         "跨境平台USD直接结算" if c[3] == "USD" else f"原币{c[3]}按{FX_TO_CNY[c[3]]}/7.10折USD",
         "T+7~14海外仓入库质检" if "EU" in c[0] or "MX" in c[0] else "T+3~7本地仓质检"]
        for c in CHANNELS
    ]
    build_excel_helper(
        ws4c,
        "附件04 · Sheet3 跨境全渠道站点映射与结算特征",
        "TikTok Shop UK 跨境店由平台端直接以 USD 跨境结算，全渠道仅涉及 USD/EUR/MXN 三种原币。",
        ["渠道站点", "渠道类型", "区域", "结算币种", "系统代码", "汇兑口径说明", "退货入仓物流时效特征"],
        ch_rule_rows,
        [18, 12, 20, 10, 12, 34, 28],
    )
    wb4.save(os.path.join(ATT, "附件04_汇率与二次销售折损参数表.xlsx"))

    # ============ 6. 写附件05：对账规则与任务验收标准.xlsx ============
    wb5 = openpyxl.Workbook()
    ws5a = wb5.active
    ws5a.title = "对账规则R01_R08"
    rules = [
        ["R-01", "周期与汇率舍入基准",
         "主对账周期为2025年11月黑五网一结算月（2025-11-01~11-30下单，关账基准快照2025-12-05 24:00）；所有原币金额均按附件04基准汇率（USD/CNY=7.10、EUR/CNY=7.80、MXN/CNY=0.41）逐单执行 ROUND_HALF_UP(原币×对CNY汇率÷7.10, 2) 折算为 USD，汇总后再按 ×7.10 呈现 CNY 辅助口径。"],
        ["R-02", "双口径指标定义",
         "1) 净退货率 = 售后净额(USD) ÷ 有效GMV(USD) × 100%；\n2) 运营BI口径(BI-OPS-V2.4)：以order_paid_month='2025-11'有效订单为分母(含待复核/误留已取消与刷单)；分子取2025-11订单截至12-05申请且已入仓/无需退货的退货退款、仅退款及已判败诉拒付(其中已入仓退货仅计折损额=退款×(1-残值率))；\n3) 财务结算口径(FIN-CLOSE-2025.11)：分母严格剔除中英文已取消及确认刷单(待复核暂留)；分子剔除确认刷单退款与已胜诉撤诉拒付，取2025-11实结退款 + 在途未入仓退货备抵 + 仲裁申诉中拒付备抵，全额100%计入不预扣二次销售残值。"],
        ["R-03", "BP-01 退款时点差",
         "界定双边因「订单付款月归集 vs 财务结算入账月归集」造成的时间差：BP-01a = 2025-10订单但在2025-11-01~30完成财务退款入账的金额（财务多计，方向+）；BP-01b = 2025-11黑五网一订单但推迟至2025-12-01~05才完成财务退款入账的金额（BI多计，方向-）。净影响 BP-01 = BP-01a − BP-01b。"],
        ["R-04", "BP-02 在途退货与拒付争议",
         "界定尚未完结入仓或仲裁中的潜在售后损失：BP-02a = 截至关账日物流处于'在途未入仓'且settled_date='未入账'的在途退货；BP-02b = dispute_status='仲裁申诉中'的Chargeback拒付争议单。BI看板排除此两类，财务按谨慎性全额计提备抵（方向+）。已胜诉撤诉(0损失)不计入BP-02。"],
        ["R-05", "BP-03 二次销售折损扣减",
         "针对2025-11正常订单已入仓质检且当月结算的退货退款：运营BI扣减二次销售可回收残值（A-可原价二次销售回收85%/留15%折损；B-微瑕7折清仓回收55%/留45%折损；C-破损报废回收0%/留100%折损），先算残值=ROUND_HALF_UP(退款USD×残值率,2)，再得净折损=退款USD−残值；财务不预扣残值、100%计入售后净额。差额 BP-03 = ΣBI扣减的残值回收额（方向+）。"],
        ["R-06", "BP-04 刷单剔除",
         "依据附件01 Sheet3风控终审台账，财务对 brush_audit_status='确认刷单' 的订单从有效GMV分母全额剔除，并将关联的虚假退款从售后净额分子同步剔除（方向-）；brush_audit_status='待复核' 的订单尚无终审结论，双边均暂保留以防提前误杀。BI因未关联风控表而未剔除。"],
        ["R-07", "数仓ETL数据质量缺陷(DQ)",
         "须将附件03 BI导出与附件01+02代码逐表复算比对，先剥离ETL缺陷再做口径对账：DQ-01 = BI dwd_ops_order_d SQL 状态过滤枚举遗漏导致部分已取消订单泄漏进分母；DQ-02 = BI dws_ops_channel_return_m 关联多包裹表未按 rma_id 去重造成的重复计数及漏过滤已胜诉撤诉 Chargeback 造成的分子虚增。"],
        ["R-08", "差异桥闭合与瀑布分解规则",
         "方向统一为「财务结算值 − BI导出值」。要求0残差闭合：\n1) 有效GMV桥：BI导出GMV − DQ-01 − BP-04(刷单GMV) = 财务有效GMV；\n2) 售后净额桥：BI导出净额 − DQ-02 + BP-01 + BP-02 + BP-03 + BP-04(刷单退款) = 财务售后净额；\n3) 净退货率瀑布分解严格按顺序：BI导出 → DQ修复 → +BP-01 → +BP-02 → +BP-03 → +BP-04 → 财务结算，逐步率值增量(pp)之和严格等于总率差。"],
    ]
    build_excel_helper(
        ws5a,
        "附件05 · Sheet1 指标血缘对账规则与计算口径标准 (R-01~R-08)",
        "本表定义全部官方计算口径、断点边界、剔除逻辑与验收闭合公式。",
        ["规则编号", "规则名称", "权威口径与计算公式"],
        rules,
        [10, 26, 95],
    )

    ws5b = wb5.create_sheet("任务单")
    task_info = [
        ["任务背景", "2025年黑五网一大促后管理层月度复盘会上，海外运营中心BI看板与财务部11月结算月报的「净退货率」与「售后净额」出现明显分歧，需指标治理团队开展端到端血缘梳理与差异对账。"],
        ["核心目标", "①基于附件01+04复算并验证BI导出与财务月报数据，剥离DQ-01/DQ-02数据质量缺陷；②按R-03~R-06量化四大口径断点（BP-01~04）实现0残差桥接；③绘制ODS→DWD→DWS→ADS/财务端到端血缘图谱并标注断点；④输出7表可审计交付物及治理建议。"],
        ["输入清单", "附件01_贴源层订单与售后明细.xlsx；附件02_数仓ETL加工链路与表血缘清单.xlsx；附件03_BI看板导出与财务结算月报.xlsx；附件04_汇率与二次销售折损参数表.xlsx；附件05_对账规则与任务验收标准.xlsx。"],
        ["交付物名称", "黑五网一跨境指标血缘与对账报告.xlsx（7个Sheet：对账总览、差异桥与率值分解、渠道站点对账明细、端到端血缘图谱与断点、数据质量缺陷与异常单清单、二次销售折损与在途拒付明细、口径治理与系统修复建议）。"],
        ["关键约束", "USD为主口径（CNY按7.10辅助展示）；严禁虚构记录；净退货率差分解须严格按R-08顺序闭合至0.00%残差。"],
    ]
    build_excel_helper(
        ws5b,
        "附件05 · Sheet2 任务工单说明书",
        "棉朵BloomBaby 指标治理委员会 · 2025-12-06 下发",
        ["项目", "详细说明"],
        task_info,
        [16, 105],
    )

    ws5c = wb5.create_sheet("验收标准AC01_AC08")
    acs = [
        ["AC-01", "双边基数复算一致", "由附件01+04独立重算Clean BI与财务有效GMV、售后净额及净退货率，与附件03核对精准吻合"],
        ["AC-02", "DQ缺陷精准剥离", "定位DQ-01（SQL枚举漏过滤中文已取消订单）及DQ-02（多包裹关联未去重重复计数+已胜诉撤诉拒付误计），精准锁定单号并量化分子分母虚增额"],
        ["AC-03", "BP-01时点差准确", "分别量化10月尾单11月入账(BP-01a)与11月订单12月初入账(BP-01b)，计算净时点差"],
        ["AC-04", "BP-02在途与拒付准确", "全量盘点在途未入仓退货与仲裁申诉中Chargeback，与已判败诉/已胜诉撤诉严格区分"],
        ["AC-05", "BP-03二次销售折损准确", "按A级85%/B级55%/C级0%回收率逐单重算可回收残值与净折损，解释财务与BI会计原则差异"],
        ["AC-06", "BP-04刷单双剔除准确", "定位确认刷单订单分母剔除额与关联刷单退款分子剔除额，说明待复核订单不剔除边界，解释分母收缩对净退货率的推升效应"],
        ["AC-07", "血缘图谱与零残差桥接", "完整输出ODS→DWD→DWS→ADS/财务字段血缘路径与断点标注，售后净额/GMV/净退货率三重差异桥残差严格为0"],
        ["AC-08", "治理建议可执行", "针对DQ SQL缺陷、风控主数据打通、在途拒付口径及管理层主口径锁定提出可落地排期与责任方"],
    ]
    build_excel_helper(
        ws5c,
        "附件05 · Sheet3 交付物验收标准 (AC-01~AC-08)",
        None,
        ["验收项编号", "验收维度", "通过标准"],
        acs,
        [14, 24, 92],
    )
    wb5.save(os.path.join(ATT, "附件05_对账规则与任务验收标准.xlsx"))

    # ============ 7. 写交付物：黑五网一跨境指标血缘与对账报告.xlsx (7 Sheets) ============
    wbd = openpyxl.Workbook()

    # Sheet1: 对账总览
    wsd1 = wbd.active
    wsd1.title = "对账总览"
    overview_rows = [
        ["有效订单数（2025-11）", T["bi_exp_orders"], T["bi_clean_orders"], T["fin_orders"],
         T["fin_orders"] - T["bi_exp_orders"], f"剔除DQ-01({T['dq01_cnt']}笔中文已取消) + BP-04({T['bp04_order_cnt']}笔确认刷单)"],
        ["有效GMV（USD）", f2(T["bi_exp_gmv"]), f2(T["bi_clean_gmv"]), f2(T["fin_gmv"]),
         f2(T["fin_gmv"] - T["bi_exp_gmv"]), "分母差异= -DQ-01 - BP-04刷单GMV"],
        ["有效GMV（CNY，×7.10）", f2(T["bi_exp_gmv"] * USD_CNY), f2(T["bi_clean_gmv"] * USD_CNY), f2(T["fin_gmv"] * USD_CNY),
         f2((T["fin_gmv"] - T["bi_exp_gmv"]) * USD_CNY), "按USD/CNY=7.10折算"],
        ["售后净额（USD）", f2(T["bi_exp_net"]), f2(T["bi_clean_net"]), f2(T["fin_net"]),
         f2(T["fin_net"] - T["bi_exp_net"]), "分子差异= -DQ-02 + BP-01 + BP-02 + BP-03 + BP-04刷单退款"],
        ["售后净额（CNY，×7.10）", f2(T["bi_exp_net"] * USD_CNY), f2(T["bi_clean_net"] * USD_CNY), f2(T["fin_net"] * USD_CNY),
         f2((T["fin_net"] - T["bi_exp_net"]) * USD_CNY), "按USD/CNY=7.10折算"],
        ["净退货率（%）", round(float(r_bi_exp * 100), 2), round(float(r_bi_clean * 100), 2), round(float(r_fin * 100), 2),
         round(float((r_fin - r_bi_exp) * 100), 2), "净退货率 = 售后净额(USD) / 有效GMV(USD)；差值为百分点(pp)"],
    ]
    build_excel_helper(
        wsd1,
        "2025黑五网一跨境全渠道「净退货率与售后净额」对账总览（基准日 2025-12-06）",
        "主口径USD，辅助CNY按USD/CNY=7.10；差异方向统一为「财务结算口径 − 运营BI导出」。",
        ["核心指标", "运营BI看板导出", "运营BI清洗后(去DQ)", "财务结算月报", "总差异(财务-BI导出)", "口径与断点解释"],
        overview_rows,
        [24, 18, 20, 18, 20, 56],
        num_fmts={2: "#,##0.00", 3: "#,##0.00", 4: "#,##0.00", 5: "+#,##0.00;-#,##0.00;0.00"},
    )

    # Sheet2: 差异桥与率值分解
    wsd2 = wbd.create_sheet("差异桥与率值分解")
    bridge_rows = []
    for label, d_num, d_den, cur_r, d_r in wf_steps:
        if label == "运营BI导出（起点）":
            desc = "BI看板初始导出值(含DQ-01/DQ-02缺陷)"
        elif "DQ" in label:
            desc = f"剔除DQ-01(2笔中文已取消GMV ${f2(T['dq01_gmv'])})与DQ-02(RMA重复+胜诉撤诉 ${f2(T['dq02_total'])})"
        elif "BP-01" in label:
            desc = f"10月单11月结 +${f2(T['bp01_oct_in_nov'])} 与 11月单12月结 -${f2(T['bp01_nov_in_dec'])} 净额"
        elif "BP-02" in label:
            desc = f"在途未入仓退货9笔 +${f2(T['bp02_transit'])} 与 仲裁中拒付5笔 +${f2(T['bp02_cb'])}"
        elif "BP-03" in label:
            desc = f"还原BI扣减的A/B级二次销售可回收残值（财务100%全额确认不预扣）"
        elif "BP-04" in label:
            desc = f"双剔除16笔刷单GMV -${f2(T['bp04_gmv'])} 及4笔虚假退款 -${f2(T['bp04_brush_ref'])}（分母收缩推升退货率）"
        else:
            desc = "财务结算月报审定值（0残差完全闭合）"
        bridge_rows.append([
            label,
            f2(d_num),
            f2(d_num * USD_CNY),
            f2(d_den),
            round(float(cur_r * 100), 2),
            round(float(d_r * 100), 2),
            desc,
        ])
    build_excel_helper(
        wsd2,
        "售后净额、有效GMV与净退货率瀑布差异桥（严格按 R-08 顺序零残差闭合）",
        "前5步增量为单步变动量，末行「财务结算口径（目标）」展示终点余额与总差异；所有步长率值变动之和严格等于总率差。",
        ["桥接步骤/断点", "售后净额变动/值(USD)", "售后净额(CNY)", "有效GMV变动/值(USD)", "阶段净退货率(%)", "净退货率增量(pp)", "根因与计算依据"],
        bridge_rows,
        [28, 20, 18, 20, 16, 16, 62],
        num_fmts={2: "+#,##0.00;-#,##0.00;0.00", 3: "+#,##0.00;-#,##0.00;0.00", 4: "+#,##0.00;-#,##0.00;0.00", 5: "0.00", 6: "+0.00;-0.00;0.00"},
    )

    # Sheet3: 渠道站点对账明细
    wsd3 = wbd.create_sheet("渠道站点对账明细")
    ch_det_rows = []
    for ch in CH_NAMES:
        s = ch_stats[ch]
        r_b = rate(s["bi_exp_net"], s["bi_exp_gmv"]) * 100
        r_f = rate(s["fin_net"], s["fin_gmv"]) * 100
        ch_det_rows.append([
            ch, s["currency"],
            f2(s["bi_exp_gmv"]), f2(-s["dq01_gmv"]), f2(-s["bp04_gmv"]), f2(s["fin_gmv"]),
            f2(s["bi_exp_net"]), f2(-s["dq02_total"]), f2(s["bp01_net"]), f2(s["bp02_net"]),
            f2(s["bp03_salvage"]), f2(s["bp04_net"]), f2(s["fin_net"]),
            round(float(r_b), 2), round(float(r_f), 2), round(float(r_f - r_b), 2),
        ])
    ch_det_rows.append([
        "合计", "USD主口径",
        f2(T["bi_exp_gmv"]), f2(-T["dq01_gmv"]), f2(-T["bp04_gmv"]), f2(T["fin_gmv"]),
        f2(T["bi_exp_net"]), f2(-T["dq02_total"]), f2(T["bp01_net"]), f2(T["bp02_net"]),
        f2(T["bp03_salvage"]), f2(T["bp04_net"]), f2(T["fin_net"]),
        round(float(r_bi_exp * 100), 2), round(float(r_fin * 100), 2), round(float((r_fin - r_bi_exp) * 100), 2),
    ])
    build_excel_helper(
        wsd3,
        "分渠道站点 GMV、售后净额与净退货率全链路对账矩阵（USD）",
        "每渠道均满足：BI导出 + 调整项 = 财务结算（0残差）；MX站集中体现BP-02在途与拒付，TikTok站集中体现BP-04刷单，EU站集中体现BP-03二次销售。",
        ["渠道站点", "原币", "BI导出GMV", "DQ01调整", "BP04刷单GMV", "财务GMV",
         "BI导出售后", "DQ02调整", "BP01时点差", "BP02在途拒付", "BP03二次折损", "BP04刷单退款", "财务售后净额",
         "BI率(%)", "财务率(%)", "率差(pp)"],
        ch_det_rows,
        [18, 9, 13, 12, 13, 13, 13, 12, 12, 13, 13, 13, 14, 10, 10, 10],
        num_fmts={c: "#,##0.00" for c in range(3, 14)} | {14: "0.00", 15: "0.00", 16: "+0.00;-0.00;0.00"},
    )

    # Sheet4: 端到端血缘图谱与断点
    wsd4 = wbd.create_sheet("端到端血缘图谱与断点")
    graph_rows = [
        ["L0→L1", "ods_cb_order_detail → dwd_ops_order_d", "运营BI", "order_id",
         "过滤 order_status NOT IN ('CANCELLED','VOID')", "DQ-01",
         f"漏过滤2笔中文'已取消'，致BI GMV虚增 ${f2(T['dq01_gmv'])}"],
        ["L0→L1", "ods_cb_order_detail + ods_cb_risk_brush_log → dwd_fin_settlement_d", "财务结算", "order_id",
         "全枚举过滤已取消 + JOIN风控表剔除确认刷单", "BP-04(分母)",
         f"剔除16笔确认刷单订单，GMV分母缩减 ${f2(T['bp04_gmv'])}"],
        ["L0→L1", "ods_cb_after_sales_rma → dwd_ops_rma_d vs dwd_fin_rma_recon_d", "双边分叉", "rma_id",
         "BI按order_paid_month=2025-11+apply<=12-05；财务按settled_date∈2025-11", "BP-01",
         f"10月单11月结 +${f2(T['bp01_oct_in_nov'])}；11月单12月结 -${f2(T['bp01_nov_in_dec'])}；净差 ${f2(T['bp01_net'])}"],
        ["L1→L2", "dwd_ops_rma_d → dws_ops_channel_return_m", "运营BI", "channel",
         "排除在途与仲裁；关联物流包裹未去重；漏滤已胜诉撤诉", "DQ-02 & BP-02",
         f"DQ-02虚增 ${f2(T['dq02_total'])}；BP-02在途9笔+仲裁5笔财务多提 ${f2(T['bp02_net'])}"],
        ["L1→L2", "dwd_ops_rma_d × dim_cb_fx_salvage_param → dws_ops_channel_return_m", "双边分叉", "rma_id×qc_grade",
         "BI扣减A级85%/B级55%残值；财务100%全额确认", "BP-03",
         f"BI少计二次销售可回收残值 ${f2(T['bp03_salvage'])}（财务净额高出该金额）"],
        ["L1→L2", "dwd_fin_rma_recon_d + ods_cb_risk_brush_log → dws_fin_channel_close_m", "财务结算", "channel",
         "剔除确认刷单订单关联的4笔虚假退款", "BP-04(分子)",
         f"财务售后净额剔除刷单退款 ${f2(T['bp04_brush_ref'])}"],
        ["L2→L3", "dws_ops_channel_return_m → ads_ops_return_dash vs fin_monthly_close_202511", "指标汇聚", "channel",
         "net_return_rate = 售后净额 / 有效GMV", "全链路汇总",
         f"BI导出 {round(float(r_bi_exp*100),2)}% → 财务 {round(float(r_fin*100),2)}%，净率差 +{round(float((r_fin-r_bi_exp)*100),2)}pp"],
    ]
    build_excel_helper(
        wsd4,
        "端到端指标血缘图谱与断点定位表（L0贴源 → L1 DWD → L2 DWS → L3 报表）",
        "拓扑路径：[L0贴源3表+维表] ─┬─→ [L1 dwd_ops_*] ─(DQ-01/02)─→ [L2 dws_ops_*] ─→ [L3 ads_ops_return_dash]\n"
        "                         └─→ [L1 dwd_fin_*] ─(BP-01~04)─→ [L2 dws_fin_*] ─→ [L3 fin_monthly_close_202511]",
        ["血缘层级跳转", "表血缘路径", "分支方向", "连接粒度", "核心转换/过滤规则", "断点编号", "量化影响(USD)"],
        graph_rows,
        [14, 42, 12, 16, 44, 15, 50],
    )

    # Sheet5: 数据质量缺陷与异常单清单
    wsd5 = wbd.create_sheet("数据质量缺陷与异常单清单")
    anomaly_rows = []
    for o in orders:
        if o["order_status"] == "已取消":
            anomaly_rows.append(["DQ-01 订单状态漏过滤", o["order_id"], o["channel"], o["currency"],
                                 float(o["order_amt_orig"]), f2(o["amt_usd"]), "订单分母",
                                 "BI SQL仅过滤英文CANCELLED，漏过滤中文'已取消'致分母虚增"])
    for r in rmas:
        if r["rma_id"] == dup_rma_id:
            anomaly_rows.append(["DQ-02a DWS重复计数", r["rma_id"] + " (订单" + r["order_id"] + ")", r["channel"], r["currency"],
                                 float(r["refund_amt_orig"]), f2(r["net_loss_usd"]), "售后分子",
                                 "BI DWS关联多包裹表未按rma_id去重，导致该单被重复计入第2次"])
        if r["bucket_tag"] == "DQ02_WON_CB":
            anomaly_rows.append(["DQ-02b 胜诉撤诉未过滤", r["rma_id"] + " (订单" + r["order_id"] + ")", r["channel"], r["currency"],
                                 float(r["refund_amt_orig"]), f2(r["refund_usd"]), "售后分子",
                                 "Chargeback已胜诉撤诉(公司0损失)，BI漏滤dispute_status致误计"])
    for o in orders:
        if o["brush_audit_status"] == "确认刷单":
            ref = [r for r in rmas if r["order_id"] == o["order_id"]]
            tag = f"分母+分子(含{ref[0]['rma_id']})" if ref else "仅订单分母"
            anomaly_rows.append(["BP-04 确认刷单未剔除", o["order_id"], o["channel"], o["currency"],
                                 float(o["order_amt_orig"]), f2(o["amt_usd"]), tag,
                                 "BI未关联ods_cb_risk_brush_log，财务已确认剔除"])
    build_excel_helper(
        wsd5,
        "数据质量缺陷(DQ-01/DQ-02)与确认刷单(BP-04)逐单明细",
        "注：另有2笔风控状态为'待复核'的订单(TikTok Shop US & Amazon US各1笔)因未终审，双边均暂保留。",
        ["异常类别", "单据编号", "渠道站点", "原币", "原币金额", "折合USD", "影响口径位置", "异常成因说明"],
        anomaly_rows,
        [22, 28, 18, 8, 14, 14, 22, 52],
        num_fmts={5: "#,##0.00", 6: "#,##0.00"},
    )

    # Sheet6: 二次销售折损与在途拒付明细
    wsd6 = wbd.create_sheet("二次销售折损与在途拒付明细")
    bp23_rows = []
    for r in rmas:
        if r["bucket_tag"] in ("BP03_RESALE", "BP02_IN_TRANSIT", "BP02_CHARGEBACK", "BP01_TIMING_OCT_IN_NOV", "BP01_TIMING_NOV_IN_DEC"):
            bname = {
                "BP03_RESALE": "BP-03 二次销售折损",
                "BP02_IN_TRANSIT": "BP-02a 在途退货",
                "BP02_CHARGEBACK": "BP-02b 拒付争议仲裁",
                "BP01_TIMING_OCT_IN_NOV": "BP-01a 10月单11月结",
                "BP01_TIMING_NOV_IN_DEC": "BP-01b 11月单12月结",
            }[r["bucket_tag"]]
            bi_val = r["net_loss_usd"] if r["bucket_tag"] in ("BP03_RESALE", "BP01_TIMING_NOV_IN_DEC") else Decimal("0.00")
            fin_val = Decimal("0.00") if r["bucket_tag"] == "BP01_TIMING_NOV_IN_DEC" else r["refund_usd"]
            bp23_rows.append([
                bname, r["rma_id"], r["order_id"], r["channel"], r["currency"],
                r["qc_grade"], r["logistics_status"], r["dispute_status"],
                f2(r["refund_usd"]), f2(bi_val), f2(fin_val), f2(fin_val - bi_val),
            ])
    build_excel_helper(
        wsd6,
        "四大口径断点（BP-01 / BP-02 / BP-03）逐单核对明细表（USD）",
        "逐单展示Clean BI计入金额、财务计入金额及单项差异(财务-BI)，便于抽样审计与复算。",
        ["断点归属", "售后单号", "订单号", "渠道站点", "原币", "质检等级", "物流状态", "拒付状态",
         "毛退款/争议额(USD)", "BI计入额(USD)", "财务计入额(USD)", "单笔差异(USD)"],
        bp23_rows,
        [22, 15, 18, 18, 8, 20, 16, 14, 18, 16, 16, 15],
        num_fmts={9: "#,##0.00", 10: "#,##0.00", 11: "#,##0.00", 12: "+#,##0.00;-#,##0.00;0.00"},
    )

    # Sheet7: 口径治理与系统修复建议
    wsd7 = wbd.create_sheet("口径治理与系统修复建议")
    recs = [
        ["P0-立即修复", "数仓DWD/DWS SQL缺陷修复(DQ-01/02)", "BI工程师", "T+2日",
         "1) dwd_ops_order_d 状态过滤改为枚举码表映射(含中英文已取消)；2) dws_ops_channel_return_m 关联包裹表前按 rma_id GROUP BY 去重，且显式限定 dispute_status <> '已胜诉撤诉'。"],
        ["P0-立即打通", "刷单风控终审维表入仓(BP-04)", "数据治理/风控", "T+5日",
         "将 ods_cb_risk_brush_log 接入运营BI层并固化「确认刷单分子分母双剔除、待复核挂起留痕」统一口径，消除 TikTok 渠道净退货率失真。"],
        ["P1-口径对齐", "确立管理层唯一标准与双口径看板拆分", "指标治理/财务/运营", "2025-12月会",
         "管理层月报唯一对齐财务结算口径「财务净退货率/售后净额」；运营看板保留辅助监控卡并更名为「参考运营净退货率(含残值回收估算)」，显式挂接口径版本标签。"],
        ["P1-备抵联动", "建立拉美/欧洲在途退货与Chargeback预警字段(BP-02)", "财务/海外运营", "2025-12月底",
         "在运营看板增设「在途未入仓退货估算」与「仲裁中拒付冻结金额」辅助列，拉齐 Mercado Libre MX 与 Amazon EU 跨月备抵预期，减少黑五次月退货率突变冲击。"],
        ["P2-机制长效", "上线指标血缘版本门禁与跨期对照快照(BP-01/03)", "指标治理专员", "2026-Q1",
         "在指标平台登记 BI-OPS-V2.5 与 FIN-CLOSE 口径血缘，将「订单付款月归集 vs 财务入账月归集」及「二次销售残值A/B/C级回冲」固化为月度自动化对账桥报表。"],
    ]
    build_excel_helper(
        wsd7,
        "指标血缘治理、SQL缺陷修复与双口径对齐行动计划",
        None,
        ["优先级", "治理事项", "责任角色", "计划排期", "具体实施路径与预期收益"],
        recs,
        [14, 32, 18, 14, 78],
    )
    wbd.save(os.path.join(DEL, "黑五网一跨境指标血缘与对账报告.xlsx"))

    # ============ 8. 输出 tmp/stats.json ============
    bp03_a_cnt = len([r for r in rmas if r["bucket_tag"] == "BP03_RESALE" and r["qc_grade"].startswith("A")])
    bp03_b_cnt = len([r for r in rmas if r["bucket_tag"] == "BP03_RESALE" and r["qc_grade"].startswith("B")])
    bp03_c_cnt = len([r for r in rmas if r["bucket_tag"] == "BP03_RESALE" and r["qc_grade"].startswith("C")])
    bp03_a_salv = sum((r["salvage_usd"] for r in rmas if r["bucket_tag"] == "BP03_RESALE" and r["qc_grade"].startswith("A")), Decimal("0.00"))
    bp03_b_salv = sum((r["salvage_usd"] for r in rmas if r["bucket_tag"] == "BP03_RESALE" and r["qc_grade"].startswith("B")), Decimal("0.00"))
    bp03_a_gross = sum((r["refund_usd"] for r in rmas if r["bucket_tag"] == "BP03_RESALE" and r["qc_grade"].startswith("A")), Decimal("0.00"))
    bp03_b_gross = sum((r["refund_usd"] for r in rmas if r["bucket_tag"] == "BP03_RESALE" and r["qc_grade"].startswith("B")), Decimal("0.00"))
    bp03_c_gross = sum((r["refund_usd"] for r in rmas if r["bucket_tag"] == "BP03_RESALE" and r["qc_grade"].startswith("C")), Decimal("0.00"))

    stats = {
        "scenario": {
            "brand": "棉朵BloomBaby",
            "period": "2025-11黑五网一结算月（关账快照2025-12-06）",
            "main_currency": "USD",
            "fx_rates": {"USD_CNY": 7.10, "EUR_CNY": 7.80, "MXN_CNY": 0.41},
            "total_ods_orders": len(orders),
            "oct_orders": len([o for o in orders if o["order_paid_month"] == "2025-10"]),
            "nov_orders": len([o for o in orders if o["order_paid_month"] == "2025-11"]),
            "total_ods_rmas": len(rmas),
            "canceled_en": len([o for o in orders if o["order_status"] == "CANCELLED"]),
            "canceled_cn": len([o for o in orders if o["order_status"] == "已取消"]),
            "brush_confirmed_orders": len([o for o in orders if o["brush_audit_status"] == "确认刷单"]),
            "brush_pending_orders": len([o for o in orders if o["brush_audit_status"] == "待复核"]),
            "brush_confirmed_ids": [o["order_id"] for o in orders if o["brush_audit_status"] == "确认刷单"],
            "dq01_order_ids": [o["order_id"] for o in orders if o["order_status"] == "已取消"],
            "dq02_dup_rma_id": dup_rma_id,
            "dq02_won_cb_id": won_cb_id,
        },
        "headline": {
            "bi_exp_orders": T["bi_exp_orders"],
            "bi_clean_orders": T["bi_clean_orders"],
            "fin_orders": T["fin_orders"],
            "bi_exp_gmv_usd": f2(T["bi_exp_gmv"]),
            "bi_exp_gmv_cny": f2(T["bi_exp_gmv"] * USD_CNY),
            "bi_clean_gmv_usd": f2(T["bi_clean_gmv"]),
            "fin_gmv_usd": f2(T["fin_gmv"]),
            "fin_gmv_cny": f2(T["fin_gmv"] * USD_CNY),
            "gmv_diff_usd": f2(T["fin_gmv"] - T["bi_exp_gmv"]),
            "bi_exp_net_usd": f2(T["bi_exp_net"]),
            "bi_exp_net_cny": f2(T["bi_exp_net"] * USD_CNY),
            "bi_clean_net_usd": f2(T["bi_clean_net"]),
            "fin_net_usd": f2(T["fin_net"]),
            "fin_net_cny": f2(T["fin_net"] * USD_CNY),
            "net_diff_usd": f2(T["fin_net"] - T["bi_exp_net"]),
            "net_diff_cny": f2((T["fin_net"] - T["bi_exp_net"]) * USD_CNY),
            "bi_exp_rate_pct": round(float(r_bi_exp * 100), 2),
            "bi_clean_rate_pct": round(float(r_bi_clean * 100), 2),
            "fin_rate_pct": round(float(r_fin * 100), 2),
            "rate_diff_pp": round(float((r_fin - r_bi_exp) * 100), 2),
        },
        "breakpoints": {
            "DQ01_gmv_usd": f2(-T["dq01_gmv"]),
            "DQ01_cnt": T["dq01_cnt"],
            "DQ02_dup_usd": f2(-T["dq02_dup_amt"]),
            "DQ02_won_cb_usd": f2(-T["dq02_won_amt"]),
            "DQ02_net_usd": f2(-T["dq02_total"]),
            "BP01_oct_in_nov_cnt": len([r for r in rmas if r["bucket_tag"] == "BP01_TIMING_OCT_IN_NOV"]),
            "BP01_oct_in_nov_usd": f2(T["bp01_oct_in_nov"]),
            "BP01_nov_in_dec_cnt": len([r for r in rmas if r["bucket_tag"] == "BP01_TIMING_NOV_IN_DEC"]),
            "BP01_nov_in_dec_usd": f2(T["bp01_nov_in_dec"]),
            "BP01_net_usd": f2(T["bp01_net"]),
            "BP02_transit_cnt": len([r for r in rmas if r["bucket_tag"] == "BP02_IN_TRANSIT"]),
            "BP02_transit_usd": f2(T["bp02_transit"]),
            "BP02_cb_cnt": len([r for r in rmas if r["bucket_tag"] == "BP02_CHARGEBACK"]),
            "BP02_cb_usd": f2(T["bp02_cb"]),
            "BP02_net_usd": f2(T["bp02_net"]),
            "BP03_a_cnt": bp03_a_cnt,
            "BP03_b_cnt": bp03_b_cnt,
            "BP03_c_cnt": bp03_c_cnt,
            "BP03_a_gross_usd": f2(bp03_a_gross),
            "BP03_b_gross_usd": f2(bp03_b_gross),
            "BP03_c_gross_usd": f2(bp03_c_gross),
            "BP03_a_salvage_usd": f2(bp03_a_salv),
            "BP03_b_salvage_usd": f2(bp03_b_salv),
            "BP03_salvage_usd": f2(T["bp03_salvage"]),
            "BP04_order_cnt": T["bp04_order_cnt"],
            "BP04_gmv_usd": f2(-T["bp04_gmv"]),
            "BP04_refund_cnt": len([r for r in rmas if r["bucket_tag"] == "BP04_BRUSH_REFUND"]),
            "BP04_refund_usd": f2(T["bp04_net"]),
        },
        "waterfall": [
            {
                "step": lbl,
                "net_usd": f2(d_num),
                "gmv_usd": f2(d_den),
                "rate_pct": round(float(cur_r * 100), 2),
                "delta_pp": round(float(d_r * 100), 2),
                "delta_pp_exact": round(float(d_r * 100), 4),
            }
            for lbl, d_num, d_den, cur_r, d_r in wf_steps
        ],
        "channels": {
            ch: {
                "currency": ch_stats[ch]["currency"],
                "bi_exp_gmv": f2(ch_stats[ch]["bi_exp_gmv"]),
                "fin_gmv": f2(ch_stats[ch]["fin_gmv"]),
                "bi_exp_net": f2(ch_stats[ch]["bi_exp_net"]),
                "fin_net": f2(ch_stats[ch]["fin_net"]),
                "net_diff": f2(ch_stats[ch]["fin_net"] - ch_stats[ch]["bi_exp_net"]),
                "dq01_gmv": f2(-ch_stats[ch]["dq01_gmv"]),
                "dq02_net": f2(-ch_stats[ch]["dq02_total"]),
                "bp01_net": f2(ch_stats[ch]["bp01_net"]),
                "bp02_net": f2(ch_stats[ch]["bp02_net"]),
                "bp03_salvage": f2(ch_stats[ch]["bp03_salvage"]),
                "bp04_gmv": f2(-ch_stats[ch]["bp04_gmv"]),
                "bp04_net": f2(ch_stats[ch]["bp04_net"]),
                "bi_rate_pct": round(float(rate(ch_stats[ch]["bi_exp_net"], ch_stats[ch]["bi_exp_gmv"]) * 100), 2),
                "fin_rate_pct": round(float(rate(ch_stats[ch]["fin_net"], ch_stats[ch]["fin_gmv"]) * 100), 2),
                "rate_diff_pp": round(float((rate(ch_stats[ch]["fin_net"], ch_stats[ch]["fin_gmv"]) - rate(ch_stats[ch]["bi_exp_net"], ch_stats[ch]["bi_exp_gmv"])) * 100), 2),
            }
            for ch in CH_NAMES
        },
    }
    json.dump(stats, open(os.path.join(TMP, "stats.json"), "w"), ensure_ascii=False, indent=2)
    print("Generated 5 attachments, 1 deliverable, and stats.json")
    print(json.dumps(stats["headline"], ensure_ascii=False, indent=2))
    print(json.dumps(stats["breakpoints"], ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
