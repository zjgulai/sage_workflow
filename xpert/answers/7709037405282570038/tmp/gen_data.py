#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037405282570038 本地补贴与活动工作流 > 设计本地补贴规则（P1，meta_hit=true）
场景：棉朵BloomBaby 2026 北美与欧洲跨境春季大促 + Prime Day 预热档（2026-04-15~2026-05-14，基准日 2026-03-20）
覆盖 7 大市场渠道单元：Amazon US/DE/UK、TikTok Shop US/UK、Shopify 独立站、北美合作门店（LA-P01/NY-P01/SEA-P01）
币种口径：USD 主核算，锚定 USD/CNY=7.10、EUR/CNY=7.80、GBP/CNY=9.00
产出：attachments/ 5份xlsx + deliverables/ 1份多Sheet含Excel公式审计工作簿 + tmp/stats.json
"""
import json
import os
import sys
from decimal import Decimal, ROUND_DOWN, ROUND_HALF_UP

ROOT = os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", ".."))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from xlsx_common import autowidth, style_header, wrap_all, write_title

TID = "7709037405282570038"
BASE = os.path.join(ROOT, "answers", TID)
ATT = os.path.join(BASE, "attachments")
DEL = os.path.join(BASE, "deliverables")
TMP = os.path.join(BASE, "tmp")
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ASOF = "2026-03-20"
CAMPAIGN_PERIOD = "2026-04-15 ~ 2026-05-14（30天）"
FX_USD_CNY = Decimal("7.10")
FX_EUR_CNY = Decimal("7.80")
FX_GBP_CNY = Decimal("9.00")

# 样式扩展
THIN = Side(style="thin", color="D0D7DE")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
SUB_FILL = PatternFill("solid", fgColor="F2F4F8")
ACCENT_FILL = PatternFill("solid", fgColor="E8F4EA")
WARN_FILL = PatternFill("solid", fgColor="FFF4E5")
FAIL_FILL = PatternFill("solid", fgColor="FDECEC")
BOLD = Font(bold=True)


def d2(val):
    return Decimal(str(val)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def d4(val):
    return Decimal(str(val)).quantize(Decimal("0.0001"), rounding=ROUND_HALF_UP)


def f2(val):
    return float(d2(val))


def usd_to_cny(usd_val):
    return float((Decimal(str(usd_val)) * FX_USD_CNY).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))


def to_usd(local_val, ccy):
    if ccy == "USD":
        return d2(local_val)
    fx = FX_EUR_CNY if ccy == "EUR" else FX_GBP_CNY
    return (Decimal(str(local_val)) * fx / FX_USD_CNY).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def sum2(vals):
    return float(sum((Decimal(str(x)) for x in vals), Decimal("0.00")).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))


def style_sheet(ws, hdr_row=2, widths=None, min_row=2, num_formats=None):
    style_header(ws, hdr_row, ws.max_column)
    wrap_all(ws, min_row=min_row)
    for row in ws.iter_rows(min_row=hdr_row, max_row=ws.max_row, min_col=1, max_col=ws.max_column):
        for cell in row:
            cell.border = BORDER
            if num_formats and cell.column in num_formats and row[0].row > hdr_row:
                cell.number_format = num_formats[cell.column]
    if widths:
        autowidth(ws, widths)


# ============ 1. 7大市场渠道与政策（附件01 源数据） ============
# (code, name, region, ccy, fx_cny, vat_rate, comm_rate, cofund_rate, form, settle_days, min_rating, min_cov_weeks, note)
MARKETS = [
    ("AMZ-US", "Amazon US", "北美", "USD", 7.10, 0.00, 0.15, 0.30, "Prime专享折扣 / 站内Coupon", 14, 4.2, 3.0,
     "美国站须遵守CPSC安全认证及近30天历史真实价基准；单笔订单品牌实付<=30美元"),
    ("AMZ-DE", "Amazon DE", "欧洲", "EUR", 7.80, 0.19, 0.15, 0.25, "站内Coupon / Prime Deal", 15, 4.2, 3.5,
     "含19%VAT价税分离，须满足CE认证及欧盟Omnibus 30天最低价合规；VAT税后净毛利率>=28%"),
    ("AMZ-UK", "Amazon UK", "欧洲", "GBP", 9.00, 0.20, 0.15, 0.25, "Voucher / Prime Deal", 15, 4.2, 3.5,
     "含20%VAT价税分离，须满足UKCA认证；VAT税后净毛利率>=28%"),
    ("TTS-US", "TikTok Shop US", "北美", "USD", 7.10, 0.00, 0.08, 0.35, "平台大促券 / 达人直播专享券", 7, 4.1, 2.5,
     "禁投二类医疗器械；须遵守合作门店价保底线且严禁暗券叠加"),
    ("TTS-UK", "TikTok Shop UK", "欧洲", "GBP", 9.00, 0.20, 0.08, 0.35, "平台大促券 / 免运费补贴", 7, 4.1, 3.0,
     "含20%VAT；禁投二类医疗器械且须持有UKCA认证；VAT税后净毛利率>=28%"),
    ("SF-D2C", "Shopify 独立站", "欧美直营", "USD", 7.10, 0.00, 0.05, 0.00, "站内阶梯满减券 / 复购专享券", 3, 4.0, 2.0,
     "品牌100%自担无平台分担；北美IP访问同步校验合作门店价保底线"),
    ("PTN-US", "北美合作门店(LA/NY/SEA)", "北美线下", "USD", 7.10, 0.00, 0.00, 0.20, "门店POS立减与堆头联营补贴", 21, 4.3, 2.0,
     "覆盖LA-P01/NY-P01/SEA-P01三店，仅限已铺货SKU，门店联营承担20%、品牌承担80%"),
]
MKT_MAP = {m[0]: {
    "code": m[0], "name": m[1], "region": m[2], "ccy": m[3], "fx_cny": Decimal(str(m[4])),
    "vat_rate": Decimal(str(m[5])), "comm_rate": Decimal(str(m[6])), "cofund_rate": Decimal(str(m[7])),
    "brand_share": Decimal("1.00") - Decimal(str(m[7])), "form": m[8], "settle_days": m[9],
    "min_rating": m[10], "min_cov_weeks": m[11], "note": m[12]
} for m in MARKETS}

# 合作门店价保明细（附件01 Sheet3 源数据）
# (store_id, store_name, city, sku, wholesale_usd, contract_retail_usd, rebate_mult, valid_until)
# 价保底线公式：Floor_USD = max(contract_retail_usd * 0.85, wholesale_usd * 1.25)
PARTNER_STORES_RAW = [
    ("LA-P01", "洛杉矶棉朵合作旗舰店", "Los Angeles", "NB-DB01", 5.20, 10.50, 1.5, "2026-12-31"),
    ("NY-P01", "纽约第五大道母婴选品店", "New York", "NB-DB01", 5.30, 10.90, 1.5, "2026-12-31"),
    ("LA-P01", "洛杉矶棉朵合作旗舰店", "Los Angeles", "BF-150", 4.40, 9.20, 1.5, "2026-12-31"),
    ("SEA-P01", "西雅图亲子集合店", "Seattle", "BF-150", 4.30, 9.00, 1.5, "2026-12-31"),
    ("LA-P01", "洛杉矶棉朵合作旗舰店", "Los Angeles", "BF-250", 5.10, 10.60, 1.5, "2026-12-31"),
    ("NY-P01", "纽约第五大道母婴选品店", "New York", "BF-250", 5.20, 10.80, 1.5, "2026-12-31"),
    ("SEA-P01", "西雅图亲子集合店", "Seattle", "SC-250", 6.40, 13.50, 1.5, "2026-12-31"),
    ("NY-P01", "纽约第五大道母婴选品店", "New York", "SC-250", 6.50, 13.80, 1.5, "2026-12-31"),
    ("LA-P01", "洛杉矶棉朵合作旗舰店", "Los Angeles", "CS-200", 85.00, 145.00, 2.0, "2026-12-31"),
    ("NY-P01", "纽约第五大道母婴选品店", "New York", "CS-200", 88.00, 148.00, 2.0, "2026-12-31"),
    ("LA-P01", "洛杉矶棉朵合作旗舰店", "Los Angeles", "FM-02", 42.00, 71.00, 1.5, "2026-12-31"),
    ("NY-P01", "纽约第五大道母婴选品店", "New York", "FM-02", 43.00, 72.00, 1.5, "2026-12-31"),
    ("SEA-P01", "西雅图亲子集合店", "Seattle", "FM-02", 41.50, 70.00, 1.5, "2026-12-31"),
    ("NY-P01", "纽约第五大道母婴选品店", "New York", "CM-90", 60.00, 102.00, 2.0, "2026-12-31"),
    ("SEA-P01", "西雅图亲子集合店", "Seattle", "TP-02", 14.50, 31.00, 1.5, "2026-12-31"),
    ("LA-P01", "洛杉矶棉朵合作旗舰店", "Los Angeles", "SM-100", 52.00, 89.00, 2.0, "2026-12-31"),
    ("NY-P01", "纽约第五大道母婴选品店", "New York", "SM-100", 53.00, 91.00, 2.0, "2026-12-31"),
    ("SEA-P01", "西雅图亲子集合店", "Seattle", "WP-120", 25.00, 42.90, 1.5, "2026-12-31"),
    ("LA-P01", "洛杉矶棉朵合作旗舰店", "Los Angeles", "PT-03", 16.00, 33.90, 1.5, "2026-12-31"),
]

# ============ 2. 30个跨境候选SKU主数据（附件02 & 附件03 源数据） ============
# (sku, name, cat1, cat2, lifecycle, age_risk, cost_usd, price_usd, weight_kg, fulfill_usd,
#  rating, refund_90d, age_gt180_pct, certs,
#  de_price_eur, de_fulfill_usd, uk_price_gbp, uk_fulfill_usd,
#  inv_us, inv_eu, inv_hz, inv_ptn, inv_transit, wk_us, wk_eu, wk_other,
#  hist_status, hist_orders, hist_gmv_usd, hist_spend_usd, hist_inc_margin_usd)
SKUS_RAW = [
    # --- A级主推候选 (11个：毛利率>=45% 且 上期ROI>=1.60 且 全门槛通过) ---
    ("NB-DB01", "纸尿裤日用NB", "消耗品", "纸尿裤", "成熟期", "低", 3.10, 9.90, 0.90, 0.80,
     4.7, 0.025, 0.06, "CPSC,CE,UKCA",
     10.90, 1.25, 9.50, 1.30,
     1450, 1120, 1800, 320, 450, 380, 240, 180,
     "历史参补", 4820, 47718.00, 9850.00, 18715.00),

    ("NB-Pull", "拉拉裤NB", "消耗品", "纸尿裤", "成熟期", "低", 3.90, 12.90, 1.00, 0.95,
     4.6, 0.031, 0.08, "CPSC,CE,UKCA",
     13.90, 1.35, 11.90, 1.40,
     1220, 980, 1400, 0, 300, 310, 210, 130,
     "历史参补", 3950, 50955.00, 8620.00, 15947.00),

    ("FW-80", "婴儿湿巾80抽", "消耗品", "湿巾", "成熟期", "低", 1.15, 4.90, 0.35, 0.55,
     4.8, 0.018, 0.05, "CPSC,CE,UKCA",
     5.40, 0.80, 4.70, 0.85,
     2200, 1650, 3100, 0, 600, 460, 320, 220,
     "历史参补", 6400, 31360.00, 5400.00, 11070.00),

    ("BF-150", "防胀气奶瓶150ml", "喂养", "奶瓶", "成长期", "低", 2.25, 8.90, 0.25, 0.65,
     4.7, 0.029, 0.07, "CPSC,FDA,CE,UKCA",
     9.90, 1.05, 8.50, 1.10,
     1100, 890, 1350, 240, 200, 250, 170, 120,
     "历史参补", 3210, 28569.00, 6150.00, 11808.00),

    ("BF-250", "防胀气奶瓶250ml", "喂养", "奶瓶", "成长期", "低", 2.65, 9.90, 0.30, 0.70,
     4.7, 0.032, 0.08, "CPSC,FDA,CE,UKCA",
     10.90, 1.10, 9.40, 1.15,
     1340, 960, 1480, 260, 280, 290, 185, 135,
     "历史参补", 3580, 35442.00, 7120.00, 13456.80),

    ("SC-250", "吸管杯250ml", "喂养", "学饮杯", "成长期", "低", 3.10, 12.90, 0.30, 0.85,
     4.5, 0.041, 0.04, "CPSC,FDA,CE,UKCA",
     13.90, 1.20, 11.90, 1.25,
     1260, 396, 1250, 220, 520, 240, 180, 110,  # 注意：inv_eu=396/180=2.20周 < 3.0周 -> 欧洲3站暂缓待补货!
     "历史参补", 2890, 37281.00, 6840.00, 12175.20),

    ("MP-60", "隔尿床笠60×80", "家居", "床品", "成熟期", "低", 2.70, 10.90, 0.50, 0.75,
     4.6, 0.034, 0.07, "CPSC,CE,UKCA",
     11.90, 1.10, 10.20, 1.15,
     980, 820, 1200, 0, 240, 210, 160, 90,
     "历史参补", 2420, 26378.00, 4950.00, 8514.00),

    ("BS-300", "二类婴儿洗发沐浴", "洗护", "洗护", "成熟期", "低", 2.15, 8.90, 0.40, 0.65,
     4.7, 0.027, 0.09, "FDA,CE,UKCA",
     9.90, 1.00, 8.50, 1.05,
     1540, 1090, 1620, 0, 310, 320, 210, 140,
     "历史参补", 4120, 36668.00, 7480.00, 14062.40),

    ("CM-50", "护臀膏50ml", "洗护", "护肤", "成熟期", "低", 1.55, 7.90, 0.15, 0.55,
     4.8, 0.021, 0.06, "FDA,CE,UKCA",
     8.90, 0.85, 7.60, 0.90,
     1350, 940, 1750, 0, 200, 270, 180, 110,
     "历史参补", 3650, 28835.00, 5600.00, 11480.00),

    ("TK-100", "早教积木100pcs", "玩具", "益智玩具", "成熟期", "中", 6.20, 24.90, 0.80, 1.75,
     4.6, 0.044, 0.10, "CPSC,CE,UKCA",
     26.90, 2.30, 23.50, 2.40,
     920, 760, 1100, 0, 220, 195, 145, 95,
     "历史参补", 2150, 53535.00, 11200.00, 19152.00),

    ("OC-200", "有机棉四季新生儿包被", "家居", "包被", "成熟期", "低", 4.60, 19.90, 0.45, 1.25,
     4.7, 0.033, 0.05, "CPSC,CE,UKCA",
     21.90, 1.65, 18.90, 1.70,
     860, 680, 940, 0, 180, 165, 130, 85,
     "历史参补", 1840, 36616.00, 6900.00, 12075.00),

    # --- B级常规候选 (9个：过全局门槛，但毛利率<45% 或 ROI<1.60 或 新品免检，含大件/价保/VAT/认证限制) ---
    ("CS-200", "提篮式安全座椅", "出行", "安全座椅", "成长期", "低", 55.00, 139.00, 5.20, 9.50,
     4.5, 0.056, 0.04, "CPSC,CE,UKCA",
     149.00, 14.50, 129.00, 15.00,
     280, 240, 410, 65, 90, 65, 48, 32,
     "历史参补", 620, 86180.00, 14800.00, 21460.00),

    ("MB-300", "新生儿提篮", "出行", "提篮", "成长期", "中", 47.00, 119.00, 3.80, 9.60,
     4.3, 0.068, 0.12, "CPSC,CE,UKCA",
     109.00, 14.50, 89.90, 15.20,  # DE/UK 全部欧洲站税后净毛利率 < 28% -> 欧洲3站禁补!
     260, 210, 350, 0, 80, 62, 45, 28,
     "历史参补", 540, 64260.00, 10500.00, 12810.00),  # ROI=1.22 踩线过1.20!

    ("FM-02", "辅食料理机", "喂养", "辅食电器", "成长期", "中", 24.50, 69.00, 1.40, 4.10,
     4.5, 0.061, 0.06, "CPSC,FDA,CE,UKCA",
     74.90, 5.20, 64.90, 5.40,
     480, 390, 620, 110, 120, 105, 78, 52,
     "历史参补", 1180, 81420.00, 13200.00, 19536.00),  # ROI=1.48<1.60 + 合作门店价保截断核心案例!

    ("CM-90", "护脊婴儿床垫90×190", "家居", "床垫", "成长期", "中", 36.50, 99.00, 7.50, 8.80,
     4.4, 0.052, 0.13, "CPSC,CE,UKCA",
     109.00, 12.20, 94.00, 12.60,
     420, 340, 520, 85, 110, 92, 68, 44,
     "历史参补", 880, 87120.00, 15200.00, 23104.00),  # 大件7.5kg 8%约束, 毛利39.2%<45%

    ("SW-60", "婴儿感统球60cm", "玩具", "感统玩具", "成熟期", "中", 5.80, 19.90, 0.60, 2.30,
     4.4, 0.048, 0.07, "CPSC,CE,UKCA",
     21.90, 2.90, 18.90, 3.00,
     620, 490, 780, 0, 140, 125, 92, 58,
     "历史参补", 1320, 26268.00, 4650.00, 7579.50),  # 毛利率44.3% 差0.7pp未达45% -> 边界B级!

    ("HT-01", "婴儿背带", "出行", "背带", "成熟期", "低", 13.80, 34.90, 0.90, 2.65,
     4.4, 0.058, 0.04, "CPSC,CE,UKCA",
     32.90, 4.10, 28.90, 4.25,  # AMZ-DE/UK(15%) < 28%，而 TTS-UK(8%) > 28% -> 平台费率差异边界!
     640, 480, 760, 0, 130, 142, 105, 65,
     "历史参补", 1450, 50605.00, 8800.00, 12496.00),  # 毛利率37.9%<45%, ROI=1.42

    ("TP-02", "婴儿体温计额温枪", "健康", "监测", "成熟期", "低", 7.80, 29.90, 0.30, 1.75,
     4.5, 0.049, 0.05, "FDA,CE",  # 二类医疗器械，缺UKCA且禁投TikTok系!
     32.90, 2.30, 28.90, 2.40,
     520, 410, 680, 95, 110, 112, 82, 48,
     "历史参补", 1120, 33488.00, 6200.00, 8804.00),  # ROI=1.42<1.60 + 限站投放

    ("SM-100", "智能高清婴儿监护仪", "健康", "看护电器", "新品", "低", 32.00, 89.00, 0.55, 3.90,
     4.6, 0.042, 0.02, "CPSC,FCC,CE,UKCA",
     99.00, 5.10, 84.00, 5.30,
     390, 310, 510, 80, 150, 82, 62, 40,
     "2026Q1新品", 0, 0.00, 0.00, 0.00),  # 新品免检最高B级 + 合作门店价保截断!

    ("WP-120", "便携无线恒温调奶器", "喂养", "调奶电器", "新品", "低", 16.50, 46.90, 0.65, 2.40,
     4.5, 0.046, 0.03, "CPSC,FDA,CE,UKCA",
     51.90, 3.10, 44.90, 3.25,
     440, 360, 590, 75, 140, 94, 70, 46,
     "2026Q1新品", 0, 0.00, 0.00, 0.00),  # 新品免检最高B级

    # --- C级不补 (10个：覆盖全部排除红线) ---
    ("BB-1000", "轻便婴儿车", "出行", "婴儿车", "成长期", "低", 86.00, 199.00, 9.80, 14.50,
     4.4, 0.072, 0.06, "CPSC,CE,UKCA",
     209.00, 18.00, 184.00, 18.50,
     95, 110, 140, 0, 210, 120, 88, 52,  # 总可售=345 / 260 = 1.33周 < 3.0周; 毛利率34.5% < 36%
     "历史参补", 480, 95520.00, 12400.00, 15624.00),

    ("BB-1100", "双人折叠婴儿车", "出行", "婴儿车", "成长期", "低", 132.00, 289.00, 12.50, 19.50,
     4.3, 0.081, 0.07, "CPSC,CE,UKCA",
     299.00, 23.00, 259.00, 24.00,
     310, 290, 260, 0, 160, 95, 72, 42,  # 毛利率32.6%<36% + ROI=0.85<1.20
     "历史参补", 320, 92480.00, 11800.00, 10030.00),

    ("NB-DB02", "纸尿裤夜用NB+", "消耗品", "纸尿裤", "成熟期", "低", 3.60, 11.90, 1.00, 0.90,
     4.5, 0.036, 0.175, "CPSC,CE,UKCA",  # 库龄>180天 17.5% >= 16.0% -> LB-06b 拦截!
     12.90, 1.25, 11.20, 1.30,
     620, 480, 810, 0, 90, 118, 86, 48,
     "历史参补", 1680, 19992.00, 3900.00, 5655.00),

    ("BS-4P", "婴儿床品4件套", "家居", "床品", "成熟期", "低", 14.20, 39.90, 1.10, 2.75,
     4.3, 0.064, 0.09, "CPSC,CE,UKCA",
     42.90, 3.60, 37.90, 3.70,
     410, 340, 590, 0, 110, 75, 58, 35,
     "历史参补", 740, 29526.00, 5800.00, 6264.00),  # 单触发ROI=1.08 < 1.20 -> LB-08拦截!

    ("NP-01", "婴儿床围护栏", "家居", "安全护栏", "成熟期", "低", 13.50, 44.90, 1.60, 3.10,
     4.1, 0.136, 0.10, "CPSC,CE,UKCA",  # 单触发90天退款率13.6% > 12.0% -> LB-06c拦截!
     48.90, 4.10, 42.50, 4.20,
     450, 360, 490, 0, 95, 72, 54, 34,
     "历史参补", 690, 30981.00, 4900.00, 6272.00),

    ("PT-03", "恒温水壶1.5L", "喂养", "水具", "成熟期", "低", 9.20, 32.90, 1.10, 2.15,
     4.6, 0.043, 0.06, "CPSC,FDA,CE,UKCA",
     35.90, 2.85, 31.50, 2.95,
     210, 165, 295, 55, 180, 132, 96, 62,  # 可售=725 / 周均290 = 2.50周 < 3.0周 -> LB-07拦截!
     "历史参补", 1560, 51324.00, 7600.00, 12160.00),

    ("SW-01", "防惊跳睡袋", "家居", "睡袋", "季节性", "高", 8.20, 27.90, 0.50, 1.65,
     4.3, 0.075, 0.18, "CPSC,CE,UKCA",
     29.90, 2.20, 26.50, 2.30,
     390, 270, 540, 0, 80, 95, 70, 45,  # 季节性高库龄 + 库龄>180天 + ROI=0.95
     "历史参补", 820, 22878.00, 4300.00, 4085.00),

    ("BB-Rain", "婴儿车雨罩", "配件", "雨具", "季节性", "高", 3.90, 14.90, 0.40, 0.95,
     4.2, 0.059, 0.14, "CPSC,CE,UKCA",
     15.90, 1.35, 13.90, 1.40,
     460, 210, 560, 0, 40, 82, 58, 35,  # 季节性高库龄 -> LB-06a拦截!
     "历史参补", 960, 14304.00, 2750.00, 3465.00),

    ("CM-Winter", "加厚连体睡衣NB", "服饰", "服饰", "季节性", "高", 5.60, 22.90, 0.40, 1.25,
     4.4, 0.062, 0.12, "CPSC,CE,UKCA",
     24.90, 1.70, 21.90, 1.80,
     380, 310, 610, 0, 60, 88, 66, 40,  # 季节性高库龄 -> LB-06a拦截!
     "历史参补", 1040, 23816.00, 3800.00, 4940.00),

    ("TK-Xmas", "圣诞主题积木", "玩具", "益智玩具", "季节性", "高", 9.40, 34.90, 0.90, 1.95,
     4.1, 0.088, 0.24, "CPSC,CE,UKCA",
     37.90, 2.60, 33.50, 2.70,
     0, 0, 0, 0, 0, 45, 32, 18,  # 季节性高库龄 + 零库存 + ROI=0.78
     "历史参补", 410, 14309.00, 3120.00, 2433.60),
]

# 上期分市场活动汇总（附件03 Sheet2 源数据，使上期各市场品牌实付汇总精确匹配SKU口径总和！）
# 检查：上期 SKU 品牌实付总和 = ? Let's compute dynamically and align market split cleanly!
TOTAL_HIST_SPEND_USD = sum((Decimal(str(r[29])) for r in SKUS_RAW), Decimal("0.00"))
# 先核对一下这 28 个历史参补 SKU 的上期实付合计，并按 7 大市场拆分生成一致的附件03 Sheet2！
# 7大市场目标占比：AMZ-US ~35.2%, TTS-US ~21.2%, AMZ-DE ~14.8%, AMZ-UK ~10.2%, TTS-UK ~8.2%, SF-D2C ~6.2%, PTN-US ~4.2%
MKT_HIST_WEIGHTS = [
    ("AMZ-US", Decimal("0.3520"), 1.68),
    ("AMZ-DE", Decimal("0.1480"), 1.49),
    ("AMZ-UK", Decimal("0.1020"), 1.44),
    ("TTS-US", Decimal("0.2120"), 1.56),
    ("TTS-UK", Decimal("0.0820"), 1.38),
    ("SF-D2C", Decimal("0.0620"), 1.72),
    ("PTN-US", Decimal("0.0420"), 1.61),
]

# 预算总盘与市场上限（附件04 源数据）
TOTAL_BUDGET_USD = Decimal("240000.00")
MARKET_CAPS = {
    "AMZ-US": Decimal("76000.00"),
    "AMZ-DE": Decimal("44000.00"),
    "AMZ-UK": Decimal("30000.00"),
    "TTS-US": Decimal("52000.00"),
    "TTS-UK": Decimal("25000.00"),
    "SF-D2C": Decimal("22000.00"),
    "PTN-US": Decimal("16000.00"),
}
MARKET_FLOORS = {
    "AMZ-US": Decimal("45000.00"),
    "AMZ-DE": Decimal("25000.00"),
    "AMZ-UK": Decimal("15000.00"),
    "TTS-US": Decimal("30000.00"),
    "TTS-UK": Decimal("12000.00"),
    "SF-D2C": Decimal("10000.00"),
    "PTN-US": Decimal("6000.00"),
}


def build_partner_floor_map():
    rows = []
    sku_max_floor = {}
    sku_stores = {}
    for st_id, st_name, city, sku, wh, cr, mult, valid in PARTNER_STORES_RAW:
        wh_d = Decimal(str(wh))
        cr_d = Decimal(str(cr))
        floor_usd = max((cr_d * Decimal("0.85")).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP),
                        (wh_d * Decimal("1.25")).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))
        rows.append({
            "store_id": st_id, "store_name": st_name, "city": city, "sku": sku,
            "wholesale_usd": float(wh_d), "contract_retail_usd": float(cr_d),
            "floor_usd": float(floor_usd), "rebate_mult": mult, "valid_until": valid
        })
        if sku not in sku_max_floor or floor_usd > sku_max_floor[sku]:
            sku_max_floor[sku] = floor_usd
        sku_stores.setdefault(sku, []).append(st_id)
    return rows, sku_max_floor, sku_stores


def evaluate_skus(sku_max_floor, sku_stores):
    evaluated = []
    for r in SKUS_RAW:
        (sku, name, cat1, cat2, lifecycle, age_risk, cost_u, price_u, wt_kg, ful_u,
         rating, refund_90d, age_180, certs_str,
         de_eur, de_ful_u, uk_gbp, uk_ful_u,
         inv_us, inv_eu, inv_hz, inv_ptn, inv_tr, wk_us, wk_eu, wk_other,
         hist_status, hist_orders, hist_gmv, hist_spend, hist_inc) = r

        cost_d = Decimal(str(cost_u))
        price_d = Decimal(str(price_u))
        ful_d = Decimal(str(ful_u))
        comm_base = Decimal("0.15")

        # 基准贡献毛利 & 毛利率
        base_margin = (price_d * (Decimal("1.00") - comm_base) - cost_d - ful_d).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
        base_margin_rate = (base_margin / price_d).quantize(Decimal("0.0001"), rounding=ROUND_HALF_UP)

        # 利润护栏上限 = 基准贡献毛利 - 标准售价 * 18%
        profit_cap = (base_margin - price_d * Decimal("0.18")).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
        is_bulky = Decimal(str(wt_kg)) >= Decimal("3.0")
        bulky_cap = (price_d * Decimal("0.08")).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP) if is_bulky else profit_cap
        base_unit_cap = min(profit_cap, bulky_cap)
        cap_driver = "大件8%红线" if is_bulky and bulky_cap < profit_cap else "利润18%底线"

        # 合作门店价保
        in_partner = sku in sku_max_floor
        max_partner_floor = sku_max_floor.get(sku, Decimal("0.00"))
        if in_partner:
            max_cust_disc_partner = max(Decimal("0.00"), (price_d - max_partner_floor).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))
            # 在无分担独立站(r=0%)、AMZ-US(r=30%)和TTS-US(r=35%)下的品牌实付价保上限（向下取整至分确保折后价严格不破底线）
            pp_cap_d2c = max_cust_disc_partner
            pp_cap_amzus = (max_cust_disc_partner * Decimal("0.70")).quantize(Decimal("0.01"), rounding=ROUND_DOWN)
            pp_cap_ttsus = (max_cust_disc_partner * Decimal("0.65")).quantize(Decimal("0.01"), rounding=ROUND_DOWN)
        else:
            max_cust_disc_partner = None
            pp_cap_d2c = None
            pp_cap_amzus = None
            pp_cap_ttsus = None

        # 欧洲 VAT 税后净毛利率
        de_net_usd = ((Decimal(str(de_eur)) * FX_EUR_CNY / FX_USD_CNY) / Decimal("1.19")).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
        de_net_margin = (de_net_usd * Decimal("0.85") - cost_d - Decimal(str(de_ful_u))).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
        de_net_rate = (de_net_margin / de_net_usd).quantize(Decimal("0.0001"), rounding=ROUND_HALF_UP)

        uk_net_usd = ((Decimal(str(uk_gbp)) * FX_GBP_CNY / FX_USD_CNY) / Decimal("1.20")).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
        amzuk_net_margin = (uk_net_usd * Decimal("0.85") - cost_d - Decimal(str(uk_ful_u))).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
        amzuk_net_rate = (amzuk_net_margin / uk_net_usd).quantize(Decimal("0.0001"), rounding=ROUND_HALF_UP)
        ttsuk_net_margin = (uk_net_usd * Decimal("0.92") - cost_d - Decimal(str(uk_ful_u))).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
        ttsuk_net_rate = (ttsuk_net_margin / uk_net_usd).quantize(Decimal("0.0001"), rounding=ROUND_HALF_UP)

        # 库存覆盖
        sellable_total = inv_us + inv_eu + inv_hz + inv_ptn
        wk_total = wk_us + wk_eu + wk_other
        cov_global = (Decimal(str(sellable_total)) / Decimal(str(wk_total))).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
        cov_us = (Decimal(str(inv_us)) / Decimal(str(wk_us))).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
        cov_eu = (Decimal(str(inv_eu)) / Decimal(str(wk_eu))).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
        cov_ptn = (Decimal(str(inv_us + inv_ptn)) / Decimal(str(wk_us))).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)

        # 上期 ROI
        is_new = hist_status == "2026Q1新品"
        hist_roi = None if is_new else (Decimal(str(hist_inc)) / Decimal(str(hist_spend))).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)

        # 全局准入判定 (LB-03a, LB-06a, LB-06b, LB-06c, LB-07a, LB-08)
        fail_reasons = []
        if base_margin_rate < Decimal("0.36"):
            fail_reasons.append(f"LB-03基准毛利率{float(base_margin_rate)*100:.1f}%<36.0%")
        if lifecycle == "季节性" and age_risk == "高":
            fail_reasons.append("LB-06a季节性+高库龄风险")
        if Decimal(str(age_180)) >= Decimal("0.16"):
            fail_reasons.append(f"LB-06b库龄>180天{float(age_180)*100:.1f}%>=16.0%")
        if Decimal(str(refund_90d)) > Decimal("0.12"):
            fail_reasons.append(f"LB-06c近90天退款率{float(refund_90d)*100:.1f}%>12.0%")
        if cov_global < Decimal("3.00"):
            fail_reasons.append(f"LB-07a全局可售覆盖{float(cov_global):.2f}周<3.0周")
        if not is_new and hist_roi < Decimal("1.20"):
            fail_reasons.append(f"LB-08上期ROI={float(hist_roi):.2f}<1.20")

        if fail_reasons:
            tier = "C级-不补"
            exec_ratio = Decimal("0.00")
            tier_reason = "未通过全局准入：" + "；".join(fail_reasons)
        else:
            if (not is_new) and base_margin_rate >= Decimal("0.45") and hist_roi >= Decimal("1.60"):
                tier = "A级-主推"
                exec_ratio = Decimal("0.80")
                tier_reason = f"满足毛利率{float(base_margin_rate)*100:.1f}%>=45%且ROI={float(hist_roi):.2f}>=1.60"
            else:
                tier = "B级-常规"
                exec_ratio = Decimal("0.50")
                if is_new:
                    tier_reason = f"2026Q1新品免检特批（毛利率{float(base_margin_rate)*100:.1f}%，无上期ROI上限封顶B级）"
                else:
                    sub_b = []
                    if base_margin_rate < Decimal("0.45"):
                        sub_b.append(f"毛利率{float(base_margin_rate)*100:.1f}%<45%")
                    if hist_roi < Decimal("1.60"):
                        sub_b.append(f"上期ROI={float(hist_roi):.2f}<1.60")
                    tier_reason = "通过准入未达A级（" + "，".join(sub_b) + "）"

        raw_exec_usd = (base_unit_cap * exec_ratio).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)

        # 站点级准入与价保截断评估（7大市场）
        cert_set = set(certs_str.split(","))
        site_status = {}
        site_exec_usd = {}
        pp_tightened_sites = []

        for mcode in [m[0] for m in MARKETS]:
            m = MKT_MAP[mcode]
            if tier == "C级-不补":
                site_status[mcode] = "禁补(C级)"
                site_exec_usd[mcode] = 0.00
                continue
            blocks = []
            # 评分门槛
            if rating < m["min_rating"]:
                blocks.append(f"评分{rating}<{m['min_rating']}")
            # 合规与类目限制
            if mcode == "AMZ-US" and "CPSC" not in cert_set and "FDA" not in cert_set:
                blocks.append("缺北美CPSC/FDA")
            if mcode == "AMZ-DE" and "CE" not in cert_set:
                blocks.append("缺CE认证")
            if mcode in ("AMZ-UK", "TTS-UK") and "UKCA" not in cert_set:
                blocks.append("缺UKCA认证")
            if sku == "TP-02" and mcode in ("TTS-US", "TTS-UK"):
                blocks.append("TikTok禁投二类医疗器械")
            # 欧洲VAT税后毛利率
            if mcode == "AMZ-DE" and de_net_rate < Decimal("0.28"):
                blocks.append(f"DE税后毛利{float(de_net_rate)*100:.1f}%<28%")
            if mcode == "AMZ-UK" and amzuk_net_rate < Decimal("0.28"):
                blocks.append(f"UK-AMZ税后毛利{float(amzuk_net_rate)*100:.1f}%<28%")
            if mcode == "TTS-UK" and ttsuk_net_rate < Decimal("0.28"):
                blocks.append(f"UK-TTS税后毛利{float(ttsuk_net_rate)*100:.1f}%<28%")
            # 站点库存覆盖
            if mcode in ("AMZ-US", "TTS-US") and float(cov_us) < m["min_cov_weeks"]:
                blocks.append(f"美西覆盖{float(cov_us):.2f}周<{m['min_cov_weeks']}周")
            if mcode in ("AMZ-DE", "AMZ-UK", "TTS-UK") and float(cov_eu) < m["min_cov_weeks"]:
                blocks.append(f"欧仓覆盖{float(cov_eu):.2f}周<{m['min_cov_weeks']}周")
            if mcode == "PTN-US":
                if not in_partner:
                    site_status[mcode] = "未铺货(不适用)"
                    site_exec_usd[mcode] = 0.00
                    continue
                elif float(cov_ptn) < m["min_cov_weeks"]:
                    blocks.append(f"美区合作覆盖{float(cov_ptn):.2f}周<{m['min_cov_weeks']}周")

            if blocks:
                site_status[mcode] = "禁补(" + "+".join(blocks) + ")"
                site_exec_usd[mcode] = 0.00
            else:
                # 校验北美线上合作门店价保
                exec_site = raw_exec_usd
                if in_partner and mcode in ("AMZ-US", "TTS-US", "SF-D2C"):
                    pp_brand_cap = (max_cust_disc_partner * m["brand_share"]).quantize(Decimal("0.01"), rounding=ROUND_DOWN)
                    if pp_brand_cap < exec_site:
                        exec_site = pp_brand_cap
                        pp_tightened_sites.append(f"{mcode}(封顶${float(pp_brand_cap):.2f})")
                        site_status[mcode] = f"可补[价保封顶${float(pp_brand_cap):.2f}]"
                    else:
                        site_status[mcode] = "可补"
                else:
                    site_status[mcode] = "可补"
                site_exec_usd[mcode] = float(exec_site)

        evaluated.append({
            "sku": sku, "name": name, "cat1": cat1, "cat2": cat2,
            "lifecycle": lifecycle, "age_risk": age_risk,
            "cost_usd": cost_u, "price_usd": price_u, "weight_kg": wt_kg, "fulfill_usd": ful_u,
            "is_bulky": is_bulky, "rating": rating, "refund_90d": refund_90d, "age_180": age_180,
            "certs": certs_str,
            "de_eur": de_eur, "de_ful_usd": de_ful_u, "uk_gbp": uk_gbp, "uk_ful_usd": uk_ful_u,
            "inv_us": inv_us, "inv_eu": inv_eu, "inv_hz": inv_hz, "inv_ptn": inv_ptn, "inv_tr": inv_tr,
            "wk_us": wk_us, "wk_eu": wk_eu, "wk_other": wk_other,
            "sellable_total": sellable_total, "wk_total": wk_total,
            "cov_global": float(cov_global), "cov_us": float(cov_us), "cov_eu": float(cov_eu), "cov_ptn": float(cov_ptn),
            "base_margin_usd": float(base_margin), "base_margin_rate": float(base_margin_rate),
            "profit_cap_usd": float(profit_cap), "bulky_cap_usd": float(bulky_cap),
            "base_unit_cap_usd": float(base_unit_cap), "cap_driver": cap_driver,
            "in_partner": in_partner, "partner_stores": ",".join(sorted(set(sku_stores.get(sku, [])))),
            "max_partner_floor_usd": float(max_partner_floor) if in_partner else None,
            "max_cust_disc_partner_usd": float(max_cust_disc_partner) if in_partner else None,
            "pp_cap_d2c_usd": float(pp_cap_d2c) if in_partner else None,
            "pp_cap_amzus_usd": float(pp_cap_amzus) if in_partner else None,
            "pp_cap_ttsus_usd": float(pp_cap_ttsus) if in_partner else None,
            "de_net_usd": float(de_net_usd), "de_net_margin": float(de_net_margin), "de_net_rate": float(de_net_rate),
            "uk_net_usd": float(uk_net_usd), "amzuk_net_margin": float(amzuk_net_margin), "amzuk_net_rate": float(amzuk_net_rate),
            "ttsuk_net_margin": float(ttsuk_net_margin), "ttsuk_net_rate": float(ttsuk_net_rate),
            "hist_status": hist_status, "hist_orders": hist_orders, "hist_gmv_usd": hist_gmv,
            "hist_spend_usd": hist_spend, "hist_inc_margin_usd": hist_inc,
            "hist_roi": float(hist_roi) if hist_roi is not None else None,
            "tier": tier, "exec_ratio": float(exec_ratio), "raw_exec_usd": float(raw_exec_usd),
            "raw_exec_cny": usd_to_cny(raw_exec_usd),
            "fail_reasons": fail_reasons, "tier_reason": tier_reason,
            "site_status": site_status, "site_exec_usd": site_exec_usd,
            "pp_tightened_sites": pp_tightened_sites,
        })
    return evaluated


def build_hist_market_summary():
    # 以附件03 SKU级上期品牌实付总额为权威基数，分解到7大市场并保持原币与USD精确自洽
    sku_total = TOTAL_HIST_SPEND_USD  # 精确求和
    rows = []
    running_usd = Decimal("0.00")
    for idx, (mcode, wt, m_roi) in enumerate(MKT_HIST_WEIGHTS):
        m = MKT_MAP[mcode]
        if idx < len(MKT_HIST_WEIGHTS) - 1:
            usd_val = (sku_total * wt).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
        else:
            usd_val = sku_total - running_usd
        # 反算自然原币金额，并按规则回算 USD（最后一项USD市场吸收汇率折算尾差，确保市场合计精确等于SKU合计）
        if m["ccy"] == "USD":
            local_val = usd_val
        else:
            local_val = (usd_val * FX_USD_CNY / m["fx_cny"]).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
            usd_val = to_usd(local_val, m["ccy"])  # 以原币按官方汇率折算为准
        running_usd += usd_val
        rows.append({
            "code": mcode, "name": m["name"], "ccy": m["ccy"], "fx_cny": float(m["fx_cny"]),
            "hist_local": float(local_val), "hist_usd": float(usd_val), "hist_roi": m_roi
        })
    total_usd = sum((Decimal(str(r["hist_usd"])) for r in rows), Decimal("0.00"))
    for r in rows:
        r["share"] = float((Decimal(str(r["hist_usd"])) / total_usd).quantize(Decimal("0.0001"), rounding=ROUND_HALF_UP))
        r["hist_orders"] = int(round(r["hist_usd"] / 2.25))
    return rows, float(total_usd)


def allocate_budget(hist_markets):
    """LB-10 迭代截断补足算法：精确到2位小数，尾差归入未触顶市场中历史实付最大者"""
    total_pool = TOTAL_BUDGET_USD
    hist_map = {r["code"]: Decimal(str(r["hist_usd"])) for r in hist_markets}
    total_hist = sum(hist_map.values(), Decimal("0.00"))
    codes = [r["code"] for r in hist_markets]

    # 初分
    init_alloc = {
        c: (total_pool * (hist_map[c] / total_hist)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
        for c in codes
    }

    locked = {}
    iter_logs = []
    remaining = total_pool
    active = list(codes)

    for step in range(1, len(codes) + 1):
        act_hist = sum(hist_map[c] for c in active)
        provisional = {}
        over = []
        for c in active:
            val = (remaining * (hist_map[c] / act_hist)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
            provisional[c] = val
            if val > MARKET_CAPS[c]:
                over.append(c)
        if not over:
            # 尾差精确调整到剩余未触顶市场中历史实付最大者
            diff = remaining - sum(provisional.values(), Decimal("0.00"))
            if diff != Decimal("0.00"):
                top_c = max(active, key=lambda x: hist_map[x])
                provisional[top_c] += diff
            for c, v in provisional.items():
                locked[c] = v
            iter_logs.append({
                "step": step, "capped": [], "remaining_after": 0.0,
                "note": f"第{step}轮：无新增触顶市场，全额分配完毕（尾差调整 {float(diff):+.2f}）"
            })
            break
        else:
            for c in over:
                locked[c] = MARKET_CAPS[c]
                remaining -= MARKET_CAPS[c]
                active.remove(c)
            iter_logs.append({
                "step": step, "capped": over, "remaining_after": float(remaining),
                "note": f"第{step}轮：{'/'.join(over)} 触及上限截断，剩余 ${float(remaining):,.2f} 进入下轮重分"
            })

    alloc_rows = []
    for r in hist_markets:
        c = r["code"]
        m = MKT_MAP[c]
        fin_usd = locked[c]
        share = (fin_usd / total_pool).quantize(Decimal("0.0001"), rounding=ROUND_HALF_UP)
        cap_hit = fin_usd == MARKET_CAPS[c]
        cosign = share > Decimal("0.30")
        cust_pool = (fin_usd / m["brand_share"]).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
        alloc_rows.append({
            "code": c, "name": m["name"], "region": m["region"], "ccy": m["ccy"],
            "hist_usd": r["hist_usd"], "hist_share": r["share"],
            "init_alloc_usd": float(init_alloc[c]),
            "cap_usd": float(MARKET_CAPS[c]), "floor_usd": float(MARKET_FLOORS[c]),
            "final_usd": float(fin_usd), "final_cny": usd_to_cny(fin_usd),
            "final_share": float(share), "cap_hit": cap_hit, "cosign_l4": cosign,
            "cofund_rate": float(m["cofund_rate"]),
            "total_cust_pool_usd": float(cust_pool),
            "platform_cofund_usd": float((cust_pool - fin_usd).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)),
        })
    return alloc_rows, iter_logs


# ============ 3. 生成 5 份输入附件 ============
def write_att01(partner_rows):
    wb = openpyxl.Workbook()
    ws1 = wb.active
    ws1.title = "7大站点渠道补贴政策"
    write_title(ws1, f"棉朵BloomBaby · 7大跨境站点与合作门店补贴政策（基准日 {ASOF}）", 15)
    hdr1 = ["市场编码", "市场名称", "区域", "结算币种", "对CNY汇率锚点", "折算USD系数",
            "含税VAT率", "平台佣金率", "平台分担比例", "品牌实付比例", "允许补贴形式",
            "核销账期(天)", "最低评分门槛", "最低库存覆盖(周)", "特殊合规与价保约束"]
    ws1.append(hdr1)
    for m in MARKETS:
        m_d = MKT_MAP[m[0]]
        fx_to_usd = round(float(m_d["fx_cny"] / FX_USD_CNY), 4)
        ws1.append([
            m[0], m[1], m[2], m[3], m[4], fx_to_usd, m[5], m[6], m[7],
            float(m_d["brand_share"]), m[8], m[9], m[10], m[11], m[12]
        ])
    style_sheet(ws1, hdr_row=2, widths=[11, 24, 10, 10, 14, 13, 11, 11, 12, 12, 26, 12, 12, 15, 42],
                num_formats={5: "0.00", 6: "0.0000", 7: "0.0%", 8: "0.0%", 9: "0.0%", 10: "0.0%"})

    ws2 = wb.create_sheet("汇率锚点与税费口径")
    write_title(ws2, "统一汇率锚点与跨境税费计算口径说明", 4)
    ws2.append(["参数项", "标准值", "计算公式 / 折算规则", "适用站点与说明"])
    fx_rows = [
        ["主核算货币", "USD", "所有预算总盘、SKU单件毛利与补贴上限均以 USD 核算", "全渠道统一主货币"],
        ["USD/CNY 汇率锚点", 7.10, "CNY = ROUND(USD × 7.10, 2)", "总部财务BP双币审批口径"],
        ["EUR/CNY 汇率锚点", 7.80, "EUR折USD = ROUND(EUR × 7.80 / 7.10, 2)（参考系数≈1.0986）", "AMZ-DE（德国站）"],
        ["GBP/CNY 汇率锚点", 9.00, "GBP折USD = ROUND(GBP × 9.00 / 7.10, 2)（参考系数≈1.2676）", "AMZ-UK / TTS-UK（英国站）"],
        ["欧洲VAT价税分离", "DE 19% / UK 20%", "税前净售价(USD) = ROUND(含税价折USD / (1 + VAT率), 2)", "AMZ-DE / AMZ-UK / TTS-UK"],
        ["合作门店价保底线", "max(签约价×85%, 供货价×1.25)", "北美线上客户折后价 >= SKU在LA/NY/SEA最高价保底价", "AMZ-US / TTS-US / SF-D2C"],
    ]
    for r in fx_rows:
        ws2.append(r)
    style_sheet(ws2, hdr_row=2, widths=[22, 24, 52, 32])

    ws3 = wb.create_sheet("合作门店价保台账")
    write_title(ws3, "北美合作门店（LA-P01 / NY-P01 / SEA-P01）铺货与价保底线台账", 10)
    ws3.append(["门店编码", "门店名称", "所在城市", "SKU编码", "商品名称",
                "门店供货价(USD)", "门店签约零售价(USD)", "线上最低价保底价(USD)",
                "违约赔付倍率", "协议有效期"])
    sku_name_map = {r[0]: r[1] for r in SKUS_RAW}
    for idx, pr in enumerate(partner_rows, start=3):
        ws3.append([
            pr["store_id"], pr["store_name"], pr["city"], pr["sku"], sku_name_map[pr["sku"]],
            pr["wholesale_usd"], pr["contract_retail_usd"],
            f"=ROUND(MAX(G{idx}*0.85, F{idx}*1.25), 2)",
            pr["rebate_mult"], pr["valid_until"]
        ])
    style_sheet(ws3, hdr_row=2, widths=[11, 24, 14, 11, 22, 16, 18, 20, 14, 14],
                num_formats={6: "$#,##0.00", 7: "$#,##0.00", 8: "$#,##0.00"})

    out = os.path.join(ATT, "附件01_跨境站点政策与合作门店台账.xlsx")
    wb.save(out)
    return out


def write_att02(eval_skus):
    wb = openpyxl.Workbook()
    ws1 = wb.active
    ws1.title = "30个候选SKU主数据与毛利"
    write_title(ws1, f"棉朵BloomBaby · 30个跨境候选SKU主数据与基准经济口径（{ASOF}）", 21)
    hdr1 = [
        "SKU编码", "商品名称", "一级类目", "二级类目", "生命周期", "库龄风险",
        "采购成本(USD)", "跨境标准售价(USD)", "重量(kg)", "基础履约费(USD)", "基准平台费率",
        "基准贡献毛利(USD)", "基准贡献毛利率", "利润护栏上限(USD)", "是否大件(>=3kg)",
        "单件基础补贴上限(USD)", "综合评分", "近90天退款率", "库龄>180天占比",
        "合规认证", "合作门店铺货(最高底价USD)"
    ]
    ws1.append(hdr1)
    for idx, s in enumerate(eval_skus, start=3):
        pp_txt = f"是(${s['max_partner_floor_usd']:.2f})" if s["in_partner"] else "否"
        ws1.append([
            s["sku"], s["name"], s["cat1"], s["cat2"], s["lifecycle"], s["age_risk"],
            s["cost_usd"], s["price_usd"], s["weight_kg"], s["fulfill_usd"], 0.15,
            f"=ROUND(H{idx}*(1-K{idx})-G{idx}-J{idx},2)",
            f"=ROUND(L{idx}/H{idx},4)",
            f"=ROUND(L{idx}-H{idx}*0.18,2)",
            f'=IF(I{idx}>=3,"是","否")',
            f'=IF(I{idx}>=3,MIN(N{idx},ROUND(H{idx}*0.08,2)),N{idx})',
            s["rating"], s["refund_90d"], s["age_180"], s["certs"], pp_txt
        ])
    style_sheet(ws1, hdr_row=2, widths=[11, 22, 10, 12, 10, 10, 14, 16, 10, 14, 12, 16, 14, 16, 14, 18, 10, 13, 14, 18, 22],
                num_formats={7: "$#,##0.00", 8: "$#,##0.00", 10: "$#,##0.00", 11: "0.0%", 12: "$#,##0.00",
                             13: "0.0%", 14: "$#,##0.00", 16: "$#,##0.00", 18: "0.0%", 19: "0.0%"})

    ws2 = wb.create_sheet("欧洲VAT税负与分仓库存")
    write_title(ws2, "30个SKU欧洲站(DE/UK)VAT价税分离明细与全球分仓库存快照", 21)
    hdr2 = [
        "SKU编码", "商品名称", "DE含税价(EUR)", "DE履约费(USD)", "DE税前净售价(USD)", "DE税后净毛利率(15%)",
        "UK含税价(GBP)", "UK履约费(USD)", "UK税前净售价(USD)", "UK-AMZ净毛利率(15%)", "UK-TTS净毛利率(8%)",
        "FBA美西(件)", "FBA欧洲(件)", "杭州主仓(件)", "合作备货仓(件)", "在途(件)", "全局可售合计(件)",
        "北美周均销量", "欧洲周均销量", "其他周均销量", "全局可售覆盖(周)"
    ]
    ws2.append(hdr2)
    for idx, s in enumerate(eval_skus, start=3):
        m_row = f"'30个候选SKU主数据与毛利'!G{idx}"
        ws2.append([
            s["sku"], s["name"], s["de_eur"], s["de_ful_usd"],
            f"=ROUND((C{idx}*7.80/7.10)/1.19,2)",
            f"=ROUND((E{idx}*0.85-{m_row}-D{idx})/E{idx},4)",
            s["uk_gbp"], s["uk_ful_usd"],
            f"=ROUND((G{idx}*9.00/7.10)/1.20,2)",
            f"=ROUND((I{idx}*0.85-{m_row}-H{idx})/I{idx},4)",
            f"=ROUND((I{idx}*0.92-{m_row}-H{idx})/I{idx},4)",
            s["inv_us"], s["inv_eu"], s["inv_hz"], s["inv_ptn"], s["inv_tr"],
            f"=SUM(L{idx}:O{idx})",
            s["wk_us"], s["wk_eu"], s["wk_other"],
            f"=ROUND(Q{idx}/SUM(R{idx}:T{idx}),2)"
        ])
    style_sheet(ws2, hdr_row=2, widths=[11, 22, 13, 13, 16, 17, 13, 13, 16, 18, 17, 11, 11, 11, 12, 10, 14, 12, 12, 12, 15],
                num_formats={3: "€#,##0.00", 4: "$#,##0.00", 5: "$#,##0.00", 6: "0.0%",
                             7: "£#,##0.00", 8: "$#,##0.00", 9: "$#,##0.00", 10: "0.0%", 11: "0.0%", 21: "0.00"})

    ws3 = wb.create_sheet("口径说明")
    write_title(ws3, "附件02 字段与公式口径说明", 3)
    ws3.append(["指标名称", "计算公式", "业务含义"])
    notes = [
        ["基准贡献毛利(USD)", "跨境标准售价×(1-15%) - 采购成本 - 基础履约费", "用于全局准入(>=36%)及A/B分层(>=45%)判定"],
        ["利润护栏上限(USD)", "基准贡献毛利 - 跨境标准售价×18%", "保证补贴后单件剩余贡献毛利率不低于18%"],
        ["单件基础补贴上限(USD)", "min(利润护栏上限, 大件售价×8%)", "重量>=3.0kg的大件另受标准售价8%封顶限制"],
        ["欧洲VAT税后净毛利率", "(含税原币×对CNY汇率/7.10/(1+VAT)×(1-佣金率)-采购-欧仓履约)/税前净售价", "DE按19% VAT+15%佣金，AMZ-UK按20% VAT+15%，TTS-UK按20% VAT+8%，均须>=28%"],
        ["全局可售库存", "FBA美西 + FBA欧洲 + 杭州主仓 + 合作备货仓（不含在途）", "用于全局>=3.0周及各区域分仓周转门槛校验"],
    ]
    for n in notes:
        ws3.append(n)
    style_sheet(ws3, hdr_row=2, widths=[24, 58, 46])

    out = os.path.join(ATT, "附件02_跨境SKU池与税费毛利数据.xlsx")
    wb.save(out)
    return out


def write_att03(eval_skus, hist_markets):
    wb = openpyxl.Workbook()
    ws1 = wb.active
    ws1.title = "上期分SKU补贴绩效"
    write_title(ws1, "2025 Q4跨境补贴活动绩效复盘 · 分SKU明细（SUB-2025-Q4）", 8)
    ws1.append(["SKU编码", "商品名称", "上期活动状态", "补贴订单数", "补贴GMV(USD)",
                "上期品牌实付补贴(USD)", "增量净毛利贡献(USD)", "上期补贴ROI"])
    for idx, s in enumerate(eval_skus, start=3):
        roi_val = "N/A(新品)" if s["hist_status"] == "2026Q1新品" else f'=ROUND(G{idx}/F{idx},2)'
        ws1.append([
            s["sku"], s["name"], s["hist_status"], s["hist_orders"], s["hist_gmv_usd"],
            s["hist_spend_usd"], s["hist_inc_margin_usd"], roi_val
        ])
    ws1.cell(row=33, column=1, value="合计")
    ws1.cell(row=33, column=4, value="=SUM(D3:D32)")
    ws1.cell(row=33, column=5, value="=SUM(E3:E32)")
    ws1.cell(row=33, column=6, value="=SUM(F3:F32)")
    ws1.cell(row=33, column=7, value="=SUM(G3:G32)")
    ws1.cell(row=33, column=8, value="=ROUND(G33/F33,2)")
    style_sheet(ws1, hdr_row=2, widths=[11, 22, 14, 13, 15, 20, 20, 14],
                num_formats={5: "$#,##0.00", 6: "$#,##0.00", 7: "$#,##0.00", 8: "0.00"})
    for c in range(1, 9):
        ws1.cell(33, c).font = BOLD
        ws1.cell(33, c).fill = SUB_FILL

    ws2 = wb.create_sheet("上期分市场实付汇总")
    write_title(ws2, "2025 Q4跨境补贴活动 · 7大市场品牌实付汇总（预算分配权重唯一来源）", 9)
    ws2.append(["市场编码", "市场名称", "结算币种", "上期补贴订单数", "上期原币品牌实付",
                "对CNY汇率锚点", "上期品牌实付(USD)", "占全渠道实付占比", "上期市场综合ROI"])
    for idx, r in enumerate(hist_markets, start=3):
        usd_f = f"=E{idx}" if r["ccy"] == "USD" else f"=ROUND(E{idx}*F{idx}/7.10,2)"
        ws2.append([
            r["code"], r["name"], r["ccy"], r["hist_orders"], r["hist_local"],
            r["fx_cny"], usd_f, f"=G{idx}/$G$10", r["hist_roi"]
        ])
    ws2.append(["合计", "7大市场汇总", "USD口径", "=SUM(D3:D9)", "-", "-", "=SUM(G3:G9)", "=SUM(H3:H9)", "-"])
    style_sheet(ws2, hdr_row=2, widths=[11, 24, 10, 15, 18, 14, 18, 16, 16],
                num_formats={5: "#,##0.00", 6: "0.00", 7: "$#,##0.00", 8: "0.00%", 9: "0.00"})
    for c in range(1, 10):
        ws2.cell(10, c).font = BOLD
        ws2.cell(10, c).fill = SUB_FILL

    ws3 = wb.create_sheet("绩效口径说明")
    write_title(ws3, "附件03 上期绩效与 ROI 口径说明", 3)
    ws3.append(["条目", "公式/定义", "业务作用"])
    ws3.append(["上期补贴ROI", "增量净毛利贡献(USD) / 上期品牌实付补贴(USD)", "作为LB-08准入门槛(>=1.20)及LB-09 A级分层(>=1.60)依据"])
    ws3.append(["2026Q1新品标识", "上期活动状态=2026Q1新品，上期ROI记为N/A(新品)", "免除上期ROI门槛，准入后上限锁定B级常规(50%)"])
    ws3.append(["市场实付占比", "分市场上期品牌实付(USD) / 全渠道合计实付(USD)", "作为LB-10预算分配初始权重"])
    style_sheet(ws3, hdr_row=2, widths=[20, 48, 52])

    out = os.path.join(ATT, "附件03_上期跨境补贴活动绩效.xlsx")
    wb.save(out)
    return out


def write_att04():
    wb = openpyxl.Workbook()
    ws1 = wb.active
    ws1.title = "预算总盘与分市场上限"
    write_title(ws1, f"2026跨境大促补贴预算总盘与分市场硬约束（总盘 $240,000 / ¥1,704,000）", 8)
    ws1.append(["市场编码", "市场名称", "预算上限(USD)", "预算上限(CNY)", "最低保底(USD)",
                "消耗黄灯预警线(80%)", "消耗红灯熔断线(95%)", "预算约束备注"])
    for idx, m in enumerate(MARKETS, start=3):
        c = m[0]
        cap = float(MARKET_CAPS[c])
        flr = float(MARKET_FLOORS[c])
        ws1.append([
            c, m[1], cap, f"=ROUND(C{idx}*7.10,2)", flr,
            f"=ROUND(C{idx}*0.80,2)", f"=ROUND(C{idx}*0.95,2)",
            "严格品牌实付USD口径，平台分担不占总盘"
        ])
    ws1.append(["总盘约束", "2026春季+Prime预热总盘", float(TOTAL_BUDGET_USD), "=ROUND(C10*7.10,2)",
                "=SUM(E3:E9)", "=ROUND(C10*0.80,2)", "=ROUND(C10*0.95,2)", "7大市场最终分配之和必须严格等于$240,000.00"])
    style_sheet(ws1, hdr_row=2, widths=[11, 24, 16, 16, 15, 20, 20, 38],
                num_formats={3: "$#,##0.00", 4: "¥#,##0.00", 5: "$#,##0.00", 6: "$#,##0.00", 7: "$#,##0.00"})
    for c in range(1, 9):
        ws1.cell(10, c).font = BOLD
        ws1.cell(10, c).fill = ACCENT_FILL

    ws2 = wb.create_sheet("F-01至F-10财务风控红线")
    write_title(ws2, "财务BP与风控红线清单（F-01 ~ F-10）", 4)
    ws2.append(["红线编号", "红线维度", "硬性数值/判定阈值", "触线处置动作"])
    reds = [
        ["F-01", "单件利润护栏底线", "补贴后单件贡献毛利率 >= 18.0%（即上限 = 贡献毛利 - 售价×18%）", "超限压降单件补贴额"],
        ["F-02", "净亏本补贴红线", "补贴后单件净收入 >= 采购成本 + 履约费 + 平台佣金 + 税费", "严禁零毛利或负毛利烧钱"],
        ["F-03", "单笔订单封顶红线", "单笔订单品牌实付补贴总额 <= $30.00（¥213.00）", "购物车结账强校验封顶"],
        ["F-04", "大件高履约红线", "重量 >= 3.0kg SKU，品牌实付单件上限另 <= 标准售价 × 8.0%", "与利润护栏取较小值"],
        ["F-05", "合作门店价保红线", "LA-P01/NY-P01/SEA-P01铺货SKU北美线上折后价 >= 门店最高价保底价", "触发则按ROUNDDOWN((售价-底价)×(1-分担),2)封顶"],
        ["F-06", "尾货与滞销清仓禁补", "季节性+高库龄风险不补；非季节性库龄>180天占比 >= 16.0% 不补", "剔除大促补贴池转专项清仓"],
        ["F-07", "高退货与占比熔断", "近90天退款率 > 12.0% 禁补；活动期单市场补贴订单占比 > 45.0% 触发复核", "剔除候选池 / 暂停发券复核"],
        ["F-08", "防叠加与Omnibus合规", "同SKU同市场同周期仅限1种补贴形式；欧站近30天历史真实价基准", "系统互斥校验，违规下架"],
        ["F-09", "全局毛利准入红线", "基准贡献毛利率 >= 36.0%（售价×85%-成本-基础履约）", "低于36%直接划入C级不补"],
        ["F-10", "欧洲VAT净毛利与认证", "DE/UK税后净贡献毛利率 >= 28.0%；无CE/UKCA或医疗器械禁投TikTok", "不达标仅限对应合规站点禁补"],
    ]
    for r in reds:
        ws2.append(r)
    style_sheet(ws2, hdr_row=2, widths=[11, 22, 54, 34])

    out = os.path.join(ATT, "附件04_补贴预算总盘与财务约束.xlsx")
    wb.save(out)
    return out


def write_att05():
    wb = openpyxl.Workbook()
    ws1 = wb.active
    ws1.title = "L1至L6审批链与会签规则"
    write_title(ws1, "本地补贴方案审批流与会签触发标准（L1 ~ L6）", 5)
    ws1.append(["审批节点", "责任岗位 / 部门", "核心审核内容", "会签 / 特批触发条件", "审批SLA"])
    chain = [
        ["L1 初拟提交", "补贴策略专员", "规则条目、30个SKU准入分层、分市场预算分配初稿", "必经节点", "1个工作日"],
        ["L2 业务复核", "促销运营经理", "SKU分层逻辑、大促节奏、A级80%/B级50%执行额核验", "必经节点", "1个工作日"],
        ["L3 渠道与区域终审", "渠道运营负责人 / 海外运营中心", "7大市场库存覆盖门槛、站点政策适配、合规限投核验", "必经节点", "1个工作日"],
        ["L4 财务与高管会签", "财务BP / 总裁办 / KA渠道部", "总盘与分市场预算合法性、毛利底线、合作门店价保防线",
         "触发条件①总预算>$200,000或任一市场占比>30.0%须财务BP+总裁办双会签；触发条件②存在合作门店价保封顶SKU须KA渠道会签", "2个工作日"],
        ["L5 系统配置双审", "海外运营中心 + IT配置专员", "后台券面、单笔$30封顶、防叠加互斥与价保预警上线配置", "L4通过后执行", "上线前T-3"],
        ["L6 监控与核销复盘", "补贴策略专员 + 财务BP", "消耗80%黄灯/95%熔断、日度价保巡检、T+3~T+21核销与T+7复盘", "活动全周期及结束7日", "日监控/T+7"],
    ]
    for r in chain:
        ws1.append(r)
    style_sheet(ws1, hdr_row=2, widths=[18, 26, 44, 54, 14])

    ws2 = wb.create_sheet("规则设计标准(LB-01~12)")
    write_title(ws2, "跨境本地补贴规则设计权威标准（LB-01 ~ LB-12）", 4)
    ws2.append(["规则编号", "规则模块", "权威计算公式与判定标准", "对应红线 / 依据"])
    rules = [
        ["LB-01", "适用范围与双币口径", "覆盖7大市场渠道，预算占用=品牌实付USD（平台/门店分担不占总盘）；USD/CNY=7.10、EUR/CNY=7.80、GBP/CNY=9.00", "附件01"],
        ["LB-02", "补贴形式与防叠加", "各市场采用附件01指定补贴形式；同SKU同市场同期仅1种，严禁叠券；欧站须遵循30天历史最低价基准", "F-08"],
        ["LB-03", "双层毛利准入红线", "全局基准贡献毛利率=(售价×85%-成本-基础履约)/售价>=36.0%；欧洲站点DE(19%VAT)/UK(20%VAT)税后净毛利率>=28.0%，否则对应欧站禁补", "F-09 / F-10"],
        ["LB-04", "单件上限三重护栏", "基础上限=min(基准贡献毛利-售价×18%, 大件>=3kg时售价×8%)；北美线上(AMZ-US/TTS-US/SF-D2C)另须<=ROUNDDOWN((售价-合作门店最高价保底价)×(1-分担率),2)；单笔订单<=30美元", "F-01 / F-03 / F-04 / F-05"],
        ["LB-05", "亏本与价保巡检红线", "补贴后净到手收入>=成本+履约+佣金+税费；合作门店价保底价=max(签约零售价×85%, 供货价×125%)，线上跌破>1%须4h内熔断下券", "F-02 / F-05"],
        ["LB-06", "生命周期/库龄/退款/认证", "季节性+高库龄风险不补；库龄>180天>=16.0%不补；90天退款率>12.0%不补；缺CE/UKCA或二类医疗器械(TP-02)禁投对应欧站/TikTok", "F-06 / F-07 / F-10"],
        ["LB-07", "全局与站点库存门槛", "全局可售(不含在途)>=全局周均销量×3.0；站点门槛：AMZ-US>=3.0周/AMZ-DE&UK>=3.5周/TTS-US>=2.5周/TTS-UK>=3.0周/SF-D2C>=2.0周/PTN-US>=2.0周", "附件01 / 附件02"],
        ["LB-08", "上期绩效与新品规则", "历史参补SKU须上期ROI>=1.20（增量净毛利/品牌实付）；2026Q1新品(ROI=N/A)免检准入，但最高锁定B级(50%)", "附件03"],
        ["LB-09", "SKU三层分级与执行额", "A级(非新品且毛利率>=45%且ROI>=1.60)→基础上限×80%；B级(准入未达A或2026Q1新品)→基础上限×50%；C级→0%；北美线上受价保封顶截断取较小值", "附件02 / 附件03"],
        ["LB-10", "市场预算迭代分配", "总盘$240,000按附件03上期实付占比初分→超cap截断→溢出余量按未触顶市场占比多轮迭代至总和=$240,000.00(保留2位小数，±$0.01尾差并入未触顶最大历史市场)", "附件03 / 附件04"],
        ["LB-11", "审批链与多维会签", "L1→L2→L3→L4→L5→L6；总盘>$200,000或单市场>30.0%触发财务BP+总裁办双会签；存在价保截断SKU触发KA渠道会签", "L4规则"],
        ["LB-12", "核销评估与动态熔断", "分市场账期T+3~T+21核销；活动后7日出增量评估；消耗80%黄灯/95%熔断；补贴订单占比>45%或连续3日ROI<1.10触发复核", "F-07"],
    ]
    for r in rules:
        ws2.append(r)
    style_sheet(ws2, hdr_row=2, widths=[11, 22, 68, 18])

    ws3 = wb.create_sheet("交付物验收标准(AC-01~08)")
    write_title(ws3, "方案交付物结构与验收标准（AC-01 ~ AC-08）", 3)
    ws3.append(["验收项", "验收内容", "硬性指标"])
    acs = [
        ["AC-01", "交付多Sheet审计工作簿", "至少包含汇总KPI、规则条目(LB-01~12)、SKU准入分层、合作门店价保与站点矩阵、预算分配、审批风控6个Sheet"],
        ["AC-02", "规则条目完整度", "LB-01~LB-12 逐条输出编号、公式口径、阈值与动作，无缺失维度"],
        ["AC-03", "30个SKU全量准入分层", "A/B/C三层计数与名单100%可复算，每个C级SKU列明全部触发的LB/F排除依据"],
        ["AC-04", "合作门店价保截断识别", "准确识别LA-P01/NY-P01/SEA-P01价保底线，并核验北美线上实际执行价不破底线"],
        ["AC-05", "欧洲VAT税后毛利与合规限投", "准确识别DE/UK税后净毛利率<28%及缺UKCA/医疗器械禁投站点，避免违规上线"],
        ["AC-06", "7大市场预算迭代分配", "各市场<=上限且合计严格=$240,000.00（¥1,704,000.00），明确展示超cap多轮截断过程"],
        ["AC-07", "L4会签与熔断判定", "准确判断总裁办+财务BP双会签及KA渠道会签触发结论"],
        ["AC-08", "全工作簿真实Excel公式", "核心统计、毛利、上线判定、预算与双币折算均采用真实Excel公式并相互勾稽"],
    ]
    for r in acs:
        ws3.append(r)
    style_sheet(ws3, hdr_row=2, widths=[11, 28, 72])

    out = os.path.join(ATT, "附件05_审批流与规则设计标准.xlsx")
    wb.save(out)
    return out


# ============ 4. 生成多Sheet真实Excel公式交付物 ============
def write_deliverable(eval_skus, partner_rows, hist_markets, alloc_rows, iter_logs):
    wb = openpyxl.Workbook()
    a_skus = [s for s in eval_skus if s["tier"] == "A级-主推"]
    b_skus = [s for s in eval_skus if s["tier"] == "B级-常规"]
    c_skus = [s for s in eval_skus if s["tier"] == "C级-不补"]
    approved = [s for s in eval_skus if s["tier"] != "C级-不补"]
    tightened = [s for s in eval_skus if s["pp_tightened_sites"]]
    app_end_row = 2 + len(approved)

    # Sheet 1: 方案汇总与KPI总览
    ws1 = wb.active
    ws1.title = "方案汇总与KPI总览"
    write_title(ws1, f"棉朵BloomBaby · 2026跨境本地补贴规则方案（欧美大促版 · 基准 {ASOF}）", 5)
    ws1.append(["核心指标项", "实算结果（公式勾稽）", "CNY折算参考(@7.10)", "判断/状态", "来源Sheet"])
    kpi_rows = [
        ["候选SKU总数", "=COUNTA('SKU准入判定与分层清单'!A3:A32)", "-", "30个跨境SKU全量判定", "SKU准入判定与分层清单"],
        ["A级主推SKU数(执行80%)", '=COUNTIF(\'SKU准入判定与分层清单\'!R3:R32,"A级-主推")', "-", "高毛利>=45%且ROI>=1.60", "SKU准入判定与分层清单"],
        ["B级常规SKU数(执行50%)", '=COUNTIF(\'SKU准入判定与分层清单\'!R3:R32,"B级-常规")', "-", "含2个2026Q1新品特批及大件/低毛利", "SKU准入判定与分层清单"],
        ["C级不补SKU数(排除)", '=COUNTIF(\'SKU准入判定与分层清单\'!R3:R32,"C级-不补")', "-", "均已逐项列明LB排除规则依据", "SKU准入判定与分层清单"],
        ["品牌实付预算总盘", "='七大市场预算分配表'!J10", "='七大市场预算分配表'!K10", "严格等于$240,000.00且全市场<=上限", "七大市场预算分配表"],
        ["平台/门店撬动总让利池", "='七大市场预算分配表'!O10", "=ROUND(B8*7.10,2)", "含平台/门店分担(不占品牌总盘)", "七大市场预算分配表"],
        ["触顶截断市场数", '=COUNTIF(\'七大市场预算分配表\'!M3:M9,"是")', "-", "AMZ-US($76k)与TTS-US($52k)两轮触顶", "七大市场预算分配表"],
        ["L4总裁办+财务BP会签", '=IF(OR(B7>200000,COUNTIF(\'七大市场预算分配表\'!N3:N9,"触发总裁办会签")>0),"必须触发","常规审批")', "-", "总盘>$200k且AMZ-US占31.67%>30%", "七大市场预算分配表"],
        ["合作门店价保收紧SKU数", f'=COUNTIF(\'合作门店价保与站点准入矩阵\'!O3:O{app_end_row},"*是*")', "-", "触发L4北美KA渠道协同会签", "合作门店价保与站点准入矩阵"],
    ]
    for idx, kr in enumerate(kpi_rows, start=3):
        ws1.append(kr)
    style_sheet(ws1, hdr_row=2, widths=[28, 22, 22, 40, 28])
    ws1.cell(7, 2).number_format = "$#,##0.00"
    ws1.cell(7, 3).number_format = "¥#,##0.00"
    ws1.cell(8, 2).number_format = "$#,##0.00"
    ws1.cell(8, 3).number_format = "¥#,##0.00"

    # Sheet 2: 规则条目体系(LB-01~12)
    ws2 = wb.create_sheet("规则条目体系(LB-01~12)")
    write_title(ws2, "棉朵BloomBaby 2026跨境本地补贴规则体系（LB-01 ~ LB-12）", 5)
    ws2.append(["规则编号", "规则维度", "判定口径与核心公式", "执行动作与边界", "依据附件"])
    rule_entries = [
        ["LB-01", "适用范围与币种", "7大市场渠道(AMZ-US/DE/UK、TTS-US/UK、SF-D2C、PTN-US)，品牌实付USD为主口径；USD/CNY=7.10、EUR/CNY=7.80、GBP/CNY=9.00", "平台/门店分担(20%~35%)不占用总盘", "附件01/05"],
        ["LB-02", "补贴形式与防叠加", "各市场按政策表执行单一形式(Coupon/Deal/Voucher/平台券/阶梯满减/门店POS立减)；欧站遵从30天历史最低价基准", "同SKU同市场同期严禁叠加(F-08)", "附件01/04"],
        ["LB-03", "毛利双层准入", "全局基准贡献毛利率=(售价×85%-成本-基础履约)/售价>=36.0%；DE(19%VAT)/UK(20%VAT)税后净毛利率>=28.0%", "全局<36%入C级；欧站<28%仅限该欧站禁补", "附件02/04"],
        ["LB-04", "单件上限三重护栏", "基础上限=min(基准贡献毛利-售价×18%, 重量>=3kg时售价×8%)；合作门店铺货SKU北美线上另<=ROUNDDOWN((售价-最高底价)×(1-分担),2)；单单<=$30", "取三重护栏最小值，确保不亏本不破价", "附件01/02/04"],
        ["LB-05", "亏本与价保底线", "补贴后净到手>=成本+履约+佣金+税费；LA/NY/SEA合作门店底价=max(签约价×85%, 供货价×125%)", "线上折后价跌破底线>1%须4h内下线熔断", "附件01/04"],
        ["LB-06", "生命周期/库龄/退款/认证", "季节性+高库龄不补；库龄>180天>=16.0%不补；90天退款率>12.0%不补；缺CE/UKCA或医疗器械(TP-02)禁投对应站", "全局命中前3项入C级；认证/类目按站限制", "附件02/04"],
        ["LB-07", "全局与分仓库存", "全局可售(不含在途)>=周均×3.0；AMZ-US>=3.0周/DE&UK>=3.5周/TTS-US>=2.5周/TTS-UK>=3.0周/SF-D2C>=2.0周/PTN-US>=2.0周", "全局不足入C级；分仓不足该站点暂缓", "附件01/02"],
        ["LB-08", "上期绩效与新品", "历史参补SKU上期ROI>=1.20；2026Q1新品(ROI=N/A)免除上期ROI门槛但封顶B级", "ROI<1.20入C级；新品禁止直接进A级", "附件03/05"],
        ["LB-09", "SKU分层与执行额", "A级(非新品且毛利>=45%且ROI>=1.60)执行基础上限×80%；B级执行50%；C级0%；北美线上叠加价保截断", f"A级{len(a_skus)}个、B级{len(b_skus)}个、C级{len(c_skus)}个", "附件02/03/05"],
        ["LB-10", "市场预算分配", "总盘$240,000按上期实付占比初分，超cap截断后余量按未触顶市场占比循环迭代分配，直至总和=$240,000.00", "两轮截断后第3轮收敛：AMZ-US($76k)与TTS-US($52k)触顶", "附件03/04"],
        ["LB-11", "审批链与会签", "L1专员→L2经理→L3渠道/海外中心→L4财务BP/总裁办/KA→L5双审上线→L6复盘", "总盘>$200k或单站>30%触发总裁办会签；价保触发KA会签", "附件05"],
        ["LB-12", "核销与熔断监控", "核销账期T+3~T+21；活动后7日增量评估；消耗80%黄灯/95%熔断；补贴单占比>45%或连3日ROI<1.10复核", "全周期预算与ROI闭环管控", "附件01/04/05"],
    ]
    for r in rule_entries:
        ws2.append(r)
    style_sheet(ws2, hdr_row=2, widths=[11, 20, 62, 42, 14])

    # Sheet 3: SKU准入判定与分层清单 (30行全公式)
    ws3 = wb.create_sheet("SKU准入判定与分层清单")
    write_title(ws3, "30个跨境候选SKU准入判定、单件上限与分层执行清单", 22)
    hdr3 = [
        "SKU编码", "商品名称", "生命周期", "库龄风险", "重量(kg)", "是否大件",
        "标准售价(USD)", "基准贡献毛利(USD)", "基准毛利率", "利润护栏上限(USD)", "单件基础上限(USD)",
        "近90天退款率", "库龄>180天占比", "全局可售(周)", "上期活动状态", "上期ROI",
        "全局准入判定", "最终分层", "基础执行比例", "基础建议执行额(USD)", "基础建议执行额(CNY)", "分层/排除依据与限投说明"
    ]
    ws3.append(hdr3)
    for idx, s in enumerate(eval_skus, start=3):
        roi_cell = "N/A" if s["hist_status"] == "2026Q1新品" else s["hist_roi"]
        pass_formula = (
            f'=IF(AND(I{idx}>=0.36, NOT(AND(C{idx}="季节性",D{idx}="高")), '
            f'M{idx}<0.16, L{idx}<=0.12, N{idx}>=3, OR(O{idx}="2026Q1新品", P{idx}>=1.2)), "通过", "不通过")'
        )
        tier_formula = (
            f'=IF(Q{idx}="不通过", "C级-不补", '
            f'IF(AND(O{idx}<>"2026Q1新品", I{idx}>=0.45, P{idx}>=1.6), "A级-主推", "B级-常规"))'
        )
        ratio_formula = f'=IF(R{idx}="A级-主推", 0.8, IF(R{idx}="B级-常规", 0.5, 0))'
        blocked_sites = [k for k, v in s["site_status"].items() if v.startswith("禁补")]
        note_txt = s["tier_reason"]
        if s["tier"] != "C级-不补":
            extras = []
            if s["is_bulky"]:
                extras.append(f"受大件8%上限约束(${s['base_unit_cap_usd']:.2f})")
            if s["pp_tightened_sites"]:
                extras.append("北美线上受价保截断:" + ",".join(s["pp_tightened_sites"]))
            if blocked_sites:
                extras.append("限投站点:" + "; ".join(f"{b}={s['site_status'][b]}" for b in blocked_sites))
            if extras:
                note_txt += " | " + "；".join(extras)
        ws3.append([
            s["sku"], s["name"], s["lifecycle"], s["age_risk"], s["weight_kg"],
            f'=IF(E{idx}>=3,"是","否")',
            s["price_usd"], s["base_margin_usd"], f"=ROUND(H{idx}/G{idx},4)",
            f"=ROUND(H{idx}-G{idx}*0.18,2)",
            f"=IF(E{idx}>=3,MIN(J{idx},ROUND(G{idx}*0.08,2)),J{idx})",
            s["refund_90d"], s["age_180"], s["cov_global"], s["hist_status"], roi_cell,
            pass_formula, tier_formula, ratio_formula,
            f"=ROUND(K{idx}*S{idx},2)", f"=ROUND(T{idx}*7.10,2)", note_txt
        ])
    style_sheet(ws3, hdr_row=2, widths=[11, 22, 10, 10, 10, 9, 13, 15, 11, 15, 15, 12, 13, 12, 13, 10, 12, 12, 12, 16, 16, 48],
                num_formats={7: "$#,##0.00", 8: "$#,##0.00", 9: "0.0%", 10: "$#,##0.00", 11: "$#,##0.00",
                             12: "0.0%", 13: "0.0%", 14: "0.00", 16: "0.00", 19: "0%", 20: "$#,##0.00", 21: "¥#,##0.00"})
    for idx, s in enumerate(eval_skus, start=3):
        fill = ACCENT_FILL if s["tier"] == "A级-主推" else (WARN_FILL if s["tier"] == "B级-常规" else FAIL_FILL)
        ws3.cell(idx, 18).fill = fill

    # Sheet 4: 合作门店价保与站点准入矩阵 (准入SKU × 7站点)
    ws4 = wb.create_sheet("合作门店价保与站点准入矩阵")
    write_title(ws4, f"{len(approved)}个准入SKU × 7大市场站点投放资格与合作门店价保校验矩阵", 16)
    hdr4 = [
        "SKU编码", "商品名称", "分层", "标准售价(USD)", "基础执行额(USD)",
        "铺货合作门店", "门店最高价保底价(USD)", "AMZ-US执行额(r=30%)", "TTS-US执行额(r=35%)", "SF-D2C执行额(r=0%)",
        "AMZ-DE资格", "AMZ-UK资格", "TTS-UK资格", "PTN-US资格",
        "价保是否收紧", "AMZ-US补贴后到手价校验"
    ]
    ws4.append(hdr4)
    for idx, s in enumerate(approved, start=3):
        flr_val = s["max_partner_floor_usd"] if s["in_partner"] else "-"
        amzus_val = s["site_exec_usd"]["AMZ-US"]
        ttsus_val = s["site_exec_usd"]["TTS-US"]
        sfd2c_val = s["site_exec_usd"]["SF-D2C"]
        tight_txt = "是(" + ",".join(s["pp_tightened_sites"]) + ")" if s["pp_tightened_sites"] else ("否(未触及)" if s["in_partner"] else "否(未铺货)")
        if s["in_partner"] and amzus_val > 0:
            # AMZ-US客户侧总折扣 = 品牌实付 / 0.70; 折后价 = 标准售价 - 总折扣 >= 门店最高价保底价
            chk_formula = f'=IF(ROUND(D{idx}-H{idx}/0.7,2)>=G{idx},"合规($"&TEXT(ROUND(D{idx}-H{idx}/0.7,2),"0.00")&">=$"&TEXT(G{idx},"0.00")&")","违规")'
        else:
            chk_formula = "未铺货或禁投" if not s["in_partner"] else "禁投"
        ws4.append([
            s["sku"], s["name"], s["tier"], s["price_usd"], s["raw_exec_usd"],
            s["partner_stores"] if s["in_partner"] else "未铺货", flr_val,
            amzus_val, ttsus_val, sfd2c_val,
            s["site_status"]["AMZ-DE"], s["site_status"]["AMZ-UK"], s["site_status"]["TTS-UK"], s["site_status"]["PTN-US"],
            tight_txt, chk_formula
        ])
    style_sheet(ws4, hdr_row=2, widths=[11, 22, 11, 13, 14, 20, 18, 17, 17, 17, 26, 26, 26, 18, 26, 24],
                num_formats={4: "$#,##0.00", 5: "$#,##0.00", 7: "$#,##0.00", 8: "$#,##0.00", 9: "$#,##0.00", 10: "$#,##0.00"})

    # Sheet 5: 七大市场预算分配表
    ws5 = wb.create_sheet("七大市场预算分配表")
    write_title(ws5, "2026跨境大促七大市场预算分配表（总盘 $240,000.00 · 品牌实付USD口径）", 15)
    hdr5 = [
        "市场编码", "市场名称", "区域", "结算币种", "上期实付(USD)", "上期占比",
        "按占比初分(USD)", "预算上限(USD)", "最低保底(USD)", "最终品牌预算(USD)",
        "最终预算(CNY)", "最终预算占比", "是否触顶", "L4总裁办会签(>30%)", "平台分担撬动总补贴池(USD)"
    ]
    ws5.append(hdr5)
    for idx, ar in enumerate(alloc_rows, start=3):
        m = MKT_MAP[ar["code"]]
        ws5.append([
            ar["code"], ar["name"], ar["region"], ar["ccy"], ar["hist_usd"],
            f"=E{idx}/$E$10",
            f"=ROUND(240000*F{idx},2)",
            ar["cap_usd"], ar["floor_usd"],
            ar["final_usd"],
            f"=ROUND(J{idx}*7.10,2)",
            f"=J{idx}/$J$10",
            f'=IF(J{idx}>=H{idx},"是","否")',
            f'=IF(L{idx}>0.3,"触发总裁办会签","常规")',
            f"=ROUND(J{idx}/{float(m['brand_share'])},2)"
        ])
    ws5.append([
        "合计", "7大市场总盘", "-", "USD/CNY",
        "=SUM(E3:E9)", "=SUM(F3:F9)", "=SUM(G3:G9)", "=SUM(H3:H9)", "=SUM(I3:I9)",
        "=SUM(J3:J9)", "=SUM(K3:K9)", "=SUM(L3:L9)",
        '=COUNTIF(M3:M9,"是")&"个触顶"',
        '=IF(COUNTIF(N3:N9,"触发总裁办会签")>0,"触发双会签","常规")',
        "=SUM(O3:O9)"
    ])
    # 附迭代过程说明区
    ws5.cell(12, 1, "LB-10 迭代分配过程与截断记录").font = BOLD
    for i, lg in enumerate(iter_logs, start=13):
        ws5.cell(i, 1, f"轮次 {lg['step']}")
        ws5.cell(i, 2, lg["note"])
        ws5.merge_cells(start_row=i, start_column=2, end_row=i, end_column=10)
    style_sheet(ws5, hdr_row=2, widths=[11, 24, 10, 10, 15, 10, 16, 15, 14, 17, 17, 13, 11, 20, 22],
                num_formats={5: "$#,##0.00", 6: "0.00%", 7: "$#,##0.00", 8: "$#,##0.00", 9: "$#,##0.00",
                             10: "$#,##0.00", 11: "¥#,##0.00", 12: "0.00%", 15: "$#,##0.00"})
    for c in range(1, 16):
        ws5.cell(10, c).font = BOLD
        ws5.cell(10, c).fill = ACCENT_FILL

    # Sheet 6: 审批流与风控熔断清单
    ws6 = wb.create_sheet("审批流与风控熔断清单")
    write_title(ws6, "审批链路执行判定与大促期风控熔断清单", 5)
    ws6.append(["审批/管控节点", "责任主体", "本方案触发状态", "数值/事实依据", "执行动作与时效"])
    tight_preview = "/".join(s["sku"] for s in tightened[:3])
    audit_rows = [
        ["L1 初拟提交", "补贴策略专员", "已完成方案测算", "30个SKU判定+7市场预算分配表齐全", "提交L2业务审核"],
        ["L2 业务复核", "促销运营经理", "待复核", f"A级{len(a_skus)}个(80%)、B级{len(b_skus)}个(50%)、C级{len(c_skus)}个(0%)", "1个工作日内完成"],
        ["L3 渠道与区域终审", "渠道运营负责人 / 海外运营中心", "需重点复核限投清单", "SC-250欧仓不足；MB-300欧站全VAT受限；HT-01仅TTS-UK可投；TP-02缺UKCA且禁投TikTok", "1个工作日内确认站点配置"],
        ["L4 财务BP+总裁办双会签", "财务BP & 总裁办", "必须触发（双条件均命中）", "总盘$240,000>$200,000 且 AMZ-US=$76,000(31.67%>30%)", "2个工作日内完成双会签"],
        ["L4 KA渠道协同会签", "北美KA渠道部", "必须触发", f"{tight_preview}等{len(tightened)}个合作门店SKU受LA/NY/SEA价保截断", "核定门店POS底线同步机制"],
        ["L5 系统双审上线", "海外运营中心 + IT配置", "上线前T-3配置", "严禁叠加(F-08)、单单<=30美元(F-03)、欧站30天底价核验", "上线前双人复核签字"],
        ["L6 实时熔断与核销", "补贴策略专员 + 财务BP", "大促期日巡检", "消耗80%黄灯/95%熔断；订单占比>45%复核；价保破线>1% 4h下券", "按T+3~T+21分站点核销、T+7复盘"],
    ]
    for r in audit_rows:
        ws6.append(r)
    style_sheet(ws6, hdr_row=2, widths=[22, 26, 22, 48, 32])

    out = os.path.join(DEL, "跨境本地补贴规则方案（2026Q2欧美大促版）.xlsx")
    wb.save(out)
    return out


def verify_and_export_stats(eval_skus, partner_rows, hist_markets, hist_total, alloc_rows, iter_logs, att_paths, dlv_path):
    # 核心自洽校验
    assert len(eval_skus) == 30
    a_skus = [s for s in eval_skus if s["tier"] == "A级-主推"]
    b_skus = [s for s in eval_skus if s["tier"] == "B级-常规"]
    c_skus = [s for s in eval_skus if s["tier"] == "C级-不补"]
    assert len(a_skus) + len(b_skus) + len(c_skus) == 30

    total_alloc = sum2(r["final_usd"] for r in alloc_rows)
    assert total_alloc == 240000.00, f"预算合计 {total_alloc} != 240000.00"
    for r in alloc_rows:
        assert r["final_usd"] <= r["cap_usd"], f"{r['code']} 超上限"
        assert r["final_usd"] >= r["floor_usd"], f"{r['code']} 低于保底"

    assert Decimal(str(hist_total)) == TOTAL_HIST_SPEND_USD, f"上期市场合计 {hist_total} != SKU合计 {TOTAL_HIST_SPEND_USD}"

    # 校验合作门店铺货SKU在北美线上折后价严格不跌破门店价保底价
    for s in eval_skus:
        if s["in_partner"] and s["tier"] != "C级-不补":
            for mc in ("AMZ-US", "TTS-US", "SF-D2C"):
                if s["site_exec_usd"][mc] > 0:
                    cust_disc = Decimal(str(s["site_exec_usd"][mc])) / MKT_MAP[mc]["brand_share"]
                    net_price = (Decimal(str(s["price_usd"])) - cust_disc).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
                    assert net_price >= Decimal(str(s["max_partner_floor_usd"])), (
                        f"{s['sku']} on {mc}: net {net_price} < floor {s['max_partner_floor_usd']}"
                    )

    stats = {
        "tid": TID,
        "asof": ASOF,
        "campaign_period": CAMPAIGN_PERIOD,
        "fx": {"USD_CNY": 7.10, "EUR_CNY": 7.80, "GBP_CNY": 9.00},
        "sku_counts": {
            "total": len(eval_skus),
            "tier_a": len(a_skus),
            "tier_b": len(b_skus),
            "tier_c": len(c_skus),
            "tier_a_list": [s["sku"] for s in a_skus],
            "tier_b_list": [s["sku"] for s in b_skus],
            "tier_c_list": [s["sku"] for s in c_skus],
            "bulky_approved": [s["sku"] for s in eval_skus if s["is_bulky"] and s["tier"] != "C级-不补"],
            "new_2026_skus": [s["sku"] for s in eval_skus if s["hist_status"] == "2026Q1新品"],
            "partner_stocked_all": [s["sku"] for s in eval_skus if s["in_partner"]],
            "partner_tightened_skus": [
                {"sku": s["sku"], "name": s["name"], "tier": s["tier"],
                 "base_exec_usd": s["raw_exec_usd"], "floor_usd": s["max_partner_floor_usd"],
                 "tightened_sites": s["pp_tightened_sites"],
                 "site_exec": {k: s["site_exec_usd"][k] for k in ("AMZ-US", "TTS-US", "SF-D2C")}}
                for s in eval_skus if s["pp_tightened_sites"]
            ],
            "eu_vat_blocked": [
                {"sku": s["sku"], "name": s["name"],
                 "de_rate": round(s["de_net_rate"] * 100, 1),
                 "amzuk_rate": round(s["amzuk_net_rate"] * 100, 1),
                 "ttsuk_rate": round(s["ttsuk_net_rate"] * 100, 1),
                 "blocked": {k: v for k, v in s["site_status"].items() if v.startswith("禁补")}}
                for s in eval_skus if s["tier"] != "C级-不补" and any(v.startswith("禁补") for v in s["site_status"].values())
            ],
        },
        "tier_c_details": [
            {"sku": s["sku"], "name": s["name"], "reasons": s["fail_reasons"]}
            for s in c_skus
        ],
        "sku_details": [
            {
                "sku": s["sku"], "name": s["name"], "tier": s["tier"],
                "base_margin_usd": s["base_margin_usd"],
                "base_margin_pct": round(s["base_margin_rate"] * 100, 1),
                "profit_cap_usd": s["profit_cap_usd"],
                "base_unit_cap_usd": s["base_unit_cap_usd"],
                "raw_exec_usd": s["raw_exec_usd"],
                "raw_exec_cny": s["raw_exec_cny"],
                "hist_roi": s["hist_roi"],
                "cov_global": s["cov_global"],
                "site_exec_usd": s["site_exec_usd"],
                "site_status": s["site_status"],
            }
            for s in eval_skus
        ],
        "hist_market_total_usd": hist_total,
        "hist_markets": hist_markets,
        "budget": {
            "total_brand_usd": total_alloc,
            "total_brand_cny": usd_to_cny(total_alloc),
            "total_cust_pool_usd": sum2(r["total_cust_pool_usd"] for r in alloc_rows),
            "total_platform_cofund_usd": sum2(r["platform_cofund_usd"] for r in alloc_rows),
            "capped_markets": [r["code"] for r in alloc_rows if r["cap_hit"]],
            "cosign_l4_markets": [r["code"] for r in alloc_rows if r["cosign_l4"]],
            "iter_logs": iter_logs,
            "markets": alloc_rows,
        },
        "files": {
            "attachments": [{"name": os.path.basename(p), "bytes": os.path.getsize(p)} for p in att_paths],
            "deliverable": {"name": os.path.basename(dlv_path), "bytes": os.path.getsize(dlv_path)},
        }
    }
    stats_path = os.path.join(TMP, "stats.json")
    with open(stats_path, "w", encoding="utf-8") as f:
        json.dump(stats, f, ensure_ascii=False, indent=2)
    return stats


def main():
    partner_rows, sku_max_floor, sku_stores = build_partner_floor_map()
    eval_skus = evaluate_skus(sku_max_floor, sku_stores)
    hist_markets, hist_total = build_hist_market_summary()
    alloc_rows, iter_logs = allocate_budget(hist_markets)

    p1 = write_att01(partner_rows)
    p2 = write_att02(eval_skus)
    p3 = write_att03(eval_skus, hist_markets)
    p4 = write_att04()
    p5 = write_att05()
    dlv = write_deliverable(eval_skus, partner_rows, hist_markets, alloc_rows, iter_logs)

    stats = verify_and_export_stats(eval_skus, partner_rows, hist_markets, hist_total, alloc_rows, iter_logs,
                                    [p1, p2, p3, p4, p5], dlv)
    print(f"Done! A={stats['sku_counts']['tier_a']}, B={stats['sku_counts']['tier_b']}, C={stats['sku_counts']['tier_c']}")
    print(f"Budget Brand=${stats['budget']['total_brand_usd']:,.2f} / ¥{stats['budget']['total_brand_cny']:,.2f}")
    print(f"Cust Pool=${stats['budget']['total_cust_pool_usd']:,.2f} (Platform Cofund=${stats['budget']['total_platform_cofund_usd']:,.2f})")
    print("Files:")
    for f in stats["files"]["attachments"] + [stats["files"]["deliverable"]]:
        print(f"  {f['name']}: {f['bytes']} bytes")


if __name__ == "__main__":
    main()
