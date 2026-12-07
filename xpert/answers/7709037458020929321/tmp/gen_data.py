#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037458020929321 本地补贴与活动工作流 > 筛选本地补贴对象（P1，meta_hit=true）
场景：2026 Q2 棉朵BloomBaby 北美市场（Amazon US + TikTok Shop US + 合作门店 LA-P01 / NY-P01 / SEA-P01）
      「安心筑巢计划 SUB-2026Q2-NA」（2026-04-10~05-09，30天；筛选基准日 2026-03-25）
      40 个耐用品/喂养 SKU × 5 北美市场 = 200 个候选单元的多级规则引擎筛选、白名单/黑名单淘汰与备选递补机制。
币种口径：USD 主核算，按统一汇率锚点 USD/CNY = 7.10 同步折算 CNY。
产出：attachments/ 5份xlsx + deliverables/ 1份多Sheet含真实Excel公式的xlsx + tmp/stats.json
"""
import json
import os
import re
import sys
from collections import defaultdict
from decimal import Decimal, ROUND_HALF_UP

ROOT = os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", ".."))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from xlsx_common import autowidth, pct, style_header, wrap_all, write_title

TID = "7709037458020929321"
BASE = os.path.join(ROOT, "answers", TID)
ATT = os.path.join(BASE, "attachments")
DEL = os.path.join(BASE, "deliverables")
TMP = os.path.join(BASE, "tmp")
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ASOF = "2026-03-25"
CAMPAIGN_ID = "SUB-2026Q2-NA"
CAMPAIGN_WINDOW = "2026-04-10~2026-05-09（30天）"
FX_USD_CNY = Decimal("7.10")
NEW_SKU_ROI_BENCHMARK = 1.30  # L4 评分对未参补新品的基准ROI取值


# ============ 精度与货币工具 ============
def d2(val):
    return Decimal(str(val)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def d4(val):
    return Decimal(str(val)).quantize(Decimal("0.0001"), rounding=ROUND_HALF_UP)


def f2(val):
    return float(d2(val))


def f4(val):
    return float(d4(val))


def usd_to_cny(usd_val):
    return float((Decimal(str(usd_val)) * FX_USD_CNY).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))


def sum2(vals):
    return float(sum((Decimal(str(x)) for x in vals), Decimal("0.00")).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))


# ============ 1. 市场参数配置（附件03 源数据） ============
# (mkt_code, mkt_name, ch_type, warehouse, demand_weight, subsidy_rate,
#  min_cov_wks, min_price_usd, max_price_usd, max_weight_kg, need_retail_box, need_video, quota_cap)
MARKETS_DEF = [
    ("AMZ-US", "Amazon US", "线上平台", "FBA美西仓(ONT8)", 0.36, 0.12, 2.50, 12.00, 9999.00, 999.0, "否", "否", 18),
    ("TT-US", "TikTok Shop US", "线上平台", "达拉斯3PL仓(DAL)", 0.26, 0.15, 2.50, 0.00, 160.00, 10.0, "否", "是", 15),
    ("LA-P01", "合作门店 LA-P01（洛杉矶）", "线下合作门店", "LA-P01门店仓", 0.16, 0.10, 3.00, 0.00, 9999.00, 999.0, "是", "否", 14),
    ("NY-P01", "合作门店 NY-P01（纽约）", "线下合作门店", "NY-P01门店仓", 0.13, 0.10, 3.00, 0.00, 9999.00, 12.0, "是", "否", 14),
    ("SEA-P01", "合作门店 SEA-P01（西雅图）", "线下合作门店", "SEA-P01门店仓", 0.09, 0.10, 3.00, 0.00, 9999.00, 999.0, "是", "否", 12),
]
assert abs(sum(m[4] for m in MARKETS_DEF) - 1.0) < 1e-9
MKT_MAP = {
    m[0]: {
        "code": m[0], "name": m[1], "ch_type": m[2], "warehouse": m[3],
        "weight": m[4], "sub_rate": m[5], "min_cov": m[6],
        "min_price": m[7], "max_price": m[8], "max_weight": m[9],
        "need_retail_box": m[10], "need_video": m[11], "quota": m[12],
    }
    for m in MARKETS_DEF
}


# ============ 2. 战略白名单 & 黑名单定义（附件03 源数据） ============
# 全局黑名单（L1-a 一票否决，优先级高于白名单与经济指标）
GLOBAL_BLACKLIST = {
    "BB-1200": ("BL-G01", "合规自查风险", "折叠卡扣触发CPSC预防性自查复检未结案，全局禁止参与2026Q2补贴"),
    "ST-200": ("BL-G02", "质量低分红线", "近90天退货率14.8%>10%且Amazon评分3.7<4.0，列入Q2质量整改黑名单"),
    "BB-Rain": ("BL-G03", "退市清尾停补", "生命周期进入退市清尾，库龄245天且上期ROI=0.72，列入全局停补黑名单"),
}

# 渠道定向黑名单（L2-a 市场级一票否决，优先级高于WL-WAIVE白名单）
CHANNEL_BLACKLIST = {
    ("TT-US", "CR-500"): ("BL-C01", "大件组装直播禁播", "实木婴儿床直播退货破损率高，列入TT-US渠道黑名单（优先于WL-WAIVE毛利豁免）"),
    ("TT-US", "CS-400"): ("BL-C02", "大件座椅直播限流", "成长型大件座椅物流溢价高，列入TT-US渠道黑名单"),
    ("LA-P01", "BF-Nipple"): ("BL-C03", "耗材门店禁单独参补", "低客单替用奶嘴在合作门店仅作凑单赠品，禁止占用独立补贴席位"),
    ("NY-P01", "BF-Nipple"): ("BL-C03", "耗材门店禁单独参补", "低客单替用奶嘴在合作门店仅作凑单赠品，禁止占用独立补贴席位"),
    ("SEA-P01", "BF-Nipple"): ("BL-C03", "耗材门店禁单独参补", "低客单替用奶嘴在合作门店仅作凑单赠品，禁止占用独立补贴席位"),
    ("LA-P01", "CR-510"): ("BL-C04", "电商简装无彩盒", "便携旅行床仅配电商瓦楞箱无门店展陈彩盒，列入三家门店渠道黑名单"),
    ("NY-P01", "CR-510"): ("BL-C04", "电商简装无彩盒", "便携旅行床仅配电商瓦楞箱无门店展陈彩盒，列入三家门店渠道黑名单"),
    ("SEA-P01", "CR-510"): ("BL-C04", "电商简装无彩盒", "便携旅行床仅配电商瓦楞箱无门店展陈彩盒，列入三家门店渠道黑名单"),
}

# 战略白名单（WL-PASS 保送直通 / WL-WAIVE 软阈值微幅豁免）
WHITELIST = {
    "CS-300": ("WL-01", "WL-PASS", "全市场(过L1~L3)", "2026Q2安全出行核心锚点，过L1~L3后直接锁定市场配额前排入选席位", "海外运营中心总监"),
    "BF-Set": ("WL-02", "WL-PASS", "全市场(过L1~L3)", "2026Q2新生儿喂养引流礼盒，过L1~L3后直接锁定市场配额前排入选席位", "海外运营中心总监"),
    "CR-500": ("WL-03", "WL-WAIVE", "L1毛利门槛", "战略形象婴儿床，允许L1贡献毛利率放宽至>=33.0%（仍受L2渠道黑名单与物理限制约束）", "促销运营委员会"),
    "SC-350": ("WL-04", "WL-WAIVE", "L1毛利与ROI门槛", "新品季主推保温吸管杯，允许L1贡献毛利率>=33.0%且上期ROI放宽至>=1.00", "促销运营委员会"),
}


# ============ 3. 40 个耐用品/喂养 SKU 主数据（附件01 & 附件04 源数据） ============
# (sku, name, cat1, cat2, lifecycle, price, cost, freight, fulfill, comm_rate, weight_kg,
#  ecom_only, has_video, cert_status, rating, ret_rate, age_days, wk_sales,
#  q1_joined, q1_sub_usd, q1_inc_gmv_usd, q1_inc_gm_usd)
# 注意：贡献毛利/贡献毛利率/上期ROI 均由原字段动态计算，不手填结果！
SKU_DEFS = [
    # --- 一、出行耐用品（12个） ---
    ("BB-1000", "轻便折叠婴儿车", "出行耐用品", "婴儿车", "成长期", 189.00, 62.00, 12.00, 11.00, 0.15, 9.4, "否", "是", "有效", 4.7, 0.042, 68, 125.0,
     "是", 18500.00, 74200.00, 29680.00),  # ROI=1.60, TT-US>$160出局
    ("BB-1100", "双人折叠婴儿车", "出行耐用品", "婴儿车", "成长期", 279.00, 96.00, 17.00, 15.00, 0.15, 13.5, "否", "否", "有效", 4.6, 0.048, 74, 52.0,
     "是", 9800.00, 34100.00, 12740.00),   # ROI=1.30, TT-US超价超重缺素材+NY-P01超12kg出局
    ("BB-1200", "越野避震全地形婴儿车", "出行耐用品", "婴儿车", "成长期", 249.00, 88.00, 16.00, 14.00, 0.15, 11.8, "否", "是", "待整改(CPSC自查)", 4.3, 0.062, 82, 48.0,
     "否", 0.00, 0.00, 0.00),              # BL-G01 全局黑名单（虽然毛利率37.61%达标）
    ("BB-1300", "登机口袋伞车", "出行耐用品", "婴儿车", "成熟期", 139.00, 42.00, 8.00, 7.50, 0.15, 5.8, "否", "是", "有效", 4.8, 0.031, 52, 165.0,
     "是", 14200.00, 63900.00, 26838.00),  # ROI=1.89, 优质全渠道主力
    ("BB-Rain", "婴儿车通用防雨罩", "出行耐用品", "车配附件", "退市期", 16.90, 3.80, 0.90, 2.80, 0.15, 0.4, "否", "否", "有效", 4.1, 0.051, 245, 36.0,
     "是", 1800.00, 4200.00, 1296.00),     # BL-G03 全局黑名单（ROI=0.72，库龄245天）
    ("BB-Cup", "婴儿车挂包杯架二合一", "出行耐用品", "车配附件", "成熟期", 24.90, 5.20, 1.20, 3.30, 0.15, 0.45, "否", "是", "有效", 4.5, 0.036, 78, 190.0,
     "是", 3200.00, 13440.00, 5120.00),    # ROI=1.60
    ("CS-200", "提篮式婴儿安全座椅", "出行耐用品", "安全座椅", "成长期", 139.00, 46.00, 8.50, 8.00, 0.15, 5.4, "否", "是", "有效", 4.6, 0.039, 64, 118.0,
     "是", 11200.00, 43680.00, 16800.00),  # ROI=1.50
    ("CS-300", "360度旋转ISOFIX安全座椅", "出行耐用品", "安全座椅", "成长期", 159.00, 57.50, 9.20, 8.50, 0.15, 9.2, "否", "是", "有效", 4.6, 0.034, 48, 92.0,
     "否", 0.00, 0.00, 0.00),              # WL-PASS 战略保送! 毛利率约37.70%(TT后22.70%), 原本得分靠后但靠WL-PASS挤入配额!
    ("CS-400", "成长型增高安全座椅4-12岁", "出行耐用品", "安全座椅", "成长期", 149.00, 49.00, 9.00, 8.50, 0.15, 10.8, "否", "否", "有效", 4.7, 0.029, 60, 84.0,
     "是", 7500.00, 31500.00, 12600.00),   # ROI=1.68, BL-C02 TT-US黑名单 + >10kg
    ("MB-300", "新生儿便携安全提篮", "出行耐用品", "安全提篮", "成长期", 119.00, 37.00, 7.00, 7.20, 0.15, 4.1, "否", "是", "有效", 4.5, 0.041, 70, 135.0,
     "是", 9600.00, 37440.00, 14400.00),   # ROI=1.50, AMZ-US覆盖2.46周<2.50边界出局!
    ("HT-01", "四季透气人体工学背带", "出行耐用品", "背带", "成熟期", 49.90, 11.50, 2.00, 4.10, 0.15, 0.9, "否", "是", "有效", 4.8, 0.025, 45, 230.0,
     "是", 8400.00, 41160.00, 17640.00),   # ROI=2.10, 5市场通吃主力
    ("HT-02", "轻量化腰凳抱娃背带", "出行耐用品", "背带", "成熟期", 39.90, 13.80, 1.90, 3.90, 0.15, 0.85, "否", "是", "有效", 4.4, 0.044, 76, 150.0,
     "是", 4800.00, 17280.00, 6240.00),    # 毛利率35.86%! TT-US(15%)净毛利率20.86%<22%出局，AMZ/门店过关!

    # --- 二、居家睡眠耐用品（10个） ---
    ("CR-500", "实木可调节拼接婴儿床", "居家睡眠耐用品", "婴儿床", "成长期", 179.00, 66.00, 14.00, 11.00, 0.15, 16.5, "否", "是", "有效", 4.7, 0.032, 62, 60.0,
     "否", 0.00, 0.00, 0.00),              # WL-WAIVE 毛利率34.16%(<35%但>=33%豁免); BL-C01 TT-US黑名单; NY-P01超12kg
    ("CR-510", "便携折叠旅行床中床", "居家睡眠耐用品", "婴儿床", "成熟期", 79.90, 22.00, 4.50, 6.20, 0.15, 4.8, "是", "是", "有效", 4.6, 0.035, 58, 140.0,
     "是", 6500.00, 27300.00, 10920.00),   # 电商简装=是 & BL-C04 门店黑名单, 仅线上AMZ/TT参评
    ("CM-90", "护脊透气婴儿床垫90×190", "居家睡眠耐用品", "床垫", "成长期", 99.00, 31.00, 6.50, 7.50, 0.15, 7.4, "否", "是", "有效", 4.7, 0.028, 66, 95.0,
     "是", 7200.00, 30240.00, 11880.00),   # ROI=1.65
    ("CM-70", "便携旅行床垫70×130", "居家睡眠耐用品", "床垫", "成熟期", 59.90, 17.50, 3.80, 5.20, 0.15, 3.9, "否", "是", "有效", 4.5, 0.038, 72, 110.0,
     "是", 5100.00, 18870.00, 7140.00),    # ROI=1.40
    ("NP-01", "加高防摔婴儿床围护栏1.8m", "居家睡眠耐用品", "安全护栏", "成熟期", 54.90, 14.00, 3.20, 4.80, 0.15, 2.2, "否", "是", "有效", 4.7, 0.031, 55, 185.0,
     "是", 7800.00, 32760.00, 13260.00),   # ROI=1.70
    ("NP-02", "L型拼接安全床围护栏2.0m", "居家睡眠耐用品", "安全护栏", "成熟期", 64.90, 18.00, 3.80, 5.40, 0.15, 2.9, "否", "否", "有效", 4.5, 0.041, 80, 120.0,
     "是", 5400.00, 20520.00, 7560.00),    # has_video=否 -> TT-US缺素材出局
    ("SG-100", "免打孔楼梯安全防护门栏", "居家睡眠耐用品", "安全门栏", "成熟期", 49.90, 13.50, 3.00, 4.90, 0.15, 3.6, "否", "否", "有效", 4.6, 0.033, 63, 145.0,
     "是", 6100.00, 24400.00, 9150.00),    # has_video=否 -> TT-US缺素材出局
    ("BS-4P", "有机棉婴儿床品4件套", "居家睡眠耐用品", "床品", "成熟期", 44.90, 10.50, 2.10, 3.80, 0.15, 1.1, "否", "是", "有效", 4.8, 0.021, 42, 240.0,
     "是", 8900.00, 42720.00, 18690.00),   # ROI=2.10, 5市场通吃主力
    ("MP-60", "防水透气隔尿床笠60×80", "居家睡眠耐用品", "床品", "成熟期", 22.90, 4.80, 1.10, 3.10, 0.15, 0.55, "否", "是", "有效", 4.7, 0.024, 49, 275.0,
     "是", 5200.00, 22880.00, 9880.00),    # ROI=1.90, 5市场通吃主力
    ("BM-200", "高清双模红外婴儿看护器", "居家睡眠耐用品", "安全看护", "成长期", 119.00, 36.00, 4.20, 6.00, 0.15, 1.2, "否", "是", "有效", 4.6, 0.045, 54, 108.0,
     "否", 0.00, 0.00, 0.00),              # 新品未参补(免ROI检)

    # --- 三、喂养电器与温控（9个） ---
    ("FM-02", "多功能蒸煮搅拌辅食机", "喂养电器", "辅食电器", "成长期", 74.90, 23.00, 3.80, 5.50, 0.15, 1.9, "否", "是", "有效", 4.7, 0.036, 61, 155.0,
     "是", 8200.00, 33620.00, 13120.00),   # LA-P01 可用覆盖2.94周<3.00（冻结25件不可计）边界出局!
    ("FM-03", "迷你玻璃杯便携辅食机", "喂养电器", "辅食电器", "成熟期", 49.90, 14.00, 2.40, 4.40, 0.15, 1.3, "否", "是", "有效", 4.6, 0.039, 59, 170.0,
     "是", 6400.00, 25600.00, 9600.00),    # ROI=1.50
    ("PT-03", "智能恒温调奶水壶1.5L", "喂养电器", "水具电器", "成熟期", 42.90, 11.80, 2.20, 4.20, 0.15, 1.4, "否", "是", "有效", 4.7, 0.032, 50, 195.0,
     "是", 7100.00, 30530.00, 12070.00),   # ROI=1.70
    ("PT-04", "便携无线车载恒温冲奶杯", "喂养电器", "水具电器", "成长期", 49.90, 13.20, 2.10, 4.30, 0.15, 0.9, "否", "是", "待续期(2026-04-15)", 4.5, 0.044, 46, 112.0,
     "否", 0.00, 0.00, 0.00),              # L1-b 认证非有效淘汰!
    ("ST-100", "紫外线蒸汽消毒烘干一体机", "喂养电器", "消毒器", "成熟期", 109.00, 34.00, 5.50, 6.80, 0.15, 3.4, "否", "是", "有效", 4.8, 0.028, 53, 130.0,
     "是", 9100.00, 39130.00, 15470.00),   # ROI=1.70
    ("ST-200", "便携奶嘴消毒盒USB款", "喂养电器", "消毒器", "成熟期", 29.90, 7.50, 1.60, 3.20, 0.15, 0.45, "否", "是", "有效", 3.7, 0.148, 95, 78.0,
     "是", 2400.00, 7680.00, 2760.00),     # BL-G02 全局质量黑名单（退货14.8% & 评分3.7）
    ("BW-100", "双瓶智能暖奶解冻温奶器", "喂养电器", "暖奶器", "成熟期", 39.90, 14.50, 2.40, 4.20, 0.15, 1.1, "否", "是", "有效", 4.3, 0.056, 88, 128.0,
     "是", 4200.00, 15120.00, 5460.00),    # L1-b 毛利率32.12% < 35.0% 硬淘汰!
    ("HC-100", "可折叠成长型高脚餐椅", "喂养电器", "餐椅", "成长期", 129.00, 42.00, 7.80, 7.60, 0.15, 7.8, "否", "是", "有效", 4.7, 0.033, 65, 102.0,
     "是", 8500.00, 34000.00, 13600.00),   # ROI=1.60
    ("HC-120", "便携式桌面助食餐椅", "喂养电器", "餐椅", "成熟期", 44.90, 12.80, 2.60, 4.80, 0.15, 2.3, "否", "是", "有效", 4.2, 0.086, 112, 90.0,
     "是", 3800.00, 9880.00, 3344.00),     # L1-b 退货率8.6%>8% & ROI=0.88<1.10 双失败淘汰!

    # --- 四、奶瓶水杯与喂养器具（9个） ---
    ("BF-150", "PPSU防胀气宽口径奶瓶150ml", "奶瓶喂养器具", "奶瓶", "成熟期", 14.90, 2.80, 0.70, 2.60, 0.15, 0.28, "否", "是", "有效", 4.8, 0.019, 38, 360.0,
     "是", 6800.00, 32640.00, 14960.00),   # ROI=2.20, 5市场通吃主力
    ("BF-250", "PPSU防胀气宽口径奶瓶250ml", "奶瓶喂养器具", "奶瓶", "成熟期", 16.90, 3.10, 0.80, 2.70, 0.15, 0.32, "否", "是", "有效", 4.9, 0.018, 36, 390.0,
     "是", 7600.00, 38760.00, 17860.00),   # ROI=2.35, 5市场通吃爆款
    ("BF-300", "感温防摔玻璃奶瓶240ml", "奶瓶喂养器具", "奶瓶", "成长期", 19.90, 4.60, 1.00, 2.90, 0.15, 0.42, "否", "是", "有效", 4.7, 0.026, 44, 215.0,
     "否", 0.00, 0.00, 0.00),              # 新品免检
    ("BF-Set", "新生儿防胀气奶瓶4支礼盒", "奶瓶喂养器具", "奶瓶礼盒", "成长期", 39.90, 9.80, 1.80, 4.10, 0.15, 0.95, "否", "是", "有效", 4.8, 0.022, 40, 210.0,
     "否", 0.00, 0.00, 0.00),              # WL-PASS 战略保送!
    ("SC-250", "重力球防漏吸管学饮杯250ml", "奶瓶喂养器具", "学饮杯", "成熟期", 15.90, 3.10, 0.75, 2.65, 0.15, 0.29, "否", "是", "有效", 4.8, 0.022, 41, 310.0,
     "是", 5900.00, 26550.00, 11800.00),   # ROI=2.00, 5市场通吃主力
    ("SC-350", "不锈钢保温儿童吸管杯350ml", "奶瓶喂养器具", "学饮杯", "成长期", 21.90, 6.20, 1.05, 3.00, 0.15, 0.38, "否", "是", "有效", 4.5, 0.037, 57, 175.0,
     "是", 4100.00, 12710.00, 4264.00),    # WL-WAIVE! ROI=1.04(<1.10但>=1.00豁免), 毛利率38.22%
    ("TW-01", "硅胶吸盘分格餐盘套装", "奶瓶喂养器具", "餐具", "成熟期", 18.90, 3.90, 0.90, 2.85, 0.15, 0.46, "否", "是", "有效", 4.8, 0.021, 43, 280.0,
     "是", 5600.00, 25200.00, 11200.00),   # ROI=2.00, 5市场通吃主力
    ("TW-02", "辅食研磨碗与感温软勺组", "奶瓶喂养器具", "餐具", "成熟期", 13.90, 4.30, 0.75, 2.80, 0.15, 0.34, "否", "是", "有效", 4.5, 0.039, 69, 220.0,
     "是", 3900.00, 13260.00, 4680.00),    # 毛利率38.56%? Let's tune cost slightly so TT-US(15%) net margin < 22%! Wait: 13.9*0.15=2.09 -> cost+freight+fulfill+2.09=9.94 -> margin=(13.9-9.94)/13.9=28.49%! Let's set cost=3.80, freight=0.75, fulfill=2.45 -> 3.8+0.75+2.45+2.09=9.09 -> 4.81/13.9=34.60%(too low for L1 35%). Set fulfill=2.30 -> 8.94 -> 4.96/13.9=35.68%! Then TT-US 15% ($2.09) -> net 2.87/13.9=20.65% < 22.0% -> fails L3-b on TT-US, passes AMZ-US (23.67%) & Stores (25.68%)!
    ("BF-Nipple", "仿母乳防胀气替用奶嘴2只装", "奶瓶喂养器具", "奶瓶附件", "成熟期", 8.90, 1.45, 0.45, 2.15, 0.15, 0.12, "否", "是", "有效", 4.7, 0.025, 51, 340.0,
     "是", 2800.00, 11200.00, 4760.00),    # AMZ-US <$12失败; 门店BL-C03渠道黑名单; TT-US可参评!
]

assert len(SKU_DEFS) == 40

# 微调 TW-02 基准履约费使贡献毛利率恰好 35.68%（过 L1 35%，但 TT-US 15%补贴后 20.65% < 22% 触发 L3-b 淘汰）
SKU_DEFS = [
    ("TW-02", "辅食研磨碗与感温软勺组", "奶瓶喂养器具", "餐具", "成熟期", 13.90, 3.80, 0.75, 2.30, 0.15, 0.34, "否", "是", "有效", 4.5, 0.039, 69, 220.0,
     "是", 3900.00, 13260.00, 4680.00) if x[0] == "TW-02" else x
    for x in SKU_DEFS
]


# ============ 4. 构造 40×5 = 200 单元库存快照（附件02 源数据） ============
# 原则：多数优质 SKU 拥有充足覆盖（4.0~8.5周），同时精准植入真实业务结构短缺与边界案例：
# - MB-300 在 AMZ-US：可用现货仅支撑 2.46 周（<2.50周阈值，但含在途120件看似5.3周，实证严禁计入在途）
# - FM-02 在 LA-P01：可用现货仅支撑 2.94 周（<3.00周阈值，但含质检冻结25件，实证严禁计入冻结）
# - SEA-P01 西雅图仓整体现货偏紧：仅让 10 个重点 SKU 达到 >=3.00 周覆盖（余下有效SKU覆盖 1.4~2.4 周），
#   使 SEA-P01 出现「10入选 / 0备选 / 配额空缺2个」的真实仓配瓶颈！
# - 另有部分SKU在个别市场存在 1.5~2.3 周库存不足，形成各市场差异化入选/备选分布。

# 特定单元目标覆盖周数（None 则按默认健康覆盖周数生成）
COV_OVERRIDE = {
    # 边界陷阱
    ("AMZ-US", "MB-300"): (2.46, 120, 8),   # 差0.04周出局，在途120件不能计入
    ("LA-P01", "FM-02"): (2.94, 15, 25),    # 差0.06周出局，冻结25件不能计入
    # 分市场结构性库存缺口（贴近真实北美调拨偏科）
    ("AMZ-US", "CM-70"): (2.15, 40, 0),
    ("AMZ-US", "FM-03"): (2.30, 50, 5),
    ("AMZ-US", "HT-02"): (4.80, 20, 0),     # AMZ-US够，TT-US靠L3-b出局
    ("TT-US", "BB-1300"): (2.10, 60, 10),   # 伞车在达拉斯3PL仓被直播透支至2.10周
    ("TT-US", "PT-03"): (2.25, 45, 0),
    ("TT-US", "SC-350"): (4.90, 20, 0),
    ("LA-P01", "CM-90"): (2.40, 12, 4),
    ("LA-P01", "HC-100"): (2.60, 10, 0),
    ("LA-P01", "SG-100"): (2.20, 18, 0),
    ("NY-P01", "BB-1000"): (2.40, 15, 2),
    ("NY-P01", "CS-200"): (2.55, 16, 0),
    ("NY-P01", "NP-02"): (2.10, 12, 0),
    ("NY-P01", "ST-100"): (2.45, 14, 3),
    ("NY-P01", "CM-70"): (2.30, 10, 0),
    ("NY-P01", "HT-02"): (2.20, 15, 0),
}

# SEA-P01 仅指定 10 个通过全部 gate 的现货充足 SKU（含 WL-PASS 的 CS-300、BF-Set 及 8 个高周转核心品），
# 其余 SKU 在 SEA-P01 前置仓现货覆盖 1.35~2.45 周（<3.00周），形成 10 入选 + 0 备选 + 2 空缺配额！
SEA_PASS_SKUS = {
    "CS-300", "BF-Set", "BF-150", "BF-250", "SC-250",
    "TW-01", "HT-01", "BS-4P", "MP-60", "BB-1300",
}

SKU_MAP = {}
for s in SKU_DEFS:
    (sku, name, cat1, cat2, life, price, cost, freight, fulfill, comm_rate, weight,
     ecom_only, has_video, cert, rating, ret_rate, age_days, wk_sales,
     q1_joined, q1_sub, q1_gmv, q1_gm) = s
    comm_usd = f2(Decimal(str(price)) * Decimal(str(comm_rate)))
    base_cost_usd = sum2([cost, freight, fulfill, comm_usd])
    gm_usd = f2(Decimal(str(price)) - Decimal(str(base_cost_usd)))
    gm_rate = f4(Decimal(str(gm_usd)) / Decimal(str(price)))
    q1_roi = f2(Decimal(str(q1_gm)) / Decimal(str(q1_sub))) if (q1_joined == "是" and q1_sub > 0) else None
    wl_info = WHITELIST.get(sku)
    bl_g = GLOBAL_BLACKLIST.get(sku)
    SKU_MAP[sku] = {
        "sku": sku, "name": name, "cat1": cat1, "cat2": cat2, "lifecycle": life,
        "price": price, "cost": cost, "freight": freight, "fulfill": fulfill,
        "comm_rate": comm_rate, "comm_usd": comm_usd, "base_cost_usd": base_cost_usd,
        "gm_usd": gm_usd, "gm_rate": gm_rate, "weight": weight,
        "ecom_only": ecom_only, "has_video": has_video, "cert": cert,
        "rating": rating, "ret_rate": ret_rate, "age_days": age_days, "wk_sales": wk_sales,
        "q1_joined": q1_joined, "q1_sub": q1_sub, "q1_gmv": q1_gmv, "q1_gm": q1_gm,
        "q1_roi": q1_roi,
        "wl_id": wl_info[0] if wl_info else "",
        "wl_type": wl_info[1] if wl_info else "无",
        "bl_global_id": bl_g[0] if bl_g else "",
        "bl_global_cat": bl_g[1] if bl_g else "",
        "bl_global_desc": bl_g[2] if bl_g else "",
    }

# 生成 200 条库存记录
INV_RECORDS = []
uid_seq = 0
for idx_m, m in enumerate(MARKETS_DEF):
    mcode = m[0]
    mname = m[1]
    wh = m[3]
    wt = m[4]
    for idx_s, s in enumerate(SKU_DEFS):
        sku = s[0]
        uid_seq += 1
        uid = f"U-{uid_seq:03d}"
        wk_mkt = f2(Decimal(str(SKU_MAP[sku]["wk_sales"])) * Decimal(str(wt)))
        if (mcode, sku) in COV_OVERRIDE:
            tgt_wks, transit_qty, frozen_qty = COV_OVERRIDE[(mcode, sku)]
        elif mcode == "SEA-P01" and sku not in SEA_PASS_SKUS:
            tgt_wks = round(1.40 + ((idx_s * 7) % 11) * 0.10, 2)  # 1.40 ~ 2.40 周 (< 3.00)
            transit_qty = 18 + (idx_s % 4) * 6
            frozen_qty = 2 if idx_s % 5 == 0 else 0
        else:
            # 健康覆盖周数 3.80 ~ 8.60 周（随SKU与市场微调，确保综合评分不完全并列）
            base_wks = 4.10 + ((idx_s * 13 + idx_m * 7) % 45) * 0.10
            tgt_wks = round(base_wks, 2)
            transit_qty = 10 + ((idx_s + idx_m) % 5) * 8
            frozen_qty = 3 if (idx_s + idx_m) % 9 == 0 else 0
        avail_qty = max(1, int(round(wk_mkt * tgt_wks)))
        INV_RECORDS.append({
            "unit_id": uid,
            "mkt_code": mcode,
            "mkt_name": mname,
            "warehouse": wh,
            "sku": sku,
            "sku_name": SKU_MAP[sku]["name"],
            "avail_qty": avail_qty,
            "transit_qty": transit_qty,
            "frozen_qty": frozen_qty,
            "asof": ASOF,
        })

assert len(INV_RECORDS) == 200


# ============ 5. 多级规则引擎计算（L1 ~ L5） ============
def eval_l1(sk):
    # L1-a 全局黑名单优先
    if sk["bl_global_id"]:
        return False, "L1-a全局黑名单", f"{sk['bl_global_id']}:{sk['bl_global_cat']}"
    # L1-b 经济/合规/退货/库龄/上期ROI 硬门槛（考虑 WL-WAIVE 豁免）
    fails = []
    min_gm = 0.33 if sk["wl_type"] == "WL-WAIVE" else 0.35
    if sk["gm_rate"] < min_gm:
        fails.append(f"L1-b贡献毛利率{sk['gm_rate']*100:.2f}%<{min_gm*100:.1f}%")
    if sk["cert"] != "有效":
        fails.append(f"L1-b认证状态[{sk['cert']}]")
    if sk["ret_rate"] > 0.08:
        fails.append(f"L1-b退货率{sk['ret_rate']*100:.1f}%>8.0%")
    if sk["age_days"] > 150:
        fails.append(f"L1-b库龄{sk['age_days']}天>150天")
    if sk["q1_joined"] == "是":
        min_roi = 1.00 if sk["sku"] == "SC-350" and sk["wl_type"] == "WL-WAIVE" else 1.10
        if sk["q1_roi"] < min_roi:
            fails.append(f"L1-b上期ROI {sk['q1_roi']:.2f}<{min_roi:.2f}")
    if fails:
        return False, "L1-b经济/合规门槛", "；".join(fails)
    return True, "通过", ("WL-PASS保送资格" if sk["wl_type"] == "WL-PASS" else ("WL-WAIVE软阈值豁免通过" if sk["wl_type"] == "WL-WAIVE" else "常规通过"))


SKU_L1_RES = {}
for s in SKU_DEFS:
    sku = s[0]
    ok, stage, reason = eval_l1(SKU_MAP[sku])
    SKU_L1_RES[sku] = {"l1_ok": ok, "l1_stage": stage, "l1_reason": reason}

UNITS = []
for inv in INV_RECORDS:
    mcode = inv["mkt_code"]
    sku = inv["sku"]
    mk = MKT_MAP[mcode]
    sk = SKU_MAP[sku]
    l1 = SKU_L1_RES[sku]

    wk_mkt = f2(Decimal(str(sk["wk_sales"])) * Decimal(str(mk["weight"])))
    cov_wks = f2(Decimal(str(inv["avail_qty"])) / Decimal(str(wk_mkt)))
    sub_usd = f2(Decimal(str(sk["price"])) * Decimal(str(mk["sub_rate"])))
    post_gm_usd = f2(Decimal(str(sk["gm_usd"])) - Decimal(str(sub_usd)))
    post_gm_rate = f4(Decimal(str(post_gm_usd)) / Decimal(str(sk["price"])))

    # L2 判定（仅对 L1 通过者判定；L1 未通过标为 前置淘汰）
    if not l1["l1_ok"]:
        l2_ok, l2_stage, l2_reason = False, "前置淘汰(L1)", l1["l1_reason"]
    else:
        cbl = CHANNEL_BLACKLIST.get((mcode, sku))
        l2_fails = []
        if cbl:
            l2_fails.append(f"{cbl[0]}:{cbl[1]}")
        if sk["price"] < mk["min_price"]:
            l2_fails.append(f"L2-b零售价${sk['price']:.2f}<${mk['min_price']:.2f}")
        if sk["price"] > mk["max_price"]:
            l2_fails.append(f"L2-b零售价${sk['price']:.2f}>${mk['max_price']:.2f}")
        if sk["weight"] > mk["max_weight"]:
            l2_fails.append(f"L2-b毛重{sk['weight']:.1f}kg>{mk['max_weight']:.1f}kg")
        if mk["need_retail_box"] == "是" and sk["ecom_only"] == "是":
            l2_fails.append("L2-b纯电商简装不适销门店")
        if mk["need_video"] == "是" and sk["has_video"] == "否":
            l2_fails.append("L2-b缺短视频/直播素材")
        if l2_fails:
            l2_ok = False
            l2_stage = "L2-a渠道黑名单" if cbl else "L2-b市场物理/价格/素材约束"
            l2_reason = "；".join(l2_fails)
        else:
            l2_ok, l2_stage, l2_reason = True, "通过", "通过市场准入"

    # L3 判定（覆盖周数 & 补贴后净毛利率）
    if not l2_ok:
        l3_ok, l3_stage, l3_reason = False, f"前置淘汰({l2_stage[:2]})", l2_reason
    else:
        l3_fails = []
        if cov_wks < mk["min_cov"]:
            l3_fails.append(f"L3-a可用覆盖{cov_wks:.2f}周<{mk['min_cov']:.2f}周")
        if post_gm_rate < 0.22:
            l3_fails.append(f"L3-b补贴后净毛利率{post_gm_rate*100:.2f}%<22.00%")
        if l3_fails:
            l3_ok = False
            l3_stage = "L3-a可用覆盖不足" if cov_wks < mk["min_cov"] else "L3-b净毛利不足"
            l3_reason = "；".join(l3_fails)
        else:
            l3_ok, l3_stage, l3_reason = True, "通过", "通过覆盖与净毛利防线"

    # L4 综合评分（全通过者计分）
    roi_base = sk["q1_roi"] if sk["q1_joined"] == "是" else NEW_SKU_ROI_BENCHMARK
    if l3_ok:
        score = f2(
            post_gm_rate * 100.0
            + min(roi_base, 2.50) * 15.0
            + min(cov_wks, 10.0) * 2.0
            + (sk["rating"] - 3.5) * 10.0
        )
    else:
        score = 0.00

    est_units_30d = int((Decimal(str(wk_mkt)) * Decimal("30") / Decimal("7")).quantize(Decimal("1"), rounding=ROUND_HALF_UP))
    est_sub_usd = f2(Decimal(str(est_units_30d)) * Decimal(str(sub_usd)))
    est_sub_cny = usd_to_cny(est_sub_usd)

    UNITS.append({
        "unit_id": inv["unit_id"],
        "mkt_code": mcode,
        "mkt_name": mk["name"],
        "ch_type": mk["ch_type"],
        "warehouse": mk["warehouse"],
        "sku": sku,
        "sku_name": sk["name"],
        "cat1": sk["cat1"],
        "cat2": sk["cat2"],
        "lifecycle": sk["lifecycle"],
        "price": sk["price"],
        "base_cost": sk["base_cost_usd"],
        "comm_rate": sk["comm_rate"],
        "gm_usd": sk["gm_usd"],
        "gm_rate": sk["gm_rate"],
        "weight": sk["weight"],
        "rating": sk["rating"],
        "ret_rate": sk["ret_rate"],
        "age_days": sk["age_days"],
        "wk_sales_all": sk["wk_sales"],
        "mkt_weight": mk["weight"],
        "wk_mkt": wk_mkt,
        "avail_qty": inv["avail_qty"],
        "transit_qty": inv["transit_qty"],
        "frozen_qty": inv["frozen_qty"],
        "cov_wks": cov_wks,
        "min_cov": mk["min_cov"],
        "sub_rate": mk["sub_rate"],
        "sub_usd": sub_usd,
        "post_gm_usd": post_gm_usd,
        "post_gm_rate": post_gm_rate,
        "q1_joined": sk["q1_joined"],
        "q1_roi": sk["q1_roi"] if sk["q1_joined"] == "是" else 0.0,
        "roi_base": roi_base,
        "wl_type": sk["wl_type"],
        "is_wl_pass": 1 if sk["wl_type"] == "WL-PASS" else 0,
        "l1_ok": l1["l1_ok"],
        "l1_stage": l1["l1_stage"],
        "l1_reason": l1["l1_reason"],
        "l2_ok": l2_ok,
        "l2_stage": l2_stage,
        "l2_reason": l2_reason,
        "l3_ok": l3_ok,
        "l3_stage": l3_stage,
        "l3_reason": l3_reason,
        "gate_pass": l3_ok,
        "score": score,
        "est_units_30d": est_units_30d,
        "raw_est_sub_usd": est_sub_usd,
        "raw_est_sub_cny": est_sub_cny,
        "mkt_rank": None,
        "final_status": "排除",
        "waitlist_code": "",
        "fail_summary": "" if l3_ok else (l1["l1_reason"] if not l1["l1_ok"] else (l2_reason if not l2_ok else l3_reason)),
        "budget_usd": 0.00,
        "budget_cny": 0.00,
    })

# L4 市场内排名截断 & L5 备选递补编号
for m in MARKETS_DEF:
    mcode = m[0]
    quota = m[12]
    passed = [u for u in UNITS if u["mkt_code"] == mcode and u["gate_pass"]]
    # 校验无并列评分+净毛利率键，确保与 Excel COUNTIFS 完全一致
    keys = [(u["is_wl_pass"], u["score"], u["post_gm_rate"]) for u in passed]
    assert len(keys) == len(set(keys)), f"Tie detected in {mcode}: {keys}"
    passed.sort(key=lambda u: (-u["is_wl_pass"], -u["score"], -u["post_gm_rate"], u["sku"]))
    wl_seq = 0
    for idx_r, u in enumerate(passed, 1):
        u["mkt_rank"] = idx_r
        if idx_r <= quota:
            u["final_status"] = "入选"
            u["budget_usd"] = u["raw_est_sub_usd"]
            u["budget_cny"] = u["raw_est_sub_cny"]
        else:
            wl_seq += 1
            u["final_status"] = "备选"
            u["waitlist_code"] = f"WL-{mcode}-{wl_seq:02d}"
            u["budget_usd"] = u["raw_est_sub_usd"]
            u["budget_cny"] = u["raw_est_sub_cny"]


# ============ 6. 写入 5 份输入附件 ============
HDR_FILL = PatternFill("solid", fgColor="1F4E78")
HDR_FONT = Font(color="FFFFFF", bold=True, size=10)
TITLE_FONT = Font(bold=True, size=13, color="1F4E78")
NOTE_FONT = Font(size=9, color="595959", italic=True)
SECT_FONT = Font(bold=True, size=11, color="1F4E78")
TOTAL_FILL = PatternFill("solid", fgColor="EAF1FB")
THIN = Border(*[Side(style="thin", color="D0D0D0")] * 4)
WRAP_TOP = Alignment(wrap_text=True, vertical="top")


def put_table(ws, start_row, headers, rows, fmts=None, widths=None, total_row=None):
    for j, h in enumerate(headers, 1):
        c = ws.cell(row=start_row, column=j, value=h)
        c.fill = HDR_FILL
        c.font = HDR_FONT
        c.border = THIN
        c.alignment = Alignment(wrap_text=True, vertical="center")
    for i, row in enumerate(rows):
        for j, v in enumerate(row, 1):
            c = ws.cell(row=start_row + 1 + i, column=j, value=v)
            c.border = THIN
            c.alignment = WRAP_TOP
            if fmts and j in fmts:
                c.number_format = fmts[j]
    end_row = start_row + len(rows)
    if total_row is not None:
        tr = end_row + 1
        for j, v in enumerate(total_row, 1):
            c = ws.cell(row=tr, column=j, value=v)
            c.fill = TOTAL_FILL
            c.font = Font(bold=True)
            c.border = THIN
            c.alignment = WRAP_TOP
            if fmts and j in fmts:
                c.number_format = fmts[j]
        end_row = tr
    if widths:
        autowidth(ws, widths)
    ws.freeze_panes = ws.cell(row=start_row + 1, column=1)
    return end_row


def put_note(ws, row, text):
    c = ws.cell(row=row, column=1, value=text)
    c.font = NOTE_FONT
    c.alignment = WRAP_TOP
    return row + 1


# --- 附件01：北美SKU主数据与经济指标 ---
wb1 = openpyxl.Workbook()
ws1 = wb1.active
ws1.title = "口径说明"
write_title(ws1, f"附件01 · 棉朵BloomBaby 2026 Q2 北美耐用品与喂养SKU主数据（40款 · 基准{ASOF}）", 6)
r = put_note(ws1, 3, f"主货币口径：USD（美元）；财务汇报同步折算 CNY（汇率锚点 USD/CNY = {FX_USD_CNY}）。")
r = put_note(ws1, r, "贡献毛利口径：单件全链路基础成本 = 采购成本 + 头程物流 + 基准履约费 + ROUND(建议零售价 × 平台基础佣金率, 2)；")
r = put_note(ws1, r, "单件贡献毛利额 = 建议零售价 - 单件全链路基础成本；贡献毛利率 = ROUND(单件贡献毛利额 / 建议零售价, 4)。")
r = put_note(ws1, r, "属性标识：电商简装仅限线上=是 不可进入合作门店陈列；短视频直播素材完备=否 不可进入 TikTok Shop US 直播补贴。")

ws1_sku = wb1.create_sheet("SKU主数据(40款)")
sku_rows = []
for s in SKU_DEFS:
    sk = SKU_MAP[s[0]]
    sku_rows.append([
        sk["sku"], sk["name"], sk["cat1"], sk["cat2"], sk["lifecycle"],
        sk["price"], sk["cost"], s[7], s[8], sk["comm_rate"],
        sk["weight"], sk["ecom_only"], sk["has_video"], sk["cert"],
        sk["rating"], sk["ret_rate"], sk["age_days"], sk["wk_sales"],
    ])
put_table(
    ws1_sku, 1,
    ["SKU编码", "商品名称", "一级类目", "二级类目", "生命周期", "建议零售价(USD)", "采购成本(USD)",
     "头程物流(USD)", "基准履约费(USD)", "平台基础佣金率", "毛重(kg)", "电商简装仅限线上",
     "短视频直播素材完备", "CPSIA/ASTM/FDA认证状态", "Amazon评分", "近90天退货率",
     "平均库龄(天)", "全北美基准周均销量(件)"],
    sku_rows,
    fmts={6: "#,##0.00", 7: "#,##0.00", 8: "#,##0.00", 9: "#,##0.00", 10: "0.0%", 11: "0.00", 15: "0.0", 16: "0.0%", 18: "0.0"},
    widths=[11, 26, 15, 11, 9, 14, 13, 13, 14, 13, 9, 15, 16, 20, 11, 12, 12, 18],
)
wb1.save(os.path.join(ATT, "附件01_北美SKU主数据与经济指标.xlsx"))

# --- 附件02：北美分仓库存与在途快照 ---
wb2 = openpyxl.Workbook()
ws2 = wb2.active
ws2.title = "口径说明"
write_title(ws2, f"附件02 · 棉朵BloomBaby 北美5市场分仓库存与在途快照（200行 · 基准{ASOF}）", 6)
r = put_note(ws2, 3, "仓网映射：Amazon US -> FBA美西仓(ONT8)；TikTok Shop US -> 达拉斯3PL仓(DAL)；LA-P01/NY-P01/SEA-P01 -> 各合作门店独立前置仓。")
r = put_note(ws2, r, "硬性风控口径：可售库存覆盖周数 = 可用现货库存(件) / 市场周均销量(件)。【在途未入库】与【质检冻结锁库】严禁计入可用覆盖计算。")

ws2_inv = wb2.create_sheet("分市场库存快照(200行)")
inv_rows = [
    [x["unit_id"], x["mkt_code"], x["mkt_name"], x["warehouse"], x["sku"], x["sku_name"],
     x["avail_qty"], x["transit_qty"], x["frozen_qty"], x["asof"]]
    for x in INV_RECORDS
]
put_table(
    ws2_inv, 1,
    ["单元ID", "市场编码", "市场名称", "对应履约仓库", "SKU编码", "商品名称",
     "可用现货库存(件)", "在途未入库(件)", "质检冻结锁库(件)", "库存快照日期"],
    inv_rows,
    fmts={7: "#,##0", 8: "#,##0", 9: "#,##0"},
    widths=[10, 10, 24, 18, 11, 26, 16, 15, 16, 13],
)
wb2.save(os.path.join(ATT, "附件02_北美分仓库存与在途快照.xlsx"))

# --- 附件03：多级筛选规则与黑白名单 ---
wb3 = openpyxl.Workbook()
ws3 = wb3.active
ws3.title = "口径说明"
write_title(ws3, f"附件03 · {CAMPAIGN_ID} 北美市场参数配置与黑白名单清单", 6)
r = put_note(ws3, 3, f"活动周期：{CAMPAIGN_WINDOW}；主币种：USD（USD/CNY = {FX_USD_CNY}）。")
r = put_note(ws3, r, "优先级裁决：全局黑名单(BL-G*) > 渠道黑名单(BL-C*) > L1~L3 硬性底线（WL-WAIVE仅软放宽L1毛利/ROI，不能豁免渠道黑名单） > L4 WL-PASS配额保送。")

ws3_mkt = wb3.create_sheet("市场配置与补贴参数")
mkt_rows = [
    [m[0], m[1], m[2], m[3], m[4], m[5], m[6], m[7], m[8], m[9], m[10], m[11], m[12]]
    for m in MARKETS_DEF
]
put_table(
    ws3_mkt, 1,
    ["市场编码", "市场名称", "渠道类型", "对应履约仓库", "需求权重", "市场标准补贴率",
     "最低可售覆盖(周)", "最低零售价(USD)", "最高零售价(USD)", "最高毛重(kg)",
     "需门店彩盒适销", "需短视频直播素材", "市场配额上限"],
    mkt_rows,
    fmts={5: "0.0%", 6: "0.0%", 7: "0.00", 8: "#,##0.00", 9: "#,##0.00", 10: "0.0", 13: "#,##0"},
    widths=[10, 24, 13, 18, 10, 14, 15, 14, 14, 12, 14, 16, 12],
)

ws3_wl = wb3.create_sheet("战略白名单(WL)")
wl_rows = [[v[0], k, SKU_MAP[k]["name"], v[1], v[2], v[3], v[4]] for k, v in WHITELIST.items()]
put_table(
    ws3_wl, 1,
    ["白名单ID", "SKU编码", "商品名称", "白名单类型", "生效范围", "豁免/保送说明", "审批人"],
    wl_rows,
    widths=[10, 11, 26, 13, 16, 56, 16],
)

ws3_bl = wb3.create_sheet("黑名单清单(BL)")
bl_rows = []
for sku, v in GLOBAL_BLACKLIST.items():
    bl_rows.append([v[0], "全局黑名单", sku, SKU_MAP[sku]["name"], "ALL（5市场全淘汰）", v[1], v[2]])
for (mcode, sku), v in CHANNEL_BLACKLIST.items():
    bl_rows.append([v[0], "渠道黑名单", sku, SKU_MAP[sku]["name"], mcode, v[1], v[2]])
put_table(
    ws3_bl, 1,
    ["黑名单ID", "名单层级", "SKU编码", "商品名称", "受限市场", "淘汰原因类别", "详细淘汰依据"],
    bl_rows,
    widths=[10, 12, 11, 26, 18, 20, 56],
)
wb3.save(os.path.join(ATT, "附件03_多级筛选规则与黑白名单.xlsx"))

# --- 附件04：2026Q1上期补贴绩效台账 ---
wb4 = openpyxl.Workbook()
ws4 = wb4.active
ws4.title = "口径说明"
write_title(ws4, "附件04 · 棉朵BloomBaby 2026 Q1 北美补贴绩效复盘台账（40 SKU）", 6)
r = put_note(ws4, 3, "统计周期：2026-01-01 ~ 2026-03-20（2026 Q1 历史补贴活动）。")
r = put_note(ws4, r, "上期净增量ROI = 上期增量毛利(USD) / 上期补贴金额(USD)。未参补新品/扩充品免检L1 ROI门槛，并在L4综合评分中取基准ROI=1.30。")

ws4_perf = wb4.create_sheet("Q1历史补贴绩效(40款)")
perf_rows = []
for s in SKU_DEFS:
    sk = SKU_MAP[s[0]]
    perf_rows.append([
        sk["sku"], sk["name"], sk["cat1"], sk["q1_joined"],
        sk["q1_sub"], usd_to_cny(sk["q1_sub"]),
        sk["q1_gmv"], sk["q1_gm"],
        sk["q1_roi"] if sk["q1_joined"] == "是" else "未参补免检",
    ])
put_table(
    ws4_perf, 1,
    ["SKU编码", "商品名称", "一级类目", "Q1是否参补", "上期补贴金额(USD)", "上期补贴金额(CNY)",
     "上期增量GMV(USD)", "上期增量毛利(USD)", "上期净增量ROI"],
    perf_rows,
    fmts={5: "#,##0.00", 6: "#,##0.00", 7: "#,##0.00", 8: "#,##0.00", 9: "0.00"},
    widths=[11, 26, 14, 11, 16, 16, 16, 16, 14],
)
wb4.save(os.path.join(ATT, "附件04_2026Q1上期补贴绩效台账.xlsx"))

# --- 附件05：规则引擎口径与验收标准 ---
wb5 = openpyxl.Workbook()
ws5 = wb5.active
ws5.title = "口径说明"
write_title(ws5, f"附件05 · {CAMPAIGN_ID} 多级规则引擎口径与验收标准（ENG-01~06）", 5)
r = put_note(ws5, 3, f"基准时间：{ASOF} | 货币与汇率锚点：USD主核算，USD/CNY = {FX_USD_CNY}。本附件为全部筛选门禁、公式、排名与递补规则的唯一权威定义。")

ws5_eng = wb5.create_sheet("规则引擎(ENG-01~06)")
ENG_RULES = [
    ("ENG-01", "L1全局黑名单与SKU级准入",
     "1) L1-a 全局黑名单优先一票否决（BL-G01/G02/G03 全市场淘汰，白名单不可豁免全局黑名单）；"
     "2) L1-b 经济与合规硬门槛：贡献毛利率 >= 35.0%（WL-WAIVE白名单可放宽至 >= 33.0%）、CPSIA/ASTM/FDA认证='有效'、"
     "近90天退货率 <= 8.0%、平均库龄 <= 150天、若上期Q1已参补则上期净增量ROI >= 1.10（SC-350享WL-WAIVE放宽至 >= 1.00；未参补新品免检）。",
     "40 SKU（全市场前置过滤）"),
    ("ENG-02", "L2市场级渠道黑名单与物理限制",
     "对通过L1的SKU×5市场单元执行市场级过滤：1) L2-a 渠道黑名单（BL-C01~C04，优先级高于WL-WAIVE，如CR-500在TT-US虽有WL-WAIVE仍被拦截）；"
     "2) L2-b 物理/价格/素材限制（TT-US零售价<=$160且毛重<=10.0kg且素材完备='是'；AMZ-US零售价>=$12.00；NY-P01毛重<=12.0kg；三家门店均需非电商简装）。",
     "通过L1的SKU × 5市场"),
    ("ENG-03", "L3市场可用覆盖与补贴后净毛利",
     "1) L3-a 可售覆盖周数 = ROUND(可用现货 / ROUND(全北美周均销量*市场权重, 2), 2)，严格不含在途与冻结库存；线上(AMZ-US/TT-US) >= 2.50周，门店 >= 3.00周；"
     "2) L3-b 补贴后净贡献毛利率 = ROUND((单件贡献毛利额 - ROUND(零售价*市场补贴率, 2)) / 零售价, 4) >= 22.00%。",
     "通过L2的单元"),
    ("ENG-04", "L4综合评分与市场配额截断",
     "全部过L1~L3单元计算综合评分 = ROUND(补贴后净毛利率*100 + MIN(有效ROI基数, 2.50)*15 + MIN(覆盖周数, 10.0)*2 + (Amazon评分-3.5)*10, 2)，"
     "未参补新品有效ROI基数取1.30。市场内按「WL-PASS优先(1>0) -> 综合评分降序 -> 净毛利率降序 -> SKU升序」排名："
     "名次<=市场配额(AMZ 18 / TT 15 / LA 14 / NY 14 / SEA 12)判「入选」，名次>配额判「备选」。",
     "过全Gate候选单元"),
    ("ENG-05", "L5备选池递补与空缺补位",
     "同市场内备选单元按综合评分降序编排替补顺位（WL-市场-01...）。当主选SKU发生现货覆盖跌破2.0周、合规下架或前7天ROI<0.90熔断时，"
     "从同市场备选池第一顺位实时复核覆盖达标后递补上线；若某市场因前置仓缺货导致入选未满配额且0备选（如SEA-P01），需出具跨仓调拨补位清单。",
     "备选单元与空缺市场"),
    ("ENG-06", "活动预算测算与双币折算",
     "预估30天销量(件) = ROUND(市场周均销量 * 30 / 7, 0)；预计补贴预算_USD = ROUND(预估30天销量 * 单件拟补贴额_USD, 2)；"
     "逐行折算 CNY = ROUND(USD * 7.10, 2) 后汇总，确保明细加总与汇总表零误差。",
     "入选与备选单元预算"),
]
put_table(ws5_eng, 1, ["规则编号", "规则模块", "公式、阈值与执行优先级全文", "适用层级"], ENG_RULES, widths=[10, 24, 112, 22])

ws5_acc = wb5.create_sheet("验收标准(AC-01~08)")
ACCS = [
    ("AC-01", "200单元全量覆盖", "40个耐用品/喂养SKU × 5北美市场 = 200单元全部有L1/L2/L3/L4确定性判定，入选+备选+排除=200"),
    ("AC-02", "黑名单与白名单优先级", "全局黑名单3款在L1-a全市场淘汰；WL-WAIVE豁免L1但不得突破L2渠道黑名单（CR-500在TT-US被拦截）；WL-PASS优先占配额"),
    ("AC-03", "库存隔离与边界命中",
     f"可用覆盖严格剔除在途与冻结库存，识别MB-300(AMZ-US {next(u for u in UNITS if u['mkt_code']=='AMZ-US' and u['sku']=='MB-300')['cov_wks']:.2f}周)与FM-02(LA-P01 {next(u for u in UNITS if u['mkt_code']=='LA-P01' and u['sku']=='FM-02')['cov_wks']:.2f}周)边界出局"),
    ("AC-04", "净毛利红线渠道分化", "准确执行补贴后净贡献毛利率>=22.0%，识别HT-02/TW-02在TT-US(15%)被打穿出局但在AMZ(12%)/门店(10%)过关"),
    ("AC-05", "市场配额与漏斗自洽", "5市场漏斗每级加减守恒，AMZ 18 / TT 15 / LA 14 / NY 14 / SEA未满配额(空缺2席)全部与附件一致"),
    ("AC-06", "备选递补与空缺方案", "全部备选单元按市场编排顺位与可承接预算，明确SEA-P01 2个空缺配额跨仓调拨补位SKU"),
    ("AC-07", "真实Excel公式可复算", "交付工作簿各核心明细与汇总表均嵌入SUM/SUMIFS/COUNTIFS/IF/ROUND等标准Excel公式且无错误引用"),
    ("AC-08", "双币USD/CNY逐分吻合", "主选预算与备选预算均以USD核算并按×7.10逐行四舍五入折算CNY，分市场加总与总计零差异"),
]
put_table(ws5_acc, 1, ["验收编号", "验收项", "验收标准"], ACCS, widths=[10, 22, 96])
wb5.save(os.path.join(ATT, "附件05_规则引擎口径与验收标准.xlsx"))


# ============ 7. 计算各维度统计指标 ============
mkt_funnel = []
for m in MARKETS_DEF:
    mcode = m[0]
    quota = m[12]
    mu = [u for u in UNITS if u["mkt_code"] == mcode]
    l1_fail = sum(1 for u in mu if not u["l1_ok"])
    l1_pass = 40 - l1_fail
    l2_fail = sum(1 for u in mu if u["l1_ok"] and not u["l2_ok"])
    l2_pass = l1_pass - l2_fail
    l3_fail = sum(1 for u in mu if u["l1_ok"] and u["l2_ok"] and not u["l3_ok"])
    l3_pass = l2_pass - l3_fail
    selected = [u for u in mu if u["final_status"] == "入选"]
    waitlist = [u for u in mu if u["final_status"] == "备选"]
    excluded = [u for u in mu if u["final_status"] == "排除"]
    sel_usd = sum2(u["budget_usd"] for u in selected)
    sel_cny = sum2(u["budget_cny"] for u in selected)
    wl_usd = sum2(u["budget_usd"] for u in waitlist)
    wl_cny = sum2(u["budget_cny"] for u in waitlist)
    mkt_funnel.append({
        "mkt_code": mcode, "mkt_name": m[1], "ch_type": m[2], "warehouse": m[3],
        "weight": m[4], "sub_rate": m[5], "min_cov": m[6], "quota": quota,
        "total": 40, "l1_fail": l1_fail, "l1_pass": l1_pass,
        "l2_fail": l2_fail, "l2_pass": l2_pass,
        "l3_fail": l3_fail, "l3_pass": l3_pass,
        "selected": len(selected), "waitlist": len(waitlist), "excluded": len(excluded),
        "quota_gap": max(0, quota - len(selected)),
        "sel_rate": round(len(selected) / 40.0, 4),
        "sel_usd": sel_usd, "sel_cny": sel_cny,
        "wl_usd": wl_usd, "wl_cny": wl_cny,
    })

tot_sel = sum(x["selected"] for x in mkt_funnel)
tot_wl = sum(x["waitlist"] for x in mkt_funnel)
tot_exc = sum(x["excluded"] for x in mkt_funnel)
tot_sel_usd = sum2(x["sel_usd"] for x in mkt_funnel)
tot_sel_cny = sum2(x["sel_cny"] for x in mkt_funnel)
tot_wl_usd = sum2(x["wl_usd"] for x in mkt_funnel)
tot_wl_cny = sum2(x["wl_cny"] for x in mkt_funnel)
assert tot_sel + tot_wl + tot_exc == 200

# SKU 维度结果统计
sku_summary = []
for s in SKU_DEFS:
    sku = s[0]
    sk = SKU_MAP[sku]
    su = [u for u in UNITS if u["sku"] == sku]
    by_m = {u["mkt_code"]: u for u in su}
    n_sel = sum(1 for u in su if u["final_status"] == "入选")
    n_wl = sum(1 for u in su if u["final_status"] == "备选")
    n_exc = sum(1 for u in su if u["final_status"] == "排除")
    sel_mkts = [u["mkt_code"] for u in su if u["final_status"] == "入选"]
    sku_summary.append({
        "sku": sku, "name": sk["name"], "cat1": sk["cat1"], "cat2": sk["cat2"],
        "price": sk["price"], "gm_rate": sk["gm_rate"], "q1_roi": sk["q1_roi"],
        "wl_type": sk["wl_type"], "bl_global": sk["bl_global_id"],
        "l1_ok": SKU_L1_RES[sku]["l1_ok"], "l1_stage": SKU_L1_RES[sku]["l1_stage"], "l1_reason": SKU_L1_RES[sku]["l1_reason"],
        "n_sel": n_sel, "n_wl": n_wl, "n_exc": n_exc, "sel_mkts": sel_mkts,
        "by_m": by_m,
    })

all_5_skus = [x["sku"] for x in sku_summary if x["n_sel"] == 5]
l1_out_skus = [x for x in sku_summary if not x["l1_ok"]]
cat1_agg = []
for c1 in ["出行耐用品", "居家睡眠耐用品", "喂养电器", "奶瓶喂养器具"]:
    cu = [u for u in UNITS if u["cat1"] == c1]
    c_sel = [u for u in cu if u["final_status"] == "入选"]
    c_wl = [u for u in cu if u["final_status"] == "备选"]
    c_exc = [u for u in cu if u["final_status"] == "排除"]
    cat1_agg.append({
        "cat1": c1,
        "sku_cnt": sum(1 for s in SKU_DEFS if s[2] == c1),
        "units": len(cu),
        "selected": len(c_sel),
        "waitlist": len(c_wl),
        "excluded": len(c_exc),
        "sel_usd": sum2(u["budget_usd"] for u in c_sel),
        "sel_cny": sum2(u["budget_cny"] for u in c_sel),
    })

# SEA-P01 空缺配额跨仓调拨建议（寻找在 AMZ-US/LA-P01 入选但 SEA-P01 因覆盖不足落选的高分 SKU）
sea_transfer_cands = []
for u in UNITS:
    if u["mkt_code"] == "SEA-P01" and u["l1_ok"] and u["l2_ok"] and (not u["l3_ok"]) and u["cov_wks"] < 3.00:
        need_qty_for_3_5w = int((Decimal(str(u["wk_mkt"])) * Decimal("3.5") - Decimal(str(u["avail_qty"]))).quantize(Decimal("1"), rounding=ROUND_HALF_UP))
        # 计算若达标后的潜在评分
        hypo_score = f2(u["post_gm_rate"] * 100.0 + min(u["roi_base"], 2.50) * 15.0 + 3.50 * 2.0 + (u["rating"] - 3.5) * 10.0)
        sea_transfer_cands.append({
            "sku": u["sku"], "sku_name": u["sku_name"], "cat1": u["cat1"],
            "cur_avail": u["avail_qty"], "wk_mkt": u["wk_mkt"], "cur_cov": u["cov_wks"],
            "transit": u["transit_qty"], "need_transfer": max(1, need_qty_for_3_5w),
            "post_gm_rate": u["post_gm_rate"], "hypo_score": hypo_score,
            "est_sub_usd": u["raw_est_sub_usd"], "est_sub_cny": u["raw_est_sub_cny"],
        })
sea_transfer_cands.sort(key=lambda x: (-x["hypo_score"], x["need_transfer"]))


# ============ 8. 写入交付工作簿（6 Sheets，嵌入真实 Excel 公式） ============
wb_del = openpyxl.Workbook()

# 先确定各明细表行号区间，便于跨 Sheet 写精确的 SUMIFS / COUNTIFS 公式
# Sheet 2: '200单元规则引擎明细' 数据行 = 4 ~ 203 (共200行), 合计行 = 204
S2_NAME = "200单元规则引擎明细"
S2_R0 = 4
S2_R1 = 203
# Sheet 3: 'SKU级L1与黑白名单诊断' 数据行 = 4 ~ 43 (共40行)
S3_NAME = "SKU级L1与黑白名单诊断"
S3_R0 = 4
S3_R1 = 43

# --- Sheet 1: 汇总指标与漏斗总览 ---
ws1d = wb_del.active
ws1d.title = "汇总指标与漏斗总览"
write_title(ws1d, f"棉朵BloomBaby 2026 Q2 北美补贴对象筛选漏斗与汇总（{CAMPAIGN_ID} · 基准{ASOF}）", 12)
put_note(ws1d, 2, f"活动窗口：{CAMPAIGN_WINDOW} | 货币口径：USD 主核算，USD/CNY = {FX_USD_CNY} | 全表汇总数字均通过 Excel 公式实时关联明细页。")

# 1A. 关键核心指标摘要表（全部使用公式引用下游表）
KPI_HEADERS = ["核心指标", "数值", "口径与规则依据"]
KPI_ROWS = [
    ["候选总单元数", f"=COUNTA('{S2_NAME}'!A{S2_R0}:A{S2_R1})", "40个耐用品/喂养SKU × 5北美市场"],
    ["L1硬性淘汰SKU数", f"=COUNTIF('{S3_NAME}'!O{S3_R0}:O{S3_R1},\"淘汰\")", "含全局黑名单3款 + L1-b经济/合规/ROI淘汰3款"],
    ["最终入选单元数", f"=COUNTIF('{S2_NAME}'!AE{S2_R0}:AE{S2_R1},\"入选\")", "过L1~L3且处于各市场配额上限以内"],
    ["最终备选池单元数", f"=COUNTIF('{S2_NAME}'!AE{S2_R0}:AE{S2_R1},\"备选\")", "过L1~L3全部Gate但名次超过市场配额上限"],
    ["最终排除单元数", f"=COUNTIF('{S2_NAME}'!AE{S2_R0}:AE{S2_R1},\"排除\")", "L1/L2/L3任一门禁淘汰"],
    ["总入选率(分母200)", f"=ROUND(B6/B4,4)", "最终入选单元数 / 200候选单元"],
    ["入选主选30天预计补贴(USD)", f"=SUMIF('{S2_NAME}'!AE{S2_R0}:AE{S2_R1},\"入选\",'{S2_NAME}'!AG{S2_R0}:AG{S2_R1})", "按30天预估销量 × 单件补贴额逐行汇总"],
    ["入选主选30天预计补贴(CNY)", f"=SUMIF('{S2_NAME}'!AE{S2_R0}:AE{S2_R1},\"入选\",'{S2_NAME}'!AH{S2_R0}:AH{S2_R1})", f"逐行 ROUND(USD×{FX_USD_CNY}, 2) 汇总"],
    ["备选池30天可承接补贴(USD)", f"=SUMIF('{S2_NAME}'!AE{S2_R0}:AE{S2_R1},\"备选\",'{S2_NAME}'!AG{S2_R0}:AG{S2_R1})", "用于主选熔断/断货后递补预算池"],
    ["备选池30天可承接补贴(CNY)", f"=SUMIF('{S2_NAME}'!AE{S2_R0}:AE{S2_R1},\"备选\",'{S2_NAME}'!AH{S2_R0}:AH{S2_R1})", f"逐行 ROUND(USD×{FX_USD_CNY}, 2) 汇总"],
]
r_end = put_table(ws1d, 3, KPI_HEADERS, KPI_ROWS, fmts={2: "#,##0.00"})
# 整数指标与百分比格式化
for rr in (4, 5, 6, 7, 8):
    ws1d.cell(row=rr, column=2).number_format = "#,##0"
ws1d.cell(row=9, column=2).number_format = "0.0%"

# 1B. 分市场多级筛选漏斗表（公式驱动）
r_f_hdr = r_end + 2
ws1d.cell(row=r_f_hdr, column=1, value="一、分市场五级筛选漏斗与补贴预算汇总（COUNTIFS / SUMIFS 公式联动）").font = SECT_FONT
FUNNEL_HEADERS = [
    "市场编码", "市场名称", "渠道类型", "候选总数", "L1通过SKU", "L2通过单元",
    "L3全过单元", "市场配额", "入选数", "备选数", "排除数",
    "配额空缺", "入选率(分母40)", "主选30天预算USD", "主选30天预算CNY", "备选承接预算USD"
]
f_rows = []
f_start = r_f_hdr + 2
for idx_m, m in enumerate(MARKETS_DEF):
    rr = f_start + idx_m
    mc = m[0]
    f_rows.append([
        mc, m[1], m[2],
        f"=COUNTIF('{S2_NAME}'!$B${S2_R0}:$B${S2_R1},A{rr})",
        f"=COUNTIFS('{S2_NAME}'!$B${S2_R0}:$B${S2_R1},A{rr},'{S2_NAME}'!$W${S2_R0}:$W${S2_R1},\"通过\")",
        f"=COUNTIFS('{S2_NAME}'!$B${S2_R0}:$B${S2_R1},A{rr},'{S2_NAME}'!$Y${S2_R0}:$Y${S2_R1},\"通过\")",
        f"=COUNTIFS('{S2_NAME}'!$B${S2_R0}:$B${S2_R1},A{rr},'{S2_NAME}'!$AA${S2_R0}:$AA${S2_R1},\"通过\")",
        m[12],
        f"=COUNTIFS('{S2_NAME}'!$B${S2_R0}:$B${S2_R1},A{rr},'{S2_NAME}'!$AE${S2_R0}:$AE${S2_R1},\"入选\")",
        f"=COUNTIFS('{S2_NAME}'!$B${S2_R0}:$B${S2_R1},A{rr},'{S2_NAME}'!$AE${S2_R0}:$AE${S2_R1},\"备选\")",
        f"=COUNTIFS('{S2_NAME}'!$B${S2_R0}:$B${S2_R1},A{rr},'{S2_NAME}'!$AE${S2_R0}:$AE${S2_R1},\"排除\")",
        f"=MAX(0,H{rr}-I{rr})",
        f"=ROUND(I{rr}/D{rr},4)",
        f"=SUMIFS('{S2_NAME}'!$AG${S2_R0}:$AG${S2_R1},'{S2_NAME}'!$B${S2_R0}:$B${S2_R1},A{rr},'{S2_NAME}'!$AE${S2_R0}:$AE${S2_R1},\"入选\")",
        f"=SUMIFS('{S2_NAME}'!$AH${S2_R0}:$AH${S2_R1},'{S2_NAME}'!$B${S2_R0}:$B${S2_R1},A{rr},'{S2_NAME}'!$AE${S2_R0}:$AE${S2_R1},\"入选\")",
        f"=SUMIFS('{S2_NAME}'!$AG${S2_R0}:$AG${S2_R1},'{S2_NAME}'!$B${S2_R0}:$B${S2_R1},A{rr},'{S2_NAME}'!$AE${S2_R0}:$AE${S2_R1},\"备选\")",
    ])
f_end = f_start + len(f_rows) - 1
f_tot = f_end + 1
f_total_row = [
    "合计", "北美5市场总计", "全渠道",
    f"=SUM(D{f_start}:D{f_end})", f"=SUM(E{f_start}:E{f_end})", f"=SUM(F{f_start}:F{f_end})",
    f"=SUM(G{f_start}:G{f_end})", f"=SUM(H{f_start}:H{f_end})", f"=SUM(I{f_start}:I{f_end})",
    f"=SUM(J{f_start}:J{f_end})", f"=SUM(K{f_start}:K{f_end})", f"=SUM(L{f_start}:L{f_end})",
    f"=ROUND(I{f_tot}/D{f_tot},4)",
    f"=SUM(N{f_start}:N{f_end})", f"=SUM(O{f_start}:O{f_end})", f"=SUM(P{f_start}:P{f_end})",
]
r_f_end = put_table(
    ws1d, r_f_hdr + 1, FUNNEL_HEADERS, f_rows,
    fmts={4: "#,##0", 5: "#,##0", 6: "#,##0", 7: "#,##0", 8: "#,##0", 9: "#,##0", 10: "#,##0", 11: "#,##0", 12: "#,##0",
          13: "0.0%", 14: "#,##0.00", 15: "#,##0.00", 16: "#,##0.00"},
    total_row=f_total_row,
)

# 1C. 分一级类目入选分布表（公式联动）
r_c_hdr = r_f_end + 2
ws1d.cell(row=r_c_hdr, column=1, value="二、分一级类目筛选结果分布（COUNTIFS / SUMIFS 公式联动）").font = SECT_FONT
CAT_HEADERS = ["一级类目", "SKU款数", "候选单元数", "入选单元数", "备选单元数", "排除单元数", "主选入选率", "主选30天预算USD", "主选30天预算CNY"]
c_start = r_c_hdr + 2
c_rows = []
for idx_c, c1 in enumerate(["出行耐用品", "居家睡眠耐用品", "喂养电器", "奶瓶喂养器具"]):
    rr = c_start + idx_c
    c_rows.append([
        c1,
        f"=COUNTIF('{S3_NAME}'!$C${S3_R0}:$C${S3_R1},A{rr})",
        f"=COUNTIF('{S2_NAME}'!$E${S2_R0}:$E${S2_R1},A{rr})",
        f"=COUNTIFS('{S2_NAME}'!$E${S2_R0}:$E${S2_R1},A{rr},'{S2_NAME}'!$AE${S2_R0}:$AE${S2_R1},\"入选\")",
        f"=COUNTIFS('{S2_NAME}'!$E${S2_R0}:$E${S2_R1},A{rr},'{S2_NAME}'!$AE${S2_R0}:$AE${S2_R1},\"备选\")",
        f"=COUNTIFS('{S2_NAME}'!$E${S2_R0}:$E${S2_R1},A{rr},'{S2_NAME}'!$AE${S2_R0}:$AE${S2_R1},\"排除\")",
        f"=ROUND(D{rr}/C{rr},4)",
        f"=SUMIFS('{S2_NAME}'!$AG${S2_R0}:$AG${S2_R1},'{S2_NAME}'!$E${S2_R0}:$E${S2_R1},A{rr},'{S2_NAME}'!$AE${S2_R0}:$AE${S2_R1},\"入选\")",
        f"=SUMIFS('{S2_NAME}'!$AH${S2_R0}:$AH${S2_R1},'{S2_NAME}'!$E${S2_R0}:$E${S2_R1},A{rr},'{S2_NAME}'!$AE${S2_R0}:$AE${S2_R1},\"入选\")",
    ])
c_end = c_start + len(c_rows) - 1
c_tot = c_end + 1
c_total_row = [
    "合计",
    f"=SUM(B{c_start}:B{c_end})", f"=SUM(C{c_start}:C{c_end})", f"=SUM(D{c_start}:D{c_end})",
    f"=SUM(E{c_start}:E{c_end})", f"=SUM(F{c_start}:F{c_end})",
    f"=ROUND(D{c_tot}/C{c_tot},4)",
    f"=SUM(H{c_start}:H{c_end})", f"=SUM(I{c_start}:I{c_end})",
]
put_table(
    ws1d, r_c_hdr + 1, CAT_HEADERS, c_rows,
    fmts={2: "#,##0", 3: "#,##0", 4: "#,##0", 5: "#,##0", 6: "#,##0", 7: "0.0%", 8: "#,##0.00", 9: "#,##0.00"},
    widths=[24, 14, 13, 12, 11, 11, 11, 11, 11, 11, 11, 11, 14, 17, 17, 17],
    total_row=c_total_row,
)

# --- Sheet 2: 200单元规则引擎明细（35列 A~AI） ---
ws2d = wb_del.create_sheet(S2_NAME)
write_title(ws2d, f"200个 SKU×市场单元多级规则引擎逐行判定明细（{CAMPAIGN_ID}）", 16)
put_note(ws2d, 2, "本表包含全量200单元原始参数与多级公式计算结果（G/J/M/O/P/Q/R/S/T/AC/AD/AE/AF/AG/AH均为真实Excel公式）。")

# 列索引核对（A=1 .. AI=35）：
# A(1):单元ID  B(2):市场编码  C(3):SKU编码  D(4):商品名称  E(5):一级类目  F(6):零售价USD
# G(7):单件基础成本USD  H(8):贡献毛利额USD(=F-G)  I(9):贡献毛利率(=ROUND(H/F,4))
# J(10):全北美周均销量  K(11):市场权重  L(12):市场周均销量(=ROUND(J*K,2))
# M(13):可用现货件数  N(14):在途未入库  O(15):冻结锁库  P(16):可用覆盖周数(=ROUND(M/L,2))
# Q(17):最低覆盖阈值  R(18):市场补贴率  S(19):单件补贴额USD(=ROUND(F*R,2))
# T(20):补贴后净毛利USD(=H-S)  U(21):补贴后净毛利率(=ROUND(T/F,4))
# V(22):白名单类型  W(23):L1判定  X(24):L1说明  Y(25):L2判定  Z(26):L2说明
# AA(27):L3判定(=IF(Y<>"通过",...,IF(AND(P>=Q,U>=0.22),"通过",...)))  AB(28):L3说明
# AC(29):综合评分(=IF(AA="通过",ROUND(U*100+MIN(有效ROI,2.5)*15+MIN(P,10)*2+(评分-3.5)*10,2),0))
# AD(30):市场内排名(COUNTIFS公式)  AE(31):最终判定(=IF(AA<>"通过","排除",IF(AD<=配额,"入选","备选")))
# AF(32):预估30天销量(=ROUND(L*30/7,0))  AG(33):预计补贴预算USD(=IF(AE="排除",0,ROUND(AF*S,2)))
# AH(34):预计补贴预算CNY(=ROUND(AG*7.10,2))  AI(35):淘汰/白名单/递补备注
# 注意: Sheet1 公式引用了 B(市场), E(一级类目), W(L1通过), Y(L2通过), AA(L3通过), AE(最终判定), AG(预算USD), AH(预算CNY)！完全匹配！

S2_HEADERS = [
    "单元ID", "市场编码", "SKU编码", "商品名称", "一级类目", "零售价(USD)",
    "基础成本(USD)", "贡献毛利额(USD)", "贡献毛利率",
    "全北美周均", "市场权重", "市场周均销量",
    "可用现货", "在途未入库", "冻结锁库", "可用覆盖周数",
    "覆盖阈值", "市场补贴率", "单件补贴(USD)",
    "补贴后净毛利(USD)", "补贴后净毛利率",
    "白名单标签", "L1判定", "L1说明", "L2判定", "L2说明",
    "L3判定", "L3说明",
    "综合评分", "市场内排名", "最终判定",
    "预估30天销量", "预计补贴预算(USD)", "预计补贴预算(CNY)", "规则判定与递补备注",
]
s2_rows = []
for idx_u, u in enumerate(UNITS):
    rr = S2_R0 + idx_u
    quota = MKT_MAP[u["mkt_code"]]["quota"]
    sk = SKU_MAP[u["sku"]]
    is_wl_pass = u["is_wl_pass"]
    roi_expr = f"{u['roi_base']:.2f}"
    note_txt = u["waitlist_code"] if u["final_status"] == "备选" else (
        "WL-PASS保送占用配额" if (u["final_status"] == "入选" and is_wl_pass) else (u["fail_summary"] or "正常入选")
    )
    # 写入真实Excel公式
    f_gm_usd = f"=ROUND(F{rr}-G{rr},2)"
    f_gm_rate = f"=ROUND(H{rr}/F{rr},4)"
    f_wk_mkt = f"=ROUND(J{rr}*K{rr},2)"
    f_cov = f"=ROUND(M{rr}/L{rr},2)"
    f_sub = f"=ROUND(F{rr}*R{rr},2)"
    f_post_gm = f"=ROUND(H{rr}-S{rr},2)"
    f_post_rate = f"=ROUND(T{rr}/F{rr},4)"
    f_l3 = (
        f'=IF(Y{rr}<>"通过","前置淘汰",'
        f'IF(AND(P{rr}>=Q{rr},U{rr}>=0.22),"通过",'
        f'IF(P{rr}<Q{rr},"L3-a可用覆盖不足","L3-b净毛利不足")))'
    )
    f_score = (
        f'=IF(AA{rr}="通过",'
        f'ROUND(U{rr}*100+MIN({roi_expr},2.5)*15+MIN(P{rr},10)*2+({sk["rating"]:.1f}-3.5)*10,2),0)'
    )
    # 使用 WL-PASS 辅助比较避免跨列复杂构造：V{rr}="WL-PASS"
    f_rank = (
        f'=IF(AA{rr}<>"通过","-",'
        f'IF(V{rr}="WL-PASS",'
        f'1+COUNTIFS($B${S2_R0}:$B${S2_R1},B{rr},$AA${S2_R0}:$AA${S2_R1},"通过",$V${S2_R0}:$V${S2_R1},"WL-PASS",$AC${S2_R0}:$AC${S2_R1},">"&AC{rr}),'
        f'1+COUNTIFS($B${S2_R0}:$B${S2_R1},B{rr},$AA${S2_R0}:$AA${S2_R1},"通过",$V${S2_R0}:$V${S2_R1},"WL-PASS")'
        f'+COUNTIFS($B${S2_R0}:$B${S2_R1},B{rr},$AA${S2_R0}:$AA${S2_R1},"通过",$V${S2_R0}:$V${S2_R1},"<>WL-PASS",$AC${S2_R0}:$AC${S2_R1},">"&AC{rr})'
        f'+COUNTIFS($B${S2_R0}:$B${S2_R1},B{rr},$AA${S2_R0}:$AA${S2_R1},"通过",$V${S2_R0}:$V${S2_R1},"<>WL-PASS",$AC${S2_R0}:$AC${S2_R1},AC{rr},$U${S2_R0}:$U${S2_R1},">"&U{rr})))'
    )
    f_final = f'=IF(AA{rr}<>"通过","排除",IF(AD{rr}<={quota},"入选","备选"))'
    f_est_qty = f"=ROUND(L{rr}*30/7,0)"
    f_bud_usd = f'=IF(AE{rr}="排除",0,ROUND(AF{rr}*S{rr},2))'
    f_bud_cny = f"=ROUND(AG{rr}*{FX_USD_CNY},2)"

    s2_rows.append([
        u["unit_id"], u["mkt_code"], u["sku"], u["sku_name"], u["cat1"], u["price"],
        u["base_cost"], f_gm_usd, f_gm_rate,
        u["wk_sales_all"], u["mkt_weight"], f_wk_mkt,
        u["avail_qty"], u["transit_qty"], u["frozen_qty"], f_cov,
        u["min_cov"], u["sub_rate"], f_sub,
        f_post_gm, f_post_rate,
        u["wl_type"], "通过" if u["l1_ok"] else u["l1_stage"], u["l1_reason"],
        "通过" if u["l2_ok"] else u["l2_stage"], u["l2_reason"],
        f_l3, u["l3_reason"],
        f_score, f_rank, f_final,
        f_est_qty, f_bud_usd, f_bud_cny, note_txt,
    ])

s2_total = [
    "合计", "5市场", "200单元", "-", "-", "-",
    "-", "-", "-",
    "-", "-", "-",
    f"=SUM(M{S2_R0}:M{S2_R1})", f"=SUM(N{S2_R0}:N{S2_R1})", f"=SUM(O{S2_R0}:O{S2_R1})", "-",
    "-", "-", "-",
    "-", "-",
    "-", "-", "-", "-", "-",
    "-", "-",
    "-", "-", "-",
    f"=SUM(AF{S2_R0}:AF{S2_R1})", f"=SUM(AG{S2_R0}:AG{S2_R1})", f"=SUM(AH{S2_R0}:AH{S2_R1})",
    "含入选+备选潜在预算；主选预算见Sheet1",
]
put_table(
    ws2d, 3, S2_HEADERS, s2_rows,
    fmts={
        6: "#,##0.00", 7: "#,##0.00", 8: "#,##0.00", 9: "0.00%",
        10: "0.0", 11: "0.0%", 12: "0.00",
        13: "#,##0", 14: "#,##0", 15: "#,##0", 16: "0.00",
        17: "0.00", 18: "0.0%", 19: "#,##0.00",
        20: "#,##0.00", 21: "0.00%",
        29: "0.00", 32: "#,##0", 33: "#,##0.00", 34: "#,##0.00",
    },
    widths=[9, 10, 10, 24, 14, 11, 12, 12, 11, 10, 9, 11, 10, 10, 10, 11, 10, 10, 12, 13, 12,
            11, 14, 24, 16, 26, 15, 22, 10, 10, 9, 12, 15, 15, 32],
    total_row=s2_total,
)

# --- Sheet 3: SKU级L1与黑白名单诊断 (40行) ---
# Cols A~T (1..20):
# A(1):SKU  B(2):品名  C(3):一级类目  D(4):零售价  E(5):基础成本  F(6):贡献毛利率(=ROUND((D-E)/D,4))
# G(7):认证状态  H(8):退货率  I(9):库龄天  J(10):Q1参补  K(11):上期补贴USD  L(12):上期增量毛利USD
# M(13):上期ROI(=IF(J="是",ROUND(L/K,2),"-"))  N(14):白名单/全局黑名单  O(15):L1结论("通过"/"淘汰")
# P(16):L1判定依据  Q(17):入选市场数(COUNTIFS)  R(18):备选市场数(COUNTIFS)  S(19):排除市场数(COUNTIFS)  T(20):入选市场清单
ws3d = wb_del.create_sheet(S3_NAME)
write_title(ws3d, "SKU级L1硬门禁、黑白名单与5市场结果诊断（40个耐用品/喂养SKU）", 14)
put_note(ws3d, 2, "Sheet1 与 Sheet4 均联动本表；Q/R/S 列使用 COUNTIFS 实时统计每款 SKU 在 5 个北美市场的入选/备选/排除个数。")
s3_rows = []
for idx_s, x in enumerate(sku_summary):
    rr = S3_R0 + idx_s
    sk = SKU_MAP[x["sku"]]
    tag_wb = sk["bl_global_id"] if sk["bl_global_id"] else (f"{sk['wl_id']}({sk['wl_type']})" if sk["wl_id"] else "无")
    f_gm = f"=ROUND((D{rr}-E{rr})/D{rr},4)"
    f_roi = f'=IF(J{rr}="是",ROUND(L{rr}/K{rr},2),"免检")'
    f_nsel = f"=COUNTIFS('{S2_NAME}'!$C${S2_R0}:$C${S2_R1},A{rr},'{S2_NAME}'!$AE${S2_R0}:$AE${S2_R1},\"入选\")"
    f_nwl = f"=COUNTIFS('{S2_NAME}'!$C${S2_R0}:$C${S2_R1},A{rr},'{S2_NAME}'!$AE${S2_R0}:$AE${S2_R1},\"备选\")"
    f_nexc = f"=COUNTIFS('{S2_NAME}'!$C${S2_R0}:$C${S2_R1},A{rr},'{S2_NAME}'!$AE${S2_R0}:$AE${S2_R1},\"排除\")"
    s3_rows.append([
        x["sku"], x["name"], x["cat1"], sk["price"], sk["base_cost_usd"], f_gm,
        sk["cert"], sk["ret_rate"], sk["age_days"], sk["q1_joined"], sk["q1_sub"], sk["q1_gm"], f_roi,
        tag_wb, "通过" if x["l1_ok"] else "淘汰", x["l1_reason"],
        f_nsel, f_nwl, f_nexc, "、".join(x["sel_mkts"]) if x["sel_mkts"] else "无（全出局/未入选）",
    ])
s3_tot = [
    "合计", "40款SKU", "-", "-", "-", "-", "-", "-", "-", "-",
    f"=SUM(K{S3_R0}:K{S3_R1})", f"=SUM(L{S3_R0}:L{S3_R1})", "-", "-",
    f'=COUNTIF(O{S3_R0}:O{S3_R1},"通过")&"通过/"&COUNTIF(O{S3_R0}:O{S3_R1},"淘汰")&"淘汰"', "-",
    f"=SUM(Q{S3_R0}:Q{S3_R1})", f"=SUM(R{S3_R0}:R{S3_R1})", f"=SUM(S{S3_R0}:S{S3_R1})", "-",
]
put_table(
    ws3d, 3,
    ["SKU编码", "商品名称", "一级类目", "零售价(USD)", "基础成本(USD)", "贡献毛利率",
     "认证状态", "退货率", "库龄(天)", "Q1参补", "Q1补贴(USD)", "Q1增量毛利(USD)", "Q1净ROI",
     "白名单/全局黑名单", "L1结论", "L1判定依据", "入选市场数", "备选市场数", "排除市场数", "入选市场清单"],
    s3_rows,
    fmts={4: "#,##0.00", 5: "#,##0.00", 6: "0.00%", 8: "0.0%", 11: "#,##0.00", 12: "#,##0.00", 13: "0.00"},
    widths=[10, 24, 14, 11, 12, 11, 18, 9, 9, 8, 12, 14, 9, 18, 10, 34, 10, 10, 10, 28],
    total_row=s3_tot,
)

# --- Sheet 4: SKU×市场入选矩阵 (40×5二维交叉矩阵，公式引用Sheet2) ---
ws4d = wb_del.create_sheet("SKU×市场入选矩阵")
write_title(ws4d, "40 SKU × 5 北美市场筛选判定矩阵（全表公式由200单元明细映射）", 12)
put_note(ws4d, 2, "每格直接展示最终判定（入选/备选/排除），右侧合计与底部各市场合计全部由 COUNTIF / COUNTIFS 公式自动统计。")
S4_R0 = 4
S4_R1 = 43
s4_rows = []
for idx_s, x in enumerate(sku_summary):
    rr = S4_R0 + idx_s
    sku = x["sku"]
    # 用简洁的 INDEX/MATCH 避免高版本函数依赖，这里直接用单元ID定位对应行（因为Sheet2按市场顺序每40行一块，每块SKU顺序固定！）
    # 市场 m 在 Sheet2 的行号 = S2_R0 + idx_m * 40 + idx_s
    cells_m = []
    for idx_m in range(5):
        s2_rr = S2_R0 + idx_m * 40 + idx_s
        cells_m.append(f"='{S2_NAME}'!AE{s2_rr}")
    s4_rows.append([
        sku, x["name"], x["cat1"], x["wl_type"],
        cells_m[0], cells_m[1], cells_m[2], cells_m[3], cells_m[4],
        f'=COUNTIF(E{rr}:I{rr},"入选")',
        f'=COUNTIF(E{rr}:I{rr},"备选")',
        f'=COUNTIF(E{rr}:I{rr},"排除")',
    ])
# 底部 3 行统计（入选/备选/排除）
r_s4_tot_sel = S4_R1 + 1
r_s4_tot_wl = S4_R1 + 2
r_s4_tot_exc = S4_R1 + 3
put_table(
    ws4d, 3,
    ["SKU编码", "商品名称", "一级类目", "白名单", "AMZ-US", "TT-US", "LA-P01", "NY-P01", "SEA-P01", "入选数", "备选数", "排除数"],
    s4_rows,
    widths=[10, 25, 14, 10, 10, 10, 10, 10, 10, 9, 9, 9],
)
for row_idx, label, sum_col in [(r_s4_tot_sel, "入选合计", 10), (r_s4_tot_wl, "备选合计", 11), (r_s4_tot_exc, "排除合计", 12)]:
    target_val = label[:2]
    ws4d.cell(row=row_idx, column=1, value=label).font = Font(bold=True)
    ws4d.cell(row=row_idx, column=2, value="-")
    ws4d.cell(row=row_idx, column=3, value="-")
    ws4d.cell(row=row_idx, column=4, value="-")
    for col_i, col_l in [(5, "E"), (6, "F"), (7, "G"), (8, "H"), (9, "I")]:
        c = ws4d.cell(row=row_idx, column=col_i, value=f'=COUNTIF({col_l}{S4_R0}:{col_l}{S4_R1},"{target_val}")')
        c.font = Font(bold=True)
    for col_i in (10, 11, 12):
        c = ws4d.cell(row=row_idx, column=col_i, value=f"=SUM(E{row_idx}:I{row_idx})" if col_i == sum_col else "-")
        c.font = Font(bold=True)
    for col_i in range(1, 13):
        ws4d.cell(row=row_idx, column=col_i).fill = TOTAL_FILL
        ws4d.cell(row=row_idx, column=col_i).border = THIN

# --- Sheet 5: 备选池与递补机制 ---
ws5d = wb_del.create_sheet("备选池与递补机制")
write_title(ws5d, f"L5 备选池清单、递补顺位与 SEA-P01 空缺跨仓调拨补位方案（{CAMPAIGN_ID}）", 12)
put_note(ws5d, 2, "递补规则：同市场主选SKU触发断货(覆盖<2.0周)/合规下架/前7天ROI<0.90熔断时，按备选顺位由高到低复核现货后递补上线。")

waitlist_all = sorted(
    [u for u in UNITS if u["final_status"] == "备选"],
    key=lambda u: (["AMZ-US", "TT-US", "LA-P01", "NY-P01", "SEA-P01"].index(u["mkt_code"]), u["mkt_rank"])
)
S5_R0 = 4
S5_R1 = S5_R0 + len(waitlist_all) - 1
s5_rows = []
for idx_w, u in enumerate(waitlist_all):
    rr = S5_R0 + idx_w
    s5_rows.append([
        u["waitlist_code"], u["mkt_code"], u["mkt_name"], u["mkt_rank"], u["mkt_rank"] - MKT_MAP[u["mkt_code"]]["quota"],
        u["sku"], u["sku_name"], u["cat1"], u["score"], u["post_gm_rate"], u["cov_wks"],
        u["est_units_30d"], u["budget_usd"], f"=ROUND(M{rr}*{FX_USD_CNY},2)",
        "主选断货(<2.0周)/合规下架/ROI<0.90熔断时按顺位复核现货递补",
    ])
s5_tot = [
    "合计", "备选池", f"{len(waitlist_all)}个单元", "-", "-", "-", "-", "-", "-", "-", "-",
    f"=SUM(L{S5_R0}:L{S5_R1})", f"=SUM(M{S5_R0}:M{S5_R1})", f"=SUM(N{S5_R0}:N{S5_R1})",
    "与Sheet1备选总预算完全勾稽",
]
r5_end = put_table(
    ws5d, 3,
    ["备选编号", "市场编码", "市场名称", "市场名次", "备选顺位", "SKU编码", "商品名称", "一级类目",
     "综合评分", "补贴后净毛利率", "当前可用覆盖", "预估30天销量", "备选预算USD", "备选预算CNY", "递补触发与复核条件"],
    s5_rows,
    fmts={9: "0.00", 10: "0.00%", 11: "0.00", 12: "#,##0", 13: "#,##0.00", 14: "#,##0.00"},
    widths=[14, 10, 22, 9, 9, 10, 24, 14, 10, 13, 12, 12, 13, 13, 42],
    total_row=s5_tot,
)

r5_sea = r5_end + 2
ws5d.cell(row=r5_sea, column=1, value="二、SEA-P01 配额空缺（入选10/配额12，0备选）跨仓调拨补位建议").font = SECT_FONT
sea_rows = []
for idx_t, tc in enumerate(sea_transfer_cands[:5], 1):
    sea_rows.append([
        f"补位建议-{idx_t}", tc["sku"], tc["sku_name"], tc["cat1"],
        tc["cur_avail"], tc["wk_mkt"], tc["cur_cov"], tc["transit"],
        tc["need_transfer"], tc["post_gm_rate"], tc["hypo_score"],
        tc["est_sub_usd"], tc["est_sub_cny"],
        "从FBA美西仓/LA-P01调拨补足至3.5周覆盖后即可解锁SEA-P01空缺配额" if idx_t <= 2 else "次选调拨储备",
    ])
put_table(
    ws5d, r5_sea + 1,
    ["建议顺位", "SKU编码", "商品名称", "一级类目", "当前现货", "周均销量", "当前覆盖周数",
     "在途未入库", "建议调拨补足(件)", "补贴后净毛利率", "补位后模拟评分", "预计补贴USD", "预计补贴CNY", "调拨说明"],
    sea_rows,
    fmts={6: "0.00", 7: "0.00", 10: "0.00%", 11: "0.00", 12: "#,##0.00", 13: "#,##0.00"},
)

# --- Sheet 6: 边界案例与策略风险提示 ---
ws6d = wb_del.create_sheet("边界案例与策略风险提示")
write_title(ws6d, "典型边界案例实证、黑白名单冲突裁决与排序机制风险提示", 6)
u_mb300_amz = next(u for u in UNITS if u["mkt_code"] == "AMZ-US" and u["sku"] == "MB-300")
u_fm02_la = next(u for u in UNITS if u["mkt_code"] == "LA-P01" and u["sku"] == "FM-02")
u_ht02_tt = next(u for u in UNITS if u["mkt_code"] == "TT-US" and u["sku"] == "HT-02")
u_tw02_tt = next(u for u in UNITS if u["mkt_code"] == "TT-US" and u["sku"] == "TW-02")
u_cr500_amz = next(u for u in UNITS if u["mkt_code"] == "AMZ-US" and u["sku"] == "CR-500")
u_cs300_tt = next(u for u in UNITS if u["mkt_code"] == "TT-US" and u["sku"] == "CS-300")

r6_rows = [
    ["边界1：黑名单优先级高于白名单", "CR-500 实木婴儿床（TT-US）",
     f"CR-500 拥有 WL-WAIVE（允许贡献毛利率{u_cr500_amz['gm_rate']*100:.2f}%>=33%通过L1），但在 TT-US 命中渠道黑名单 BL-C01（且超重/超价），最终在 L2 被拦截出局；但在 AMZ-US 净毛利率 {u_cr500_amz['post_gm_rate']*100:.2f}% >= 22.0% 过关参评。",
     "严禁因存在全局软白名单而绕过渠道定向黑名单"],
    ["边界2：全局黑名单一票否决", "BB-1200 / ST-200 / BB-Rain",
     f"BB-1200 贡献毛利率{SKU_MAP['BB-1200']['gm_rate']*100:.2f}%、ST-200 毛利率{SKU_MAP['ST-200']['gm_rate']*100:.2f}%，但分别因 CPSC 预防性自查未结与高退货低分(14.8%/3.7星)被 BL-G01/G02 在 L1-a 一票否决，5市场全出局。",
     "合规与质量红线绝对优先于毛利与促销诉求"],
    ["边界3：严格剔除在途/冻结库存", "MB-300(AMZ-US) / FM-02(LA-P01)",
     f"MB-300 在 AMZ-US 可用覆盖 {u_mb300_amz['cov_wks']:.2f}周 < 2.50周（差{2.50-u_mb300_amz['cov_wks']:.2f}周出局，另有在途{u_mb300_amz['transit_qty']}件不可计入）；FM-02 在 LA-P01 可用覆盖 {u_fm02_la['cov_wks']:.2f}周 < 3.00周（差{3.00-u_fm02_la['cov_wks']:.2f}周，另有质检冻结{u_fm02_la['frozen_qty']}件不可计入）。",
     "开促前仅在途实际入库或冻结解锁后，方可从排除态转回备选验证"],
    ["边界4：补贴后净毛利红线渠道分化", "HT-02 / TW-02（15% vs 12%/10%）",
     f"HT-02({u_ht02_tt['gm_rate']*100:.2f}%) 与 TW-02({u_tw02_tt['gm_rate']*100:.2f}%) 均过 L1 35%底线，但在 TT-US(15%补贴) 净毛利率跌至 {u_ht02_tt['post_gm_rate']*100:.2f}% 与 {u_tw02_tt['post_gm_rate']*100:.2f}% (<22.0%) 被 L3-b 淘汰；在 AMZ-US(12%) 与合作门店(10%) 维持 23.67%~25.86% 得以过关。",
     "不同市场补贴率直接决定同一SKU的盈利可行性"],
    ["边界5：WL-PASS 保送挤出效应", "CS-300 安全座椅 / BF-Set 奶瓶礼盒",
     f"CS-300(WL-PASS) 在 TT-US 净毛利率仅 {u_cs300_tt['post_gm_rate']*100:.2f}%（纯评分仅{u_cs300_tt['score']:.2f}分，纯评分位列第23），但凭借 WL-PASS 直接占位第2名入选，将高分/高ROI的常规品（如TT-US的CS-200、LA-P01的CS-400/MB-300、NY-P01的PT-03/NP-01）挤入备选池。",
     "建议下期对 WL-PASS 设置单市场名额上限（如不超过配额15%），避免过度挤占高ROI自然爆品"],
    ["边界6：配额未满市场仓配瓶颈", "SEA-P01 西雅图门店（10入选/12配额）",
     "SEA-P01 仅 10 个单元通过全部 Gate（0备选、空缺2席），核心受限于前置仓现货偏紧（需>=3.0周），需优先从 FBA美西仓/LA-P01 调拨高毛利 SKU 补足。",
     "跨仓调拨比盲目放宽3.0周门店覆盖红线更可控"],
]
put_table(
    ws6d, 3,
    ["案例类别", "涉及对象/市场", "量化实证与机制解析", "运营风控建议"],
    r6_rows,
    widths=[24, 24, 62, 42],
)

del_path = os.path.join(DEL, "2026Q2北美本地补贴对象筛选与备选递补报告.xlsx")
wb_del.save(del_path)


# ============ 9. 独立回读磁盘验证（从落盘附件01~05全量复算200单元并校验交付工作簿公式） ============
def verify_from_disk():
    w1 = openpyxl.load_workbook(os.path.join(ATT, "附件01_北美SKU主数据与经济指标.xlsx"), data_only=True)
    w2 = openpyxl.load_workbook(os.path.join(ATT, "附件02_北美分仓库存与在途快照.xlsx"), data_only=True)
    w3 = openpyxl.load_workbook(os.path.join(ATT, "附件03_多级筛选规则与黑白名单.xlsx"), data_only=True)
    w4 = openpyxl.load_workbook(os.path.join(ATT, "附件04_2026Q1上期补贴绩效台账.xlsx"), data_only=True)
    w5 = openpyxl.load_workbook(os.path.join(ATT, "附件05_规则引擎口径与验收标准.xlsx"), data_only=True)

    r_sku = list(w1["SKU主数据(40款)"].iter_rows(min_row=2, values_only=True))
    r_inv = list(w2["分市场库存快照(200行)"].iter_rows(min_row=2, values_only=True))
    r_mkt = list(w3["市场配置与补贴参数"].iter_rows(min_row=2, values_only=True))
    r_wl = list(w3["战略白名单(WL)"].iter_rows(min_row=2, values_only=True))
    r_bl = list(w3["黑名单清单(BL)"].iter_rows(min_row=2, values_only=True))
    r_q1 = list(w4["Q1历史补贴绩效(40款)"].iter_rows(min_row=2, values_only=True))
    r_eng = list(w5["规则引擎(ENG-01~06)"].iter_rows(min_row=2, values_only=True))

    assert len(r_sku) == 40 and len(r_inv) == 200 and len(r_mkt) == 5
    assert len(r_wl) == 4 and len(r_bl) == 11 and len(r_q1) == 40 and len(r_eng) == 6

    # 由落盘附件重建字典并复算 L1~L4
    d_q1 = {x[0]: x for x in r_q1}
    d_wl = {x[1]: x[3] for x in r_wl}
    d_gbl = {x[2] for x in r_bl if x[1] == "全局黑名单"}
    d_cbl = {(x[4], x[2]) for x in r_bl if x[1] == "渠道黑名单"}
    d_mkt = {x[0]: x for x in r_mkt}
    d_sku = {x[0]: x for x in r_sku}

    recomp_sel, recomp_wl, recomp_exc = 0, 0, 0
    recomp_sel_usd, recomp_wl_usd = [], []
    recomp_by_mkt = defaultdict(list)
    for ir in r_inv:
        mcode, sku, avail = ir[1], ir[4], ir[6]
        sr, mr, qr = d_sku[sku], d_mkt[mcode], d_q1[sku]
        price, cost, frt, ful, comm = sr[5], sr[6], sr[7], sr[8], sr[9]
        comm_usd = f2(Decimal(str(price)) * Decimal(str(comm)))
        gm_usd = f2(Decimal(str(price)) - Decimal(str(sum2([cost, frt, ful, comm_usd]))))
        gm_rate = f4(Decimal(str(gm_usd)) / Decimal(str(price)))
        wl_t = d_wl.get(sku, "无")
        q1_roi = f2(Decimal(str(qr[7])) / Decimal(str(qr[4]))) if (qr[3] == "是" and qr[4] > 0) else None
        l1_ok = (
            (sku not in d_gbl)
            and gm_rate >= (0.33 if wl_t == "WL-WAIVE" else 0.35)
            and sr[13] == "有效"
            and sr[15] <= 0.08
            and sr[16] <= 150
            and (qr[3] != "是" or q1_roi >= (1.00 if (sku == "SC-350" and wl_t == "WL-WAIVE") else 1.10))
        )
        l2_ok = l1_ok and (
            ((mcode, sku) not in d_cbl)
            and mr[7] <= price <= mr[8]
            and sr[10] <= mr[9]
            and not (mr[10] == "是" and sr[11] == "是")
            and not (mr[11] == "是" and sr[12] == "否")
        )
        wk_mkt = f2(Decimal(str(sr[17])) * Decimal(str(mr[4])))
        cov = f2(Decimal(str(avail)) / Decimal(str(wk_mkt)))
        sub_usd = f2(Decimal(str(price)) * Decimal(str(mr[5])))
        post_rate = f4(Decimal(str(f2(Decimal(str(gm_usd)) - Decimal(str(sub_usd))))) / Decimal(str(price)))
        l3_ok = l2_ok and (cov >= mr[6]) and (post_rate >= 0.22)
        if l3_ok:
            rb = q1_roi if qr[3] == "是" else NEW_SKU_ROI_BENCHMARK
            sc = f2(post_rate * 100.0 + min(rb, 2.50) * 15.0 + min(cov, 10.0) * 2.0 + (sr[14] - 3.5) * 10.0)
            est_q = int((Decimal(str(wk_mkt)) * Decimal("30") / Decimal("7")).quantize(Decimal("1"), rounding=ROUND_HALF_UP))
            bud = f2(Decimal(str(est_q)) * Decimal(str(sub_usd)))
            recomp_by_mkt[mcode].append((1 if wl_t == "WL-PASS" else 0, sc, post_rate, sku, bud))
        else:
            recomp_exc += 1

    for mcode, arr in recomp_by_mkt.items():
        quota = d_mkt[mcode][12]
        arr.sort(key=lambda z: (-z[0], -z[1], -z[2], z[3]))
        for idx, item in enumerate(arr, 1):
            if idx <= quota:
                recomp_sel += 1
                recomp_sel_usd.append(item[4])
            else:
                recomp_wl += 1
                recomp_wl_usd.append(item[4])

    assert recomp_sel == tot_sel and recomp_wl == tot_wl and recomp_exc == tot_exc
    assert sum2(recomp_sel_usd) == tot_sel_usd and sum2(recomp_wl_usd) == tot_wl_usd

    # 回读交付工作簿（data_only=False 检查公式与Sheet结构）
    wd = openpyxl.load_workbook(del_path, data_only=False)
    assert len(wd.sheetnames) == 6
    formula_cnt = 0
    for sn in wd.sheetnames:
        ws_chk = wd[sn]
        for row in ws_chk.iter_rows(values_only=True):
            for v in row:
                if isinstance(v, str) and v.startswith("="):
                    formula_cnt += 1
                    assert "#REF!" not in v and "#NAME?" not in v
                    assert v.count("(") == v.count(")"), f"Paren mismatch in {sn}: {v}"
    assert formula_cnt >= 2500, f"Expected rich Excel formulas, got {formula_cnt}"

    for p in [os.path.join(ATT, fn) for fn in sorted(os.listdir(ATT))] + [del_path]:
        assert os.path.getsize(p) >= 3000, f"File too small: {p}"
    return formula_cnt


formula_total = verify_from_disk()


# ============ 10. 输出 stats.json ============
stats = {
    "scenario": {
        "brand": "棉朵BloomBaby",
        "campaign_id": CAMPAIGN_ID,
        "campaign_window": CAMPAIGN_WINDOW,
        "asof": ASOF,
        "fx_usd_cny": float(FX_USD_CNY),
        "sku_count": 40,
        "market_count": 5,
        "unit_count": 200,
        "quota_total": sum(m[12] for m in MARKETS_DEF),
        "excel_formula_count": formula_total,
    },
    "overall": {
        "l1_fail_skus": len(l1_out_skus),
        "l1_pass_skus": 40 - len(l1_out_skus),
        "l1_fail_units": sum(x["l1_fail"] for x in mkt_funnel),
        "l2_fail_units": sum(x["l2_fail"] for x in mkt_funnel),
        "l3_fail_units": sum(x["l3_fail"] for x in mkt_funnel),
        "gate_pass_units": sum(x["l3_pass"] for x in mkt_funnel),
        "selected_units": tot_sel,
        "waitlist_units": tot_wl,
        "excluded_units": tot_exc,
        "selected_rate": round(tot_sel / 200.0, 4),
        "selected_budget_usd": tot_sel_usd,
        "selected_budget_cny": tot_sel_cny,
        "waitlist_budget_usd": tot_wl_usd,
        "waitlist_budget_cny": tot_wl_cny,
    },
    "market_funnel": mkt_funnel,
    "category_agg": cat1_agg,
    "l1_excluded_skus": [
        {"sku": x["sku"], "name": x["name"], "stage": x["l1_stage"], "reason": x["l1_reason"], "gm_rate": x["gm_rate"], "q1_roi": x["q1_roi"]}
        for x in l1_out_skus
    ],
    "all_5_market_skus": all_5_skus,
    "boundary_cases": {
        "mb300_amz_us": next(u for u in UNITS if u["mkt_code"] == "AMZ-US" and u["sku"] == "MB-300"),
        "fm02_la_p01": next(u for u in UNITS if u["mkt_code"] == "LA-P01" and u["sku"] == "FM-02"),
        "cr500_tt_us": next(u for u in UNITS if u["mkt_code"] == "TT-US" and u["sku"] == "CR-500"),
        "cr500_amz_us": next(u for u in UNITS if u["mkt_code"] == "AMZ-US" and u["sku"] == "CR-500"),
        "sc350_amz_us": next(u for u in UNITS if u["mkt_code"] == "AMZ-US" and u["sku"] == "SC-350"),
        "ht02_tt_us": next(u for u in UNITS if u["mkt_code"] == "TT-US" and u["sku"] == "HT-02"),
        "tw02_tt_us": next(u for u in UNITS if u["mkt_code"] == "TT-US" and u["sku"] == "TW-02"),
        "cs300_tt_us": next(u for u in UNITS if u["mkt_code"] == "TT-US" and u["sku"] == "CS-300"),
        "cs300_amz_us": next(u for u in UNITS if u["mkt_code"] == "AMZ-US" and u["sku"] == "CS-300"),
        "bf_nipple_amz_us": next(u for u in UNITS if u["mkt_code"] == "AMZ-US" and u["sku"] == "BF-Nipple"),
        "bf_nipple_tt_us": next(u for u in UNITS if u["mkt_code"] == "TT-US" and u["sku"] == "BF-Nipple"),
        "cr510_la_p01": next(u for u in UNITS if u["mkt_code"] == "LA-P01" and u["sku"] == "CR-510"),
        "bb1100_ny_p01": next(u for u in UNITS if u["mkt_code"] == "NY-P01" and u["sku"] == "BB-1100"),
        "bb1000_tt_us": next(u for u in UNITS if u["mkt_code"] == "TT-US" and u["sku"] == "BB-1000"),
    },
    "waitlist_by_market": {
        m[0]: [
            {"wl_code": u["waitlist_code"], "sku": u["sku"], "sku_name": u["sku_name"],
             "rank": u["mkt_rank"], "score": u["score"], "post_gm_rate": u["post_gm_rate"],
             "cov_wks": u["cov_wks"], "budget_usd": u["budget_usd"], "budget_cny": u["budget_cny"]}
            for u in waitlist_all if u["mkt_code"] == m[0]
        ]
        for m in MARKETS_DEF
    },
    "sea_p01_transfer_candidates": sea_transfer_cands[:5],
    "sku_matrix": [
        {"sku": x["sku"], "name": x["name"], "n_sel": x["n_sel"], "n_wl": x["n_wl"], "n_exc": x["n_exc"], "sel_mkts": x["sel_mkts"]}
        for x in sku_summary
    ],
}

stats_path = os.path.join(TMP, "stats.json")
with open(stats_path, "w", encoding="utf-8") as f:
    json.dump(stats, f, ensure_ascii=False, indent=1)

print("Generated attachments:", sorted(os.listdir(ATT)))
print("Generated deliverables:", sorted(os.listdir(DEL)))
print("Excel formula count:", formula_total)
print(f"Overall: sel={tot_sel}, wl={tot_wl}, exc={tot_exc}, sel_rate={tot_sel/200*100:.1f}%")
print(f"Budget: sel=${tot_sel_usd:,.2f} (¥{tot_sel_cny:,.2f}), wl=${tot_wl_usd:,.2f} (¥{tot_wl_cny:,.2f})")
for mf in mkt_funnel:
    print(f"  {mf['mkt_code']:8s}: L1={mf['l1_pass']}, L2={mf['l2_pass']}, L3={mf['l3_pass']}, "
          f"sel={mf['selected']}/{mf['quota']}, wl={mf['waitlist']}, exc={mf['excluded']}, "
          f"gap={mf['quota_gap']}, bud=${mf['sel_usd']:,.2f}")
