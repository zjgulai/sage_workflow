#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037416077954835 品类战略规划工作流 > 分析品类市场规模（P1，meta_hit=true）
场景：2026 北美市场（美国 + 加拿大）高端婴童耐用品（婴儿推车 / 安全座椅 / 折叠婴儿床）
      自下而上市场规模测算与 TAM / SAM / SOM 三层分析（USD 主口径 + 7.10 人民币参考）。
渠道：Amazon US/CA、Shopify 独立站、北美合作门店（LA-P01 / NY-P01 / SEA-P01）。
与姊妹题 T3（中国大陆一二线城市洗护睡袋 CNY 口径）彻底区隔。
产出：attachments/ 5份xlsx + deliverables/ 1份多Sheet含真实Excel公式xlsx + tmp/stats.json
"""
import json
import os
import sys
from collections import defaultdict
from decimal import Decimal, ROUND_HALF_UP

ROOT = os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", ".."))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from xlsx_common import autowidth, pct, style_header, wrap_all, write_title

TID = "7709037416077954835"
BASE = os.path.join(ROOT, "answers", TID)
ATT = os.path.join(BASE, "attachments")
DEL = os.path.join(BASE, "deliverables")
TMP = os.path.join(BASE, "tmp")
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ASOF = "2026-01-05"
FX_USD_CNY = Decimal("7.10")
FX_USD_CAD = Decimal("1.38")
RETURN_WARN_TH = 0.08  # 8.0% 高退货预警阈值

# 统一样式扩展
NOTE_FONT = Font(italic=True, size=10, color="333333")
SECT_FONT = Font(bold=True, size=11, color="1F4E78")
TOT_FILL = PatternFill("solid", fgColor="EDF2F8")
TOT_FONT = Font(bold=True)
THIN_SIDE = Side(style="thin", color="D9D9D9")
CELL_BORDER = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)


# ============ 精度与货币工具 ============
def d2(val):
    return Decimal(str(val)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def f2(val):
    return float(d2(val))


def d4(val):
    return float(Decimal(str(val)).quantize(Decimal("0.0001"), rounding=ROUND_HALF_UP))


def usd_to_cny(usd_val):
    return float((Decimal(str(usd_val)) * FX_USD_CNY).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))


def cad_to_usd(cad_val):
    return float((Decimal(str(cad_val)) / FX_USD_CAD).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))


def sum2(vals):
    return float(sum((Decimal(str(x)) for x in vals), Decimal("0.00")).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))


# ============ 样式与写表工具 ============
def put_note(ws, row, text, ncol=8):
    c = ws.cell(row=row, column=1, value=text)
    c.font = NOTE_FONT
    c.alignment = Alignment(wrap_text=True, vertical="top")
    if ncol > 1:
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=ncol)


def put_table(ws, start_row, headers, rows, fmts=None, widths=None, bold_last=False):
    ncol = len(headers)
    for j, h in enumerate(headers, 1):
        cell = ws.cell(row=start_row, column=j, value=h)
        cell.border = CELL_BORDER
    style_header(ws, start_row, ncol)
    ws.row_dimensions[start_row].height = 28

    for idx, rdata in enumerate(rows, 1):
        rr = start_row + idx
        is_last = bold_last and idx == len(rows)
        for j, val in enumerate(rdata, 1):
            c = ws.cell(row=rr, column=j, value=val)
            c.border = CELL_BORDER
            c.alignment = Alignment(wrap_text=True, vertical="top")
            if fmts and j in fmts:
                c.number_format = fmts[j]
            if is_last:
                c.font = TOT_FONT
                c.fill = TOT_FILL
    if widths:
        autowidth(ws, widths)
    return start_row + len(rows)


def apply_col_widths(ws, widths):
    autowidth(ws, widths)


# ============ 1. 原始业务数据源（对应附件01~05） ============
COUNTRIES = ["US", "CA"]
CATEGORIES = ["婴儿推车", "安全座椅", "折叠婴儿床"]
PRICE_TIERS = ["大众平价(<$120)", "中高端($120-$450)", "奢华高端(>$450)"]

# 附件01-Sheet1: 2026 北美适龄家庭与购买频次（12行 = 2国 × 3品类 × 2客群）
# (id, country, category, cohort, eligible_hh, pen_rate, freq_per_yr, src_note, desc)
COHORT_INPUTS = [
    ("COH-01", "US", "婴儿推车", "0-1岁新生儿首购户", 3600000, 0.78, 1.0, "CDC出生人口/JPMA母婴耐用品白皮书", "首胎与新生儿家庭刚需首购标准/轻便推车"),
    ("COH-02", "US", "婴儿推车", "1-4岁换新及双人增购户", 10600000, 0.12, 1.0, "US Census 1-4岁家庭/耐用品换新调查", "轻便伞车替换及二胎双人折叠车增购"),
    ("COH-03", "CA", "婴儿推车", "0-1岁新生儿首购户", 355000, 0.80, 1.0, "Statistics Canada出生统计/北美育儿报告", "冬季雪地与折叠出行推车首购需求"),
    ("COH-04", "CA", "婴儿推车", "1-4岁换新及双人增购户", 1050000, 0.12, 1.0, "Statistics Canada家庭调查", "二胎与轻便登机伞车换代需求"),
    ("COH-05", "US", "安全座椅", "0-1岁初生提篮及底座首购", 3600000, 0.95, 1.0, "NHTSA儿童乘车法规/出生人口基数", "出院强制安全提篮与新生儿反向安装座椅"),
    ("COH-06", "US", "安全座椅", "1-6岁成长及增高换代户", 17500000, 0.24, 1.0, "NHTSA分龄安全法/家庭多车配置率", "从提篮升级至360旋转/全阶段/增高座椅"),
    ("COH-07", "CA", "安全座椅", "0-1岁初生提篮及底座首购", 355000, 0.94, 1.0, "Transport Canada乘车安全法规", "新生儿刚性首购（需符合CMVSS 213）"),
    ("COH-08", "CA", "安全座椅", "1-6岁成长及增高换代户", 1730000, 0.23, 1.0, "Statistics Canada 1-6岁家庭池", "跨阶段座椅换代及第二台家庭用车加购"),
    ("COH-09", "US", "折叠婴儿床", "0-1岁床边及便携折叠首购", 3600000, 0.52, 1.0, "CPSC居家安全睡姿普及调查", "同房分床(Room-sharing)床边摇篮与游戏床"),
    ("COH-10", "US", "折叠婴儿床", "1-3岁出行及备用折叠增购", 7100000, 0.10, 1.0, "美国家庭差旅与祖辈照护调研", "便携旅行折叠床与日托/老人家备用床"),
    ("COH-11", "CA", "折叠婴儿床", "0-1岁床边及便携折叠首购", 355000, 0.54, 1.0, "Health Canada安全睡眠指南", "便携床边摇篮床与折叠游戏床首购"),
    ("COH-12", "CA", "折叠婴儿床", "1-3岁出行及备用折叠增购", 700000, 0.10, 1.0, "加拿大亲子出行与托育调研", "跨省探亲便携床与备用护脊折叠床"),
]

# 附件01-Sheet2: 价格带分布与 ASP（18行 = 2国 × 3品类 × 3价格带）
# (param_id, country, category, tier, price_range, unit_share, asp_usd, is_target, note)
TIER_INPUTS = [
    ("PT-01", "US", "婴儿推车", "大众平价(<$120)", "$45-$119", 0.45, 75.00, "否", "Walmart/Target基础伞车与白牌走量款"),
    ("PT-02", "US", "婴儿推车", "中高端($120-$450)", "$120-$450", 0.38, 260.00, "是", "棉朵BB-1000/1100/1200核心竞争价位带"),
    ("PT-03", "US", "婴儿推车", "奢华高端(>$450)", "$451-$1,300", 0.17, 780.00, "否", "UPPAbaby Vista/Bugaboo等奢华旗舰款"),
    ("PT-04", "CA", "婴儿推车", "大众平价(<$120)", "$50-$119", 0.42, 78.00, "否", "大众商超基础款（折算USD口径）"),
    ("PT-05", "CA", "婴儿推车", "中高端($120-$450)", "$120-$450", 0.40, 265.00, "是", "棉朵轻便及双人推车核心目标价位带"),
    ("PT-06", "CA", "婴儿推车", "奢华高端(>$450)", "$451-$1,350", 0.18, 790.00, "否", "高寒奢华全地形推车区间"),
    ("PT-07", "US", "安全座椅", "大众平价(<$120)", "$55-$119", 0.48, 85.00, "否", "基础增高垫与入门大卖场安全座椅"),
    ("PT-08", "US", "安全座椅", "中高端($120-$450)", "$120-$450", 0.40, 225.00, "是", "棉朵CS-200/MB-300/CS-360核心目标价位带"),
    ("PT-09", "US", "安全座椅", "奢华高端(>$450)", "$451-$900", 0.12, 540.00, "否", "Nuna Rava/Cybex SensorSafe奢华旋转款"),
    ("PT-10", "CA", "安全座椅", "大众平价(<$120)", "$60-$119", 0.46, 88.00, "否", "基础入门款（折算USD口径）"),
    ("PT-11", "CA", "安全座椅", "中高端($120-$450)", "$120-$450", 0.41, 230.00, "是", "棉朵中高端提篮及旋转座椅目标价位带"),
    ("PT-12", "CA", "安全座椅", "奢华高端(>$450)", "$451-$920", 0.13, 550.00, "否", "高价进口奢华安全座椅区间"),
    ("PT-13", "US", "折叠婴儿床", "大众平价(<$120)", "$40-$119", 0.50, 70.00, "否", "传统铁管入门游戏床与平价旅行床"),
    ("PT-14", "US", "折叠婴儿床", "中高端($120-$450)", "$120-$450", 0.38, 195.00, "是", "棉朵FC-500/520/580便携与床边床目标带"),
    ("PT-15", "US", "折叠婴儿床", "奢华高端(>$450)", "$451-$850", 0.12, 480.00, "否", "智能电动安抚摇篮床(如SNOO级高价带)"),
    ("PT-16", "CA", "折叠婴儿床", "大众平价(<$120)", "$45-$119", 0.48, 72.00, "否", "基础游戏床（折算USD口径）"),
    ("PT-17", "CA", "折叠婴儿床", "中高端($120-$450)", "$120-$450", 0.40, 200.00, "是", "棉朵有机棉护脊折叠床核心价位带"),
    ("PT-18", "CA", "折叠婴儿床", "奢华高端(>$450)", "$451-$880", 0.12, 490.00, "否", "高端原木/智能监控婴儿床"),
]

# 附件01-Sheet3: SAM 服务边界过滤参数（6行）
# (sam_id, country, category, ch_reach_rate, compliance_rate, reg_note, rationale)
SAM_FILTERS = [
    ("SAM-01", "US", "婴儿推车", 0.56, 0.90, "ASTM F833 / CPSC 16 CFR 1227 / JPMA", "电商(Amazon/Shopify)+精品合作店触达56%；剔除慢跑特种三轮与纯全尺寸豪华系统10%"),
    ("SAM-02", "CA", "婴儿推车", 0.52, 0.88, "Health Canada SOR/2016-167 双语标签", "加拿大线上与合作零售触达52%；双语说明书与雪地全地形规格适配率88%"),
    ("SAM-03", "US", "安全座椅", 0.48, 0.85, "FMVSS 213 / NHTSA 侧撞新规213a", "安全座椅线下百货/专业店占比更高，电商+合作店触达48%；剔除增高无靠背低客单细分15%"),
    ("SAM-04", "CA", "安全座椅", 0.45, 0.78, "Transport Canada CMVSS 213 / NSM国家安全标", "严苛CMVSS 213独立碰撞认证+法语双标导致美标款不可直接平移，适配率下修至78%"),
    ("SAM-05", "US", "折叠婴儿床", 0.62, 0.92, "ASTM F1169 / F2194 / CPSC 16 CFR 1220&1221", "便携与床边折叠床高度契合电商DTC与独立站场景（62%）；仅剔除不可折叠固定实木床8%"),
    ("SAM-06", "CA", "折叠婴儿床", 0.58, 0.90, "Health Canada SOR/2016-152 婴儿床与摇篮法规", "加区线上+精品店渗透58%；严格限制围栏高度与网布透气标准适配率90%"),
]

# 附件02-Sheet3: 北美合作门店与季节系数
SEASON_WEIGHTS = {"Q1": 0.20, "Q2": 0.25, "Q3": 0.20, "Q4": 0.35}
PARTNER_STORES = [
    ("LA-P01", "US", "洛杉矶比弗利母婴精选合作店", "2024-03", 12, 1.00, "全品类陈列（推车/安全座椅/折叠床）", "2026年维持高毛利旗舰主推配额"),
    ("NY-P01", "US", "纽约曼哈顿Soho都市育儿合作店", "2024-06", 12, 1.00, "轻便折叠推车+床边折叠床为主，安全座椅小规模试销", "侧重都市紧凑户型便携耐用品"),
    ("SEA-P01", "US", "西雅图Bellevue新开业合作店", "2025-10", 3, 0.35, "2025Q4试运营仅陈列推车BB-1000与折叠床FC-500", "2026年起转全年12个月运营并新增BB-1100/FC-580"),
]

# 附件02-Sheet1: 2025 分 SKU 分渠道历史销售明细（含 USD/CAD 原币、已停采清库 BB-900、SEA-P01 试运营、CS-200 高退货预警）
# (rec_id, country, channel, ch_group, sku, sku_name, category, status_2025, orig_ccy, unit_price_orig, units_sold, return_units, op_months, season_wt, note)
RAW_SALES_2025 = [
    # 婴儿推车 US
    ("S25-01", "US", "Amazon US", "Amazon", "BB-1000", "轻便婴儿车", "婴儿推车", "在售主力", "USD", 199.00, 12500, 475, 12, 1.00, "北美第一核心大单品"),
    ("S25-02", "US", "Amazon US", "Amazon", "BB-1100", "双人折叠婴儿车", "婴儿推车", "在售主力", "USD", 289.00, 5600, 246, 12, 1.00, "二胎家庭高频爆款"),
    ("S25-03", "US", "Amazon US", "Amazon", "BB-900", "初代基础婴儿车", "婴儿推车", "已停采清库", "USD", 149.00, 1800, 108, 12, 1.00, "老一代清库退市，2026配额=0"),
    ("S25-04", "US", "Shopify 独立站-US", "Shopify独立站", "BB-1000", "轻便婴儿车", "婴儿推车", "在售主力", "USD", 199.00, 3100, 99, 12, 1.00, "独立站内容种草主力"),
    ("S25-05", "US", "Shopify 独立站-US", "Shopify独立站", "BB-1100", "双人折叠婴儿车", "婴儿推车", "在售主力", "USD", 289.00, 1450, 52, 12, 1.00, "独立站套餐高客单"),
    ("S25-06", "US", "Shopify 独立站-US", "Shopify独立站", "BB-900", "初代基础婴儿车", "婴儿推车", "已停采清库", "USD", 149.00, 780, 42, 12, 1.00, "清库尾货折扣出清，2026停售"),
    ("S25-07", "US", "北美合作店-LA-P01", "北美合作店", "BB-1000", "轻便婴儿车", "婴儿推车", "在售主力", "USD", 199.00, 520, 12, 12, 1.00, "西海岸线下门店体验转化"),
    ("S25-08", "US", "北美合作店-LA-P01", "北美合作店", "BB-1100", "双人折叠婴儿车", "婴儿推车", "在售主力", "USD", 289.00, 310, 8, 12, 1.00, "线下试推后成交率高"),
    ("S25-09", "US", "北美合作店-NY-P01", "北美合作店", "BB-1000", "轻便婴儿车", "婴儿推车", "在售主力", "USD", 199.00, 480, 11, 12, 1.00, "纽约地铁便携出行刚需"),
    ("S25-10", "US", "北美合作店-SEA-P01", "北美合作店", "BB-1000", "轻便婴儿车", "婴儿推车", "在售主力", "USD", 199.00, 210, 5, 3, 0.35, "2025-10开业仅Q4试运营，按Q4权重0.35年化"),

    # 婴儿推车 CA (CAD 原币结算，锚定 1 USD = 1.38 CAD)
    ("S25-11", "CA", "Amazon CA", "Amazon", "BB-1000", "轻便婴儿车", "婴儿推车", "在售主力", "CAD", 274.62, 1300, 55, 12, 1.00, "加元原币结算，折合USD 199.00"),
    ("S25-12", "CA", "Amazon CA", "Amazon", "BB-1100", "双人折叠婴儿车", "婴儿推车", "在售主力", "CAD", 398.82, 460, 21, 12, 1.00, "加元原币结算，折合USD 289.00"),
    ("S25-13", "CA", "Shopify 独立站-CA", "Shopify独立站", "BB-1000", "轻便婴儿车", "婴儿推车", "在售主力", "CAD", 274.62, 320, 11, 12, 1.00, "加元原币结算，多伦多/温哥华DTC"),

    # 安全座椅 US
    ("S25-14", "US", "Amazon US", "Amazon", "CS-200", "提篮式安全座椅", "安全座椅", "在售主力", "USD", 139.00, 12400, 1141, 12, 1.00, "退货率9.20%>8%预警：因ISOFIX卡扣说明不清晰"),
    ("S25-15", "US", "Amazon US", "Amazon", "MB-300", "新生儿提篮", "安全座椅", "在售主力", "USD", 119.00, 7200, 345, 12, 1.00, "搭配BB-1000出行系统销售"),
    ("S25-16", "US", "Shopify 独立站-US", "Shopify独立站", "CS-200", "提篮式安全座椅", "安全座椅", "在售主力", "USD", 139.00, 2900, 145, 12, 1.00, "独立站视频教程降低退货至5.0%"),
    ("S25-17", "US", "Shopify 独立站-US", "Shopify独立站", "MB-300", "新生儿提篮", "安全座椅", "在售主力", "USD", 119.00, 1700, 68, 12, 1.00, "独立站出行套装连带"),
    ("S25-18", "US", "北美合作店-LA-P01", "北美合作店", "CS-200", "提篮式安全座椅", "安全座椅", "在售主力", "USD", 139.00, 420, 12, 12, 1.00, "合作店现场试装导购"),
    ("S25-19", "US", "北美合作店-NY-P01", "北美合作店", "CS-200", "提篮式安全座椅", "安全座椅", "在售主力", "USD", 139.00, 260, 8, 12, 1.00, "都市网约车快拆刚需"),

    # 安全座椅 CA (CAD)
    ("S25-20", "CA", "Amazon CA", "Amazon", "CS-200", "提篮式安全座椅", "安全座椅", "在售主力", "CAD", 191.82, 820, 42, 12, 1.00, "已获CMVSS 213基础款认证，加元结算"),
    ("S25-21", "CA", "Amazon CA", "Amazon", "MB-300", "新生儿提篮", "安全座椅", "在售主力", "CAD", 164.22, 480, 19, 12, 1.00, "加元原币结算"),
    ("S25-22", "CA", "Shopify 独立站-CA", "Shopify独立站", "CS-200", "提篮式安全座椅", "安全座椅", "在售主力", "CAD", 191.82, 240, 10, 12, 1.00, "加元原币结算"),

    # 折叠婴儿床 US
    ("S25-23", "US", "Amazon US", "Amazon", "FC-500", "便携折叠婴儿床", "折叠婴儿床", "在售主力", "USD", 169.00, 7400, 310, 12, 1.00, "Amazon Choice高转化单品"),
    ("S25-24", "US", "Amazon US", "Amazon", "FC-520", "护脊折叠婴儿床组合", "折叠婴儿床", "在售主力", "USD", 219.00, 3400, 129, 12, 1.00, "含CM-90护脊床垫联名套装"),
    ("S25-25", "US", "Shopify 独立站-US", "Shopify独立站", "FC-500", "便携折叠婴儿床", "折叠婴儿床", "在售主力", "USD", 169.00, 2100, 67, 12, 1.00, "独立站旅行场景内容转化"),
    ("S25-26", "US", "Shopify 独立站-US", "Shopify独立站", "FC-520", "护脊折叠婴儿床组合", "折叠婴儿床", "在售主力", "USD", 219.00, 1150, 35, 12, 1.00, "高毛利组合装"),
    ("S25-27", "US", "北美合作店-LA-P01", "北美合作店", "FC-500", "便携折叠婴儿床", "折叠婴儿床", "在售主力", "USD", 169.00, 340, 8, 12, 1.00, "合作店实物开合体验"),
    ("S25-28", "US", "北美合作店-NY-P01", "北美合作店", "FC-520", "护脊折叠婴儿床组合", "折叠婴儿床", "在售主力", "USD", 219.00, 260, 7, 12, 1.00, "公寓小户型主推款"),
    ("S25-29", "US", "北美合作店-SEA-P01", "北美合作店", "FC-500", "便携折叠婴儿床", "折叠婴儿床", "在售主力", "USD", 169.00, 180, 4, 3, 0.35, "2025-10开业仅Q4试运营，按Q4权重0.35年化"),

    # 折叠婴儿床 CA (CAD)
    ("S25-30", "CA", "Amazon CA", "Amazon", "FC-500", "便携折叠婴儿床", "折叠婴儿床", "在售主力", "CAD", 233.22, 860, 34, 12, 1.00, "符合SOR/2016-152，加元结算"),
    ("S25-31", "CA", "Amazon CA", "Amazon", "FC-520", "护脊折叠婴儿床组合", "折叠婴儿床", "在售主力", "CAD", 302.22, 260, 9, 12, 1.00, "加元原币结算"),
    ("S25-32", "CA", "Shopify 独立站-CA", "Shopify独立站", "FC-500", "便携折叠婴儿床", "折叠婴儿床", "在售主力", "CAD", 233.22, 240, 8, 12, 1.00, "加元原币结算"),
]

# 附件02-Sheet2: 2026 分 SKU 分渠道规划与产能/合规约束明细
# 说明：
# - US 婴儿推车：Amazon US 对 BB-1000/1100/1200 需求旺盛，但美西大件 FBA 仓容+头程产能设上限，触发「供给产能受限」；
# - CA 安全座椅：CS-360 因 Transport Canada CMVSS 213 认证延迟至 2026-07 上市（window=0.50），触发「合规窗口受限」；
# - US 安全座椅：渠道供需计划略超 2.5% 竞争可达上限，在品类级汇总触发「竞争天花板受限」；
# - 折叠婴儿床（US/CA）& CA 婴儿推车：供需与竞争天花板健康匹配，触发「需求正常达成」。
# (plan_id, country, channel, ch_group, sku, sku_name, category, is_new_2026, price_usd, launch_mon, win_ratio, unconstr_demand_units, supply_cap_units, est_ret_rate, gm_rate, note)
PLAN_2026 = [
    # US 婴儿推车 (产能受限示例：Amazon US 需求合计 22800+10400+6200=39400台，但大件FBA产能限制为 18200+8200+5000=31400台)
    ("P26-01", "US", "Amazon US", "Amazon", "BB-1000", "轻便婴儿车", "婴儿推车", "存量老品", 199.00, "2026-01", 1.00, 17800, 14200, 0.038, 0.48, "FBA美西仓容限制导致3600台产能缺口"),
    ("P26-02", "US", "Amazon US", "Amazon", "BB-1100", "双人折叠婴儿车", "婴儿推车", "存量老品", 289.00, "2026-01", 1.00, 8600, 6600, 0.044, 0.46, "超大件海运柜配额受限截断2000台"),
    ("P26-03", "US", "Amazon US", "Amazon", "BB-1200 Pro", "航空级一键收车旗舰推车", "婴儿推车", "2026新品", 349.00, "2026-03", 0.85, 6200, 4400, 0.035, 0.52, "3月上市(窗口0.85)，初期模具产能爬坡受限"),
    ("P26-04", "US", "Shopify 独立站-US", "Shopify独立站", "BB-1000", "轻便婴儿车", "婴儿推车", "存量老品", 199.00, "2026-01", 1.00, 3900, 4200, 0.032, 0.51, "独立站直发海外仓配额充足"),
    ("P26-05", "US", "Shopify 独立站-US", "Shopify独立站", "BB-1100", "双人折叠婴儿车", "婴儿推车", "存量老品", 289.00, "2026-01", 1.00, 1900, 2100, 0.035, 0.49, "独立站套装转化"),
    ("P26-06", "US", "Shopify 独立站-US", "Shopify独立站", "BB-1200 Pro", "航空级一键收车旗舰推车", "婴儿推车", "2026新品", 349.00, "2026-03", 0.85, 2500, 2700, 0.030, 0.54, "新品首波DTC主力承接"),
    ("P26-07", "US", "北美合作店-LA-P01", "北美合作店", "BB-1000", "轻便婴儿车", "婴儿推车", "存量老品", 199.00, "2026-01", 1.00, 650, 720, 0.022, 0.45, "门店配额稳增"),
    ("P26-08", "US", "北美合作店-LA-P01", "北美合作店", "BB-1100", "双人折叠婴儿车", "婴儿推车", "存量老品", 289.00, "2026-01", 1.00, 400, 450, 0.025, 0.44, "门店试推转化"),
    ("P26-09", "US", "北美合作店-LA-P01", "北美合作店", "BB-1200 Pro", "航空级一键收车旗舰推车", "婴儿推车", "2026新品", 349.00, "2026-03", 0.85, 360, 400, 0.020, 0.50, "旗舰柜台新品样机"),
    ("P26-10", "US", "北美合作店-NY-P01", "北美合作店", "BB-1000", "轻便婴儿车", "婴儿推车", "存量老品", 199.00, "2026-01", 1.00, 600, 650, 0.022, 0.45, "纽约通勤刚需"),
    ("P26-11", "US", "北美合作店-NY-P01", "北美合作店", "BB-1200 Pro", "航空级一键收车旗舰推车", "婴儿推车", "2026新品", 349.00, "2026-03", 0.85, 320, 360, 0.020, 0.50, "Soho新品陈列"),
    ("P26-12", "US", "北美合作店-SEA-P01", "北美合作店", "BB-1000", "轻便婴儿车", "婴儿推车", "存量老品", 199.00, "2026-01", 1.00, 720, 800, 0.023, 0.45, "转全年12个月运营增量"),
    ("P26-13", "US", "北美合作店-SEA-P01", "北美合作店", "BB-1100", "双人折叠婴儿车", "婴儿推车", "存量老品", 289.00, "2026-01", 1.00, 240, 280, 0.025, 0.44, "2026新增陈列SKU"),

    # CA 婴儿推车 (需求正常达成，~$697k < Ceil $755.7k)
    ("P26-14", "CA", "Amazon CA", "Amazon", "BB-1000", "轻便婴儿车", "婴儿推车", "存量老品", 199.00, "2026-01", 1.00, 1500, 1650, 0.040, 0.47, "加区稳健放量"),
    ("P26-15", "CA", "Amazon CA", "Amazon", "BB-1100", "双人折叠婴儿车", "婴儿推车", "存量老品", 289.00, "2026-01", 1.00, 560, 620, 0.044, 0.45, "冬季折叠双人车"),
    ("P26-16", "CA", "Amazon CA", "Amazon", "BB-1200 Pro", "航空级一键收车旗舰推车", "婴儿推车", "2026新品", 349.00, "2026-04", 0.75, 360, 420, 0.036, 0.51, "4月加区上市"),
    ("P26-17", "CA", "Shopify 独立站-CA", "Shopify独立站", "BB-1000", "轻便婴儿车", "婴儿推车", "存量老品", 199.00, "2026-01", 1.00, 420, 460, 0.034, 0.50, "独立站加元自动折USD"),
    ("P26-18", "CA", "Shopify 独立站-CA", "Shopify独立站", "BB-1200 Pro", "航空级一键收车旗舰推车", "婴儿推车", "2026新品", 349.00, "2026-04", 0.75, 200, 240, 0.032, 0.53, "独立站新品首发"),

    # US 安全座椅 (类别层将触发竞争天花板上限 $6,995,160.00，计划供需额设计在 ~$7,240,000)
    # US 安全座椅 (类别层触发竞争天花板上限 $6,995,160.00，供需计划 ~$7.38M)
    ("P26-19", "US", "Amazon US", "Amazon", "CS-200", "提篮式安全座椅", "安全座椅", "存量老品", 139.00, "2026-01", 1.00, 16000, 17000, 0.062, 0.50, "改进ISOFIX说明书降退货率至6.2%"),
    ("P26-20", "US", "Amazon US", "Amazon", "MB-300", "新生儿提篮", "安全座椅", "存量老品", 119.00, "2026-01", 1.00, 9000, 9600, 0.045, 0.49, "连带BB-1000组合需求"),
    ("P26-21", "US", "Amazon US", "Amazon", "CS-360", "全阶段i-Size旋转安全座椅", "安全座椅", "2026新品", 269.00, "2026-04", 0.75, 11000, 11800, 0.042, 0.53, "4月美站上市(窗口0.75)，核心拉高客单"),
    ("P26-22", "US", "Shopify 独立站-US", "Shopify独立站", "CS-200", "提篮式安全座椅", "安全座椅", "存量老品", 139.00, "2026-01", 1.00, 4000, 4400, 0.045, 0.52, "独立站安装视频赋能"),
    ("P26-23", "US", "Shopify 独立站-US", "Shopify独立站", "MB-300", "新生儿提篮", "安全座椅", "存量老品", 119.00, "2026-01", 1.00, 2300, 2500, 0.038, 0.51, "独立站出行套件"),
    ("P26-24", "US", "Shopify 独立站-US", "Shopify独立站", "CS-360", "全阶段i-Size旋转安全座椅", "安全座椅", "2026新品", 269.00, "2026-04", 0.75, 3600, 4000, 0.035, 0.55, "DTC视频演示带动旋转座椅爆单"),
    ("P26-25", "US", "北美合作店-LA-P01", "北美合作店", "CS-200", "提篮式安全座椅", "安全座椅", "存量老品", 139.00, "2026-01", 1.00, 540, 600, 0.028, 0.46, "门店试装"),
    ("P26-26", "US", "北美合作店-LA-P01", "北美合作店", "CS-360", "全阶段i-Size旋转安全座椅", "安全座椅", "2026新品", 269.00, "2026-04", 0.75, 420, 460, 0.025, 0.50, "门店重点体验新品"),
    ("P26-27", "US", "北美合作店-NY-P01", "北美合作店", "CS-200", "提篮式安全座椅", "安全座椅", "存量老品", 139.00, "2026-01", 1.00, 320, 360, 0.028, 0.46, "都市网约车提篮"),
    ("P26-28", "US", "北美合作店-SEA-P01", "北美合作店", "CS-200", "提篮式安全座椅", "安全座椅", "存量老品", 139.00, "2026-01", 1.00, 360, 400, 0.028, 0.46, "2026合作店新增陈列"),

    # CA 安全座椅 (触发合规窗口受限：CS-360 因 CMVSS 213 认证延后至 2026-07 上市，window=0.50 导致计划GMV ~$366k < Ceil $435.9k)
    ("P26-29", "CA", "Amazon CA", "Amazon", "CS-200", "提篮式安全座椅", "安全座椅", "存量老品", 139.00, "2026-01", 1.00, 920, 1000, 0.050, 0.49, "已有CMVSS 213证书正常在售"),
    ("P26-30", "CA", "Amazon CA", "Amazon", "MB-300", "新生儿提篮", "安全座椅", "存量老品", 119.00, "2026-01", 1.00, 520, 580, 0.040, 0.48, "已有CMVSS 213证书正常在售"),
    ("P26-31", "CA", "Amazon CA", "Amazon", "CS-360", "全阶段i-Size旋转安全座椅", "安全座椅", "2026新品", 269.00, "2026-07", 0.50, 760, 820, 0.042, 0.52, "CMVSS 213认证延迟至7月获批，H1窗口丧失50%"),
    ("P26-32", "CA", "Shopify 独立站-CA", "Shopify独立站", "CS-200", "提篮式安全座椅", "安全座椅", "存量老品", 139.00, "2026-01", 1.00, 260, 300, 0.040, 0.51, "独立站常规增长"),
    ("P26-33", "CA", "Shopify 独立站-CA", "Shopify独立站", "CS-360", "全阶段i-Size旋转安全座椅", "安全座椅", "2026新品", 269.00, "2026-07", 0.50, 280, 320, 0.036, 0.54, "CMVSS 213取证后Q3同步独立站"),

    # US 折叠婴儿床 (需求正常达成，高增长高毛利主攻引擎，~$5.70M < Ceil $6.00M)
    ("P26-34", "US", "Amazon US", "Amazon", "FC-500", "便携折叠婴儿床", "折叠婴儿床", "存量老品", 169.00, "2026-01", 1.00, 9800, 10600, 0.040, 0.52, "持续稳居类目BSR前列"),
    ("P26-35", "US", "Amazon US", "Amazon", "FC-520", "护脊折叠婴儿床组合", "折叠婴儿床", "存量老品", 219.00, "2026-01", 1.00, 4700, 5100, 0.036, 0.51, "护脊床垫升级装"),
    ("P26-36", "US", "Amazon US", "Amazon", "FC-580", "智享床边可折叠摇篮床", "折叠婴儿床", "2026新品", 249.00, "2026-02", 0.90, 5100, 5600, 0.035, 0.54, "2月上市(窗口0.90)，承接同房分床趋势"),
    ("P26-37", "US", "Shopify 独立站-US", "Shopify独立站", "FC-500", "便携折叠婴儿床", "折叠婴儿床", "存量老品", 169.00, "2026-01", 1.00, 3000, 3300, 0.032, 0.55, "独立站场景视频高复购"),
    ("P26-38", "US", "Shopify 独立站-US", "Shopify独立站", "FC-520", "护脊折叠婴儿床组合", "折叠婴儿床", "存量老品", 219.00, "2026-01", 1.00, 1750, 1900, 0.030, 0.54, "独立站客单拉升"),
    ("P26-39", "US", "Shopify 独立站-US", "Shopify独立站", "FC-580", "智享床边可折叠摇篮床", "折叠婴儿床", "2026新品", 249.00, "2026-02", 0.90, 2200, 2400, 0.028, 0.56, "DTC重点主推新品"),
    ("P26-40", "US", "北美合作店-LA-P01", "北美合作店", "FC-500", "便携折叠婴儿床", "折叠婴儿床", "存量老品", 169.00, "2026-01", 1.00, 460, 500, 0.022, 0.48, "门店稳定配额"),
    ("P26-41", "US", "北美合作店-LA-P01", "北美合作店", "FC-580", "智享床边可折叠摇篮床", "折叠婴儿床", "2026新品", 249.00, "2026-02", 0.90, 340, 380, 0.020, 0.52, "新品进店展示"),
    ("P26-42", "US", "北美合作店-NY-P01", "北美合作店", "FC-520", "护脊折叠婴儿床组合", "折叠婴儿床", "存量老品", 219.00, "2026-01", 1.00, 360, 400, 0.022, 0.48, "纽约小户型主力"),
    ("P26-43", "US", "北美合作店-NY-P01", "北美合作店", "FC-580", "智享床边可折叠摇篮床", "折叠婴儿床", "2026新品", 249.00, "2026-02", 0.90, 320, 360, 0.020, 0.52, "床边摇篮高转化"),
    ("P26-44", "US", "北美合作店-SEA-P01", "北美合作店", "FC-500", "便携折叠婴儿床", "折叠婴儿床", "存量老品", 169.00, "2026-01", 1.00, 620, 680, 0.022, 0.48, "转全年运营增量"),
    ("P26-45", "US", "北美合作店-SEA-P01", "北美合作店", "FC-580", "智享床边可折叠摇篮床", "折叠婴儿床", "2026新品", 249.00, "2026-02", 0.90, 300, 340, 0.020, 0.52, "新品进驻西雅图店"),

    # CA 折叠婴儿床 (需求正常达成，~$474k < Ceil $524.6k)
    ("P26-46", "CA", "Amazon CA", "Amazon", "FC-500", "便携折叠婴儿床", "折叠婴儿床", "存量老品", 169.00, "2026-01", 1.00, 1160, 1300, 0.038, 0.51, "加区稳健放量"),
    ("P26-47", "CA", "Amazon CA", "Amazon", "FC-520", "护脊折叠婴儿床组合", "折叠婴儿床", "存量老品", 219.00, "2026-01", 1.00, 380, 440, 0.035, 0.50, "护脊组合需求升"),
    ("P26-48", "CA", "Amazon CA", "Amazon", "FC-580", "智享床边可折叠摇篮床", "折叠婴儿床", "2026新品", 249.00, "2026-03", 0.85, 440, 480, 0.032, 0.53, "3月获SOR/2016-152测试后上市"),
    ("P26-49", "CA", "Shopify 独立站-CA", "Shopify独立站", "FC-500", "便携折叠婴儿床", "折叠婴儿床", "存量老品", 169.00, "2026-01", 1.00, 330, 380, 0.032, 0.54, "独立站稳增"),
    ("P26-50", "CA", "Shopify 独立站-CA", "Shopify独立站", "FC-580", "智享床边可折叠摇篮床", "折叠婴儿床", "2026新品", 249.00, "2026-03", 0.85, 220, 260, 0.030, 0.55, "独立站新品首发"),
]

# 附件03-Sheet1: 2025-2028 市场增长驱动因子（6行 = 2国 × 3品类）
GROWTH_DRIVERS = [
    ("GD-01", "US", "婴儿推车", -0.004, 0.015, 0.042, 0.032, 0.12, "出生率微降但轻便折叠/双人推车升级推高ASP与电商渗透"),
    ("GD-02", "CA", "婴儿推车", 0.005, 0.018, 0.040, 0.030, 0.12, "移民拉动温和出生增长+严寒全地形轻便车高端化"),
    ("GD-03", "US", "安全座椅", -0.004, 0.010, 0.036, 0.028, 0.06, "NHTSA侧撞新规213a推动360旋转款替换，但品类基数已高度饱和"),
    ("GD-04", "CA", "安全座椅", 0.005, 0.012, 0.035, 0.025, 0.08, "CMVSS 213法规壁垒限制白牌进入，高端旋转款稳步替代"),
    ("GD-05", "US", "折叠婴儿床", -0.004, 0.034, 0.038, 0.045, 0.16, "同房分床+亲子出行热潮驱动便携床边床在DTC/Amazon双位数扩张"),
    ("GD-06", "CA", "折叠婴儿床", 0.005, 0.036, 0.036, 0.042, 0.16, "都市公寓面积紧凑+护脊睡眠意识提升，折叠床增速居三大品类之首"),
]

# 附件03-Sheet2: 三情景敏感性调整参数
# (scen_name, tam_2026_shock, sam_2026_shock, som_mult, tam_cagr_delta, sam_cagr_delta, cap_unlock, desc)
SCENARIOS = [
    ("Bear(悲观情景)", -0.025, -0.040, 0.80, -0.025, -0.030, "否", "通胀压制消费降级+关税上行，SOM受需求萎缩压低至0.80x且受竞争上限约束"),
    ("Base(基准情景)", 0.000, 0.000, 1.00, 0.000, 0.000, "否", "严格执行2026产能、CMVSS 213合规窗口与竞争可达上限双重约束"),
    ("Bull(乐观情景)", 0.020, 0.035, 1.20, 0.020, 0.025, "是", "假设紧急扩产解锁US推车FBA仓容并加速取证，SOM按1.20x放量但仍受竞争可达上限约束"),
]

# 附件03-Sheet3: 2026 分渠道营销与获客预算费率参数
CHANNEL_BUDGET_PARAMS = [
    ("Amazon", "Amazon US/CA", 0.125, 0.150, 0.035, "站内SP/SB广告+Prime Day/黑五大促费比12.5%，平台佣金15%"),
    ("Shopify独立站", "Shopify 独立站 US/CA", 0.180, 0.029, 0.045, "Meta/TikTok/Google引流广告18.0%，支付网关2.9%，高毛利DTC留存"),
    ("北美合作店", "LA-P01 / NY-P01 / SEA-P01", 0.060, 0.000, 0.025, "陈列道具补贴与联合营销费比6.0%，门店买断/寄售结算无平台佣金"),
]

# 附件04-Sheet1: 2025 北美 SAM 竞争格局份额明细（按 3 大品类北美 SAM 盘子，含棉朵2025有效在售实绩比例，其余由长尾Others补齐100%）
# 注意：棉朵2025份额将在程序中依据2025全盘实绩占2025倒推SAM自动精确核算或校验一致，保证100%勾稽！
COMPETITORS_BASE = [
    # 婴儿推车：中度集中 (Named HHI ~ 1580)
    ("婴儿推车", "UPPAbaby (中端Cruz/Minu线)", "头部高端品牌", 0.280, "$399-$699", "北美中产高心智口碑，线下Nordstrom/精品店重仓"),
    ("婴儿推车", "Graco (Modes中端线)", "大众巨头延伸", 0.190, "$159-$349", "国民级性价比渠道之王，Amazon好评基数庞大"),
    ("婴儿推车", "Mockingbird", "DTC新锐标杆", 0.140, "$395-$450", "独立站DTC起家，模块化和颜值社交裂变强"),
    ("婴儿推车", "Doona", "垂直创新大单品", 0.110, "$550(入门特价$449)", "汽车座椅+推车一体专利垄断短途出行"),
    ("婴儿推车", "Nuna (TRVL轻便线)", "高端轻奢品牌", 0.090, "$399-$450", "轻量化单手收车设计，百货与精品店强渗透"),
    ("婴儿推车", "Evenflo (Pivot中端线)", "老牌价值品牌", 0.060, "$179-$329", "旅游系统组合性价比高"),
    # 安全座椅：高度集中 (Named HHI > 2500)
    ("安全座椅", "Graco (Extend2Fit/4Ever)", "绝对领导巨头", 0.400, "$169-$349", "安全座椅销量冠军，全年龄段覆盖+高安全口碑"),
    ("安全座椅", "Chicco (KeyFit/NextFit)", "头部安全品牌", 0.240, "$199-$359", "提篮安装便捷度评分极高，儿科/医院背书强"),
    ("安全座椅", "Britax (Poplar/One4Life)", "技术安全标杆", 0.170, "$249-$399", "ClickTight安装专利+钢骨架防撞口碑"),
    ("安全座椅", "Evenflo (Revolve360)", "旋转创新强敌", 0.090, "$279-$399", "率先普及360度旋转座椅并抢占Amazon高增速段"),
    ("安全座椅", "Nuna (Pipa轻便提篮)", "高端安全品牌", 0.050, "$349-$450", "超轻航天铝材+无阻燃剂环保面料"),
    # 折叠婴儿床：竞争分散 (Named HHI < 1500)
    ("折叠婴儿床", "Graco (Pack 'n Play高配版)", "大众经典巨头", 0.200, "$129-$229", "覆盖广泛但设计偏重偏旧，年轻父母转向轻量化"),
    ("折叠婴儿床", "Guava Family (Lotus)", "便携DTC头部", 0.150, "$249-$299", "航空背包收纳+侧拉链门设计，独立站口碑好"),
    ("折叠婴儿床", "BabyBjörn (Travel Crib)", "北欧极简高端", 0.120, "$299-$349", "极轻6kg一体折叠+OEKO-TEX环保面料"),
    ("折叠婴儿床", "Nuna (Sena Aire)", "奢华便携品牌", 0.100, "$349-$429", "透气网布与快开结构，定价显著高于棉朵"),
    ("折叠婴儿床", "4moms / Newton Baby", "功能创新品牌", 0.080, "$249-$329", "主打水洗透气床垫与一键收合"),
    ("折叠婴儿床", "Chicco (Lullago/Alfa)", "综合母婴品牌", 0.060, "$139-$219", "床边摇篮与旅行床中档竞争者"),
]

# 附件04-Sheet2: 可达份额天花板与五维壁垒评分（6行 = 2国 × 3品类）
COMP_CEILINGS = [
    ("CEIL-01", "US", "婴儿推车", 0.045, 4, 3, 4, 3, "ASTM F833 / JPMA", "$199-$349", "轻量化一键收车+二胎双人高质价比切入"),
    ("CEIL-02", "CA", "婴儿推车", 0.038, 4, 4, 4, 3, "SOR/2016-167双语", "$199-$349", "避震防风雪地套件+Shopify多语种DTC"),
    ("CEIL-03", "US", "安全座椅", 0.025, 5, 5, 4, 4, "FMVSS 213 / 213a", "$119-$269", "CS-360高毛利旋转座椅+视频安装降退货"),
    ("CEIL-04", "CA", "安全座椅", 0.018, 5, 5, 4, 4, "CMVSS 213 / NSM标", "$119-$269", "严守CMVSS 213取证节奏，不盲目铺货"),
    ("CEIL-05", "US", "折叠婴儿床", 0.055, 3, 3, 3, 2, "ASTM F1169 / CPSC", "$169-$249", "护脊床垫组合FC-520+同房床边床FC-580"),
    ("CEIL-06", "CA", "折叠婴儿床", 0.048, 3, 4, 3, 2, "SOR/2016-152双语", "$169-$249", "有机棉环保无毒卖点切入北美中产"),
]

# 附件05: 规则标准 R-01 ~ R-08 & 验收标准 AC-01 ~ AC-08
RULES_STD = [
    ("R-01", "时间基准与多币种口径", "主口径USD + 1.38 CAD换算 + 7.10 CNY折算",
     "基准日2026-01-05；市场规模与SOM统一按不含税终端零售成交额(Retail GMV, USD)核算，同步列示退货后净收入(Net_Rev = GMV*(1-退货率))。所有加元(CAD)销售明细须按 1 USD = 1.38 CAD 即 USD = ROUND(CAD/1.38, 2) 折算，严禁CAD与USD直接相加；人民币参考统一按 CNY = ROUND(USD*7.10, 2) 折算。",
     "禁止混用CAD与USD原币、或按零售含税价/出厂价混算"),
    ("R-02", "2025基线数据清洗与年化", "剔除停采清库 + Q4试运营按0.35年化 + >8%退货预警",
     "1) 标记「已停采清库」SKU（如BB-900）计入2025全盘实绩对账，但2026基线预测配额清零(0)不作外推；2) 2025年运营不满12个月的新合作门店（如SEA-P01 2025-10开业仅Q4），按当期季节权重0.35还原年化基线 = ROUND(实绩USD/0.35, 2)，严禁直接乘4；3) 退货率 > 8.0% 触发质量与说明书专项整改预警。",
     "禁止把清库SKU带入2026增量或将Q4单季简单乘4"),
    ("R-03", "自下而上TAM测算公式", "适龄家庭户数 × 渗透/换新率 × 年购台数 × 价格带占比 × ASP",
     "先按(国家×品类×生命周期客群)计算年需求台数 = ROUND(适龄家庭户数 × 渗透率 × 单户年购台数, 0) 并加总为品类总台数；再乘3个价格带占比得各价格带台数(ROUND取整)，乘对应ASP(USD)并求和得2026年总TAM。",
     "禁止直接拍脑袋引用第三方宏大报告口径而不列底层人群拆分"),
    ("R-04", "SAM三层过滤边界规则", "价格带($120-$450) × 可达渠道占比 × 法规规格适配率",
     "SAM仅保留中高端品质段($120-$450)TAM，并依次乘以棉朵可达渠道(Amazon/Shopify/精品合作店)占比与法规规格适配率（含US FMVSS 213 / ASTM F833 / ASTM F1169及CA CMVSS 213 / SOR合规折损）。严禁将<$120大众白牌或>$450奢华段计入SAM。",
     "禁止把大众商超线下货架或未认证不适配规格纳入SAM"),
    ("R-05", "2026 SOM双重约束裁剪", "SOM = MIN(供需有效计划GMV, SAM × 可达份额上限)",
     "先在(SKU×渠道)层级计算有效窗口需求 = ROUND(无约束需求×上市窗口, 0) 与有效供货上限 = ROUND(最大供货产能×上市窗口, 0)，取MIN得可售台数与渠道供需GMV；再在(国家×品类)层级与竞争可达天花板(SAM×可达SAM份额%)比对取MIN得最终2026 SOM，并自动判定瓶颈类型（供给产能受限 / 合规窗口受限 / 竞争天花板受限 / 需求正常达成）。",
     "禁止忽略大件FBA产能约束、CMVSS 213认证窗口延迟或竞争上限"),
    ("R-06", "市场份额与SOM差距桥接", "2025实绩/有效基线 → 2026 SOM 完整拆解对齐",
     "计算2025历史SAM份额（分母=2025倒推SAM）、2026目标SOM占SAM/TAM份额，并将「2025全盘实绩 → 2026最终SOM」拆解为：停采SKU退出(-)、试运营年化基线调整(+)、老品内生增长(+)、2026新品贡献(+)、合作店与渠道扩充(+)、产能/合规/竞争截断(-)六段桥接，误差必须=0.00。",
     "禁止只给最终增长百分比而无SKU退出与截断扣减桥接"),
    ("R-07", "2025-2028增长预测与敏感性", "CAGR合成公式 + 2026基准前后推 + Bear/Base/Bull三情景",
     "TAM_CAGR_Base = (1+出生率变动)*(1+渗透提升)*(1+ASP升级)-1；SAM_CAGR_Base = (1+TAM_CAGR_Base)*(1+渠道迁移)-1。以2026为自下而上基准年，2025 SAM按 2026_SAM/(1+SAM_CAGR_Base) 倒推，2027-2028按复合增速前推。三情景：Bear(2026 TAM -2.5%/SAM -4.0%/SOM 0.80x)、Base(基准受双重约束)、Bull(2026 TAM +2.0%/SAM +3.5%/SOM 1.20x假设扩产解锁仅受竞争上限约束)。",
     "禁止只拍单一线性增速且不考虑竞争天花板封顶"),
    ("R-08", "竞争集中度HHI与决策输入", "CR3/CR5 + 在榜品牌HHI + 四维品类投入评级",
     "基于附件04各品类SAM品牌份额，计算CR3、CR5与HHI = SUM((在榜品牌份额%)²)，长尾Others(<1%碎片卖家)不作单一体平方计入。<1500竞争分散、1500-2500中度集中、>=2500高度集中。结合SAM规模、SAM CAGR、HHI与瓶颈类型，输出优先扩产/主攻增长/认证解锁与三渠道预算配置建议。",
     "禁止将长尾Others整体平方计入HHI导致伪垄断误判"),
]

ACCEPTANCE_STD = [
    ("AC-01", "底层可复算与公式化", "交付物7个Sheet须使用真实Excel公式(=SUM/=SUMIFS/=ROUND/=MIN/=IF/=SUMPRODUCT)跨表勾稽，附件01~04可独立复算全部数字"),
    ("AC-02", "币种与口径无误", "所有CAD金额按1.38换算USD，主口径全USD且逐表同步ROUND(USD*7.10, 2)输出CNY参考；Retail GMV与Net Revenue严格区隔"),
    ("AC-03", "三层漏斗边界严谨", "TAM(全价位全渠道) → 中高端($120-$450) → SAM(渠道可达×法规适配) → SOM(供需×竞争取MIN)层层可审计"),
    ("AC-04", "异常与数据清洗完整", "显式处理BB-900停采清库、SEA-P01试运营Q4权重0.35年化、CS-200退货9.20%>8%预警及CS-360加区CMVSS 213延迟"),
    ("AC-05", "双重约束与桥接闭环", "准确识别US推车供给产能受限、US安全座椅竞争天花板受限、CA安全座椅合规窗口受限；2025→2026桥接差额=0"),
    ("AC-06", "3年预测与三情景", "输出2025-2028分品类/分国家TAM/SAM/SOM与Bear/Base/Bull敏感性区间，Bull体现产能解锁边界"),
    ("AC-07", "竞争格局与预算输入", "准确计算3品类CR3/CR5/HHI并完成战略分级与Amazon/Shopify/合作店营销投产预算映射"),
    ("AC-08", "场景差异化隔离", "严格聚焦2026北美(US+CA)高端婴童耐用品USD主口径与合作店LA/NY/SEA-P01，不混入中国大陆洗护睡袋CNY口径"),
]


# ============ 2. 自下而上核心计算引擎 ============
# 2.1 TAM & SAM
COHORT_RES = []
CAT_UNITS = defaultdict(int)
for cid, ctry, cat, coh, hh, pen, freq, src, desc in COHORT_INPUTS:
    units = int(Decimal(str(hh * pen * freq)).quantize(Decimal("1"), rounding=ROUND_HALF_UP))
    COHORT_RES.append({
        "id": cid, "country": ctry, "category": cat, "cohort": coh,
        "hh": hh, "pen": pen, "freq": freq, "units": units, "src": src, "desc": desc,
    })
    CAT_UNITS[(ctry, cat)] += units

TIER_RES = []
TAM_SEG = defaultdict(float)
MID_TAM_SEG = defaultdict(float)
BUDGET_TAM_SEG = defaultdict(float)
LUX_TAM_SEG = defaultdict(float)
for pid, ctry, cat, tier, prange, ushare, asp, is_tgt, note in TIER_INPUTS:
    base_u = CAT_UNITS[(ctry, cat)]
    t_units = int(Decimal(str(base_u * ushare)).quantize(Decimal("1"), rounding=ROUND_HALF_UP))
    tam_usd = f2(t_units * asp)
    tam_cny = usd_to_cny(tam_usd)
    TIER_RES.append({
        "id": pid, "country": ctry, "category": cat, "tier": tier, "prange": prange,
        "unit_share": ushare, "units": t_units, "asp_usd": asp,
        "tam_usd": tam_usd, "tam_cny": tam_cny, "is_target": is_tgt, "note": note,
    })
    TAM_SEG[(ctry, cat)] = sum2([TAM_SEG[(ctry, cat)], tam_usd])
    if is_tgt == "是":
        MID_TAM_SEG[(ctry, cat)] = sum2([MID_TAM_SEG[(ctry, cat)], tam_usd])
    elif "大众" in tier:
        BUDGET_TAM_SEG[(ctry, cat)] = sum2([BUDGET_TAM_SEG[(ctry, cat)], tam_usd])
    else:
        LUX_TAM_SEG[(ctry, cat)] = sum2([LUX_TAM_SEG[(ctry, cat)], tam_usd])

SAM_RES = {}
for sid, ctry, cat, ch_reach, comp_rate, reg_note, rationale in SAM_FILTERS:
    tot_tam = TAM_SEG[(ctry, cat)]
    mid_tam = MID_TAM_SEG[(ctry, cat)]
    sam_usd = f2(Decimal(str(mid_tam)) * Decimal(str(ch_reach)) * Decimal(str(comp_rate)))
    sam_cny = usd_to_cny(sam_usd)
    SAM_RES[(ctry, cat)] = {
        "sam_id": sid, "country": ctry, "category": cat,
        "tot_units": CAT_UNITS[(ctry, cat)],
        "tot_tam_usd": tot_tam, "tot_tam_cny": usd_to_cny(tot_tam),
        "budget_tam_usd": BUDGET_TAM_SEG[(ctry, cat)],
        "mid_tam_usd": mid_tam,
        "lux_tam_usd": LUX_TAM_SEG[(ctry, cat)],
        "mid_share_of_tam": d4(mid_tam / tot_tam),
        "ch_reach": ch_reach, "comp_rate": comp_rate,
        "sam_usd": sam_usd, "sam_cny": sam_cny,
        "sam_of_tam": d4(sam_usd / tot_tam),
        "sam_of_mid": d4(sam_usd / mid_tam),
        "reg_note": reg_note, "rationale": rationale,
    }

# 2.2 2025 历史销售清洗与年化
SALES_2025_RES = []
for row in RAW_SALES_2025:
    rid, ctry, ch, chg, sku, sname, cat, st, ccy, up_orig, u_sold, ret_u, op_m, swt, note = row
    gmv_orig = f2(up_orig * u_sold)
    gmv_usd = gmv_orig if ccy == "USD" else cad_to_usd(gmv_orig)
    gmv_cny = usd_to_cny(gmv_usd)
    ret_rate = d4(ret_u / u_sold)
    ret_warn = "预警(>8%)" if ret_rate > RETURN_WARN_TH else "正常"
    net_rev_usd = f2(Decimal(str(gmv_usd)) * (Decimal("1") - Decimal(str(ret_u)) / Decimal(str(u_sold))))
    if st == "已停采清库":
        active_ann_usd = 0.0
        clean_tag = "剔除停采清库"
    elif swt < 1.0:
        active_ann_usd = f2(Decimal(str(gmv_usd)) / Decimal(str(swt)))
        clean_tag = f"Q4试运营年化(/{swt})"
    else:
        active_ann_usd = gmv_usd
        clean_tag = "常规在售保留"
    SALES_2025_RES.append({
        "rec_id": rid, "country": ctry, "channel": ch, "ch_group": chg,
        "sku": sku, "sku_name": sname, "category": cat, "status": st,
        "orig_ccy": ccy, "unit_price_orig": up_orig, "units_sold": u_sold,
        "gmv_orig": gmv_orig, "gmv_usd": gmv_usd, "gmv_cny": gmv_cny,
        "return_units": ret_u, "return_rate": ret_rate, "ret_warn": ret_warn,
        "net_rev_usd": net_rev_usd, "op_months": op_m, "season_wt": swt,
        "active_ann_usd": active_ann_usd, "clean_tag": clean_tag, "note": note,
    })

# 2.3 2026 SKU × 渠道底层规划（产能与上市窗口约束）
PLAN_2026_RES = []
for row in PLAN_2026:
    pid, ctry, ch, chg, sku, sname, cat, is_new, p_usd, lmon, wr, udem, scap, eret, gm, note = row
    eff_dem_u = int(Decimal(str(udem * wr)).quantize(Decimal("1"), rounding=ROUND_HALF_UP))
    eff_cap_u = int(Decimal(str(scap * wr)).quantize(Decimal("1"), rounding=ROUND_HALF_UP))
    sell_u = min(eff_dem_u, eff_cap_u)
    unconstr_full_gmv = f2(udem * p_usd)
    win_loss_u = udem - eff_dem_u
    win_loss_gmv = f2(win_loss_u * p_usd)
    cap_loss_u = eff_dem_u - sell_u
    cap_loss_gmv = f2(cap_loss_u * p_usd)
    plan_gmv_usd = f2(sell_u * p_usd)
    plan_gmv_cny = usd_to_cny(plan_gmv_usd)
    net_rev_usd = f2(Decimal(str(plan_gmv_usd)) * (Decimal("1") - Decimal(str(eret))))
    gp_usd = f2(Decimal(str(net_rev_usd)) * Decimal(str(gm)))
    PLAN_2026_RES.append({
        "plan_id": pid, "country": ctry, "channel": ch, "ch_group": chg,
        "sku": sku, "sku_name": sname, "category": cat, "is_new": is_new,
        "price_usd": p_usd, "launch_mon": lmon, "win_ratio": wr,
        "unconstr_units": udem, "supply_cap_units": scap,
        "eff_dem_units": eff_dem_u, "eff_cap_units": eff_cap_u, "sell_units": sell_u,
        "unconstr_full_gmv": unconstr_full_gmv, "win_loss_gmv": win_loss_gmv,
        "cap_loss_gmv": cap_loss_gmv, "plan_gmv_usd": plan_gmv_usd, "plan_gmv_cny": plan_gmv_cny,
        "est_ret_rate": eret, "net_rev_usd": net_rev_usd, "gm_rate": gm, "gp_usd": gp_usd, "note": note,
    })

# 2.4 Growth Drivers (附件03) & 2025-2028 Forecast Base
GD_RES = {}
for gd_id, ctry, cat, br, pen, asp_u, ch_s, sh_step, note in GROWTH_DRIVERS:
    tam_cagr = (1.0 + br) * (1.0 + pen) * (1.0 + asp_u) - 1.0
    sam_cagr = (1.0 + tam_cagr) * (1.0 + ch_s) - 1.0
    sam_2026 = SAM_RES[(ctry, cat)]["sam_usd"]
    tam_2026 = SAM_RES[(ctry, cat)]["tot_tam_usd"]
    tam_2025 = f2(Decimal(str(tam_2026)) / Decimal(str(1.0 + tam_cagr)))
    sam_2025 = f2(Decimal(str(sam_2026)) / Decimal(str(1.0 + sam_cagr)))
    tam_2027 = f2(Decimal(str(tam_2026)) * Decimal(str(1.0 + tam_cagr)))
    sam_2027 = f2(Decimal(str(sam_2026)) * Decimal(str(1.0 + sam_cagr)))
    tam_2028 = f2(Decimal(str(tam_2026)) * Decimal(str((1.0 + tam_cagr) ** 2)))
    sam_2028 = f2(Decimal(str(sam_2027)) * Decimal(str(1.0 + sam_cagr)))
    GD_RES[(ctry, cat)] = {
        "gd_id": gd_id, "country": ctry, "category": cat,
        "birth_rate": br, "pen_shift": pen, "asp_upgrade": asp_u, "ch_shift": ch_s,
        "sh_step": sh_step,
        "tam_cagr_raw": tam_cagr, "sam_cagr_raw": sam_cagr,
        "tam_cagr": d4(tam_cagr), "sam_cagr": d4(sam_cagr),
        "tam_2025": tam_2025, "tam_2026": tam_2026, "tam_2027": tam_2027, "tam_2028": tam_2028,
        "sam_2025": sam_2025, "sam_2026": sam_2026, "sam_2027": sam_2027, "sam_2028": sam_2028,
        "note": note,
    }

# 2.5 国家 × 品类 SOM 裁决与瓶颈识别
CEIL_MAP = {(c[1], c[2]): c for c in COMP_CEILINGS}
SOM_SEG = []
for ctry in COUNTRIES:
    for cat in CATEGORIES:
        s25_rows = [r for r in SALES_2025_RES if r["country"] == ctry and r["category"] == cat]
        p26_rows = [r for r in PLAN_2026_RES if r["country"] == ctry and r["category"] == cat]

        act25_all = sum2(r["gmv_usd"] for r in s25_rows)
        act25_discont = sum2(r["gmv_usd"] for r in s25_rows if r["status"] == "已停采清库")
        act25_active_raw = sum2(r["gmv_usd"] for r in s25_rows if r["status"] != "已停采清库")
        act25_ann_active = sum2(r["active_ann_usd"] for r in s25_rows)
        sea_ann_uplift = f2(act25_ann_active - act25_active_raw)

        plan26_gmv = sum2(r["plan_gmv_usd"] for r in p26_rows)
        unconstr_full = sum2(r["unconstr_full_gmv"] for r in p26_rows)
        win_loss = sum2(r["win_loss_gmv"] for r in p26_rows)
        cap_loss = sum2(r["cap_loss_gmv"] for r in p26_rows)

        sam26 = SAM_RES[(ctry, cat)]["sam_usd"]
        tam26 = SAM_RES[(ctry, cat)]["tot_tam_usd"]
        sam25 = GD_RES[(ctry, cat)]["sam_2025"]
        ceil_pct = CEIL_MAP[(ctry, cat)][3]
        comp_cap_usd = f2(Decimal(str(sam26)) * Decimal(str(ceil_pct)))

        som26_usd = min(plan26_gmv, comp_cap_usd)
        comp_loss = f2(plan26_gmv - som26_usd)
        som26_cny = usd_to_cny(som26_usd)

        # 主导瓶颈判定
        if comp_loss > 0:
            bottleneck = "竞争天花板受限"
        elif ctry == "CA" and cat == "安全座椅" and win_loss > 0:
            bottleneck = "合规窗口受限(CMVSS213)"
        elif cap_loss > 0:
            bottleneck = "供给产能受限(FBA/头程)"
        else:
            bottleneck = "需求正常达成"

        # 净收入与毛利折算（若存在竞争天花板裁剪，按最终SOM/供需计划比例同步折算）
        scale = Decimal(str(som26_usd)) / Decimal(str(plan26_gmv)) if plan26_gmv else Decimal("1")
        net_rev26 = f2(Decimal(str(sum2(r["net_rev_usd"] for r in p26_rows))) * scale)
        gp26 = f2(Decimal(str(sum2(r["gp_usd"] for r in p26_rows))) * scale)

        # 增长桥接要素（用于 Sheet 5 核对）
        old_sku_plan = sum2(r["plan_gmv_usd"] for r in p26_rows if r["is_new"] == "存量老品")
        new_sku_plan = sum2(r["plan_gmv_usd"] for r in p26_rows if r["is_new"] == "2026新品")
        old_organic_net = f2(old_sku_plan - act25_ann_active)

        SOM_SEG.append({
            "country": ctry, "category": cat,
            "act25_all_usd": act25_all, "act25_discont_usd": act25_discont,
            "act25_active_raw_usd": act25_active_raw, "sea_ann_uplift_usd": sea_ann_uplift,
            "act25_ann_active_usd": act25_ann_active,
            "share25_sam": d4(act25_all / sam25),
            "unconstr_full_usd": unconstr_full, "win_loss_usd": win_loss, "cap_loss_usd": cap_loss,
            "plan26_gmv_usd": plan26_gmv,
            "sam26_usd": sam26, "tam26_usd": tam26,
            "ceil_pct": ceil_pct, "comp_cap_usd": comp_cap_usd,
            "comp_loss_usd": comp_loss, "som26_usd": som26_usd, "som26_cny": som26_cny,
            "net_rev26_usd": net_rev26, "gp26_usd": gp26,
            "share26_sam": d4(som26_usd / sam26), "share26_tam": d4(som26_usd / tam26),
            "gap_vs_25all_usd": f2(som26_usd - act25_all),
            "gap_vs_25ann_usd": f2(som26_usd - act25_ann_active),
            "yoy_vs_25all": d4((som26_usd - act25_all) / act25_all),
            "old_organic_net_usd": old_organic_net, "new_sku_plan_usd": new_sku_plan,
            "bottleneck": bottleneck,
        })

SOM_MAP = {(x["country"], x["category"]): x for x in SOM_SEG}

# 2.6 分品类 2025 竞品格局 & HHI
COMP_ANAL = {}
for cat in CATEGORIES:
    sam25_cat = sum2(GD_RES[(ctry, cat)]["sam_2025"] for ctry in COUNTRIES)
    act25_cat = sum2(SOM_MAP[(ctry, cat)]["act25_all_usd"] for ctry in COUNTRIES)
    cotton_sh25 = d4(act25_cat / sam25_cat)

    c_rows = [c for c in COMPETITORS_BASE if c[0] == cat]
    named_shares = [c[3] for c in c_rows] + [cotton_sh25]
    sorted_named = sorted(named_shares, reverse=True)
    cr3 = d4(sum(sorted_named[:3]))
    cr5 = d4(sum(sorted_named[:5]))
    hhi = f2(sum((s * 100.0) ** 2 for s in named_shares))
    others_sh = d4(1.0 - sum(named_shares))
    if hhi >= 2500:
        conc_grade = "高度集中(>=2500)"
    elif hhi >= 1500:
        conc_grade = "中度集中(1500-2500)"
    else:
        conc_grade = "竞争分散(<1500)"

    COMP_ANAL[cat] = {
        "sam25_usd": sam25_cat, "cotton_25_usd": act25_cat,
        "cotton_sh25": cotton_sh25, "others_sh25": others_sh,
        "cr3": cr3, "cr5": cr5, "hhi": hhi, "conc_grade": conc_grade,
        "rows": c_rows,
    }

# 2.7 2026-2028 三情景预测（Bear / Base / Bull）
FORECAST_SCEN = []
for sc_name, t_shk, s_shk, som_m, tc_d, sc_d, unlock, desc in SCENARIOS:
    for ctry in COUNTRIES:
        for cat in CATEGORIES:
            gd = GD_RES[(ctry, cat)]
            sm = SOM_MAP[(ctry, cat)]
            ceil_p = sm["ceil_pct"]

            tam26 = f2(Decimal(str(gd["tam_2026"])) * Decimal(str(1.0 + t_shk)))
            sam26 = f2(Decimal(str(gd["sam_2026"])) * Decimal(str(1.0 + s_shk)))
            tc = gd["tam_cagr_raw"] + tc_d
            sc = gd["sam_cagr_raw"] + sc_d
            tam27 = f2(Decimal(str(tam26)) * Decimal(str(1.0 + tc)))
            sam27 = f2(Decimal(str(sam26)) * Decimal(str(1.0 + sc)))
            tam28 = f2(Decimal(str(tam26)) * Decimal(str((1.0 + tc) ** 2)))
            sam28 = f2(Decimal(str(sam27)) * Decimal(str(1.0 + sc)))

            # 2026 SOM：Base取双重约束结果；Bear为0.80x；Bull在解锁产能/取证后按1.20x并受各自SAM竞争上限约束
            base_anchor = sm["plan26_gmv_usd"] if unlock == "是" else sm["som26_usd"]
            if unlock == "是":
                # Bull假设解锁US推车产能及CA认证窗口，以未截断需求基准×1.05或1.20x对比竞争上限
                raw_som26 = f2(Decimal(str(sm["som26_usd"])) * Decimal(str(som_m)))
            else:
                raw_som26 = f2(Decimal(str(sm["som26_usd"])) * Decimal(str(som_m)))
            som26 = min(raw_som26, f2(Decimal(str(sam26)) * Decimal(str(ceil_p))))

            # 2027/2028 SOM：在当年竞争上限内按 (SAM_CAGR + Share_Expansion * som_m) 递推
            step_rate = sc + gd["sh_step"] * som_m
            som27 = min(f2(Decimal(str(som26)) * Decimal(str(1.0 + step_rate))), f2(Decimal(str(sam27)) * Decimal(str(ceil_p))))
            som28 = min(f2(Decimal(str(som27)) * Decimal(str(1.0 + step_rate))), f2(Decimal(str(sam28)) * Decimal(str(ceil_p))))

            FORECAST_SCEN.append({
                "scenario": sc_name, "country": ctry, "category": cat,
                "tam_cagr": d4(tc), "sam_cagr": d4(sc),
                "tam26": tam26, "tam27": tam27, "tam28": tam28,
                "sam26": sam26, "sam27": sam27, "sam28": sam28,
                "som26": som26, "som27": som27, "som28": som28,
                "som26_cny": usd_to_cny(som26), "som28_cny": usd_to_cny(som28),
            })


# ============ 3. 生成 5 份原始输入附件 ============
def write_att01():
    wb = openpyxl.Workbook()
    ws1 = wb.active
    ws1.title = "适龄家庭与购买频次"
    write_title(ws1, "棉朵BloomBaby · 2026北美(US+CA)高端婴童耐用品适龄家庭与频次参数", 8)
    put_table(ws1, 3,
              ["客群ID", "国家", "细分品类", "生命周期客群", "2026适龄家庭户数", "年度渗透/换新率", "单户年购台数", "数据来源", "口径说明"],
              [[c["id"], c["country"], c["category"], c["cohort"], c["hh"], c["pen"], c["freq"], c["src"], c["desc"]] for c in COHORT_RES],
              fmts={5: "#,##0", 6: "0.0%", 7: "0.0"},
              widths=[10, 8, 12, 24, 18, 16, 14, 30, 38])

    ws2 = wb.create_sheet("价格带分布与ASP")
    write_title(ws2, "2026北美分国家×品类价格带台数占比与平均客单价(ASP, USD)", 9)
    put_table(ws2, 3,
              ["参数ID", "国家", "细分品类", "价格带", "价格区间", "台数占比", "平均客单价ASP(USD)", "棉朵目标价位带", "定价带说明"],
              [[t["id"], t["country"], t["category"], t["tier"], t["prange"], t["unit_share"], t["asp_usd"], t["is_target"], t["note"]] for t in TIER_RES],
              fmts={6: "0.0%", 7: "#,##0.00"},
              widths=[10, 8, 12, 18, 14, 11, 18, 14, 40])

    ws3 = wb.create_sheet("SAM边界过滤参数")
    write_title(ws3, "SAM可服务市场边界过滤参数（渠道可达率 × 法规规格适配率）", 8)
    put_table(ws3, 3,
              ["边界ID", "国家", "细分品类", "棉朵目标价位带", "可达渠道(电商+合作店)占比", "法规规格适配率", "核心合规标准", "过滤逻辑说明"],
              [[s[0], s[1], s[2], "中高端($120-$450)", s[3], s[4], s[5], s[6]] for s in SAM_FILTERS],
              fmts={5: "0.0%", 6: "0.0%"},
              widths=[10, 8, 12, 18, 22, 15, 32, 48])

    wb.save(os.path.join(ATT, "附件01_北美人口需求与TAM底层参数表.xlsx"))


def write_att02():
    wb = openpyxl.Workbook()
    ws1 = wb.active
    ws1.title = "2025历史销售明细"
    write_title(ws1, f"棉朵BloomBaby · 2025北美历史分SKU渠道销售台账（含USD/CAD原币，锚定1 USD={FX_USD_CAD} CAD）", 15)
    put_table(ws1, 3,
              ["流水ID", "国家", "渠道名称", "渠道组", "SKU编码", "商品名称", "细分品类", "2025状态",
               "结算原币", "原币成交单价", "销量(台)", "原币成交GMV", "退货台数", "2025运营月数", "当期季节权重", "业务备注"],
              [[r["rec_id"], r["country"], r["channel"], r["ch_group"], r["sku"], r["sku_name"], r["category"], r["status"],
                r["orig_ccy"], r["unit_price_orig"], r["units_sold"], r["gmv_orig"], r["return_units"], r["op_months"], r["season_wt"], r["note"]]
               for r in SALES_2025_RES],
              fmts={10: "#,##0.00", 11: "#,##0", 12: "#,##0.00", 13: "#,##0", 15: "0.00"},
              widths=[9, 7, 22, 14, 11, 20, 12, 13, 10, 13, 10, 14, 10, 13, 13, 38])

    ws2 = wb.create_sheet("2026规划与产能上限")
    write_title(ws2, "2026分SKU分渠道销售规划、上市窗口与供应链产能上限（USD主口径）", 15)
    put_table(ws2, 3,
              ["规划ID", "国家", "渠道名称", "渠道组", "SKU编码", "商品名称", "细分品类", "SKU属性",
               "2026零售价(USD)", "上市月份", "上市可用窗口占比", "2026无约束需求(台)", "供应链最大产能(台)", "预估退货率", "毛利率目标", "规划约束说明"],
              [[r["plan_id"], r["country"], r["channel"], r["ch_group"], r["sku"], r["sku_name"], r["category"], r["is_new"],
                r["price_usd"], r["launch_mon"], r["win_ratio"], r["unconstr_units"], r["supply_cap_units"], r["est_ret_rate"], r["gm_rate"], r["note"]]
               for r in PLAN_2026_RES],
              fmts={9: "#,##0.00", 11: "0.00", 12: "#,##0", 13: "#,##0", 14: "0.0%", 15: "0.0%"},
              widths=[9, 7, 22, 14, 12, 22, 12, 11, 15, 10, 16, 18, 18, 12, 12, 38])

    ws3 = wb.create_sheet("合作店与季节系数")
    write_title(ws3, "北美合作门店台账（LA-P01 / NY-P01 / SEA-P01）与季度季节性权重", 7)
    r_end = put_table(ws3, 3,
                      ["门店ID", "国家", "合作门店名称", "开业月份", "2025运营月数", "2025当期季节权重", "陈列品类范围", "2026合作规划"],
                      PARTNER_STORES,
                      fmts={6: "0.00"},
                      widths=[12, 8, 30, 11, 14, 18, 36, 40])
    ws3.cell(row=r_end + 2, column=1, value="北美婴童耐用品标准季度季节性分布（用于不满12个月试运营渠道年化还原）").font = SECT_FONT
    put_table(ws3, r_end + 3,
              ["季度", "季节权重", "主要大促/消费节点说明"],
              [["Q1 (1-3月)", 0.20, "新年返工与春季出行备货"],
               ["Q2 (4-6月)", 0.25, "春季出游+母亲节/年中促销"],
               ["Q3 (7-9月)", 0.20, "夏季暑期出行与返校季"],
               ["Q4 (10-12月)", 0.35, "黑五(11-28~12-02)+圣诞大促(12-15~25)旺季"]],
              fmts={2: "0.00"})

    wb.save(os.path.join(ATT, "附件02_棉朵北美历史销售与渠道产能台账.xlsx"))


def write_att03():
    wb = openpyxl.Workbook()
    ws1 = wb.active
    ws1.title = "品类增长驱动因子"
    write_title(ws1, "2025-2028 北美高端婴童耐用品复合增长驱动因子（用于TAM/SAM复合增速测算）", 9)
    put_table(ws1, 3,
              ["因子ID", "国家", "细分品类", "出生率变动", "渗透率提升", "ASP高端升级", "SAM渠道迁移加速", "棉朵年度份额扩张步长", "驱动逻辑说明"],
              [[r[0], r[1], r[2], r[3], r[4], r[5], r[6], r[7], r[8]] for r in GROWTH_DRIVERS],
              fmts={4: "0.0%", 5: "0.0%", 6: "0.0%", 7: "0.0%", 8: "0.0%"},
              widths=[10, 8, 12, 12, 12, 13, 18, 20, 48])

    ws2 = wb.create_sheet("三情景敏感性参数")
    write_title(ws2, "Bear / Base / Bull 三情景敏感性调整系数", 8)
    put_table(ws2, 3,
              ["情景名称", "2026 TAM冲击", "2026 SAM冲击", "SOM乘数", "2027-28 TAM增速偏移", "2027-28 SAM增速偏移", "是否解锁瓶颈", "情景假设说明"],
              SCENARIOS,
              fmts={2: "0.0%", 3: "0.0%", 4: "0.00", 5: "0.0%", 6: "0.0%"},
              widths=[18, 14, 14, 11, 20, 20, 14, 52])

    ws3 = wb.create_sheet("渠道营销与费率参数")
    write_title(ws3, "2026 分渠道营销预算费率与平台佣金参数（投入决策输入）", 6)
    put_table(ws3, 3,
              ["渠道组", "包含子渠道", "营销投流预算占GMV比", "平台交易佣金率", "物流履约杂费附加率", "渠道费率说明"],
              CHANNEL_BUDGET_PARAMS,
              fmts={3: "0.0%", 4: "0.0%", 5: "0.0%"},
              widths=[16, 28, 22, 16, 20, 46])

    wb.save(os.path.join(ATT, "附件03_市场增长驱动与敏感性预测参数.xlsx"))


def write_att04():
    wb = openpyxl.Workbook()
    ws1 = wb.active
    ws1.title = "竞品SAM份额明细"
    write_title(ws1, "2025 北美SAM中高端市场主要竞品份额结构（含棉朵BloomBaby在榜基线）", 6)
    rows1 = []
    for cat in CATEGORIES:
        ca = COMP_ANAL[cat]
        for _, bname, tier, sh, pr, adv in ca["rows"]:
            rows1.append([cat, bname, tier, sh, pr, adv])
        rows1.append([cat, "棉朵BloomBaby(2025基线)", "出海新锐品牌", ca["cotton_sh25"], "$119-$289", "轻量化耐用品+DTC与精品门店双轮驱动"])
        rows1.append([cat, "长尾中小/白牌合计(Others)", "分散长尾(不计入HHI单方)", ca["others_sh25"], "$120-$200", "几十个小品牌分散占据，单体份额均<1%"])
    put_table(ws1, 3,
              ["细分品类", "品牌名称", "竞争梯队", "2025 SAM份额", "主流价位带", "核心竞争力与渠道特征"],
              rows1, fmts={4: "0.00%"},
              widths=[12, 28, 22, 14, 18, 44])

    ws2 = wb.create_sheet("可达份额上限与壁垒")
    write_title(ws2, "分国家×品类可达SAM份额天花板与五维进入壁垒评分（1-5分）", 11)
    put_table(ws2, 3,
              ["壁垒ID", "国家", "细分品类", "可达SAM份额上限", "心智壁垒", "认证合规壁垒", "退货逆向壁垒", "专利渠道壁垒", "核心合规门禁", "棉朵锚定价格带", "破局切入点"],
              COMP_CEILINGS,
              fmts={4: "0.0%"},
              widths=[10, 8, 12, 16, 10, 13, 13, 13, 22, 14, 38])

    wb.save(os.path.join(ATT, "附件04_北美竞争格局与壁垒对标表.xlsx"))


def write_att05():
    wb = openpyxl.Workbook()
    ws1 = wb.active
    ws1.title = "测算口径与规则标准"
    write_title(ws1, f"棉朵BloomBaby · 2026北美市场规模测算口径与规则标准（基准{ASOF}，汇率USD/CNY={FX_USD_CNY}）", 5)
    put_table(ws1, 3,
              ["规则编号", "规则模块", "核心参数/阈值", "权威计算公式与执行逻辑", "严禁红线"],
              RULES_STD, widths=[10, 22, 30, 62, 34])

    ws2 = wb.create_sheet("交付验收标准AC")
    write_title(ws2, "交付物《北美高端婴童耐用品市场规模与TAM_SAM_SOM测算报告.xlsx》验收标准", 3)
    put_table(ws2, 3,
              ["标准ID", "核验维度", "达标判定依据"],
              ACCEPTANCE_STD, widths=[10, 22, 74])

    wb.save(os.path.join(ATT, "附件05_测算口径与规则标准.xlsx"))


# ============ 4. 生成含真实 Excel 公式的多 Sheet 交付工作簿 ============
def build_deliverable():
    wb = openpyxl.Workbook()

    # 先创建全部 7 个 Sheet 对象以便跨表公式准确引用
    ws_exec = wb.active
    ws_exec.title = "执行摘要与核心指标"
    ws_tam = wb.create_sheet("TAM自下而上测算")
    ws_sam = wb.create_sheet("SAM边界界定与分层")
    ws_som = wb.create_sheet("SOM测算与2025基线清洗")
    ws_gap = wb.create_sheet("市场份额与差距桥接")
    ws_fc = wb.create_sheet("2025-2028增长预测与敏感性")
    ws_comp = wb.create_sheet("竞争格局与投入决策建议")

    # ------------------------------------------------------------
    # Sheet 2: TAM自下而上测算
    # ------------------------------------------------------------
    write_title(ws_tam, f"2026 北美(US+CA)高端婴童耐用品自下而上 TAM 测算模型（USD主口径 / 7.10 CNY参考）", 10)
    put_note(ws_tam, 2, "依据 R-03：先按适龄家庭户数×渗透/换新率×单户年购台数汇总品类总台数，再按3个价格带占比×ASP加总总TAM。", 10)

    # Table 2A: 适龄家庭与年需求量计算 (start_row=4 -> header=4, data=5..16, total=17)
    ws_tam.cell(row=3, column=1, value="表2A：2026 分国家×品类×生命周期客群年需求台数测算").font = SECT_FONT
    hdr_2a = ["客群ID", "国家", "细分品类", "生命周期客群", "适龄家庭户数", "渗透/换新率", "单户年购台数", "年需求台数(公式)", "国家×品类标签", "数据来源"]
    r_2a_start = 5
    rows_2a = []
    for idx, c in enumerate(COHORT_RES):
        rr = r_2a_start + idx
        rows_2a.append([
            c["id"], c["country"], c["category"], c["cohort"], c["hh"], c["pen"], c["freq"],
            f"=ROUND(E{rr}*F{rr}*G{rr},0)",
            f'=B{rr}&"-"&C{rr}',
            c["src"],
        ])
    r_2a_end = r_2a_start + len(COHORT_RES) - 1  # 16
    rows_2a.append([
        "TOTAL", "北美全区", "全品类", "12客群合计",
        f"=SUM(E{r_2a_start}:E{r_2a_end})", "", "",
        f"=SUM(H{r_2a_start}:H{r_2a_end})", "ALL", "汇总校验"
    ])
    end_2a = put_table(ws_tam, 4, hdr_2a, rows_2a,
                       fmts={5: "#,##0", 6: "0.0%", 7: "0.0", 8: "#,##0"},
                       widths=[10, 9, 12, 22, 16, 13, 13, 18, 16, 28], bold_last=True)

    # Table 2B: 分价格带 TAM 测算 (18行)
    r_2b_title = end_2a + 2
    ws_tam.cell(row=r_2b_title, column=1, value="表2B：2026 分价格带 TAM 明细（含中高端目标带标识）").font = SECT_FONT
    r_2b_hdr = r_2b_title + 1
    r_2b_start = r_2b_hdr + 1
    hdr_2b = ["参数ID", "国家", "细分品类", "价格带", "棉朵目标带", "品类总台数(引用2A)", "价格带占比", "分价格带台数", "ASP(USD)", "TAM_USD", "TAM_CNY(7.10)"]
    rows_2b = []
    for idx, t in enumerate(TIER_RES):
        rr = r_2b_start + idx
        rows_2b.append([
            t["id"], t["country"], t["category"], t["tier"], t["is_target"],
            f"=SUMIFS($H${r_2a_start}:$H${r_2a_end},$B${r_2a_start}:$B${r_2a_end},B{rr},$C${r_2a_start}:$C${r_2a_end},C{rr})",
            t["unit_share"],
            f"=ROUND(F{rr}*G{rr},0)",
            t["asp_usd"],
            f"=ROUND(H{rr}*I{rr},2)",
            f"=ROUND(J{rr}*7.10,2)",
        ])
    r_2b_end = r_2b_start + len(TIER_RES) - 1
    rows_2b.append([
        "TOTAL", "北美全区", "全品类", "全价格带合计", "全量",
        "", "", f"=SUM(H{r_2b_start}:H{r_2b_end})", "",
        f"=SUM(J{r_2b_start}:J{r_2b_end})", f"=SUM(K{r_2b_start}:K{r_2b_end})"
    ])
    end_2b = put_table(ws_tam, r_2b_hdr, hdr_2b, rows_2b,
                       fmts={6: "#,##0", 7: "0.0%", 8: "#,##0", 9: "#,##0.00", 10: "#,##0.00", 11: "#,##0.00"},
                       bold_last=True)

    # Table 2C: 国家 × 品类 TAM 汇总矩阵（6行 + 合计）
    r_2c_title = end_2b + 2
    ws_tam.cell(row=r_2c_title, column=1, value="表2C：2026 分国家×品类 TAM 汇总与价位带拆分").font = SECT_FONT
    r_2c_hdr = r_2c_title + 1
    r_2c_start = r_2c_hdr + 1
    hdr_2c = ["国家", "细分品类", "年需求总台数", "总TAM(USD)", "总TAM(CNY)", "中高端TAM($120-$450)", "大众平价(<$120)", "奢华高端(>$450)", "中高端占TAM比", "综合加权ASP(USD)"]
    rows_2c = []
    seg_order = [(ctry, cat) for ctry in COUNTRIES for cat in CATEGORIES]
    for idx, (ctry, cat) in enumerate(seg_order):
        rr = r_2c_start + idx
        rows_2c.append([
            ctry, cat,
            f"=SUMIFS($H${r_2a_start}:$H${r_2a_end},$B${r_2a_start}:$B${r_2a_end},A{rr},$C${r_2a_start}:$C${r_2a_end},B{rr})",
            f"=SUMIFS($J${r_2b_start}:$J${r_2b_end},$B${r_2b_start}:$B${r_2b_end},A{rr},$C${r_2b_start}:$C${r_2b_end},B{rr})",
            f"=ROUND(D{rr}*7.10,2)",
            f'=SUMIFS($J${r_2b_start}:$J${r_2b_end},$B${r_2b_start}:$B${r_2b_end},A{rr},$C${r_2b_start}:$C${r_2b_end},B{rr},$E${r_2b_start}:$E${r_2b_end},"是")',
            f'=SUMIFS($J${r_2b_start}:$J${r_2b_end},$B${r_2b_start}:$B${r_2b_end},A{rr},$C${r_2b_start}:$C${r_2b_end},B{rr},$D${r_2b_start}:$D${r_2b_end},"大众平价(<$120)")',
            f'=SUMIFS($J${r_2b_start}:$J${r_2b_end},$B${r_2b_start}:$B${r_2b_end},A{rr},$C${r_2b_start}:$C${r_2b_end},B{rr},$D${r_2b_start}:$D${r_2b_end},"奢华高端(>$450)")',
            f"=F{rr}/D{rr}",
            f"=ROUND(D{rr}/C{rr},2)",
        ])
    r_2c_end = r_2c_start + len(seg_order) - 1
    rows_2c.append([
        "ALL", "北美全品类合计",
        f"=SUM(C{r_2c_start}:C{r_2c_end})", f"=SUM(D{r_2c_start}:D{r_2c_end})", f"=SUM(E{r_2c_start}:E{r_2c_end})",
        f"=SUM(F{r_2c_start}:F{r_2c_end})", f"=SUM(G{r_2c_start}:G{r_2c_end})", f"=SUM(H{r_2c_start}:H{r_2c_end})",
        f"=F{r_2c_end+1}/D{r_2c_end+1}", f"=ROUND(D{r_2c_end+1}/C{r_2c_end+1},2)"
    ])
    end_2c = put_table(ws_tam, r_2c_hdr, hdr_2c, rows_2c,
                       fmts={3: "#,##0", 4: "#,##0.00", 5: "#,##0.00", 6: "#,##0.00", 7: "#,##0.00", 8: "#,##0.00", 9: "0.0%", 10: "#,##0.00"},
                       widths=[10, 14, 15, 18, 18, 20, 18, 18, 14, 16], bold_last=True)

    # ------------------------------------------------------------
    # Sheet 3: SAM边界界定与分层
    # ------------------------------------------------------------
    write_title(ws_sam, "2026 TAM → 中高端目标价位带 → SAM 可服务市场三层漏斗界定（R-04）", 12)
    put_note(ws_sam, 2, "漏斗规则：SAM = 中高端($120-$450)TAM × 棉朵可达渠道占比(Amazon/Shopify/精品合作店) × 法规规格适配率(ASTM/FMVSS/CMVSS/SOR)。", 12)
    hdr_sam = ["边界ID", "国家", "细分品类", "2026总TAM(USD)", "中高端TAM(USD)", "价位带留存率", "可达渠道占比", "法规规格适配率", "2026 SAM(USD)", "2026 SAM(CNY)", "SAM占总TAM比", "剔除规模(TAM-SAM)"]
    r_sam_start = 4
    rows_sam = []
    for idx, sf in enumerate(SAM_FILTERS):
        rr = r_sam_start + idx
        r2c_row = r_2c_start + idx  # 与表2C顺序一致
        rows_sam.append([
            sf[0], sf[1], sf[2],
            f"='TAM自下而上测算'!D{r2c_row}",
            f"='TAM自下而上测算'!F{r2c_row}",
            f"=E{rr}/D{rr}",
            sf[3], sf[4],
            f"=ROUND(E{rr}*G{rr}*H{rr},2)",
            f"=ROUND(I{rr}*7.10,2)",
            f"=I{rr}/D{rr}",
            f"=D{rr}-I{rr}",
        ])
    r_sam_end = r_sam_start + len(SAM_FILTERS) - 1  # 9
    r_sam_tot = r_sam_end + 1  # 10
    rows_sam.append([
        "TOTAL", "北美全区", "全品类合计",
        f"=SUM(D{r_sam_start}:D{r_sam_end})", f"=SUM(E{r_sam_start}:E{r_sam_end})", f"=E{r_sam_tot}/D{r_sam_tot}",
        f"=I{r_sam_tot}/E{r_sam_tot}", "",
        f"=SUM(I{r_sam_start}:I{r_sam_end})", f"=SUM(J{r_sam_start}:J{r_sam_end})",
        f"=I{r_sam_tot}/D{r_sam_tot}", f"=D{r_sam_tot}-I{r_sam_tot}"
    ])
    end_sam = put_table(ws_sam, 3, hdr_sam, rows_sam,
                        fmts={4: "#,##0.00", 5: "#,##0.00", 6: "0.0%", 7: "0.0%", 8: "0.0%", 9: "#,##0.00", 10: "#,##0.00", 11: "0.0%", 12: "#,##0.00"},
                        widths=[9, 8, 12, 18, 18, 13, 13, 14, 18, 18, 13, 18], bold_last=True)

    # 表3B: 按国家 & 按品类汇总 SAM
    r_3b_title = end_sam + 2
    ws_sam.cell(row=r_3b_title, column=1, value="表3B：分品类与分国家 TAM / SAM 汇总对比").font = SECT_FONT
    r_3b_hdr = r_3b_title + 1
    r_3b_start = r_3b_hdr + 1
    rows_3b = []
    for idx, cat in enumerate(CATEGORIES):
        rr = r_3b_start + idx
        rows_3b.append([
            "按品类", cat,
            f"=SUMIFS($D${r_sam_start}:$D${r_sam_end},$C${r_sam_start}:$C${r_sam_end},B{rr})",
            f"=SUMIFS($E${r_sam_start}:$E${r_sam_end},$C${r_sam_start}:$C${r_sam_end},B{rr})",
            f"=SUMIFS($I${r_sam_start}:$I${r_sam_end},$C${r_sam_start}:$C${r_sam_end},B{rr})",
            f"=ROUND(E{rr}*7.10,2)",
            f"=E{rr}/$I${r_sam_tot}",
        ])
    for idx, ctry in enumerate(COUNTRIES):
        rr = r_3b_start + len(CATEGORIES) + idx
        rows_3b.append([
            "按国家", ctry,
            f"=SUMIFS($D${r_sam_start}:$D${r_sam_end},$B${r_sam_start}:$B${r_sam_end},B{rr})",
            f"=SUMIFS($E${r_sam_start}:$E${r_sam_end},$B${r_sam_start}:$B${r_sam_end},B{rr})",
            f"=SUMIFS($I${r_sam_start}:$I${r_sam_end},$B${r_sam_start}:$B${r_sam_end},B{rr})",
            f"=ROUND(E{rr}*7.10,2)",
            f"=E{rr}/$I${r_sam_tot}",
        ])
    put_table(ws_sam, r_3b_hdr,
              ["维度", "分组名称", "2026 TAM(USD)", "中高端TAM(USD)", "2026 SAM(USD)", "2026 SAM(CNY)", "占总SAM比例"],
              rows_3b,
              fmts={3: "#,##0.00", 4: "#,##0.00", 5: "#,##0.00", 6: "#,##0.00", 7: "0.0%"})

    # ------------------------------------------------------------
    # Sheet 4: SOM测算与2025基线清洗
    # ------------------------------------------------------------
    write_title(ws_som, "2025棉朵历史销售清洗年化、2026分SKU渠道测算与双重约束 SOM 裁决（R-01 / R-02 / R-05）", 16)
    put_note(ws_som, 2, "清洗口径：CAD按1.38折USD；BB-900已停采清库计入2025实绩但2026基线归零；SEA-P01按Q4权重0.35年化；CS-200退货率9.20%>8%预警。", 16)

    # Table 4A: 2025 清洗表 (32 rows)
    ws_som.cell(row=3, column=1, value="表4A：2025 分SKU分渠道历史销售明细清洗与年化还原（32条）").font = SECT_FONT
    hdr_4a = ["流水ID", "国家", "渠道名称", "渠道组", "SKU", "品类", "2025状态", "原币", "原币GMV", "折算GMV(USD)", "GMV(CNY)", "退货台数", "退货率", "退货预警", "季节权重", "2026有效年化基线(USD)"]
    r_4a_start = 5
    rows_4a = []
    for idx, r in enumerate(SALES_2025_RES):
        rr = r_4a_start + idx
        rows_4a.append([
            r["rec_id"], r["country"], r["channel"], r["ch_group"], r["sku"], r["category"], r["status"],
            r["orig_ccy"], r["gmv_orig"],
            f'=IF(H{rr}="CAD",ROUND(I{rr}/1.38,2),I{rr})',
            f"=ROUND(J{rr}*7.10,2)",
            r["return_units"],
            r["return_rate"],
            f'=IF(M{rr}>0.08,"预警(>8%)","正常")',
            r["season_wt"],
            f'=IF(G{rr}="已停采清库",0,ROUND(J{rr}/O{rr},2))',
        ])
    r_4a_end = r_4a_start + len(SALES_2025_RES) - 1  # 36
    r_4a_tot = r_4a_end + 1  # 37
    rows_4a.append([
        "TOTAL", "北美", "全渠道", "ALL", "7款SKU", "全品类", "含停采清库", "USD", "",
        f"=SUM(J{r_4a_start}:J{r_4a_end})", f"=SUM(K{r_4a_start}:K{r_4a_end})",
        f"=SUM(L{r_4a_start}:L{r_4a_end})", "", "", "",
        f"=SUM(P{r_4a_start}:P{r_4a_end})",
    ])
    end_4a = put_table(ws_som, 4, hdr_4a, rows_4a,
                       fmts={9: "#,##0.00", 10: "#,##0.00", 11: "#,##0.00", 12: "#,##0", 13: "0.0%", 15: "0.00", 16: "#,##0.00"},
                       widths=[9, 6, 19, 13, 10, 11, 12, 7, 13, 14, 14, 9, 9, 12, 9, 20], bold_last=True)

    # Table 4B: 2026 SKU×渠道供需与窗口测算 (50 rows)
    r_4b_title = end_4a + 2
    ws_som.cell(row=r_4b_title, column=1, value="表4B：2026 分SKU分渠道上市窗口与供给产能裁剪测算（50条）").font = SECT_FONT
    r_4b_hdr = r_4b_title + 1
    r_4b_start = r_4b_hdr + 1
    hdr_4b = ["规划ID", "国家", "渠道名称", "渠道组", "SKU", "品类", "SKU属性", "2026价(USD)", "上市窗口",
              "无约束需求(台)", "供货上限(台)", "有效窗口需求", "有效供货上限", "可售台数(MIN)", "供需计划GMV(USD)", "产能截断损失(USD)", "预估退货率", "计划净收入(USD)"]
    rows_4b = []
    for idx, r in enumerate(PLAN_2026_RES):
        rr = r_4b_start + idx
        rows_4b.append([
            r["plan_id"], r["country"], r["channel"], r["ch_group"], r["sku"], r["category"], r["is_new"],
            r["price_usd"], r["win_ratio"], r["unconstr_units"], r["supply_cap_units"],
            f"=ROUND(J{rr}*I{rr},0)",
            f"=ROUND(K{rr}*I{rr},0)",
            f"=MIN(L{rr},M{rr})",
            f"=ROUND(N{rr}*H{rr},2)",
            f"=ROUND((L{rr}-N{rr})*H{rr},2)",
            r["est_ret_rate"],
            f"=ROUND(O{rr}*(1-Q{rr}),2)",
        ])
    r_4b_end = r_4b_start + len(PLAN_2026_RES) - 1
    r_4b_tot = r_4b_end + 1
    rows_4b.append([
        "TOTAL", "北美", "全渠道", "ALL", "9款在售/新品", "全品类", "汇总", "", "",
        f"=SUM(J{r_4b_start}:J{r_4b_end})", f"=SUM(K{r_4b_start}:K{r_4b_end})",
        f"=SUM(L{r_4b_start}:L{r_4b_end})", f"=SUM(M{r_4b_start}:M{r_4b_end})",
        f"=SUM(N{r_4b_start}:N{r_4b_end})", f"=SUM(O{r_4b_start}:O{r_4b_end})",
        f"=SUM(P{r_4b_start}:P{r_4b_end})", "", f"=SUM(R{r_4b_start}:R{r_4b_end})",
    ])
    end_4b = put_table(ws_som, r_4b_hdr, hdr_4b, rows_4b,
                       fmts={8: "#,##0.00", 9: "0.00", 10: "#,##0", 11: "#,##0", 12: "#,##0", 13: "#,##0",
                             14: "#,##0", 15: "#,##0.00", 16: "#,##0.00", 17: "0.0%", 18: "#,##0.00"},
                       bold_last=True)

    # Table 4C: 国家 × 品类 SOM 最终裁决表 (6行 + 合计)
    r_4c_title = end_4b + 2
    ws_som.cell(row=r_4c_title, column=1, value="表4C：2026 分国家×品类 SOM 双重约束最终裁决与瓶颈识别").font = SECT_FONT
    r_4c_hdr = r_4c_title + 1
    r_4c_start = r_4c_hdr + 1
    hdr_4c = ["国家", "细分品类", "2025全盘实绩(USD)", "2025有效年化基线(USD)", "2026供需计划GMV(USD)",
              "2026 SAM(USD)", "可达份额上限", "竞争上限GMV(USD)", "最终2026 SOM(USD)", "最终2026 SOM(CNY)",
              "占SAM份额", "占TAM份额", "产能截断损失", "竞争裁剪损失", "主导瓶颈判定"]
    rows_4c = []
    for idx, sm in enumerate(SOM_SEG):
        rr = r_4c_start + idx
        sam_row = r_sam_start + idx
        tam_row = r_2c_start + idx
        rows_4c.append([
            sm["country"], sm["category"],
            f"=SUMIFS($J${r_4a_start}:$J${r_4a_end},$B${r_4a_start}:$B${r_4a_end},A{rr},$F${r_4a_start}:$F${r_4a_end},B{rr})",
            f"=SUMIFS($P${r_4a_start}:$P${r_4a_end},$B${r_4a_start}:$B${r_4a_end},A{rr},$F${r_4a_start}:$F${r_4a_end},B{rr})",
            f"=SUMIFS($O${r_4b_start}:$O${r_4b_end},$B${r_4b_start}:$B${r_4b_end},A{rr},$F${r_4b_start}:$F${r_4b_end},B{rr})",
            f"='SAM边界界定与分层'!I{sam_row}",
            sm["ceil_pct"],
            f"=ROUND(F{rr}*G{rr},2)",
            f"=MIN(E{rr},H{rr})",
            f"=ROUND(I{rr}*7.10,2)",
            f"=I{rr}/F{rr}",
            f"=I{rr}/'TAM自下而上测算'!D{tam_row}",
            f"=SUMIFS($P${r_4b_start}:$P${r_4b_end},$B${r_4b_start}:$B${r_4b_end},A{rr},$F${r_4b_start}:$F${r_4b_end},B{rr})",
            f"=E{rr}-I{rr}",
            f'=IF(N{rr}>0,"竞争天花板受限",IF(AND(A{rr}="CA",B{rr}="安全座椅"),"合规窗口受限(CMVSS213)",IF(M{rr}>0,"供给产能受限(FBA/头程)","需求正常达成")))',
        ])
    r_4c_end = r_4c_start + len(SOM_SEG) - 1
    r_4c_tot = r_4c_end + 1
    rows_4c.append([
        "ALL", "北美全品类合计",
        f"=SUM(C{r_4c_start}:C{r_4c_end})", f"=SUM(D{r_4c_start}:D{r_4c_end})", f"=SUM(E{r_4c_start}:E{r_4c_end})",
        f"=SUM(F{r_4c_start}:F{r_4c_end})", f"=H{r_4c_tot}/F{r_4c_tot}", f"=SUM(H{r_4c_start}:H{r_4c_end})",
        f"=SUM(I{r_4c_start}:I{r_4c_end})", f"=SUM(J{r_4c_start}:J{r_4c_end})",
        f"=I{r_4c_tot}/F{r_4c_tot}", f"=I{r_4c_tot}/'TAM自下而上测算'!D{r_2c_end+1}",
        f"=SUM(M{r_4c_start}:M{r_4c_end})", f"=SUM(N{r_4c_start}:N{r_4c_end})", "三大约束并存"
    ])
    end_4c = put_table(ws_som, r_4c_hdr, hdr_4c, rows_4c,
                       fmts={3: "#,##0.00", 4: "#,##0.00", 5: "#,##0.00", 6: "#,##0.00", 7: "0.0%", 8: "#,##0.00",
                             9: "#,##0.00", 10: "#,##0.00", 11: "0.00%", 12: "0.00%", 13: "#,##0.00", 14: "#,##0.00"},
                       bold_last=True)

    # ------------------------------------------------------------
    # Sheet 5: 市场份额与差距桥接
    # ------------------------------------------------------------
    write_title(ws_gap, "2025→2026 市场份额跃迁、SOM增长桥接拆解与分渠道矩阵（R-06）", 12)
    put_note(ws_gap, 2, "桥接等式：2025全盘实绩 - 停采清库退出 + 试运营年化补齐 + 存量老品净增(含产能截断后) + 2026新品贡献 - 竞争上限裁剪 = 2026最终SOM（差额=0.00）。", 12)

    ws_gap.cell(row=3, column=1, value="表5A：2025→2026 分国家×品类 SOM 增长桥接与份额对比").font = SECT_FONT
    hdr_5a = ["国家", "细分品类", "2025全盘实绩", "(-)停采BB-900退出", "(+)SEA-P01年化调整", "2025有效年化基线",
              "(+)存量老品净增", "(+)2026新品贡献", "(-)竞争上限裁剪", "2026最终SOM(USD)", "相对2025实绩增幅", "桥接核对差额"]
    r_5a_start = 5
    rows_5a = []
    for idx, sm in enumerate(SOM_SEG):
        rr = r_5a_start + idx
        r4c_row = r_4c_start + idx
        rows_5a.append([
            sm["country"], sm["category"],
            f"='SOM测算与2025基线清洗'!C{r4c_row}",
            f'=-SUMIFS(\'SOM测算与2025基线清洗\'!$J${r_4a_start}:$J${r_4a_end},\'SOM测算与2025基线清洗\'!$B${r_4a_start}:$B${r_4a_end},A{rr},\'SOM测算与2025基线清洗\'!$F${r_4a_start}:$F${r_4a_end},B{rr},\'SOM测算与2025基线清洗\'!$G${r_4a_start}:$G${r_4a_end},"已停采清库")',
            f"=F{rr}-C{rr}-D{rr}",
            f"='SOM测算与2025基线清洗'!D{r4c_row}",
            f'=SUMIFS(\'SOM测算与2025基线清洗\'!$O${r_4b_start}:$O${r_4b_end},\'SOM测算与2025基线清洗\'!$B${r_4b_start}:$B${r_4b_end},A{rr},\'SOM测算与2025基线清洗\'!$F${r_4b_start}:$F${r_4b_end},B{rr},\'SOM测算与2025基线清洗\'!$G${r_4b_start}:$G${r_4b_end},"存量老品")-F{rr}',
            f'=SUMIFS(\'SOM测算与2025基线清洗\'!$O${r_4b_start}:$O${r_4b_end},\'SOM测算与2025基线清洗\'!$B${r_4b_start}:$B${r_4b_end},A{rr},\'SOM测算与2025基线清洗\'!$F${r_4b_start}:$F${r_4b_end},B{rr},\'SOM测算与2025基线清洗\'!$G${r_4b_start}:$G${r_4b_end},"2026新品")',
            f"=-'SOM测算与2025基线清洗'!N{r4c_row}",
            f"='SOM测算与2025基线清洗'!I{r4c_row}",
            f"=(J{rr}-C{rr})/C{rr}",
            f"=ROUND((C{rr}+D{rr}+E{rr}+G{rr}+H{rr}+I{rr})-J{rr},2)",
        ])
    r_5a_end = r_5a_start + len(SOM_SEG) - 1
    r_5a_tot = r_5a_end + 1
    rows_5a.append([
        "ALL", "全品类合计",
        f"=SUM(C{r_5a_start}:C{r_5a_end})", f"=SUM(D{r_5a_start}:D{r_5a_end})", f"=SUM(E{r_5a_start}:E{r_5a_end})",
        f"=SUM(F{r_5a_start}:F{r_5a_end})", f"=SUM(G{r_5a_start}:G{r_5a_end})", f"=SUM(H{r_5a_start}:H{r_5a_end})",
        f"=SUM(I{r_5a_start}:I{r_5a_end})", f"=SUM(J{r_5a_start}:J{r_5a_end})",
        f"=(J{r_5a_tot}-C{r_5a_tot})/C{r_5a_tot}", f"=SUM(L{r_5a_start}:L{r_5a_end})"
    ])
    end_5a = put_table(ws_gap, 4, hdr_5a, rows_5a,
                       fmts={3: "#,##0.00", 4: "#,##0.00", 5: "#,##0.00", 6: "#,##0.00", 7: "#,##0.00",
                             8: "#,##0.00", 9: "#,##0.00", 10: "#,##0.00", 11: "0.0%", 12: "0.00"},
                       widths=[8, 12, 15, 16, 16, 16, 15, 15, 15, 16, 15, 13], bold_last=True)

    # 表5B: 7细分渠道与3大渠道组汇总矩阵
    r_5b_title = end_5a + 2
    ws_gap.cell(row=r_5b_title, column=1, value="表5B：2025 vs 2026 分渠道供需计划、净收入与退货口径汇总（7渠道）").font = SECT_FONT
    r_5b_hdr = r_5b_title + 1
    r_5b_start = r_5b_hdr + 1
    CHANNELS_ALL = [
        ("US", "Amazon US", "Amazon"),
        ("CA", "Amazon CA", "Amazon"),
        ("US", "Shopify 独立站-US", "Shopify独立站"),
        ("CA", "Shopify 独立站-CA", "Shopify独立站"),
        ("US", "北美合作店-LA-P01", "北美合作店"),
        ("US", "北美合作店-NY-P01", "北美合作店"),
        ("US", "北美合作店-SEA-P01", "北美合作店"),
    ]
    rows_5b = []
    for idx, (ctry, ch, chg) in enumerate(CHANNELS_ALL):
        rr = r_5b_start + idx
        rows_5b.append([
            ctry, ch, chg,
            f"=SUMIFS('SOM测算与2025基线清洗'!$J${r_4a_start}:$J${r_4a_end},'SOM测算与2025基线清洗'!$C${r_4a_start}:$C${r_4a_end},B{rr})",
            f"=SUMIFS('SOM测算与2025基线清洗'!$P${r_4a_start}:$P${r_4a_end},'SOM测算与2025基线清洗'!$C${r_4a_start}:$C${r_4a_end},B{rr})",
            f"=SUMIFS('SOM测算与2025基线清洗'!$O${r_4b_start}:$O${r_4b_end},'SOM测算与2025基线清洗'!$C${r_4b_start}:$C${r_4b_end},B{rr})",
            f"=SUMIFS('SOM测算与2025基线清洗'!$R${r_4b_start}:$R${r_4b_end},'SOM测算与2025基线清洗'!$C${r_4b_start}:$C${r_4b_end},B{rr})",
            f"=1-G{rr}/F{rr}",
            f"=(F{rr}-D{rr})/D{rr}",
            f"=F{rr}/F${r_5b_start+len(CHANNELS_ALL)}",
        ])
    r_5b_end = r_5b_start + len(CHANNELS_ALL) - 1
    r_5b_tot = r_5b_end + 1
    rows_5b.append([
        "ALL", "全渠道合计(供需裁剪后口径)", "ALL",
        f"=SUM(D{r_5b_start}:D{r_5b_end})", f"=SUM(E{r_5b_start}:E{r_5b_end})",
        f"=SUM(F{r_5b_start}:F{r_5b_end})", f"=SUM(G{r_5b_start}:G{r_5b_end})",
        f"=1-G{r_5b_tot}/F{r_5b_tot}", f"=(F{r_5b_tot}-D{r_5b_tot})/D{r_5b_tot}", 1.0
    ])
    end_5b = put_table(ws_gap, r_5b_hdr,
                       ["国家", "渠道名称", "渠道组", "2025全盘实绩(USD)", "2025年化基线(USD)", "2026供需计划GMV(USD)", "2026计划净收入(USD)", "加权预估退货率", "名义YoY增幅", "供需盘占比"],
                       rows_5b,
                       fmts={4: "#,##0.00", 5: "#,##0.00", 6: "#,##0.00", 7: "#,##0.00", 8: "0.0%", 9: "0.0%", 10: "0.0%"},
                       bold_last=True)
    put_note(ws_gap, end_5b + 1, f"口径衔接注：全渠道供需计划GMV合计=F{r_5b_tot}，再扣减表5A US安全座椅竞争天花板裁剪额(-I{r_5a_tot})，即严格等于2026最终约束后SOM=J{r_5a_tot}。", 10)

    # ------------------------------------------------------------
    # Sheet 6: 2025-2028增长预测与敏感性
    # ------------------------------------------------------------
    write_title(ws_fc, "2025-2028 北美市场复合增长预测与 Bear / Base / Bull 三情景敏感性分析（R-07）", 12)
    put_note(ws_fc, 2, "CAGR公式：TAM_CAGR=(1+出生)*(1+渗透)*(1+ASP)-1；SAM_CAGR=(1+TAM_CAGR)*(1+渠道迁移)-1；2025按Base倒推，2027-28前推，Bull解锁产能瓶颈。", 12)

    ws_fc.cell(row=3, column=1, value="表6A：2025-2028 分国家×品类 TAM & SAM 基准预测（USD）").font = SECT_FONT
    hdr_6a = ["国家", "细分品类", "出生率变动", "渗透提升", "ASP升级", "渠道迁移", "TAM_CAGR", "SAM_CAGR",
              "2025 SAM(倒推)", "2026 SAM(基准)", "2027 SAM(预测)", "2028 SAM(预测)"]
    r_6a_start = 5
    rows_6a = []
    for idx, (ctry, cat) in enumerate(seg_order):
        rr = r_6a_start + idx
        gd = GD_RES[(ctry, cat)]
        sam_row = r_sam_start + idx
        rows_6a.append([
            ctry, cat, gd["birth_rate"], gd["pen_shift"], gd["asp_upgrade"], gd["ch_shift"],
            f"=(1+C{rr})*(1+D{rr})*(1+E{rr})-1",
            f"=(1+G{rr})*(1+F{rr})-1",
            f"=ROUND(J{rr}/(1+H{rr}),2)",
            f"='SAM边界界定与分层'!I{sam_row}",
            f"=ROUND(J{rr}*(1+H{rr}),2)",
            f"=ROUND(K{rr}*(1+H{rr}),2)",
        ])
    r_6a_end = r_6a_start + len(seg_order) - 1
    r_6a_tot = r_6a_end + 1
    rows_6a.append([
        "ALL", "北美SAM总盘", "", "", "", "", "",
        f"=(L{r_6a_tot}/J{r_6a_tot})^(1/2)-1",
        f"=SUM(I{r_6a_start}:I{r_6a_end})", f"=SUM(J{r_6a_start}:J{r_6a_end})",
        f"=SUM(K{r_6a_start}:K{r_6a_end})", f"=SUM(L{r_6a_start}:L{r_6a_end})"
    ])
    end_6a = put_table(ws_fc, 4, hdr_6a, rows_6a,
                       fmts={3: "0.0%", 4: "0.0%", 5: "0.0%", 6: "0.0%", 7: "0.00%", 8: "0.00%",
                             9: "#,##0.00", 10: "#,##0.00", 11: "#,##0.00", 12: "#,##0.00"},
                       widths=[8, 12, 11, 10, 10, 10, 11, 11, 17, 17, 17, 17], bold_last=True)

    # 表6B: Bear / Base / Bull 三情景汇总 (18明细行 + 3情景总计)
    r_6b_title = end_6a + 2
    ws_fc.cell(row=r_6b_title, column=1, value="表6B：Bear / Base / Bull 三情景 2026-2028 TAM / SAM / SOM 敏感性矩阵（USD）").font = SECT_FONT
    r_6b_hdr = r_6b_title + 1
    r_6b_start = r_6b_hdr + 1
    hdr_6b = ["情景", "国家", "细分品类", "SAM_CAGR", "2026 TAM(USD)", "2026 SAM(USD)", "2026 SOM(USD)",
              "2027 SAM(USD)", "2027 SOM(USD)", "2028 TAM(USD)", "2028 SAM(USD)", "2028 SOM(USD)", "2028 SOM(CNY)"]
    rows_6b = []
    scen_map_param = {s[0]: s for s in SCENARIOS}
    for idx, frow in enumerate(FORECAST_SCEN):
        rr = r_6b_start + idx
        sc_p = scen_map_param[frow["scenario"]]
        seg_idx = seg_order.index((frow["country"], frow["category"]))
        r2c_row = r_2c_start + seg_idx
        r6a_row = r_6a_start + seg_idx
        r4c_row = r_4c_start + seg_idx
        gd = GD_RES[(frow["country"], frow["category"])]
        t_shk, s_shk, som_m, tc_d, sc_d = sc_p[1], sc_p[2], sc_p[3], sc_p[4], sc_p[5]
        rows_6b.append([
            frow["scenario"], frow["country"], frow["category"],
            f"=H{r6a_row}+({sc_d})",
            f"=ROUND('TAM自下而上测算'!D{r2c_row}*(1+({t_shk})),2)",
            f"=ROUND(J{r6a_row}*(1+({s_shk})),2)",
            f"=MIN(ROUND('SOM测算与2025基线清洗'!I{r4c_row}*{som_m},2),ROUND(F{rr}*'SOM测算与2025基线清洗'!G{r4c_row},2))",
            f"=ROUND(F{rr}*(1+D{rr}),2)",
            f"=MIN(ROUND(G{rr}*(1+D{rr}+{gd['sh_step']}*{som_m}),2),ROUND(H{rr}*'SOM测算与2025基线清洗'!G{r4c_row},2))",
            f"=ROUND(E{rr}*(1+G{r6a_row}+({tc_d}))^2,2)",
            f"=ROUND(H{rr}*(1+D{rr}),2)",
            f"=MIN(ROUND(I{rr}*(1+D{rr}+{gd['sh_step']}*{som_m}),2),ROUND(K{rr}*'SOM测算与2025基线清洗'!G{r4c_row},2))",
            f"=ROUND(L{rr}*7.10,2)",
        ])
    r_6b_end = r_6b_start + len(FORECAST_SCEN) - 1
    end_6b = put_table(ws_fc, r_6b_hdr, hdr_6b, rows_6b,
                       fmts={4: "0.00%", 5: "#,##0.00", 6: "#,##0.00", 7: "#,##0.00", 8: "#,##0.00",
                             9: "#,##0.00", 10: "#,##0.00", 11: "#,##0.00", 12: "#,##0.00", 13: "#,##0.00"})

    # 表6C: 三情景总盘汇总对比
    r_6c_title = end_6b + 2
    ws_fc.cell(row=r_6c_title, column=1, value="表6C：北美全区三情景(Bear/Base/Bull)总盘对比汇总").font = SECT_FONT
    r_6c_hdr = r_6c_title + 1
    r_6c_start = r_6c_hdr + 1
    rows_6c = []
    for idx, sc_p in enumerate(SCENARIOS):
        rr = r_6c_start + idx
        sc_name = sc_p[0]
        rows_6c.append([
            sc_name,
            f"=SUMIFS($E${r_6b_start}:$E${r_6b_end},$A${r_6b_start}:$A${r_6b_end},A{rr})",
            f"=SUMIFS($F${r_6b_start}:$F${r_6b_end},$A${r_6b_start}:$A${r_6b_end},A{rr})",
            f"=SUMIFS($G${r_6b_start}:$G${r_6b_end},$A${r_6b_start}:$A${r_6b_end},A{rr})",
            f"=ROUND(D{rr}*7.10,2)",
            f"=SUMIFS($J${r_6b_start}:$J${r_6b_end},$A${r_6b_start}:$A${r_6b_end},A{rr})",
            f"=SUMIFS($K${r_6b_start}:$K${r_6b_end},$A${r_6b_start}:$A${r_6b_end},A{rr})",
            f"=SUMIFS($L${r_6b_start}:$L${r_6b_end},$A${r_6b_start}:$A${r_6b_end},A{rr})",
            f"=ROUND(H{rr}*7.10,2)",
            f"=H{rr}/G{rr}",
        ])
    put_table(ws_fc, r_6c_hdr,
              ["情景", "2026 TAM(USD)", "2026 SAM(USD)", "2026 SOM(USD)", "2026 SOM(CNY)",
               "2028 TAM(USD)", "2028 SAM(USD)", "2028 SOM(USD)", "2028 SOM(CNY)", "2028可达SAM份额"],
              rows_6c,
              fmts={2: "#,##0.00", 3: "#,##0.00", 4: "#,##0.00", 5: "#,##0.00",
                    6: "#,##0.00", 7: "#,##0.00", 8: "#,##0.00", 9: "#,##0.00", 10: "0.00%"})

    # ------------------------------------------------------------
    # Sheet 7: 竞争格局与投入决策建议
    # ------------------------------------------------------------
    write_title(ws_comp, "北美三大耐用品品类竞争集中度(CR3/CR5/HHI)与 2026 战略资源投入建议（R-08）", 10)
    put_note(ws_comp, 2, "HHI公式：对在榜头部品牌与棉朵份额(%)求平方和(长尾Others不按单一垄断个体平方)；<1500竞争分散、1500-2500中度集中、>=2500高度集中。", 10)

    # 表7A: 2025 竞品在榜明细 + HHI 计算区块
    ws_comp.cell(row=3, column=1, value="表7A：2025 分品类在榜竞品SAM份额结构与长尾分布").font = SECT_FONT
    r_7a_hdr = 4
    r_7a_start = 5
    rows_7a = []
    cat_row_ranges = {}
    cur_r = r_7a_start
    for cat in CATEGORIES:
        ca = COMP_ANAL[cat]
        c_start = cur_r
        for _, bname, tier, sh, pr, adv in ca["rows"]:
            rows_7a.append([cat, bname, tier, sh, "在榜", f"=ROUND(D{cur_r}*100,2)^2", pr, adv])
            cur_r += 1
        # 棉朵在榜行（动态引用 2025 实绩 / 2025 倒推SAM）
        rows_7a.append([
            cat, "棉朵BloomBaby(2025基线)", "出海新锐品牌",
            f"=SUMIFS('SOM测算与2025基线清洗'!$C${r_4c_start}:$C${r_4c_end},'SOM测算与2025基线清洗'!$B${r_4c_start}:$B${r_4c_end},A{cur_r})/SUMIFS('2025-2028增长预测与敏感性'!$I${r_6a_start}:$I${r_6a_end},'2025-2028增长预测与敏感性'!$B${r_6a_start}:$B${r_6a_end},A{cur_r})",
            "在榜", f"=ROUND(D{cur_r}*100,2)^2", "$119-$289", "轻量化+高质价比+DTC独立站与合作店"
        ])
        named_end = cur_r
        cur_r += 1
        # 长尾 Others 行（不计入 HHI 单方平方）
        rows_7a.append([
            cat, "长尾中小/白牌合计(Others)", "分散长尾",
            f"=1-SUM(D{c_start}:D{named_end})",
            "长尾剔除", 0, "$120-$200", "几十个小品牌分散，各<1%"
        ])
        cat_row_ranges[cat] = (c_start, named_end, cur_r)
        cur_r += 1

    end_7a = put_table(ws_comp, r_7a_hdr,
                       ["细分品类", "品牌名称", "梯队定位", "2025 SAM份额", "HHI纳入标志", "份额平方贡献", "主流价位带", "核心特征"],
                       rows_7a, fmts={4: "0.00%", 6: "#,##0.0"},
                       widths=[12, 26, 18, 13, 12, 14, 16, 40])

    # 表7B: 品类集中度指标与战略决策矩阵
    r_7b_title = end_7a + 2
    ws_comp.cell(row=r_7b_title, column=1, value="表7B：三大耐用品品类集中度(CR3/CR5/HHI)、瓶颈与 2026 战略投入优先级").font = SECT_FONT
    r_7b_hdr = r_7b_title + 1
    r_7b_start = r_7b_hdr + 1
    rows_7b = []
    strat_recs = {
        "折叠婴儿床": ("P0 主攻扩张引擎", "竞争分散+SAM增速最高(+11.8%)，加码独立站与FC-580新品放量"),
        "婴儿推车": ("P1 扩产解绑优先", "US供给产能受限卡住$1.83M需求，优先扩容美西大件FBA/海外仓柜量"),
        "安全座椅": ("P2 控价精耕+合规解锁", "高度集中(HHI>2500)+CA CMVSS213受限，控制US价格战并加速CA认证+降退货"),
    }
    for idx, cat in enumerate(CATEGORIES):
        rr = r_7b_start + idx
        c_start, named_end, _ = cat_row_ranges[cat]
        s_tag, s_act = strat_recs[cat]
        rows_7b.append([
            cat,
            f"=SUMIFS('SAM边界界定与分层'!$I${r_sam_start}:$I${r_sam_end},'SAM边界界定与分层'!$C${r_sam_start}:$C${r_sam_end},A{rr})",
            f"=SUMIFS('SOM测算与2025基线清洗'!$I${r_4c_start}:$I${r_4c_end},'SOM测算与2025基线清洗'!$B${r_4c_start}:$B${r_4c_end},A{rr})",
            f"=C{rr}/B{rr}",
            f"=LARGE(D{c_start}:D{named_end},1)+LARGE(D{c_start}:D{named_end},2)+LARGE(D{c_start}:D{named_end},3)",
            f"=LARGE(D{c_start}:D{named_end},1)+LARGE(D{c_start}:D{named_end},2)+LARGE(D{c_start}:D{named_end},3)+LARGE(D{c_start}:D{named_end},4)+LARGE(D{c_start}:D{named_end},5)",
            f"=SUM(F{c_start}:F{named_end})",
            f'=IF(G{rr}>=2500,"高度集中(>=2500)",IF(G{rr}>=1500,"中度集中(1500-2500)","竞争分散(<1500)"))',
            s_tag, s_act,
        ])
    end_7b = put_table(ws_comp, r_7b_hdr,
                       ["细分品类", "2026 SAM(USD)", "2026 SOM(USD)", "2026 SAM份额", "CR3", "CR5", "HHI指数", "集中度分型", "战略投入评级", "2026核心投入动作"],
                       rows_7b,
                       fmts={2: "#,##0.00", 3: "#,##0.00", 4: "0.00%", 5: "0.0%", 6: "0.0%", 7: "#,##0.0"},
                       widths=[12, 18, 16, 13, 10, 10, 11, 20, 18, 46])

    # 表7C: 分渠道组 2026 营销/佣金预算与投入决策参考
    r_7c_title = end_7b + 2
    ws_comp.cell(row=r_7c_title, column=1, value="表7C：2026 三大渠道组营销与平台费用预算测算（基于表5B供需计划GMV口径，含CNY参考）").font = SECT_FONT
    r_7c_hdr = r_7c_title + 1
    r_7c_start = r_7c_hdr + 1
    rows_7c = []
    for idx, (chg, sub_ch, mkt_r, comm_r, log_r, m_note) in enumerate(CHANNEL_BUDGET_PARAMS):
        rr = r_7c_start + idx
        rows_7c.append([
            chg, sub_ch,
            f"=SUMIFS('市场份额与差距桥接'!$F${r_5b_start}:$F${r_5b_end},'市场份额与差距桥接'!$C${r_5b_start}:$C${r_5b_end},A{rr})",
            mkt_r,
            f"=ROUND(C{rr}*D{rr},2)",
            comm_r,
            f"=ROUND(C{rr}*F{rr},2)",
            f"=E{rr}+G{rr}",
            f"=ROUND(H{rr}*7.10,2)",
            m_note,
        ])
    r_7c_end = r_7c_start + len(CHANNEL_BUDGET_PARAMS) - 1
    rows_7c.append([
        "ALL", "全渠道合计(供需基准)",
        f"=SUM(C{r_7c_start}:C{r_7c_end})", "",
        f"=SUM(E{r_7c_start}:E{r_7c_end})", "",
        f"=SUM(G{r_7c_start}:G{r_7c_end})",
        f"=SUM(H{r_7c_start}:H{r_7c_end})", f"=SUM(I{r_7c_start}:I{r_7c_end})",
        "营销与佣金合计预算（注：US安全座椅受竞争上限裁剪后应优先压降Amazon冗余竞价广告）"
    ])
    put_table(ws_comp, r_7c_hdr,
              ["渠道组", "子渠道", "2026供需计划GMV(USD)", "营销费率", "营销预算(USD)", "平台佣金率", "佣金预算(USD)", "营销+佣金合计(USD)", "合计(CNY)", "投入配置要点"],
              rows_7c,
              fmts={3: "#,##0.00", 4: "0.0%", 5: "#,##0.00", 6: "0.0%", 7: "#,##0.00", 8: "#,##0.00", 9: "#,##0.00"},
              bold_last=True)

    # ------------------------------------------------------------
    # Sheet 1: 执行摘要与核心指标（全动态公式引用 Sheet 2~7）
    # ------------------------------------------------------------
    write_title(ws_exec, f"棉朵BloomBaby · 2026北美高端婴童耐用品市场规模与TAM/SAM/SOM执行摘要（基准{ASOF}）", 4)
    put_note(ws_exec, 2, f"主货币USD（精确至$0.01）；加元换算1 USD = {FX_USD_CAD} CAD；人民币参考 CNY = ROUND(USD*{FX_USD_CNY}, 2)。全表关键数值均由公式联动下游明细表。", 4)

    r_sam_tot_row = r_sam_tot
    r_tam_tot_row = r_2c_end + 1
    r_4a_tot_row = r_4a_tot
    r_4b_tot_row = r_4b_tot
    r_4c_tot_row = r_4c_tot
    r_5a_tot_row = r_5a_tot
    r_6a_tot_row = r_6a_tot

    exec_rows = [
        ["2026 北美总TAM (USD)", f"='TAM自下而上测算'!D{r_tam_tot_row}", f"=ROUND(B4*7.10,2)", "US+CA 3大耐用品全价位带全渠道总潜在市场"],
        ["2026 中高端价位带TAM ($120-$450)", f"='TAM自下而上测算'!F{r_tam_tot_row}", f"=ROUND(B5*7.10,2)", "剔除<$120平价白牌与>$450奢华超高端"],
        ["2026 北美总SAM (USD)", f"='SAM边界界定与分层'!I{r_sam_tot_row}", f"=ROUND(B6*7.10,2)", "叠加可达渠道占比×法规合规适配率过滤"],
        ["SAM 占总 TAM 比例", f"=B6/B4", "—", "中高端且棉朵电商+合作店+合规可达占比"],
        ["2025 棉朵全盘历史实绩 (USD)", f"='SOM测算与2025基线清洗'!C{r_4c_tot_row}", f"=ROUND(B8*7.10,2)", "含BB-900清库、CAD按1.38折算、SEA-P01仅Q4"],
        ["2025 有效年化基线 (USD)", f"='SOM测算与2025基线清洗'!D{r_4c_tot_row}", f"=ROUND(B9*7.10,2)", "剔除BB-900清库并将SEA-P01按Q4权重0.35年化"],
        ["2026 渠道供需裁剪后计划 (USD)", f"='SOM测算与2025基线清洗'!E{r_4c_tot_row}", f"=ROUND(B10*7.10,2)", "已扣除US推车FBA产能截断与CA安全座椅窗口折损"],
        ["2026 最终约束后 SOM (USD)", f"='SOM测算与2025基线清洗'!I{r_4c_tot_row}", f"=ROUND(B11*7.10,2)", "再叠加坡道竞争天花板MIN裁决(含US座椅上限裁剪)"],
        ["2026 SOM 占 SAM 份额", f"=B11/B6", "—", "棉朵2026目标可达SAM渗透率"],
        ["2026 SOM 占 TAM 份额", f"=B11/B4", "—", "棉朵2026目标占北美总盘份额"],
        ["2026 SOM 相对2025全盘实绩净增", f"=B11-B8", f"=ROUND(B14*7.10,2)", "对应名义同比增速=(SOM-2025实绩)/2025实绩"],
        ["2026 产能截断损失总额 (USD)", f"='SOM测算与2025基线清洗'!M{r_4c_tot_row}", f"=ROUND(B15*7.10,2)", "集中于US婴儿推车Amazon US大件FBA仓容不足"],
        ["2026 竞争上限裁剪总额 (USD)", f"='SOM测算与2025基线清洗'!N{r_4c_tot_row}", f"=ROUND(B16*7.10,2)", "集中于US安全座椅受2.5%竞争上限约束"],
        ["2026-2028 北美 SAM 复合增速", f"='2025-2028增长预测与敏感性'!H{r_6a_tot_row}", "—", "折叠婴儿床SAM CAGR达~11.8%居首"],
        ["2028 基准情景 SOM 预测 (USD)", f"='2025-2028增长预测与敏感性'!H{r_6c_start+1}", f"=ROUND(B18*7.10,2)", "三情景2028区间：Bear vs Base vs Bull"],
    ]
    end_exec = put_table(ws_exec, 3, ["核心指标", "USD数值 / 比率", "CNY参考(7.10)", "口径与核心结论"], exec_rows,
                         widths=[34, 22, 20, 56])
    # 为摘要表设置精准格式
    for rr in (4, 5, 6, 8, 9, 10, 11, 14, 15, 16, 18):
        ws_exec.cell(row=rr, column=2).number_format = "#,##0.00"
        ws_exec.cell(row=rr, column=3).number_format = "#,##0.00"
    for rr in (7, 12, 13, 17):
        ws_exec.cell(row=rr, column=2).number_format = "0.00%"

    # 表1B: 分品类 2026 TAM/SAM/SOM & 瓶颈汇总
    ws_exec.cell(row=end_exec + 2, column=1, value="表1B：2026 分品类 TAM / SAM / SOM 与主导瓶颈一览").font = SECT_FONT
    r_1b_hdr = end_exec + 3
    r_1b_start = r_1b_hdr + 1
    rows_1b = []
    for idx, cat in enumerate(CATEGORIES):
        rr = r_1b_start + idx
        r7b_row = r_7b_start + idx
        rows_1b.append([
            cat,
            f"=SUMIFS('TAM自下而上测算'!$D${r_2c_start}:$D${r_2c_end},'TAM自下而上测算'!$B${r_2c_start}:$B${r_2c_end},A{rr})",
            f"='竞争格局与投入决策建议'!B{r7b_row}",
            f"='竞争格局与投入决策建议'!C{r7b_row}",
            f"=ROUND(D{rr}*7.10,2)",
            f"='竞争格局与投入决策建议'!D{r7b_row}",
            f"='竞争格局与投入决策建议'!G{r7b_row}",
            f"='竞争格局与投入决策建议'!I{r7b_row}",
        ])
    rows_1b.append([
        "全品类合计",
        f"=SUM(B{r_1b_start}:B{r_1b_start+2})",
        f"=SUM(C{r_1b_start}:C{r_1b_start+2})",
        f"=SUM(D{r_1b_start}:D{r_1b_start+2})",
        f"=SUM(E{r_1b_start}:E{r_1b_start+2})",
        f"=D{r_1b_start+3}/C{r_1b_start+3}",
        "—", "差异化分级投入"
    ])
    put_table(ws_exec, r_1b_hdr,
              ["细分品类", "2026 TAM(USD)", "2026 SAM(USD)", "2026 SOM(USD)", "2026 SOM(CNY)", "SAM份额", "HHI指数", "战略投入评级"],
              rows_1b,
              fmts={2: "#,##0.00", 3: "#,##0.00", 4: "#,##0.00", 5: "#,##0.00", 6: "0.00%", 7: "#,##0.0"},
              bold_last=True)

    del_path = os.path.join(DEL, "北美高端婴童耐用品市场规模与TAM_SAM_SOM测算报告.xlsx")
    wb.save(del_path)
    return del_path


write_att01()
write_att02()
write_att03()
write_att04()
write_att05()
DEL_PATH = build_deliverable()


# ============ 5. 独立回读验证（附件实算勾稽 + 交付物公式检查） ============
def verify_from_disk():
    w1 = openpyxl.load_workbook(os.path.join(ATT, "附件01_北美人口需求与TAM底层参数表.xlsx"), data_only=True)
    w2 = openpyxl.load_workbook(os.path.join(ATT, "附件02_棉朵北美历史销售与渠道产能台账.xlsx"), data_only=True)
    w3 = openpyxl.load_workbook(os.path.join(ATT, "附件03_市场增长驱动与敏感性预测参数.xlsx"), data_only=True)
    w4 = openpyxl.load_workbook(os.path.join(ATT, "附件04_北美竞争格局与壁垒对标表.xlsx"), data_only=True)
    w5 = openpyxl.load_workbook(os.path.join(ATT, "附件05_测算口径与规则标准.xlsx"), data_only=True)
    wd = openpyxl.load_workbook(DEL_PATH, data_only=False)

    # 校验附件01回读重算 TAM/SAM
    coh_disk = list(w1["适龄家庭与购买频次"].iter_rows(min_row=4, max_row=15, values_only=True))
    assert len(coh_disk) == 12
    disk_units = defaultdict(int)
    for row in coh_disk:
        disk_units[(row[1], row[2])] += int(round(row[4] * row[5] * row[6]))
    assert dict(disk_units) == dict(CAT_UNITS)

    tier_disk = list(w1["价格带分布与ASP"].iter_rows(min_row=4, max_row=21, values_only=True))
    assert len(tier_disk) == 18
    disk_tam = sum2(round(disk_units[(r[1], r[2])] * r[5]) * r[6] for r in tier_disk)
    assert disk_tam == sum2(TAM_SEG.values())

    # 校验附件02历史销售与CAD折算
    s25_disk = list(w2["2025历史销售明细"].iter_rows(min_row=4, max_row=35, values_only=True))
    assert len(s25_disk) == 32
    disk_25_usd = sum2(r[11] if r[8] == "USD" else cad_to_usd(r[11]) for r in s25_disk)
    assert disk_25_usd == sum2(x["act25_all_usd"] for x in SOM_SEG)

    # 校验附件03/04/05行数
    assert len(list(w3["品类增长驱动因子"].iter_rows(min_row=4, max_row=9, values_only=True))) == 6
    assert len(list(w4["可达份额上限与壁垒"].iter_rows(min_row=4, max_row=9, values_only=True))) == 6
    assert len(list(w5["测算口径与规则标准"].iter_rows(min_row=4, max_row=11, values_only=True))) == 8

    # 校验交付物7个Sheet均含真实Excel公式且无明显语法错误
    assert len(wd.sheetnames) == 7
    formula_counts = {}
    for sname in wd.sheetnames:
        ws = wd[sname]
        fcnt = 0
        for row in ws.iter_rows(values_only=True):
            for val in row:
                if isinstance(val, str) and val.startswith("="):
                    fcnt += 1
                    assert val.count("(") == val.count(")"), f"Unbalanced parens in {sname}: {val}"
        assert fcnt > 0, f"Sheet {sname} has no Excel formulas!"
        formula_counts[sname] = fcnt
    return formula_counts


FORMULA_COUNTS = verify_from_disk()


# ============ 6. 汇总指标并输出 stats.json ============
tot_tam26_usd = sum2(TAM_SEG.values())
tot_mid_tam26_usd = sum2(MID_TAM_SEG.values())
tot_budget_tam26_usd = sum2(BUDGET_TAM_SEG.values())
tot_lux_tam26_usd = sum2(LUX_TAM_SEG.values())
tot_sam26_usd = sum2(v["sam_usd"] for v in SAM_RES.values())
tot_sam25_usd = sum2(v["sam_2025"] for v in GD_RES.values())
tot_tam25_usd = sum2(v["tam_2025"] for v in GD_RES.values())
tot_sam27_usd = sum2(v["sam_2027"] for v in GD_RES.values())
tot_sam28_usd = sum2(v["sam_2028"] for v in GD_RES.values())
tot_tam27_usd = sum2(v["tam_2027"] for v in GD_RES.values())
tot_tam28_usd = sum2(v["tam_2028"] for v in GD_RES.values())

tot_act25_all = sum2(x["act25_all_usd"] for x in SOM_SEG)
tot_act25_discont = sum2(x["act25_discont_usd"] for x in SOM_SEG)
tot_act25_ann = sum2(x["act25_ann_active_usd"] for x in SOM_SEG)
tot_sea_uplift = sum2(x["sea_ann_uplift_usd"] for x in SOM_SEG)
tot_plan26_gmv = sum2(x["plan26_gmv_usd"] for x in SOM_SEG)
tot_som26_usd = sum2(x["som26_usd"] for x in SOM_SEG)
tot_som26_cny = usd_to_cny(tot_som26_usd)
tot_som26_rowsum_cny = sum2(x["som26_cny"] for x in SOM_SEG)
tot_cap_loss = sum2(x["cap_loss_usd"] for x in SOM_SEG)
tot_win_loss = sum2(x["win_loss_usd"] for x in SOM_SEG)
tot_comp_loss = sum2(x["comp_loss_usd"] for x in SOM_SEG)
tot_net_rev26 = sum2(x["net_rev26_usd"] for x in SOM_SEG)
tot_gp26 = sum2(x["gp26_usd"] for x in SOM_SEG)

# 分品类汇总
by_category = {}
for cat in CATEGORIES:
    segs = [x for x in SOM_SEG if x["category"] == cat]
    by_category[cat] = {
        "units_2026": sum(SAM_RES[(c, cat)]["tot_units"] for c in COUNTRIES),
        "tam26_usd": sum2(SAM_RES[(c, cat)]["tot_tam_usd"] for c in COUNTRIES),
        "tam26_cny": sum2(SAM_RES[(c, cat)]["tot_tam_cny"] for c in COUNTRIES),
        "mid_tam26_usd": sum2(SAM_RES[(c, cat)]["mid_tam_usd"] for c in COUNTRIES),
        "sam26_usd": sum2(SAM_RES[(c, cat)]["sam_usd"] for c in COUNTRIES),
        "sam26_cny": sum2(SAM_RES[(c, cat)]["sam_cny"] for c in COUNTRIES),
        "sam25_usd": sum2(GD_RES[(c, cat)]["sam_2025"] for c in COUNTRIES),
        "act25_all_usd": sum2(s["act25_all_usd"] for s in segs),
        "act25_ann_usd": sum2(s["act25_ann_active_usd"] for s in segs),
        "plan26_gmv_usd": sum2(s["plan26_gmv_usd"] for s in segs),
        "som26_usd": sum2(s["som26_usd"] for s in segs),
        "som26_cny": sum2(s["som26_cny"] for s in segs),
        "share26_sam": d4(sum2(s["som26_usd"] for s in segs) / sum2(SAM_RES[(c, cat)]["sam_usd"] for c in COUNTRIES)),
        "cr3": COMP_ANAL[cat]["cr3"],
        "cr5": COMP_ANAL[cat]["cr5"],
        "hhi": COMP_ANAL[cat]["hhi"],
        "conc_grade": COMP_ANAL[cat]["conc_grade"],
        "cotton_sh25": COMP_ANAL[cat]["cotton_sh25"],
    }

# 分国家汇总
by_country = {}
for ctry in COUNTRIES:
    segs = [x for x in SOM_SEG if x["country"] == ctry]
    by_country[ctry] = {
        "tam26_usd": sum2(SAM_RES[(ctry, c)]["tot_tam_usd"] for c in CATEGORIES),
        "sam26_usd": sum2(SAM_RES[(ctry, c)]["sam_usd"] for c in CATEGORIES),
        "act25_all_usd": sum2(s["act25_all_usd"] for s in segs),
        "act25_ann_usd": sum2(s["act25_ann_active_usd"] for s in segs),
        "som26_usd": sum2(s["som26_usd"] for s in segs),
        "som26_cny": sum2(s["som26_cny"] for s in segs),
        "share26_sam": d4(sum2(s["som26_usd"] for s in segs) / sum2(SAM_RES[(ctry, c)]["sam_usd"] for c in CATEGORIES)),
    }

# 分渠道明细汇总（供需计划口径 + 2025对比）
by_channel = {}
for ctry, ch, chg in [
    ("US", "Amazon US", "Amazon"), ("CA", "Amazon CA", "Amazon"),
    ("US", "Shopify 独立站-US", "Shopify独立站"), ("CA", "Shopify 独立站-CA", "Shopify独立站"),
    ("US", "北美合作店-LA-P01", "北美合作店"), ("US", "北美合作店-NY-P01", "北美合作店"), ("US", "北美合作店-SEA-P01", "北美合作店"),
]:
    s25 = [r for r in SALES_2025_RES if r["channel"] == ch]
    p26 = [r for r in PLAN_2026_RES if r["channel"] == ch]
    by_channel[ch] = {
        "country": ctry, "ch_group": chg,
        "act25_all_usd": sum2(r["gmv_usd"] for r in s25),
        "act25_ann_usd": sum2(r["active_ann_usd"] for r in s25),
        "plan26_gmv_usd": sum2(r["plan_gmv_usd"] for r in p26),
        "plan26_net_rev_usd": sum2(r["net_rev_usd"] for r in p26),
        "plan26_gp_usd": sum2(r["gp_usd"] for r in p26),
    }

by_channel_group = {}
for chg, _, mkt_r, comm_r, _, _ in CHANNEL_BUDGET_PARAMS:
    p26 = [r for r in PLAN_2026_RES if r["ch_group"] == chg]
    gmv = sum2(r["plan_gmv_usd"] for r in p26)
    mkt_b = f2(Decimal(str(gmv)) * Decimal(str(mkt_r)))
    comm_b = f2(Decimal(str(gmv)) * Decimal(str(comm_r)))
    by_channel_group[chg] = {
        "act25_all_usd": sum2(r["gmv_usd"] for r in SALES_2025_RES if r["ch_group"] == chg),
        "plan26_gmv_usd": gmv,
        "mkt_budget_usd": mkt_b,
        "comm_budget_usd": comm_b,
        "tot_fee_usd": sum2([mkt_b, comm_b]),
        "tot_fee_cny": usd_to_cny(sum2([mkt_b, comm_b])),
    }

# 三情景汇总
by_scenario = {}
for sc_p in SCENARIOS:
    sc_name = sc_p[0]
    rows = [f for f in FORECAST_SCEN if f["scenario"] == sc_name]
    s26_som = sum2(f["som26"] for f in rows)
    s28_som = sum2(f["som28"] for f in rows)
    s28_sam = sum2(f["sam28"] for f in rows)
    by_scenario[sc_name] = {
        "tam26_usd": sum2(f["tam26"] for f in rows),
        "sam26_usd": sum2(f["sam26"] for f in rows),
        "som26_usd": s26_som,
        "som26_cny": usd_to_cny(s26_som),
        "tam27_usd": sum2(f["tam27"] for f in rows),
        "sam27_usd": sum2(f["sam27"] for f in rows),
        "som27_usd": sum2(f["som27"] for f in rows),
        "tam28_usd": sum2(f["tam28"] for f in rows),
        "sam28_usd": s28_sam,
        "som28_usd": s28_som,
        "som28_cny": usd_to_cny(s28_som),
        "share28_sam": d4(s28_som / s28_sam),
    }

# 边界与异常汇总
cad_rows = [r for r in SALES_2025_RES if r["orig_ccy"] == "CAD"]
cad_orig_total = sum2(r["gmv_orig"] for r in cad_rows)
cad_usd_total = sum2(r["gmv_usd"] for r in cad_rows)
ret_warn_rows = [r for r in SALES_2025_RES if r["ret_warn"] != "正常"]
bridge_old_net = sum2(x["old_organic_net_usd"] for x in SOM_SEG)
bridge_new_sku = sum2(x["new_sku_plan_usd"] for x in SOM_SEG)
bridge_check = f2(tot_act25_all - tot_act25_discont + tot_sea_uplift + bridge_old_net + bridge_new_sku - tot_comp_loss - tot_som26_usd)
assert bridge_check == 0.0, f"Bridge mismatch: {bridge_check}"

stats = {
    "meta": {
        "brand": "棉朵BloomBaby",
        "asof": ASOF,
        "market": "2026 北美市场 (US + CA)",
        "categories": CATEGORIES,
        "fx_usd_cny": float(FX_USD_CNY),
        "fx_usd_cad": float(FX_USD_CAD),
        "formula_counts_by_sheet": FORMULA_COUNTS,
    },
    "totals_2026": {
        "total_units": sum(CAT_UNITS.values()),
        "tam26_usd": tot_tam26_usd,
        "tam26_cny": usd_to_cny(tot_tam26_usd),
        "budget_tam26_usd": tot_budget_tam26_usd,
        "mid_tam26_usd": tot_mid_tam26_usd,
        "lux_tam26_usd": tot_lux_tam26_usd,
        "mid_share_of_tam": d4(tot_mid_tam26_usd / tot_tam26_usd),
        "sam26_usd": tot_sam26_usd,
        "sam26_cny": usd_to_cny(tot_sam26_usd),
        "sam_of_tam": d4(tot_sam26_usd / tot_tam26_usd),
        "sam_of_mid": d4(tot_sam26_usd / tot_mid_tam26_usd),
        "act25_all_usd": tot_act25_all,
        "act25_all_cny": usd_to_cny(tot_act25_all),
        "act25_discont_usd": tot_act25_discont,
        "sea_ann_uplift_usd": tot_sea_uplift,
        "act25_ann_active_usd": tot_act25_ann,
        "plan26_gmv_usd": tot_plan26_gmv,
        "som26_usd": tot_som26_usd,
        "som26_cny": tot_som26_cny,
        "som26_rowsum_cny": tot_som26_rowsum_cny,
        "som26_net_rev_usd": tot_net_rev26,
        "som26_gp_usd": tot_gp26,
        "share25_sam": d4(tot_act25_all / tot_sam25_usd),
        "share26_sam": d4(tot_som26_usd / tot_sam26_usd),
        "share26_tam": d4(tot_som26_usd / tot_tam26_usd),
        "gap_vs_25all_usd": f2(tot_som26_usd - tot_act25_all),
        "yoy_vs_25all": d4((tot_som26_usd - tot_act25_all) / tot_act25_all),
        "gap_vs_25ann_usd": f2(tot_som26_usd - tot_act25_ann),
        "cap_loss_usd": tot_cap_loss,
        "win_loss_usd": tot_win_loss,
        "comp_loss_usd": tot_comp_loss,
        "bridge_old_net_usd": bridge_old_net,
        "bridge_new_sku_usd": bridge_new_sku,
        "bridge_check_diff": bridge_check,
        "sam25_usd": tot_sam25_usd,
        "sam27_usd": tot_sam27_usd,
        "sam28_usd": tot_sam28_usd,
        "tam25_usd": tot_tam25_usd,
        "tam27_usd": tot_tam27_usd,
        "tam28_usd": tot_tam28_usd,
        "sam_cagr_26_28": d4((tot_sam28_usd / tot_sam26_usd) ** 0.5 - 1.0),
        "tam_cagr_26_28": d4((tot_tam28_usd / tot_tam26_usd) ** 0.5 - 1.0),
    },
    "edge_cases": {
        "discontinued_bb900_25_usd": tot_act25_discont,
        "sea_p01_q4_raw_usd": by_channel["北美合作店-SEA-P01"]["act25_all_usd"],
        "sea_p01_ann_usd": by_channel["北美合作店-SEA-P01"]["act25_ann_usd"],
        "sea_p01_uplift_usd": tot_sea_uplift,
        "cad_rows_count": len(cad_rows),
        "cad_orig_total": cad_orig_total,
        "cad_usd_total": cad_usd_total,
        "cad_inflation_avoided_usd": f2(cad_orig_total - cad_usd_total),
        "return_warnings": [
            {"rec_id": r["rec_id"], "channel": r["channel"], "sku": r["sku"],
             "units": r["units_sold"], "returns": r["return_units"], "ret_rate": r["return_rate"]}
            for r in ret_warn_rows
        ],
    },
    "by_country": by_country,
    "by_category": by_category,
    "by_channel": by_channel,
    "by_channel_group": by_channel_group,
    "segments": SOM_SEG,
    "growth_drivers": {f"{k[0]}-{k[1]}": v for k, v in GD_RES.items()},
    "by_scenario": by_scenario,
}

stats_path = os.path.join(TMP, "stats.json")
with open(stats_path, "w", encoding="utf-8") as f:
    json.dump(stats, f, ensure_ascii=False, indent=1)

print("Attachments:", sorted(os.listdir(ATT)))
print("Deliverables:", sorted(os.listdir(DEL)))
print("Formula counts:", FORMULA_COUNTS)
print(f"TAM26=${tot_tam26_usd:,.2f} | MidTAM=${tot_mid_tam26_usd:,.2f} | SAM26=${tot_sam26_usd:,.2f}")
print(f"2025All=${tot_act25_all:,.2f} | 2025Ann=${tot_act25_ann:,.2f} | Plan26=${tot_plan26_gmv:,.2f} | SOM26=${tot_som26_usd:,.2f} (¥{tot_som26_cny:,.2f})")
print(f"Losses: Win=${tot_win_loss:,.2f} | Cap=${tot_cap_loss:,.2f} | Comp=${tot_comp_loss:,.2f}")
for s in SOM_SEG:
    print(f"  {s['country']}-{s['category']}: SAM=${s['sam26_usd']:,.2f}, Plan=${s['plan26_gmv_usd']:,.2f}, Ceil=${s['comp_cap_usd']:,.2f}, SOM=${s['som26_usd']:,.2f}, {s['bottleneck']}")
