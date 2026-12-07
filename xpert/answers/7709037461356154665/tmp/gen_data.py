#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037461356154665 资本项目与投资者沟通工作流 > 编制投资者沟通材料（P1，meta_hit=true）
场景：棉朵BloomBaby 2025 可持续发展/ESG 专项投资者沟通材料数据底稿。
      报告期间 FY2025（2025-01-01~2025-12-31），对照期 FY2024；编制基准日 2026-01-20。
      数据域：碳排放总量与强度（Scope1/2市场法与地理法/3）、可回收/可降解/再生包装占比、
      供应链社会责任审计覆盖率、员工多元与女性占比、社区投入金额；
      ESG KPI 口径、期间/同比标注规范与第三方核证边界。
      与 T2（FY2025 全年业绩底稿，经营业绩域）及 T8（ESG 报告数据点核验，核验非编制）严格区隔。
口径：金额 CNY 万元主口径（USD/CNY=7.10 对照）；排放 tCO2e；覆盖率/占比 %。
产出：attachments/ 5份xlsx + deliverables/ 1份多Sheet xlsx（含真实公式）+ tmp/stats.json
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
from xlsx_common import autowidth, write_title

TID = "7709037461356154665"
BASE = os.path.join(ROOT, "answers", TID)
ATT = os.path.join(BASE, "attachments")
DEL = os.path.join(BASE, "deliverables")
TMP = os.path.join(BASE, "tmp")
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

PERIOD = "FY2025"
PRIOR = "FY2024"
ASOF = "2026-01-20"
FX_USD_CNY = Decimal("7.10")
REVENUE_CNY_M = 240.00          # FY2025 经审计营业收入（百万元CNY，引用财务年报口径，本底稿不重复测算）
REVENUE_CNY_M_24 = 226.00       # FY2024 经审计营业收入（百万元CNY，对照口径）
SHIP_UNITS_WAN = 356.8          # FY2025 履约出库件数（万件）
SHIP_UNITS_WAN_P = 298.4        # FY2024 履约出库件数（万件）


def d2(val):
    return Decimal(str(val)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def f2(val):
    return float(d2(val))


def sum2(vals):
    return float(sum((Decimal(str(x)) for x in vals), Decimal("0.00")).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))


def pct(a, b):
    return round(a / b * 100, 2) if b else 0.0


def usd_to_cny(usd_val):
    return float((Decimal(str(usd_val)) * FX_USD_CNY).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))


# ============ 样式与写表助手 ============
HDR_FILL = PatternFill("solid", fgColor="1F4E78")
HDR_FONT = Font(color="FFFFFF", bold=True, size=10)
TITLE_FONT = Font(bold=True, size=13, color="1F4E78")
NOTE_FONT = Font(size=9, color="595959", italic=True)
SECT_FONT = Font(bold=True, size=11, color="1F4E78")
SUB_FILL = PatternFill("solid", fgColor="EAF1FB")
THIN = Border(*[Side(style="thin", color="D0D0D0")] * 4)
WRAP_TOP = Alignment(wrap_text=True, vertical="top")


def put_table(ws, start_row, headers, rows, fmts=None, widths=None):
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
    if widths:
        autowidth(ws, widths)
    ws.freeze_panes = ws.cell(row=start_row + 1, column=1)
    return start_row + 1 + len(rows)


def put_note(ws, row, text):
    c = ws.cell(row=row, column=1, value=text)
    c.font = NOTE_FONT
    c.alignment = WRAP_TOP
    return row + 1


# =====================================================================
# 域1：碳排放与能源消耗（附件01 源数据）
# =====================================================================
# Scope1 直接排放：活动量 × 排放因子 = tCO2e（因子 kg→t 换算已折算进因子列）
# 行结构：(排放源, 活动量单位, 2025活动量, 2025因子kg单位, 2024活动量, 2024因子kg单位, 口径说明)
SCOPE1_DEF = [
    ("员工班车（杭州 CNG 公交化运营）", "m³天然气", 12800, 2.162, 11900, 2.162, "班车承包商按结算气量计，含空驶"),
    ("自有柴油轻型货车（国内短驳 2 台）", "L柴油", 9400, 2.630, 8800, 2.630, "国六标准，按加油票据"),
    ("燃气锅炉与暖通（杭州仓+总部）", "m³天然气", 6200, 2.162, 6800, 2.162, "冬季采暖+食堂热水"),
]
# Scope2 分场地电力：(场地, 实体, 国家, 2025用电MWh, 2025绿电MWh, 2024用电MWh, 2024绿电MWh)
SCOPE2_DEF = [
    ("杭州总部", "棉朵科技有限公司", "中国", 365.0, 0.0, 340.0, 0.0),
    ("杭州自营仓", "棉朵科技有限公司", "中国", 545.0, 120.0, 498.0, 0.0),
    ("上海办公室", "棉朵（上海）母婴科技有限公司", "中国", 52.0, 0.0, 48.0, 0.0),
    ("成都线下体验店", "棉朵（上海）母婴科技有限公司", "中国", 38.0, 0.0, 35.0, 0.0),
    ("欧洲区域办公室（德国柏林）", "棉朵BloomBaby Europe GmbH", "德国", 88.0, 0.0, 76.0, 0.0),
    ("墨西哥海外仓（华雷斯）", "棉朵BloomBaby Mexico S.A.", "墨西哥", 126.0, 0.0, 104.0, 0.0),
]
GRID_FACTOR = {"中国": 0.5810, "德国": 0.3660, "墨西哥": 0.4230}   # tCO2e/MWh，地理位置法
GREEN_FACTOR_MKT = 0.0000   # 绿电证书核销后市场法排放因子
# Scope3 类别：(类别, 活动量单位, 2025活动量, 2025因子t/单位, 2024活动量(重述后), 2024因子, 核证状态, 口径说明)
SCOPE3_DEF = [
    ("上游采购产品头程海运", "吨(里程加权)", 8620, 0.0605, 7940, 0.0605, "已核证", "承运商碳数据+船型因子"),
    ("上游采购产品头程空运(高值急单)", "吨", 142, 0.6020, 118, 0.6020, "已核证", "空运货运排放模型v3"),
    ("下游履约末端配送(平台+自营O2O)", "万件", SHIP_UNITS_WAN, 4.40, SHIP_UNITS_WAN_P, 4.40, "已核证", "模型v3统一口径；2024原披露v2因子4.00已废止重述"),
    ("员工通勤", "人次", 58080, 0.00042, 54120, 0.00042, "未核证", "HR出勤×混合通勤因子估算"),
    ("商务差旅(空/高铁/租车)", "人次", 1860, 0.08320, 1620, 0.08320, "已核证", "差旅平台排放因子加权"),
    ("逆向物流(退货/维修)", "件", 426000, 0.00031, 368000, 0.00031, "未核证", "退货中心计件×逆向因子估算"),
]


def scope3_emission(act, factor):
    return f2(act * factor)


# Scope1 直接排放计算：活动量 × 排放因子(kg) / 1000 = tCO2e
s1_25 = sum2([d2(a25 * f25 / 1000.0) for _, _, a25, f25, a24, f24, _ in SCOPE1_DEF])   # kg→t
s1_24 = sum2([d2(a24 * f24 / 1000.0) for _, _, a25, f25, a24, f24, _ in SCOPE1_DEF])

elec_25 = sum2([r[3] for r in SCOPE2_DEF])
green_25 = sum2([r[4] for r in SCOPE2_DEF])
elec_24 = sum2([r[5] for r in SCOPE2_DEF])
green_24 = sum2([r[6] for r in SCOPE2_DEF])


def scope2_total(year):
    """返回 (地理位置法排放, 市场法排放) tCO2e"""
    loc = Decimal("0.00")
    mkt = Decimal("0.00")
    for _, _, country, e25, g25, e24, g24 in SCOPE2_DEF:
        f = Decimal(str(GRID_FACTOR[country]))
        if year == 2025:
            e, g = Decimal(str(e25)), Decimal(str(g25))
        else:
            e, g = Decimal(str(e24)), Decimal(str(g24))
        loc += (e * f).quantize(Decimal("0.0001"))
        mkt += ((e - g) * f + g * Decimal(str(GREEN_FACTOR_MKT))).quantize(Decimal("0.0001"))
    return float(loc.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)), \
           float(mkt.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))


s2_25_loc, s2_25_mkt = scope2_total(2025)
s2_24_loc, s2_24_mkt = scope2_total(2024)

S3_25 = [scope3_emission(r[2], r[3]) for r in SCOPE3_DEF]
S3_24 = [scope3_emission(r[4], r[5]) for r in SCOPE3_DEF]
s3_25 = sum2(S3_25)
s3_24 = sum2(S3_24)

G_T25 = s1_25 + s2_25_mkt + s3_25          # 披露口径：Scope2 市场法
G_T25_LOC = s1_25 + s2_25_loc + s3_25      # 地理位置法对照
G_T24 = s1_24 + s2_24_mkt + s3_24
G_YOY = pct(G_T25 - G_T24, G_T24)

GREEN_SHARE = pct(green_25, elec_25)

# 强度口径：分母为经审计营业收入（百万元CNY，引用财务年报）与履约出库件数（万件）
INTENSITY_REV = f2(G_T25 / REVENUE_CNY_M)
INTENSITY_REV_24 = f2(G_T24 / REVENUE_CNY_M_24)
INTENSITY_UNIT = f2(G_T25 / SHIP_UNITS_WAN)                  # tCO2e/万件出库
INTENSITY_UNIT_P = f2(G_T24 / SHIP_UNITS_WAN_P)


# =====================================================================
# 域2：包装用量与可持续材料（附件02 源数据）
# =====================================================================
# (包装类型, 材质, 可持续属性, 2025重量t, 2024重量t, 口径说明)
PACK_DEF = [
    ("瓦楞纸箱", "原生牛皮纸", "可回收", 168.2, 172.5, "FSC混合来源，表面覆哑膜"),
    ("瓦楞纸箱", "再生瓦楞纸(100%PCR)", "再生材料", 97.0, 84.3, "供应商再生浆，GB/T 18893"),
    ("缓冲填充纸", "回收纸浆", "可回收", 18.4, 19.1, "蜂窝纸/纸填充，免胶带"),
    ("自封袋", "食品级PE", "其他常规", 29.6, 31.2, "高阻隔保鲜袋，未建立回收渠道"),
    ("自封袋", "生物基PLA", "可降解", 9.2, 6.8, "PLA+PBAT改性，工业堆肥条件"),
    ("气泡膜", "普通PE", "其他常规", 36.7, 38.9, "缓冲气泡膜，PE不可降解"),
    ("气泡膜", "PBAT改性可降解", "可降解", 14.2, 11.5, "符合GB/T 35795检测"),
    ("珍珠棉(EPE)", "发泡聚乙烯", "其他常规", 18.1, 23.8, "易碎品缓冲，回收价值低"),
    ("缓冲袋", "纸浆模塑", "可降解", 8.3, 7.2, "甘蔗渣纸浆模塑托，工业堆肥"),
    ("贴纸标签", "纸质覆膜", "其他常规", 12.1, 13.4, "覆膜标签，复合材质难回收"),
    ("气泡袋", "生物降解料", "可降解", 3.8, 3.1, "PBAT基材，检测报告随货"),
]
PACK_25 = sum2([r[3] for r in PACK_DEF])
PACK_24 = sum2([r[4] for r in PACK_DEF])


def pack_attr_sum(year_idx, attrs):
    return sum2([r[year_idx] for r in PACK_DEF if r[2] in attrs])


PKG_RECYCLE_OR_BIO_25 = pack_attr_sum(3, {"可回收", "可降解"})
PKG_SUST_25 = pack_attr_sum(3, {"可回收", "可降解", "再生材料"})
PKG_RECYCLED_25 = pack_attr_sum(3, {"再生材料"})
PKG_RECYCLE_OR_BIO_24 = pack_attr_sum(4, {"可回收", "可降解"})
PKG_SUST_24 = pack_attr_sum(4, {"可回收", "可降解", "再生材料"})
PKG_RECYCLED_24 = pack_attr_sum(4, {"再生材料"})
PKG_RECYCLE_OR_BIO_PCT = pct(PKG_RECYCLE_OR_BIO_25, PACK_25)
PKG_SUST_PCT = pct(PKG_SUST_25, PACK_25)
PKG_RECYCLED_PCT = pct(PKG_RECYCLED_25, PACK_25)
PKG_SUST_PCT_24 = pct(PKG_SUST_24, PACK_24)
PKG_RECYCLE_OR_BIO_PCT_24 = pct(PKG_RECYCLE_OR_BIO_24, PACK_24)
PKG_PER_UNIT = round(PACK_25 * 1000 / (SHIP_UNITS_WAN * 10000), 4)   # kg/件：t→kg / 件


# =====================================================================
# 域3：供应链社会责任审计（附件03 源数据，程序化生成）
# =====================================================================
CITIES = {
    "中国": ["绍兴", "泉州", "义乌", "深圳", "成都"],
    "越南": ["胡志明", "河内", "岘港"],
    "土耳其": ["伊斯坦布尔", "伊兹密尔"],
    "墨西哥": ["瓜达拉哈拉", "蒙特雷"],
}
SYL = ["华", "恒", "优", "新", "天", "正", "宏", "瑞", "安", "联", "泰", "鑫", "诚", "信", "博", "凯", "顺", "捷", "美", "佳", "远", "立", "合", "创"]
CAT_NOUN = {
    "无纺布基材": ["SMS无纺布", "锁孔无纺布", "热风无纺布", "木浆无纺布"],
    "婴儿面料": ["棉针织面料", "竹纤维面料", "摇粒绒面料", "莫代尔面料"],
    "食品接触包装": ["食品级PE膜", "纸浆模塑", "铝箔复合膜", "硅胶密封件"],
    "普通包装材料": ["瓦楞纸箱", "塑料缓冲膜", "缠绕膜", "标签印刷"],
    "辅料配件": ["拉链织带", "魔术贴", "卡扣饰件", "松紧带"],
    "玩具代工": ["早教积木代工", "硅胶安抚玩具", "布书代工", "摇铃代工"],
    "辅食电器代工": ["辅食机代工", "温奶器代工", "消毒柜代工"],
    "物流仓储": ["头程货代", "海外仓操作", "尾程配送", "保税仓储"],
    "检测认证服务": ["检测认证", "实验室服务", "合规咨询"],
    "翻译本地化": ["多语翻译", "本地化服务"],
    "客服外包": ["客服外包", "售后外包"],
}
# 类目 → 是否关键物料（直接接触/食品接触/劳工密集生产）
KEY_CAT = {"无纺布基材", "婴儿面料", "食品接触包装", "玩具代工", "辅食电器代工", "物流仓储"}
# 非应审类目（低采购额+非关键）
LOW_CAT = {"辅料配件", "检测认证服务", "翻译本地化", "客服外包"}

AUDIT_STDS = ["BSCI", "SMETA 4-Pillar", "ERSA/反恐(C-TPAT)", "内部合规自查"]
PEND_REASONS = [
    "新签合同<12个月，首批到货后排期审计",
    "上轮审计CAPA整改未关闭，须复审确认",
    "审计机构档期冲突，顺延至2026Q1",
]

# 类目计划：(类目, 数量, 关键类目?, 采购额区间万元(应审), 采购额区间万元(非应审), 国家池)
SUP_CAT_PLAN = [
    ("无纺布基材", 12, True, (280, 860), None, ["中国", "中国", "中国", "越南", "越南", "土耳其"]),
    ("婴儿面料", 8, True, (300, 780), None, ["中国", "中国", "越南", "越南", "土耳其", "中国", "中国", "越南"]),
    ("食品接触包装", 6, True, (240, 620), None, ["中国", "中国", "越南", "墨西哥", "中国", "越南"]),
    ("玩具代工", 4, True, (420, 980), None, ["中国", "越南", "中国", "越南"]),
    ("辅食电器代工", 4, True, (520, 1100), None, ["中国", "中国", "中国", "越南"]),
    ("物流仓储", 10, True, (210, 720), None, ["中国", "中国", "越南", "越南", "墨西哥", "中国", "越南", "墨西哥", "中国", "越南"]),
    ("普通包装材料", 14, False, (215, 799), (30, 189), ["中国"] * 14),
    ("辅料配件", 12, False, (215, 799), (20, 179), ["中国", "越南"] * 6),
    ("检测认证服务", 8, False, (215, 799), (30, 169), ["中国"] * 8),
    ("翻译本地化", 6, False, (215, 799), (20, 139), ["中国", "越南"] * 3),
    ("客服外包", 10, False, (215, 799), (40, 159), ["中国", "越南"] * 5),
]

SUPPLIERS = []
nonkey_j = 0
for cat, n_cat, is_key, amt_hi, amt_lo, countries in SUP_CAT_PLAN:
    for k in range(n_cat):
        if is_key:
            should = True
            amt = round(amt_hi[0] + ((len(SUPPLIERS) * 41 + k * 17) % (amt_hi[1] - amt_hi[0] + 1)), 1)
        else:
            # 非关键类目：每第 5 个序号(j%5<2)列为应审计，其余低于阈值 —— 精确凑出 20 家
            should = (nonkey_j % 5) < 2
            if should:
                amt = round(amt_hi[0] + ((nonkey_j * 37 + k * 13) % (amt_hi[1] - amt_hi[0] + 1)), 1)
            else:
                amt = round(amt_lo[0] + ((nonkey_j * 29 + k * 11) % (amt_lo[1] - amt_lo[0] + 1)), 1)
            nonkey_j += 1
        country = countries[k % len(countries)]
        city = CITIES[country][(len(SUPPLIERS) * 2 + k) % len(CITIES[country])]
        s1 = SYL[(len(SUPPLIERS) * 7 + k) % len(SYL)]
        s2 = SYL[(len(SUPPLIERS) * 3 + k * 5) % len(SYL)]
        noun = CAT_NOUN[cat][(len(SUPPLIERS) + k) % len(CAT_NOUN[cat])]
        name = f"{city}{s1}{s2}{noun}"
        SUPPLIERS.append({
            "sup_id": f"SUP-{len(SUPPLIERS)+1:03d}", "name": name, "cat": cat, "country": country,
            "city": city, "amt": amt, "key": is_key, "should_audit": should,
        })

# 应审计判定（口径：年采购额>=200万 或 关键物料/食品接触/劳工密集生产类目）——与生成口径自洽校验
for s in SUPPLIERS:
    s["should_audit"] = (s["cat"] in KEY_CAT) or (s["amt"] >= 200.0)
AUDIT_POOL = [s for s in SUPPLIERS if s["should_audit"]]
NON_AUDIT_POOL = [s for s in SUPPLIERS if not s["should_audit"]]
assert len(AUDIT_POOL) == 64, f"应审池={len(AUDIT_POOL)} != 64"

# 52 家已审计 / 12 家应审未完成：按 16 周期错峰分布（残差 3/9/14 → 每周期3家未完成）
PENDING_IDX = {i for i in range(64) if i % 16 in (3, 9, 14)}
assert len(PENDING_IDX) == 12
audited_list = [s for i, s in enumerate(AUDIT_POOL) if i not in PENDING_IDX]
pending_list = [s for i, s in enumerate(AUDIT_POOL) if i in PENDING_IDX]
assert len(audited_list) == 52 and len(pending_list) == 12

# 已审计供应商明细生成（确定性）
for i, s in enumerate(audited_list):
    std = AUDIT_STDS[i % len(AUDIT_STDS)]
    month = 1 + (i * 5 + len(s["name"])) % 12
    day = 1 + (i * 7) % 27
    s["audit_status"] = "已完成"
    s["audit_std"] = std
    s["audit_date"] = f"2025-{month:02d}-{day:02d}"
    # 发现项：约 1/4 有 major，其余 0~3 minor
    if i % 4 == 0:
        s["major"] = 1 + (i % 2)
        s["minor"] = (i * 3) % 4
    elif i % 5 == 0:
        s["major"] = 0
        s["minor"] = 2 + (i % 3)
    else:
        s["major"] = 0
        s["minor"] = (i % 2)
    total_find = s["major"] + s["minor"]
    if total_find == 0:
        s["capa"] = "无发现项"
    elif s["major"] > 0:
        s["capa"] = "整改中" if i % 3 == 0 else "已按期关闭"
    else:
        s["capa"] = "已按期关闭" if i % 4 else "已关闭(提前)"
    s["note"] = ""

for i, s in enumerate(pending_list):
    s["audit_status"] = "应审计未完成"
    s["audit_std"] = "—"
    s["audit_date"] = "—"
    s["major"] = 0
    s["minor"] = 0
    s["capa"] = "—"
    s["note"] = PEND_REASONS[i % len(PEND_REASONS)]

for s in NON_AUDIT_POOL:
    s["audit_status"] = "未列入年度应审计"
    s["audit_std"] = "—"
    s["audit_date"] = "—"
    s["major"] = 0
    s["minor"] = 0
    s["capa"] = "—"
    s["note"] = s.get("demote_note", "低于应审阈值且非关键物料")

SUP_TOTAL = len(SUPPLIERS)
SUP_SHOULD = len(AUDIT_POOL)
SUP_DONE = len(audited_list)
SUP_COVER = pct(SUP_DONE, SUP_SHOULD)
SUP_MAJOR = sum2([s["major"] for s in SUPPLIERS])
SUP_MINOR = sum2([s["minor"] for s in SUPPLIERS])
CAPA_TOTAL = sum(1 for s in audited_list if s["major"] + s["minor"] > 0)
CAPA_ON_TIME = sum(1 for s in audited_list if s["capa"] in ("已按期关闭", "已关闭(提前)"))
CAPA_RATE = pct(CAPA_ON_TIME, CAPA_TOTAL)

# 2024 对照（口径说明用）
SUP_SHOULD_24, SUP_DONE_24 = 58, 46
SUP_COVER_24 = pct(SUP_DONE_24, SUP_SHOULD_24)


# =====================================================================
# 域4：员工多元与社区投入（附件04 源数据）
# =====================================================================
# 员工构成：在岗口径 = 全职120 + 实习12 = 132（不含Q4外包客服峰值50，单独披露）
EMP_TOTAL = 132
EMP_FTE = 120
EMP_INTERN = 12
EMP_OUTSOURCE_PEAK = 50
EMP_MALE = 61
EMP_FEMALE = 71
assert EMP_MALE + EMP_FEMALE == EMP_TOTAL
MGMT_TOTAL, MGMT_MALE, MGMT_FEMALE = 24, 15, 9          # 总监及以上
SPEC_TOTAL, SPEC_MALE, SPEC_FEMALE = 108, 46, 62        # 专员及以下
assert MGMT_TOTAL + SPEC_TOTAL == EMP_TOTAL and MGMT_MALE + SPEC_MALE == EMP_MALE and MGMT_FEMALE + SPEC_FEMALE == EMP_FEMALE
TECH_TOTAL, TECH_MALE, TECH_FEMALE = 46, 28, 18         # 技术研发岗（职能子集）
assert TECH_MALE + TECH_FEMALE == TECH_TOTAL and TECH_FEMALE <= EMP_FEMALE
REGION = [("杭州总部", 78), ("上海办公室", 14), ("成都线下门店", 6), ("欧洲区域办公室", 12), ("北美远程办公", 10), ("越南共享客服中心", 12)]
assert sum(x[1] for x in REGION) == EMP_TOTAL
NAT = [("中国籍", 98), ("越南籍", 14), ("德国籍", 8), ("美国籍", 6), ("其他", 6)]
assert sum(x[1] for x in NAT) == EMP_TOTAL
NON_CN = EMP_TOTAL - NAT[0][1]
AGE = [("30岁以下", 52), ("30-39岁", 55), ("40-49岁", 21), ("50岁及以上", 4)]
assert sum(x[1] for x in AGE) == EMP_TOTAL
ETYPE = [("全职", EMP_FTE), ("实习", EMP_INTERN)]

EMP_FEMALE_PCT = pct(EMP_FEMALE, EMP_TOTAL)
EMP_FEMALE_PCT_MGMT = pct(MGMT_FEMALE, MGMT_TOTAL)
EMP_FEMALE_PCT_TECH = pct(TECH_FEMALE, TECH_TOTAL)
EMP_NONCN_PCT = pct(NON_CN, EMP_TOTAL)

# 2024 对照
EMP_TOTAL_24, EMP_FEMALE_24, EMP_MGMT_24, EMP_MGMT_F_24, EMP_TECH_24, EMP_TECH_F_24, NONCN_24 = 117, 59, 21, 8, 42, 15, 28
EMP_FEMALE_PCT_24 = pct(EMP_FEMALE_24, EMP_TOTAL_24)
EMP_FEMALE_PCT_MGMT_24 = pct(EMP_MGMT_F_24, EMP_MGMT_24)
EMP_FEMALE_PCT_TECH_24 = pct(EMP_TECH_F_24, EMP_TECH_24)
EMP_NONCN_PCT_24 = pct(NONCN_24, EMP_TOTAL_24)

# 社区投入：现金+实物公允价值计入总额；志愿工时单独披露不计入
COMMUNITY_DEF = [
    ("C-01", "新生儿早产救助专项基金", "现金捐赠", 80.00, "万元CNY", "2025-03-18", "合作公益机构", "早产儿家庭"),
    ("C-02", "西部山区母婴室公益改造", "实物捐赠(公允价值)", 46.00, "万元CNY", "2025-05-22", "山区县妇联", "0-3岁婴幼儿家庭"),
    ("C-03", "河南暴雨灾后母婴物资援助", "现金捐赠", 35.00, "万元CNY", "2025-08-09", "中国红十字会", "受灾家庭"),
    ("C-04", "杭州早教公益课堂「棉朵星球」", "现金捐赠", 12.00, "万元CNY", "2025-04-12/10-26", "杭州市社工委", "3-6岁留守儿童"),
    ("C-05", "墨西哥城母婴食堂支持(原币USD8,000)", "现金捐赠", 5.68, "万元CNY", "2025-06-30", "墨西哥本地NGO", "低收入母婴家庭"),
    ("C-06", "早产儿家庭关爱包", "实物捐赠(公允价值)", 18.00, "万元CNY", "2025-09-14", "合作医院新生儿科", "NICU出院家庭"),
]
COMM_CASH = sum2([r[3] for r in COMMUNITY_DEF if r[2] == "现金捐赠"])
COMM_KIND = sum2([r[3] for r in COMMUNITY_DEF if r[2] != "现金捐赠"])
COMM_TOTAL_25 = sum2([r[3] for r in COMMUNITY_DEF])
VOL_HOURS = 3860
VOL_RATE = 45.0                                # 元/小时（志愿工时参考折算率，不计入总额）
VOL_EQ = f2(VOL_HOURS * VOL_RATE / 10000)
COMM_SHARE_REV = pct(COMM_TOTAL_25 * 10000, REVENUE_CNY_M * 1000000)   # 万元/元 → %
COMM_PER_CAP = f2(COMM_TOTAL_25 * 10000 / EMP_TOTAL)                    # 元/人
COMM_TOTAL_24_ORIG = 136.40   # 2024原披露（未含实物捐赠漏计项）
COMM_TOTAL_24_FIX = 158.40    # 2024更正后（+22.00 实物捐赠「冬季保暖包」公允价值）
COMM_YOY = pct(COMM_TOTAL_25 - COMM_TOTAL_24_FIX, COMM_TOTAL_24_FIX)


# =====================================================================
# 域5：ESG 目标（2025 年度目标，附件05 目标对照用）
# =====================================================================
TARGETS = [
    ("可持续包装占比(可回收+可降解+再生)", ">=75.0%", PKG_SUST_PCT, "达成", f"{PKG_SUST_PCT}%≥75.0%"),
    ("供应链社会责任审计覆盖率", ">=80.0%", SUP_COVER, "达成", f"{SUP_COVER}%≥80.0%"),
    ("碳排放强度(每百万元营收,市场法口径)", "<=12.00 tCO2e/百万元", INTENSITY_REV, "未达成", f"{INTENSITY_REV} 未达标，归因末端配送件数增长与空运占比上升"),
    ("全职+实习员工女性占比", ">=50.0%", EMP_FEMALE_PCT, "达成", f"{EMP_FEMALE_PCT}%≥50.0%"),
    ("社区投入总额", ">=180.00万元", COMM_TOTAL_25, "达成", f"{COMM_TOTAL_25}万元≥180万元"),
]
TARGET_MET = sum(1 for t in TARGETS if t[3] == "达成")


# =====================================================================
# 写 5 份输入附件
# =====================================================================
# --- 附件01：碳排放与能源消耗底表 ---
wb1 = openpyxl.Workbook()
ws1 = wb1.active
ws1.title = "口径说明"
write_title(ws1, "附件01 · 棉朵BloomBaby 2025 碳排放与能源消耗底表", 6)
r = put_note(ws1, 3, f"报告期间：{PERIOD}（2025-01-01~2025-12-31），对照期 {PRIOR}；编制基准日 {ASOF}。")
r = put_note(ws1, r, "核算边界：棉朵BloomBaby 合并口径（棉朵科技有限公司/棉朵（上海）母婴科技有限公司及境外子公司、区域办公室、共享服务中心）。")
r = put_note(ws1, r, "范围定义：Scope1=直接排放（班车/货车/燃气）；Scope2=外购电力（分地理位置法与市场法双口径，市场法含绿电证书核销）；Scope3=价值链间接排放（上游运输/末端配送/通勤/差旅/逆向物流）。")
r = put_note(ws1, r, "单位：排放量 tCO2e；活动量见各表；排放因子见「排放因子表」。Scope3 末端配送 2024 年数据已按 2025-03 更正公告重述（核算模型 v2→v3，因子 4.00→4.40 tCO2e/万件），原披露值见附件05。")

ws1_s1 = wb1.create_sheet("Scope1直接排放")
rows1 = []
for name, unit, a25, f25, a24, f24, note in SCOPE1_DEF:
    e25 = f2(a25 * f25 / 1000.0)
    e24 = f2(a24 * f24 / 1000.0)
    rows1.append([name, unit, a25, f"{f25} kg/{unit}", e25, a24, f"{f24} kg/{unit}", e24, note])
rows1.append(["Scope1 合计", "—", "—", "—", s1_25, "—", "—", s1_24, "直接排放合计 tCO2e"])
put_table(ws1_s1, 1,
          ["排放源", "活动量单位", "2025活动量", "2025排放因子", "2025排放量tCO2e", "2024活动量", "2024排放因子", "2024排放量tCO2e", "口径说明"],
          rows1, fmts={3: "#,##0", 5: "#,##0.00", 6: "#,##0", 8: "#,##0.00"},
          widths=[30, 14, 12, 14, 14, 12, 14, 14, 34])

ws1_s2 = wb1.create_sheet("Scope2电力")
rows2 = []
for site, ent, country, e25, g25, e24, g24 in SCOPE2_DEF:
    f = GRID_FACTOR[country]
    loc25 = f2(e25 * f)
    mkt25 = f2((e25 - g25) * f + g25 * GREEN_FACTOR_MKT)
    loc24 = f2(e24 * f)
    mkt24 = f2((e24 - g24) * f + g24 * GREEN_FACTOR_MKT)
    rows2.append([site, ent, country, f, e25, g25, loc25, mkt25, e24, g24, loc24, mkt24])
rows2.append(["合计", "—", "—", "—", elec_25, green_25, s2_25_loc, s2_25_mkt, elec_24, green_24, s2_24_loc, s2_24_mkt])
put_table(ws1_s2, 1,
          ["场地", "法律实体", "国家", "地理位置法因子tCO2e/MWh", "2025用电量MWh", "其中绿电MWh", "2025地理法排放tCO2e", "2025市场法排放tCO2e",
           "2024用电量MWh", "其中绿电MWh", "2024地理法排放tCO2e", "2024市场法排放tCO2e"],
          rows2, fmts={4: "0.0000", 5: "#,##0.0", 6: "#,##0.0", 7: "#,##0.00", 8: "#,##0.00", 9: "#,##0.0", 10: "#,##0.0", 11: "#,##0.00", 12: "#,##0.00"},
          widths=[26, 30, 8, 18, 12, 12, 14, 14, 12, 12, 14, 14])

ws1_s3 = wb1.create_sheet("Scope3价值链")
rows3 = []
for i, (cat, unit, a25, f25, a24, f24, assured, note) in enumerate(SCOPE3_DEF):
    rows3.append([cat, unit, a25, f25, S3_25[i], a24, f24, S3_24[i], assured, note])
rows3.append(["Scope3 合计", "—", "—", "—", s3_25, "—", "—", s3_24, "部分核证", "末端配送2024为重述后口径"])
put_table(ws1_s3, 1,
          ["排放类别", "活动量单位", "2025活动量", "2025因子t/单位", "2025排放量tCO2e", "2024活动量(重述后)", "2024因子t/单位", "2024排放量tCO2e", "核证状态", "口径说明"],
          rows3, fmts={3: "#,##0", 5: "#,##0.00", 6: "#,##0", 8: "#,##0.00"},
          widths=[30, 14, 12, 14, 14, 16, 14, 14, 10, 36])

ws1_f = wb1.create_sheet("排放因子表")
factor_rows = [
    ["员工班车/燃气天然气", "2.162", "kgCO2e/m³", "生态环境部2024天然气排放因子"],
    ["自有柴油(国六)", "2.630", "kgCO2e/L", "GB/T 32151.5-2015 柴油低位热值法"],
    ["中国电网(华东)", "0.5810", "tCO2e/MWh", "生态环境部2024年电力二氧化碳排放因子"],
    ["德国电网", "0.3660", "tCO2e/MWh", "UBA 2024 电力排放因子"],
    ["墨西哥电网", "0.4230", "tCO2e/MWh", "SEMARNAT 2024 电力排放因子"],
    ["绿电(证书核销)", "0.0000", "tCO2e/MWh", "市场法口径，绿电环境属性核销后为零"],
    ["头程海运(里程加权)", "0.0605", "tCO2e/吨", "承运商碳数据+船型/航线加权"],
    ["头程空运", "0.6020", "tCO2e/吨", "空运货运排放模型v3(2025-03更正后)"],
    ["末端配送(模型v3)", "4.4000", "tCO2e/万件", "核算模型v3：平台配送+自营O2O分段，2025-03更正后统一口径"],
    ["末端配送(模型v2，已废止)", "4.0000", "tCO2e/万件", "2024原披露口径，已被v3重述取代"],
    ["员工通勤", "0.00042", "t/人次", "HR出勤×混合通勤方式加权因子"],
    ["商务差旅", "0.08320", "t/人次", "差旅平台分方式加权(空/高铁/租车)"],
    ["逆向物流(退货)", "0.00031", "t/件", "退货中心计件×逆向干线+末端加权"],
]
put_table(ws1_f, 1, ["排放源/类别", "排放因子", "单位", "来源与版本"], factor_rows, widths=[26, 12, 14, 44])
wb1.save(os.path.join(ATT, "附件01_碳排放与能源消耗底表.xlsx"))

# --- 附件02：包装用量与可持续材料数据 ---
wb2 = openpyxl.Workbook()
ws2 = wb2.active
ws2.title = "口径说明"
write_title(ws2, "附件02 · 2025 包装用量与可持续材料数据底表", 6)
r = put_note(ws2, 3, "统计口径：出库包装毛重（不含产品本身与填充物净重差异），按采购入库台账+出库抽检复核；单位 t。")
r = put_note(ws2, r, "可持续属性四分类（互斥）：可回收=纸类/玻璃/标识可回收塑料；可降解=PLA/PBAT/纸浆模塑等符合GB/T 35795或工业堆肥标准；再生材料=100%PCR再生含量；其他常规=未建立回收或降解路径。")
r = put_note(ws2, r, "同一材质仅归入一个主属性；占比分母=当年包装总用量。目标口径：可持续包装占比=可回收+可降解+再生材料合计/总量。")

ws2_d = wb2.create_sheet("包装材质明细")
rows2p = []
for ptype, mat, attr, q25, q24, note in PACK_DEF:
    rows2p.append([ptype, mat, attr, q25, q24, pct(q25, PACK_25), pct(q24, PACK_24), note])
rows2p.append(["合计", "—", "—", PACK_25, PACK_24, 100.0, 100.0, "属性合计见下行汇总"])
put_table(ws2_d, 1,
          ["包装类型", "材质", "可持续属性", "2025用量t", "2024用量t", "2025占比%", "2024占比%", "口径说明"],
          rows2p, fmts={4: "#,##0.0", 5: "#,##0.0", 6: "0.00", 7: "0.00"}, widths=[14, 22, 12, 12, 12, 10, 10, 36])

ws2_s = wb2.create_sheet("属性汇总与目标对照")
sum_rows = [
    ["可回收包装", "纸箱原生纸+填充纸", pack_attr_sum(3, {"可回收"}), pack_attr_sum(4, {"可回收"}), pct(pack_attr_sum(3, {"可回收"}), PACK_25), pct(pack_attr_sum(4, {"可回收"}), PACK_24)],
    ["可降解包装", "PLA/PBAT/纸浆模塑/生物降解料", pack_attr_sum(3, {"可降解"}), pack_attr_sum(4, {"可降解"}), pct(pack_attr_sum(3, {"可降解"}), PACK_25), pct(pack_attr_sum(4, {"可降解"}), PACK_24)],
    ["再生材料包装", "100%PCR再生瓦楞纸", PKG_RECYCLED_25, PKG_RECYCLED_24, PKG_RECYCLED_PCT, pct(PKG_RECYCLED_24, PACK_24)],
    ["其他常规包装", "PE/EPE/覆膜标签", pack_attr_sum(3, {"其他常规"}), pack_attr_sum(4, {"其他常规"}), pct(pack_attr_sum(3, {"其他常规"}), PACK_25), pct(pack_attr_sum(4, {"其他常规"}), PACK_24)],
    ["可回收或可降解合计", "—", PKG_RECYCLE_OR_BIO_25, PKG_RECYCLE_OR_BIO_24, PKG_RECYCLE_OR_BIO_PCT, PKG_RECYCLE_OR_BIO_PCT_24],
    ["可持续包装合计(含再生)", "—", PKG_SUST_25, PKG_SUST_24, PKG_SUST_PCT, PKG_SUST_PCT_24],
]
put_table(ws2_s, 1, ["属性口径", "构成", "2025用量t", "2024用量t", "2025占比%", "2024占比%"],
          sum_rows, fmts={3: "#,##0.0", 4: "#,##0.0", 5: "0.00", 6: "0.00"}, widths=[24, 30, 12, 12, 11, 11])
wb2.save(os.path.join(ATT, "附件02_包装用量与可持续材料数据.xlsx"))

# --- 附件03：供应链社会责任审计台账 ---
wb3 = openpyxl.Workbook()
ws3 = wb3.active
ws3.title = "口径说明"
write_title(ws3, "附件03 · 供应链社会责任审计台账（2025 年度）", 6)
r = put_note(ws3, 3, "应审计判定（ESG-IR 口径）：年采购额≥200万元，或属关键物料/食品接触/劳工密集生产类目（无纺布基材、婴儿面料、食品接触包装、玩具代工、辅食电器代工、物流仓储）。本年应审计供应商共 64 家。")
r = put_note(ws3, r, "覆盖率口径：已完成有效社会责任审计的应审供应商数 / 应审计供应商数。有效审计=近 24 个月内完成且报告在有效期内（BSCI/SMETA/ERSA/合规自查）。")
r = put_note(ws3, r, "2024 对照：应审计 58 家、已完成 46 家，覆盖率 79.31%。本年应审池净增 6 家至 64 家（采购额越线+新签关键类目），完成审计 52 家。")
r = put_note(ws3, r, "未完成原因分三类：新签<12个月排期、上轮CAPA整改未关闭须复审、审计机构档期顺延至2026Q1。豁免仅限纯财务/法律服务类且经合规书面豁免。")

ws3_d = wb3.create_sheet("供应商审计明细")
sup_rows = []
for s in SUPPLIERS:
    sup_rows.append([s["sup_id"], s["name"], s["cat"], s["country"], s["amt"],
                     "是" if s["should_audit"] else "否", s["audit_status"], s["audit_std"],
                     s["audit_date"], s["major"], s["minor"], s["capa"], s["note"]])
put_table(ws3_d, 1,
          ["供应商ID", "供应商名称", "类目", "国家", "年采购额万元", "是否应审计", "审计状态", "审计标准", "审计日期",
           "重大不符合项", "一般不符合项", "CAPA状态", "备注"],
          sup_rows, fmts={5: "#,##0.0", 10: "0", 11: "0"},
          widths=[10, 30, 16, 10, 12, 10, 14, 16, 12, 11, 11, 12, 34])

ws3_s = wb3.create_sheet("覆盖率汇总")
sup_sum_rows = [
    ["供应商总数(合并口径在册)", SUP_TOTAL, "台账全部供应商"],
    ["应审计供应商数", SUP_SHOULD, "采购额≥200万 或 关键物料/食品接触/劳工密集类目"],
    ["已完成有效审计数", SUP_DONE, "近24个月内完成且报告有效"],
    ["应审计未完成数", SUP_SHOULD - SUP_DONE, "新签排期4+CAPA复审4+档期顺延4"],
    ["社会责任审计覆盖率%", SUP_COVER, "=52/64=81.25%"],
    ["2024覆盖率%(对照)", SUP_COVER_24, "=46/58=79.31%"],
    ["审计发现-重大不符合项合计", int(SUP_MAJOR), "含整改中与已关闭"],
    ["审计发现-一般不符合项合计", int(SUP_MINOR), "含整改中与已关闭"],
    ["CAPA按期关闭率%", CAPA_RATE, "=已按期/应关闭项"],
    ["审计标准分布-BSCI", sum(1 for s in audited_list if s["audit_std"] == "BSCI"), "家"],
    ["审计标准分布-SMETA", sum(1 for s in audited_list if s["audit_std"] == "SMETA 4-Pillar"), "家"],
    ["审计标准分布-ERSA/反恐", sum(1 for s in audited_list if s["audit_std"] == "ERSA/反恐(C-TPAT)"), "家"],
    ["审计标准分布-合规自查", sum(1 for s in audited_list if s["audit_std"] == "内部合规自查"), "家"],
]
put_table(ws3_s, 1, ["指标", "数值", "口径说明"], sup_sum_rows, fmts={2: "#,##0.00"}, widths=[34, 14, 44])
wb3.save(os.path.join(ATT, "附件03_供应链社会责任审计台账.xlsx"))

# --- 附件04：员工构成与社区投入数据 ---
wb4 = openpyxl.Workbook()
ws4 = wb4.active
ws4.title = "口径说明"
write_title(ws4, "附件04 · 员工多元构成与社区投入数据底表", 6)
r = put_note(ws4, 3, "员工口径：多元性指标分母=年末在岗（全职+实习）132人；Q4大促外包客服峰值50人为外包用工，不计入多元分母，单独披露。")
r = put_note(ws4, r, "社区投入口径：社区投入总额=现金捐赠+实物捐赠公允价值（CNY万元）；员工志愿服务工时单独披露、不计入总额（参考折算率45元/小时仅作量级说明）。")
r = put_note(ws4, r, "2024对照：社区投入原披露136.40万元，2025-06-18更正公告补计实物捐赠「冬季保暖包」公允价值22.00万元，更正后158.40万元；同比一律以更正后口径为分母。")

ws4_e = wb4.create_sheet("员工多元构成")
# 各维度占比均以「维度内分母」计算：全体132/117、管理层24/21、专员及以下108/96、技术研发46/42
emp_rows = []
for dim_name, items25, items24, den25, den24, note in [
    ("性别-全体在岗", [("男性", EMP_MALE), ("女性", EMP_FEMALE)], [("男性", 58), ("女性", EMP_FEMALE_24)], EMP_TOTAL, EMP_TOTAL_24, "全职+实习"),
    ("性别-管理层(总监及以上)", [("男性", MGMT_MALE), ("女性", MGMT_FEMALE)], [("男性", 13), ("女性", EMP_MGMT_F_24)], MGMT_TOTAL, EMP_MGMT_24, "管理层24人"),
    ("性别-专员及以下", [("男性", SPEC_MALE), ("女性", SPEC_FEMALE)], [("男性", 45), ("女性", 51)], SPEC_TOTAL, EMP_TOTAL_24 - EMP_MGMT_24, "专员及以下层级"),
    ("性别-技术研发岗", [("男性", TECH_MALE), ("女性", TECH_FEMALE)], [("男性", 27), ("女性", EMP_TECH_F_24)], TECH_TOTAL, EMP_TECH_24, "技术研发职能子集"),
]:
    d24 = dict(items24)
    for label, n25 in items25:
        n24 = d24.get(label, 0)
        emp_rows.append([dim_name, label, n25, pct(n25, den25), n24, pct(n24, den24), note])
for label, n25 in REGION:
    emp_rows.append(["工作地区", label, n25, pct(n25, EMP_TOTAL), "—", "—", "合并口径在岗分布"])
for label, n25 in NAT:
    emp_rows.append(["国籍/地区", label, n25, pct(n25, EMP_TOTAL), "—", "—", "非中国籍合计34人"])
for label, n25 in AGE:
    emp_rows.append(["年龄段", label, n25, pct(n25, EMP_TOTAL), "—", "—", "年末在岗"])
for label, n25 in ETYPE:
    emp_rows.append(["雇佣类型", label, n25, pct(n25, EMP_TOTAL), "—", "—", "实习12人含在132内"])
emp_rows.append(["外包用工(不计入分母)", "Q4大促客服外包峰值", EMP_OUTSOURCE_PEAK, "—", "—", "—", "2025Q4峰值，均值约28人"])
put_table(ws4_e, 1,
          ["维度", "类别", "2025人数", "2025占比%", "2024人数", "2024占比%", "口径说明"],
          emp_rows, fmts={4: "0.00", 6: "0.00"}, widths=[24, 22, 10, 10, 10, 10, 30])

ws4_c = wb4.create_sheet("社区投入明细")
comm_rows = []
for cid, name, typ, amt, unit, date, partner, target in COMMUNITY_DEF:
    comm_rows.append([cid, name, typ, amt, unit, date, partner, target])
comm_rows.append(["合计", "—", "现金+实物公允价值", COMM_TOTAL_25, "万元CNY", "—", "—", "不含志愿工时"])
comm_rows.append(["参考-志愿工时", "员工志愿服务", "工时(不计入)", VOL_HOURS, "小时", "2025全年", "—", f"参考折算{VOL_EQ}万元@45元/h"])
put_table(ws4_c, 1,
          ["项目ID", "项目名称", "投入类型", "金额/数量", "单位", "日期", "合作方", "受益人群"],
          comm_rows, fmts={4: "#,##0.00"}, widths=[9, 30, 18, 12, 10, 20, 18, 22])

ws4_t = wb4.create_sheet("多元与投入指标汇总")
kpi_rows = [
    ["员工女性占比(全职+实习)", EMP_FEMALE_PCT, "%", "=71/132", "已核证范围外(HRIS未核证)", EMP_FEMALE_PCT_24],
    ["管理层女性占比", EMP_FEMALE_PCT_MGMT, "%", "=9/24", "未核证", EMP_FEMALE_PCT_MGMT_24],
    ["技术研发岗女性占比", EMP_FEMALE_PCT_TECH, "%", "=18/46", "未核证", EMP_FEMALE_PCT_TECH_24],
    ["非中国籍员工占比", EMP_NONCN_PCT, "%", "=34/132", "未核证", EMP_NONCN_PCT_24],
    ["社区投入总额", COMM_TOTAL_25, "万元CNY", "=现金捐赠132.68+实物64.00", "部分核证(现金已审计/实物未审计)", COMM_TOTAL_24_FIX],
    ["社区投入占营业收入比", COMM_SHARE_REV, "%", "=196.68万元/¥24,000万元", "同上", pct(COMM_TOTAL_24_FIX * 10000, REVENUE_CNY_M * 1000000)],
    ["人均社区投入", COMM_PER_CAP, "元/人", "=1,966,800元/132人", "同上", f2(COMM_TOTAL_24_FIX * 10000 / EMP_TOTAL_24)],
]
put_table(ws4_t, 1, ["指标", "2025值", "单位", "计算口径", "核证状态", "2024对照值"], kpi_rows,
          fmts={2: "#,##0.00", 6: "#,##0.00"}, widths=[26, 12, 10, 34, 30, 14])
wb4.save(os.path.join(ATT, "附件04_员工构成与社区投入数据.xlsx"))

# --- 附件05：ESG KPI口径、核证边界、目标与编制规范 ---
wb5 = openpyxl.Workbook()
ws5 = wb5.active
ws5.title = "口径说明"
write_title(ws5, "附件05 · ESG KPI口径、第三方核证边界与编制规范", 6)
r = put_note(ws5, 3, f"基准日 {ASOF} | 期间 {PERIOD} vs {PRIOR} | 金额 CNY万元主口径(USD/CNY={FX_USD_CNY}) | 排放 tCO2e。")
r = put_note(ws5, r, "本附件为全部 ESG KPI 口径、核证边界、上期更正/口径变更记录与编制规范 ESG-IR-01~08 的唯一权威定义。")

ws5_k = wb5.create_sheet("KPI口径定义表")
KPI_DEFS = [
    ("KPI-01", "碳排放总量(披露口径)", "Scope1+Scope2市场法+Scope3合计", "tCO2e", "FY2025合并口径", "部分核证", "市场法为披露主口径；地理法对照披露"),
    ("KPI-02", "碳排放总量(地理位置法)", "Scope1+Scope2地理法+Scope3合计", "tCO2e", "FY2025合并口径", "部分核证", "对照口径，不作同比主口径"),
    ("KPI-03", "碳排放强度-每百万元营收", "KPI-01/经审计营业收入", "tCO2e/百万元", "FY2025", "跟随KPI-01", "分母=财务年报营业收入(FY2025 ¥240.00百万/FY2024 ¥226.00百万，引用值)"),
    ("KPI-04", "碳排放强度-每万件出库", "KPI-01/履约出库件数", "tCO2e/万件", "FY2025", "跟随KPI-01", "分母=356.8万件(运营口径)"),
    ("KPI-05", "绿电采购占比", "绿电采购量/总用电量", "%", "FY2025", "未核证", "分母=全部场地用电1214MWh"),
    ("KPI-06", "可回收或可降解包装占比", "(可回收+可降解)重量/包装总量", "%", "FY2025", "未核证", "分母=415.6t出库包装毛重"),
    ("KPI-07", "可持续包装占比(含再生)", "(可回收+可降解+再生)/包装总量", "%", "FY2025", "未核证", "目标≥75%"),
    ("KPI-08", "再生材料包装占比", "100%PCR再生材料重量/包装总量", "%", "FY2025", "未核证", "—"),
    ("KPI-09", "供应链社会责任审计覆盖率", "已完成有效审计/应审计供应商", "%", "FY2025年末", "已核证-有限保证", "分母=应审计64家"),
    ("KPI-10", "审计CAPA按期关闭率", "按期关闭CAPA/应关闭CAPA", "%", "FY2025", "已核证-有限保证", "分母=有发现项供应商数"),
    ("KPI-11", "员工女性占比", "女性在岗人数/(全职+实习)", "%", "2025年末", "未核证", "分母=132人；外包不计入"),
    ("KPI-12", "管理层女性占比", "管理层女性/管理层总数", "%", "2025年末", "未核证", "分母=总监及以上24人"),
    ("KPI-13", "技术研发岗女性占比", "技术研发女性/技术研发总数", "%", "2025年末", "未核证", "分母=46人"),
    ("KPI-14", "非中国籍员工占比", "非中国籍在岗/(全职+实习)", "%", "2025年末", "未核证", "分母=132人"),
    ("KPI-15", "社区投入总额", "现金捐赠+实物捐赠公允价值", "万元CNY", "FY2025", "部分核证", "现金已审计/实物公允未审计；志愿工时不计入"),
    ("KPI-16", "社区投入占营业收入比", "KPI-15/营业收入", "%", "FY2025", "跟随KPI-15", "分母=FY2025 ¥240.00百万/FY2024 ¥226.00百万(引用值)"),
]
put_table(ws5_k, 1, ["KPI编号", "指标名称", "计算口径(公式)", "单位", "期间", "核证状态", "口径备注"],
          KPI_DEFS, widths=[9, 30, 40, 14, 14, 18, 40])

ws5_v = wb5.create_sheet("第三方核证边界")
VERIFY_ROWS = [
    ["Scope1+Scope2(市场法与地理法)", "中诚信绿金认证(CGCA)", "ISAE3000有限保证", "FY2025合并口径，全部6场地", "2026-01-15", "已核证"],
    ["Scope3-头程运输/末端配送/商务差旅", "中诚信绿金认证(CGCA)", "ISAE3000有限保证", "4/6类别，承运商与差旅平台数据", "2026-01-15", "已核证"],
    ["Scope3-员工通勤/逆向物流", "—", "未核证", "HR出勤与退货中心估算模型", "—", "未核证(估算)"],
    ["包装可持续占比(KPI-06~08)", "—", "未核证", "供应商自报+到货抽检，未第三方鉴证", "—", "未核证"],
    ["供应链审计覆盖率(KPI-09/10)", "中诚信绿金认证(CGCA)", "ISAE3000有限保证", "对64家应审台账真实性抽样核验", "2026-01-15", "已核证"],
    ["员工多元(KPI-11~14)", "—", "未核证", "HRIS系统数据，未第三方鉴证", "—", "未核证"],
    ["社区投入-现金捐赠", "财务审计范围", "财务审计", "纳入年度财务报表审计", "2026-01-10", "已审计"],
    ["社区投入-实物捐赠公允价值", "—", "未审计", "按市场公允价评估，未经审计", "—", "未核证"],
]
put_table(ws5_v, 1, ["核证范围", "核证/审计机构", "保证类型", "核证边界", "报告/审计日", "状态"],
          VERIFY_ROWS, widths=[34, 24, 18, 40, 14, 14])

ws5_h = wb5.create_sheet("上期数据与更正口径变更")
HIST_ROWS = [
    ["更正-01", "社区投入总额(FY2024)", "原披露136.40万元 → 更正后158.40万元", "2025-06-18更正公告：漏计实物捐赠「冬季保暖包」公允价值22.00万元；同比分母用更正后158.40万元", "数据更正"],
    ["重述-01", "Scope3末端配送(FY2024)", "原披露1,193.60tCO2e → 重述1,312.96tCO2e", "核算模型v2→v3升级（末端配送因子4.00→4.40 tCO2e/万件）；Scope3合计由2,016.60重述为2,135.96tCO2e；同比分母用重述后", "口径重述"],
    ["口径变更-01", "员工女性占比(FY2024)", "2024披露50.43%(分母117人含实习) → 口径不变", "2025起明确「全职+实习」为唯一口径并追溯标注；2024年曾短暂按全职口径试算51.28%未对外发布，无需更正", "口径统一(未发布)"],
    ["目标值口径", "2025年度ESG目标", "目标值为管理层目标非承诺", "目标设定基准=2024重述后口径；未达成项须归因", "ESG-IR-07/08"],
]
put_table(ws5_h, 1, ["编号", "事项", "原披露→现行口径", "说明与处理", "类型"], HIST_ROWS, widths=[12, 26, 46, 60, 14])

ws5_r = wb5.create_sheet("编制规范ESG-IR-01~08")
RULES = [
    ("ESG-IR-01", "底稿八部分结构", "交付物须含：①核心ESG KPI摘要 ②碳排放与能源 ③包装可持续 ④供应链社会责任审计 ⑤员工多元与社区投入 ⑥2025目标达成与差距 ⑦投资者Q&A数据备查 ⑧口径与核证边界说明。", "全底稿"),
    ("ESG-IR-02", "KPI口径唯一性", "每个KPI须注明公式、分母、期间、单位、数据状态与核证状态；同名指标不得混用口径（如Scope2市场法/地理法、可持续含再生与不含再生）。", "全部KPI"),
    ("ESG-IR-03", "期间与同比标注", "报告期=FY2025；YoY=(本期-上期)/上期，分母=FY2024重述后披露值；单期值与累计值须显式标注；比率变化用pp(百分点)表述。", "全部同比指标"),
    ("ESG-IR-04", "币种与单位", "金额CNY万元主口径，涉外币须按USD/CNY=7.10折算对照；排放tCO2e、包装t、覆盖率/占比%；禁止中英文单位混写。", "全部数值"),
    ("ESG-IR-05", "上期一致性与更正", "更正公告后口径优先，原披露值不得引用；口径变更须显式标注新旧口径及生效期；重述值须给出重述原因。", "FY2024对照"),
    ("ESG-IR-06", "核证边界标注", "每个KPI必须标注核证状态：已核证-有限保证/已审计/部分核证/未核证；已核证项须给机构、标准(ISAE3000/财务审计)与边界期间；未核证项须说明原因。", "全部KPI"),
    ("ESG-IR-07", "目标达成量化", "2025年度ESG目标须逐项目标vs实际并给达成判定；未达成项须量化归因（量、价、结构分解）；目标值标注「管理层目标非承诺」。", "目标对照"),
    ("ESG-IR-08", "预测与免责声明", "展望性内容（目标、路径、净零愿景）须附免责声明：管理层目标非承诺、不构成业绩预测；历史数据未经审计部分须标注。", "Q&A与展望"),
]
put_table(ws5_r, 1, ["规范编号", "规范名称", "规范全文", "适用范围"], RULES, widths=[12, 20, 100, 14])

ws5_t = wb5.create_sheet("2025年度ESG目标")
tgt_rows = []
for name, target, actual, verdict, note in TARGETS:
    tgt_rows.append([name, target, actual, verdict, note])
tgt_rows.append(["目标达成汇总", f"{len(TARGETS)}项", f"{TARGET_MET}项达成/1项未达成", "—", f"未达成=碳排放强度{INTENSITY_REV:.2f}>{12.00:.2f}，归因末端配送件数增长与空运占比上升"])
put_table(ws5_t, 1, ["目标指标", "2025目标", "2025实际", "判定", "说明"], tgt_rows, widths=[34, 20, 18, 10, 52])
wb5.save(os.path.join(ATT, "附件05_ESG_KPI口径核证边界与编制规范.xlsx"))


# =====================================================================
# 写交付物：2025可持续发展专项投资者沟通材料数据底稿.xlsx（7 Sheets，含真实公式）
# =====================================================================
wb_del = openpyxl.Workbook()

# Sheet1: 核心ESG KPI摘要
ws = wb_del.active
ws.title = "核心ESG_KPI摘要"
write_title(ws, f"棉朵BloomBaby 2025 可持续发展/ESG 专项投资者沟通材料数据底稿 — 核心KPI摘要（{PERIOD} vs {PRIOR}）", 9)
put_note(ws, 2, f"编制基准日 {ASOF} | 披露口径 Scope2=市场法 | 金额CNY万元 | 同比分母={PRIOR}重述后披露值（ESG-IR-03/05）")
KPI_SUMMARY = [
    ["碳排放总量(市场法口径)", G_T25, "tCO2e", f"{G_T24}", "YoY", G_YOY, "部分核证", "Scope1+Scope2市场法+Scope3"],
    ["碳排放总量(地理位置法)", G_T25_LOC, "tCO2e", f"{s1_24 + s2_24_loc + s3_24}", "对照", pct(G_T25_LOC - (s1_24 + s2_24_loc + s3_24), (s1_24 + s2_24_loc + s3_24)), "部分核证", "对照口径不作主同比"],
    ["碳排放强度-每百万元营收", INTENSITY_REV, "tCO2e/百万元", INTENSITY_REV_24, "YoY", pct(INTENSITY_REV - INTENSITY_REV_24, INTENSITY_REV_24), "跟随总量", f"分母=经审计营收FY2025 ¥{REVENUE_CNY_M}/FY2024 ¥{REVENUE_CNY_M_24}百万元"],
    ["碳排放强度-每万件出库", INTENSITY_UNIT, "tCO2e/万件", INTENSITY_UNIT_P, "YoY", pct(INTENSITY_UNIT - INTENSITY_UNIT_P, INTENSITY_UNIT_P), "跟随总量", "分母=356.8万件出库"],
    ["绿电采购占比", GREEN_SHARE, "%", 0.0, "新增", "—", "未核证", "120/1214MWh，2024为0"],
    ["可回收或可降解包装占比", PKG_RECYCLE_OR_BIO_PCT, "%", PKG_RECYCLE_OR_BIO_PCT_24, "YoY", pct(PKG_RECYCLE_OR_BIO_PCT - PKG_RECYCLE_OR_BIO_PCT_24, PKG_RECYCLE_OR_BIO_PCT_24), "未核证", "分母=415.6t包装毛重"],
    ["可持续包装占比(含再生)", PKG_SUST_PCT, "%", PKG_SUST_PCT_24, "YoY", pct(PKG_SUST_PCT - PKG_SUST_PCT_24, PKG_SUST_PCT_24), "未核证", "目标≥75%"],
    ["供应链社会责任审计覆盖率", SUP_COVER, "%", SUP_COVER_24, "YoY", pct(SUP_COVER - SUP_COVER_24, SUP_COVER_24), "已核证-有限保证", "52/64家"],
    ["审计CAPA按期关闭率", CAPA_RATE, "%", "—", "新增", "—", "已核证-有限保证", "分母=有发现项供应商"],
    ["员工女性占比(全职+实习)", EMP_FEMALE_PCT, "%", EMP_FEMALE_PCT_24, "YoY", pct(EMP_FEMALE_PCT - EMP_FEMALE_PCT_24, EMP_FEMALE_PCT_24), "未核证", "分母=132人"],
    ["管理层女性占比", EMP_FEMALE_PCT_MGMT, "%", EMP_FEMALE_PCT_MGMT_24, "YoY", pct(EMP_FEMALE_PCT_MGMT - EMP_FEMALE_PCT_MGMT_24, EMP_FEMALE_PCT_MGMT_24), "未核证", "分母=24人"],
    ["技术研发岗女性占比", EMP_FEMALE_PCT_TECH, "%", EMP_FEMALE_PCT_TECH_24, "YoY", pct(EMP_FEMALE_PCT_TECH - EMP_FEMALE_PCT_TECH_24, EMP_FEMALE_PCT_TECH_24), "未核证", "分母=46人"],
    ["非中国籍员工占比", EMP_NONCN_PCT, "%", EMP_NONCN_PCT_24, "YoY", pct(EMP_NONCN_PCT - EMP_NONCN_PCT_24, EMP_NONCN_PCT_24), "未核证", "分母=132人"],
    ["社区投入总额", COMM_TOTAL_25, "万元CNY", COMM_TOTAL_24_FIX, "YoY", COMM_YOY, "部分核证", "分母=2024更正后158.40万元"],
    ["社区投入占营业收入比", COMM_SHARE_REV, "%", pct(COMM_TOTAL_24_FIX * 10000, REVENUE_CNY_M_24 * 1000000), "YoY", pct(COMM_SHARE_REV - pct(COMM_TOTAL_24_FIX * 10000, REVENUE_CNY_M_24 * 1000000), pct(COMM_TOTAL_24_FIX * 10000, REVENUE_CNY_M_24 * 1000000)), "跟随投入", f"分母=FY2025 ¥{REVENUE_CNY_M}百万元"],
]
put_table(ws, 4, ["KPI指标", "FY2025值", "单位", "FY2024值(重述后)", "标注类型", "同比%", "核证状态", "口径说明"],
          KPI_SUMMARY, fmts={2: "#,##0.00", 4: "#,##0.00", 6: "0.00"},
          widths=[32, 14, 14, 16, 9, 9, 18, 36])

# Sheet2: 碳排放与能源（含公式）
ws2d = wb_del.create_sheet("碳排放与能源")
write_title(ws2d, "碳排放分Scope明细与强度测算（FY2025 vs FY2024，tCO2e）", 10)
put_note(ws2d, 2, f"披露口径=Scope1+Scope2市场法+Scope3；地理位置法Scope2={s2_25_loc} vs 市场法={s2_25_mkt}（绿电核销差额{f2(s2_25_loc - s2_25_mkt)}）。")
r2 = put_table(ws2d, 4, ["排放范围", "明细项", "2025排放量tCO2e", "2024排放量tCO2e(重述后)", "核证状态", "口径说明"],
               [["Scope1直接排放", r[0], f2(r[2] * r[3] / 1000.0), f2(r[4] * r[5] / 1000.0), "已核证", r[6]] for r in SCOPE1_DEF] +
               [["Scope1合计", "—", s1_25, s1_24, "已核证", "班车+货车+燃气"]])
r2 = put_table(ws2d, r2 + 1, ["排放范围", "明细项", "2025排放量tCO2e", "2024排放量tCO2e(重述后)", "核证状态", "口径说明"],
               [["Scope2电力-市场法", r[0], r[7], r[11], "已核证", f"{r[1]} {r[2]} 用电{r[4]}MWh(绿电{r[5]})"] for r in rows2] +
               [["Scope2合计-市场法", "—", s2_25_mkt, s2_24_mkt, "已核证", "市场法为披露口径"],
                ["Scope2合计-地理位置法", "—", s2_25_loc, s2_24_loc, "已核证", "对照口径"],
                ["Scope2地理法-市场法差额", "绿电核销贡献", f2(s2_25_loc - s2_25_mkt), f2(s2_24_loc - s2_24_mkt), "—", "绿电120MWh×0.5810"]])
s3_rows_d = [["Scope3-" + r[0], f"{r[1]}：{r[2]}×{r[3]}", S3_25[i], S3_24[i], r[6], r[7]] for i, r in enumerate(SCOPE3_DEF)]
r2 = put_table(ws2d, r2 + 1, ["排放范围", "明细项", "2025排放量tCO2e", "2024排放量tCO2e(重述后)", "核证状态", "口径说明"],
               s3_rows_d +
               [["Scope3合计", "—", s3_25, s3_24, "部分核证", "通勤/逆向物流未核证"]])
# 汇总与强度（公式）
r2 += 1
ws2d.cell(row=r2, column=1, value="汇总与强度测算").font = SECT_FONT
put_table(ws2d, r2 + 1,
          ["指标", "2025值", "2024值(重述后)", "同比%", "口径/分母", "核证状态"],
          [["碳排放总量(市场法)", G_T25, G_T24, G_YOY, "S1+S2市场法+S3", "部分核证"],
           ["碳排放总量(地理位置法)", G_T25_LOC, s1_24 + s2_24_loc + s3_24, pct(G_T25_LOC - (s1_24 + s2_24_loc + s3_24), (s1_24 + s2_24_loc + s3_24)), "S1+S2地理法+S3", "部分核证"],
           ["强度-每百万元营收", INTENSITY_REV, INTENSITY_REV_24, pct(INTENSITY_REV - INTENSITY_REV_24, INTENSITY_REV_24), f"分母=FY2025 ¥{REVENUE_CNY_M}/FY2024 ¥{REVENUE_CNY_M_24}百万元", "跟随总量"],
           ["强度-每万件出库", INTENSITY_UNIT, INTENSITY_UNIT_P, pct(INTENSITY_UNIT - INTENSITY_UNIT_P, INTENSITY_UNIT_P), "分母=356.8万件", "跟随总量"],
           ["绿电采购占比", GREEN_SHARE, 0.0, "—", "120/1214MWh", "未核证"]],
          fmts={2: "#,##0.00", 3: "#,##0.00", 4: "0.00"}, widths=[30, 14, 16, 10, 26, 14])
# 在表格下方加真实公式示例区（引用本表实际单元格）
fr = r2 + 9
ws2d.cell(row=fr, column=1, value="复算公式（Excel）").font = SECT_FONT
put_table(ws2d, fr + 1,
          ["公式项", "公式", "结果", "说明"],
          [["Scope1合计", "=SUM(C5:C7)", s1_25, "三项直接排放(C5:C7)加总=本表C8"],
           ["Scope2市场法合计", "=SUM(C11:C16)", s2_25_mkt, "六场地市场法排放(C11:C16)加总=本表C17"],
           ["Scope3合计", "=SUM(C22:C27)", s3_25, "六类价值链排放(C22:C27)加总=本表C28"],
           ["碳排放总量(市场法)", "=C8+C17+C28", G_T25, "S1合计+S2市场法合计+S3合计"],
           ["强度-每百万元营收", "=B32/240", INTENSITY_REV, "B32总量÷FY2025经审计营收240.00百万元"]],
          widths=[28, 18, 14, 44])

# Sheet3: 包装可持续占比（公式）
ws3d = wb_del.create_sheet("包装可持续占比")
write_title(ws3d, "包装材质可持续属性占比（FY2025 vs FY2024，分母=出库包装毛重）", 8)
put_note(ws3d, 2, "属性四分类互斥：可回收/可降解/再生材料/其他常规；占比=属性重量/当年总用量。")
r3 = put_table(ws3d, 4, ["包装类型", "材质", "可持续属性", "2025用量t", "2024用量t", "2025占比%", "2024占比%", "口径说明"],
               [[p[0], p[1], p[2], p[3], p[4], pct(p[3], PACK_25), pct(p[4], PACK_24), p[5]] for p in PACK_DEF] +
               [["合计", "—", "—", PACK_25, PACK_24, 100.0, 100.0, "—"]],
               fmts={4: "#,##0.0", 5: "#,##0.0", 6: "0.00", 7: "0.00"}, widths=[14, 22, 12, 12, 12, 10, 10, 32])
r3 += 1
ws3d.cell(row=r3, column=1, value="属性汇总与目标对照").font = SECT_FONT
r3 = put_table(ws3d, r3 + 1,
               ["属性口径", "2025用量t", "2024用量t", "2025占比%", "2024占比%", "2025目标", "达成判定", "归因/说明"],
               [["可回收包装", pack_attr_sum(3, {"可回收"}), pack_attr_sum(4, {"可回收"}), pct(pack_attr_sum(3, {"可回收"}), PACK_25), pct(pack_attr_sum(4, {"可回收"}), PACK_24), "—", "—", "纸箱原生纸+填充纸"],
                ["可降解包装", pack_attr_sum(3, {"可降解"}), pack_attr_sum(4, {"可降解"}), pct(pack_attr_sum(3, {"可降解"}), PACK_25), pct(pack_attr_sum(4, {"可降解"}), PACK_24), "—", "—", "PLA/PBAT/纸浆模塑"],
                ["再生材料包装", PKG_RECYCLED_25, PKG_RECYCLED_24, PKG_RECYCLED_PCT, pct(PKG_RECYCLED_24, PACK_24), "—", "—", "100%PCR再生瓦楞纸"],
                ["可回收或可降解合计", PKG_RECYCLE_OR_BIO_25, PKG_RECYCLE_OR_BIO_24, PKG_RECYCLE_OR_BIO_PCT, PKG_RECYCLE_OR_BIO_PCT_24, "—", "—", "—"],
                ["可持续包装合计(含再生)", PKG_SUST_25, PKG_SUST_24, PKG_SUST_PCT, PKG_SUST_PCT_24, ">=75.0%", "达成", "再生纸箱切换+PLA袋放量"]],
               fmts={2: "#,##0.0", 3: "#,##0.0", 4: "0.00", 5: "0.00"}, widths=[26, 12, 12, 11, 11, 10, 10, 34])
r3 = put_table(ws3d, r3 + 1,
               ["辅助指标", "数值", "单位", "口径说明"],
               [["单件包装重量(出库)", PKG_PER_UNIT, "kg/件", f"={PACK_25}t÷{SHIP_UNITS_WAN}万件=0.1165"]],
               fmts={2: "0.0000"}, widths=[26, 12, 10, 40])
fr3 = r3 + 2
put_table(ws3d, fr3,
          ["公式项", "公式", "结果", "说明"],
          [["可回收或可降解占比%", "=(B20+B21)/B16*100", PKG_RECYCLE_OR_BIO_PCT, "(可回收186.6+可降解35.5)÷总量415.6"],
           ["可持续包装占比%", "=(B20+B21+B22)/B16*100", PKG_SUST_PCT, "(可回收+可降解+再生)÷总量"],
           ["单件包装重量kg/件", "=B16*1000/3568000", PKG_PER_UNIT, "总用量t→kg÷出库件数"]],
          widths=[26, 24, 12, 44])

# Sheet4: 供应链社会责任审计（公式）
ws4d = wb_del.create_sheet("供应链社会责任审计")
write_title(ws4d, "供应链社会责任审计覆盖率与发现项（FY2025年末）", 8)
put_note(ws4d, 2, "应审计=采购额≥200万 或 关键物料/食品接触/劳工密集类目；覆盖率=已完成有效审计/应审计64家。")
r4 = put_table(ws4d, 4, ["审计标准", "已完成家数", "占已审%", "重大不符合项", "一般不符合项", "CAPA按期关闭", "CAPA整改中", "说明"],
               [[std, sum(1 for s in audited_list if s["audit_std"] == std),
                 pct(sum(1 for s in audited_list if s["audit_std"] == std), SUP_DONE),
                 sum(s["major"] for s in audited_list if s["audit_std"] == std),
                 sum(s["minor"] for s in audited_list if s["audit_std"] == std),
                 sum(1 for s in audited_list if s["audit_std"] == std and s["capa"] in ("已按期关闭", "已关闭(提前)")),
                 sum(1 for s in audited_list if s["audit_std"] == std and s["capa"] == "整改中"),
                 "BSCI=业务社会合规倡议;SMETA=SEDEX;ERSA=反恐认证"] for std in AUDIT_STDS] +
               [["合计", SUP_DONE, 100.0, int(SUP_MAJOR), int(SUP_MINOR), CAPA_ON_TIME, sum(1 for s in audited_list if s["capa"] == "整改中"), "—"]],
               fmts={2: "0", 3: "0.00", 4: "0", 5: "0", 6: "0", 7: "0"}, widths=[24, 12, 10, 14, 14, 14, 12, 36])
r4 += 1
ws4d.cell(row=r4, column=1, value="覆盖率与发现项汇总").font = SECT_FONT
r4 = put_table(ws4d, r4 + 1,
               ["指标", "2025值", "2024值", "同比/对照", "口径说明"],
               [["供应商总数(在册)", SUP_TOTAL, "—", "—", "合并口径"],
                ["应审计供应商数", SUP_SHOULD, 58, "+6家", "新增采购越线+新签关键类目"],
                ["已完成有效审计数", SUP_DONE, 46, "+6家", "近24个月内完成"],
                ["审计覆盖率", SUP_COVER, SUP_COVER_24, f"+{f2(SUP_COVER - SUP_COVER_24)}pp", "=52/64 vs 46/58"],
                ["重大不符合项合计", int(SUP_MAJOR), "—", "—", "已按期关闭+整改中"],
                ["一般不符合项合计", int(SUP_MINOR), "—", "—", "—"],
                ["CAPA按期关闭率", CAPA_RATE, "—", "—", f"={CAPA_ON_TIME}/{CAPA_TOTAL}有发现项供应商"]],
               fmts={2: "#,##0.00", 3: "#,##0.00", 4: "0.00"}, widths=[30, 14, 14, 14, 36])
# 未完成12家原因分布
r4 += 1
ws4d.cell(row=r4, column=1, value="应审计未完成12家原因分布").font = SECT_FONT
reason_counts = defaultdict(int)
for s in pending_list:
    for key, label in [("新签合同<12个月", "新签排期"), ("上轮审计CAPA整改未关闭", "CAPA复审"), ("审计机构档期冲突", "档期顺延")]:
        if key in s["note"]:
            reason_counts[label] += 1
            break
r4 = put_table(ws4d, r4 + 1, ["未完成原因", "家数", "占未完成%", "计划完成时点", "说明"],
               [[k, reason_counts.get(k, 0), pct(reason_counts.get(k, 0), len(pending_list)), ddl, "顺延不视为豁免，纳入2026Q1审计计划"]
                for k, ddl in [("新签排期", "2026Q1"), ("CAPA复审", "2026Q1"), ("档期顺延", "2026Q1")]],
               fmts={2: "0", 3: "0.00"}, widths=[20, 10, 12, 14, 44])
fr4 = r4 + 2
put_table(ws4d, fr4, ["公式项", "公式", "结果", "说明"],
          [["审计覆盖率%", "=B15/B14*100", SUP_COVER, "已完成52÷应审计64（汇总表B15/B14）"],
           ["CAPA按期关闭率%", "=F9/(F9+G9)*100", CAPA_RATE, "按期关闭÷(按期关闭+整改中)，见标准分布合计行"]],
          widths=[24, 20, 12, 44])

# Sheet5: 员工多元与社区投入（公式）
ws5d = wb_del.create_sheet("员工多元与社区投入")
write_title(ws5d, "员工多元构成与社区投入（FY2025，分母=全职+实习132人）", 7)
r5 = put_table(ws5d, 4, ["维度", "类别", "2025人数/金额", "2025占比%", "2024对照", "核证状态", "口径说明"],
               [["性别", "女性(全体在岗)", EMP_FEMALE, EMP_FEMALE_PCT, f"59人/{EMP_FEMALE_PCT_24}%", "未核证", "71/132"],
                ["性别", "男性(全体在岗)", EMP_MALE, pct(EMP_MALE, EMP_TOTAL), "58人", "未核证", "61/132"],
                ["性别", "女性(管理层24人)", MGMT_FEMALE, EMP_FEMALE_PCT_MGMT, f"8人/{EMP_FEMALE_PCT_MGMT_24}%", "未核证", "9/24"],
                ["性别", "女性(技术研发46人)", TECH_FEMALE, EMP_FEMALE_PCT_TECH, f"15人/{EMP_FEMALE_PCT_TECH_24}%", "未核证", "18/46"],
                ["国籍/地区", "非中国籍合计", NON_CN, EMP_NONCN_PCT, f"28人/{EMP_NONCN_PCT_24}%", "未核证", "越南14+德国8+美国6+其他6=34"],
                ["雇佣类型", "全职+实习", EMP_TOTAL, 100.0, "117人", "—", "外包峰值50不计入"],
                ["社区投入", "现金捐赠合计", COMM_CASH, "—", "—", "已审计", "万元CNY"],
                ["社区投入", "实物捐赠公允价值", COMM_KIND, "—", "—", "未核证", "万元CNY"],
                ["社区投入", "总额", COMM_TOTAL_25, COMM_SHARE_REV, f"{COMM_TOTAL_24_FIX}万元/{pct(COMM_TOTAL_24_FIX*10000, REVENUE_CNY_M_24*1000000)}%", "部分核证", "占营收比0.82%"]],
               fmts={4: "0.00", 5: "0.00"}, widths=[14, 24, 16, 11, 22, 12, 30])
r5 += 1
ws5d.cell(row=r5, column=1, value="社区投入项目明细").font = SECT_FONT
r5 = put_table(ws5d, r5 + 1, ["项目ID", "项目名称", "类型", "金额万元", "日期", "合作方", "受益人群"],
               [[c[0], c[1], c[2], c[3], c[5], c[6], c[7]] for c in COMMUNITY_DEF] +
               [["合计", "—", "现金+实物", COMM_TOTAL_25, "—", "—", f"不含志愿工时{VOL_HOURS}h(参考折算{VOL_EQ}万元)"]],
               fmts={4: "#,##0.00"}, widths=[9, 30, 20, 12, 22, 18, 20])
fr5 = r5 + 2
put_table(ws5d, fr5, ["公式项", "公式", "结果", "说明"],
          [["员工女性占比%", "=C5/132*100", EMP_FEMALE_PCT, "女性71÷在岗132（首表C5）"],
           ["社区投入总额万元", "=SUM(D17:D22)", COMM_TOTAL_25, "六项目金额(D17:D22)加总=明细表D23"],
           ["人均社区投入元", "=C13*10000/132", COMM_PER_CAP, "总额万元→元÷132人（首表C13）"]],
          widths=[26, 20, 14, 44])

# Sheet6: 口径与核证边界说明
ws6 = wb_del.create_sheet("口径与核证边界说明")
write_title(ws6, "ESG KPI口径、第三方核证边界与上期更正记录（ESG-IR-01~08）", 7)
r6 = put_table(ws6, 3, ["KPI编号", "指标", "计算口径", "单位", "期间", "核证状态", "口径备注"],
               [[k[0], k[1], k[2], k[3], k[4], k[5], k[6]] for k in KPI_DEFS],
               widths=[9, 30, 38, 14, 14, 18, 38])
r6 += 1
ws6.cell(row=r6, column=1, value="第三方核证边界").font = SECT_FONT
r6 = put_table(ws6, r6 + 1, ["核证范围", "机构", "保证类型", "边界", "日期", "状态"],
               [[v[0], v[1], v[2], v[3], v[4], v[5]] for v in VERIFY_ROWS], widths=[36, 24, 18, 40, 14, 16])
r6 += 1
ws6.cell(row=r6, column=1, value="上期数据更正与口径变更").font = SECT_FONT
put_table(ws6, r6 + 1, ["编号", "事项", "原披露→现行", "说明", "类型"],
          [[h[0], h[1], h[2], h[3], h[4]] for h in HIST_ROWS], widths=[12, 26, 44, 58, 12])

# Sheet7: Q&A数据备查
ws7 = wb_del.create_sheet("Q&A数据备查")
write_title(ws7, "投资者 ESG Q&A 数据备查（答案均可由本底稿/附件独立复算）", 4)
QA_ROWS = [
    ["Q1", "2025年碳排放总量与强度是多少？与上年比如何？",
     f"披露口径总量{G_T25:,.2f} tCO2e（Scope1 {s1_25:,.2f}+Scope2市场法{s2_25_mkt:,.2f}+Scope3 {s3_25:,.2f}），YoY{G_YOY:+.2f}%；强度{INTENSITY_REV:.2f} tCO2e/百万元营收（目标≤12.00未达成，归因末端配送件数增长与空运占比上升）；每万件出库{INTENSITY_UNIT:.2f} tCO2e。地理位置法口径{G_T25_LOC:,.2f} tCO2e作对照。"],
    ["Q2", "Scope3占比多高？哪些类别已核证？",
     f"Scope3占{pct(s3_25, G_T25):.2f}%（{s3_25:,.2f}/{G_T25:,.2f}），其中末端配送{S3_25[2]:,.2f} tCO2e为最大项；已核证类别=头程海运/空运/末端配送/商务差旅（4/6），未核证=员工通勤{S3_25[3]:,.2f}、逆向物流{S3_25[5]:,.2f}（估算）。"],
    ["Q3", "可持续包装占比与2025目标达成情况？",
     f"可持续包装（含再生）占比{PKG_SUST_PCT:.2f}%（{PKG_SUST_25:,.1f}/{PACK_25:,.1f}t），达成≥75%目标；其中可回收{pack_attr_sum(3, {'可回收'}):,.1f}t+可降解{pack_attr_sum(3, {'可降解'}):,.1f}t+再生{PKG_RECYCLED_25:,.1f}t；其他常规{pack_attr_sum(3, {'其他常规'}):,.1f}t主要为PE/EPE与覆膜标签。2024年{PKG_SUST_PCT_24:.2f}%。"],
    ["Q4", "供应链社会责任审计覆盖率？未完成的12家如何处理？",
     f"覆盖率{SUP_COVER:.2f}%（{SUP_DONE}/{SUP_SHOULD}家），较2024年{SUP_COVER_24:.2f}%提升{f2(SUP_COVER - SUP_COVER_24):.2f}pp；未完成12家=新签排期4+CAPA复审4+档期顺延4，全部纳入2026Q1计划不视为豁免；CAPA按期关闭率{CAPA_RATE:.2f}%（{CAPA_ON_TIME}/{CAPA_TOTAL}有发现项供应商）。"],
    ["Q5", "员工多元指标表现？外包客服是否计入？",
     f"在岗口径{EMP_TOTAL}人（全职{EMP_FTE}+实习{EMP_INTERN}）：女性占比{EMP_FEMALE_PCT:.2f}%（{EMP_FEMALE}/{EMP_TOTAL}）、管理层女性{EMP_FEMALE_PCT_MGMT:.2f}%（{MGMT_FEMALE}/{MGMT_TOTAL}）、技术研发女性{EMP_FEMALE_PCT_TECH:.2f}%（{TECH_FEMALE}/{TECH_TOTAL}）、非中国籍{EMP_NONCN_PCT:.2f}%（{NON_CN}/{EMP_TOTAL}）；Q4外包客服峰值{EMP_OUTSOURCE_PEAK}人不计入分母单独披露。"],
    ["Q6", "2025社区投入多少？与上年可比吗？",
     f"总额{COMM_TOTAL_25:,.2f}万元CNY（现金{COMM_CASH:,.2f}+实物公允{COMM_KIND:,.2f}），占营收{COMM_SHARE_REV:.2f}%、人均{COMM_PER_CAP:,.0f}元；同比{COMM_YOY:+.2f}%（分母=2024更正后{COMM_TOTAL_24_FIX}万元，原披露{COMM_TOTAL_24_ORIG}万元已按2025-06-18更正公告作废）。志愿工时{VOL_HOURS:,}小时单独披露不计入总额。"],
    ["Q7", "哪些ESG数据经过第三方核证？未核证数据如何使用？",
     "已核证-有限保证（CGCA/ISAE3000）：Scope1+Scope2+Scope3之4类别、供应链审计覆盖率；已审计：现金捐赠；未核证：包装占比、员工多元、实物捐赠公允、Scope3通勤与逆向物流——对外引用未核证数据须显式标注并说明估算口径。"],
]
put_table(ws7, 3, ["编号", "投资者问题", "底稿数据备查答案（含出处）"], QA_ROWS, widths=[7, 44, 100])

del_path = os.path.join(DEL, "2025可持续发展专项投资者沟通材料数据底稿.xlsx")
wb_del.save(del_path)


# =====================================================================
# 独立回读验证（从落盘 xlsx 复算，校验 0 误差）
# =====================================================================
def verify_from_disk():
    w1 = openpyxl.load_workbook(os.path.join(ATT, "附件01_碳排放与能源消耗底表.xlsx"), data_only=True)
    w2 = openpyxl.load_workbook(os.path.join(ATT, "附件02_包装用量与可持续材料数据.xlsx"), data_only=True)
    w3 = openpyxl.load_workbook(os.path.join(ATT, "附件03_供应链社会责任审计台账.xlsx"), data_only=True)
    w4 = openpyxl.load_workbook(os.path.join(ATT, "附件04_员工构成与社区投入数据.xlsx"), data_only=True)
    wd = openpyxl.load_workbook(del_path)

    # 附件01 Scope1/2/3 复算
    s1_rows = list(w1["Scope1直接排放"].iter_rows(min_row=2, values_only=True))
    assert abs(sum2([r[4] for r in s1_rows[:-1]]) - s1_25) < 0.02
    s2_rows = list(w1["Scope2电力"].iter_rows(min_row=2, values_only=True))
    assert len(s2_rows) == 7
    s3_rows = list(w1["Scope3价值链"].iter_rows(min_row=2, values_only=True))
    assert abs(sum2([r[4] for r in s3_rows[:-1]]) - s3_25) < 0.02
    assert abs((s1_25 + s2_25_mkt + s3_25) - G_T25) < 0.02

    # 附件02 包装复算
    p_rows = list(w2["包装材质明细"].iter_rows(min_row=2, values_only=True))
    assert abs(sum2([r[3] for r in p_rows[:-1]]) - PACK_25) < 0.02
    assert abs(sum2([r[3] for r in p_rows[:-1] if r[2] in ("可回收", "可降解", "再生材料")]) - PKG_SUST_25) < 0.02

    # 附件03 审计复算
    sup_rows = list(w3["供应商审计明细"].iter_rows(min_row=2, values_only=True))
    assert len(sup_rows) == SUP_TOTAL
    assert sum(1 for r in sup_rows if r[5] == "是") == SUP_SHOULD
    assert sum(1 for r in sup_rows if r[6] == "已完成") == SUP_DONE

    # 附件04 员工/社区复算
    c_rows = list(w4["社区投入明细"].iter_rows(min_row=2, values_only=True))
    assert abs(sum2([r[3] for r in c_rows if isinstance(r[3], (int, float)) and r[0] != "合计" and not str(r[0]).startswith("参考")]) - COMM_TOTAL_25) < 0.02

    # 交付物含 7 个 Sheet 且含公式
    assert len(wd.sheetnames) == 7
    formula_cells = 0
    for sn in wd.sheetnames:
        for row in wd[sn].iter_rows():
            for c in row:
                if isinstance(c.value, str) and c.value.startswith("="):
                    formula_cells += 1
    assert formula_cells >= 3, f"deliverable formulas={formula_cells}"


verify_from_disk()


# =====================================================================
# 输出 stats.json
# =====================================================================
stats = {
    "scenario": {
        "brand": "棉朵BloomBaby",
        "period": PERIOD,
        "prior": PRIOR,
        "asof": ASOF,
        "fx_usd_cny": float(FX_USD_CNY),
        "revenue_cny_million": REVENUE_CNY_M,
        "revenue_cny_million_prior": REVENUE_CNY_M_24,
        "ship_units_wan": SHIP_UNITS_WAN,
        "ship_units_wan_prior": SHIP_UNITS_WAN_P,
        "scope": "ESG专项投资者沟通材料数据底稿（非经营业绩）",
        "entities": ["棉朵科技有限公司", "棉朵（上海）母婴科技有限公司", "棉朵BloomBaby Europe GmbH", "棉朵BloomBaby Mexico S.A."],
    },
    "carbon": {
        "scope1_2025": s1_25, "scope1_2024": s1_24,
        "scope2_location_2025": s2_25_loc, "scope2_market_2025": s2_25_mkt,
        "scope2_location_2024": s2_24_loc, "scope2_market_2024": s2_24_mkt,
        "scope3_2025": s3_25, "scope3_2024_restated": s3_24,
        "scope3_2024_original": f2(s3_24 - S3_24[2] + f2(SHIP_UNITS_WAN_P * 4.00)),
        "scope3_2024_restatement_delta": f2(S3_24[2] - f2(SHIP_UNITS_WAN_P * 4.00)),
        "scope3_share_pct": pct(s3_25, G_T25),
        "total_market_2025": G_T25, "total_location_2025": G_T25_LOC, "total_2024": G_T24,
        "yoy_pct": G_YOY,
        "intensity_per_mn_cny": INTENSITY_REV, "intensity_per_wan_units": INTENSITY_UNIT,
        "intensity_per_mn_cny_2024": INTENSITY_REV_24, "intensity_per_mn_cny_yoy_pct": pct(INTENSITY_REV - INTENSITY_REV_24, INTENSITY_REV_24),
        "intensity_per_wan_units_2024": INTENSITY_UNIT_P,
        "green_power_mwh": green_25, "total_elec_mwh": elec_25, "green_share_pct": GREEN_SHARE,
        "target_intensity": 12.0, "target_met": False,
    },
    "packaging": {
        "total_2025_t": PACK_25, "total_2024_t": PACK_24,
        "recyclable_t": pack_attr_sum(3, {"可回收"}), "biodegradable_t": pack_attr_sum(3, {"可降解"}),
        "recycled_t": PKG_RECYCLED_25, "conventional_t": pack_attr_sum(3, {"其他常规"}),
        "recycle_or_bio_pct": PKG_RECYCLE_OR_BIO_PCT, "sustainable_pct": PKG_SUST_PCT,
        "recycled_pct": PKG_RECYCLED_PCT, "per_unit_kg": PKG_PER_UNIT,
        "sustainable_pct_2024": PKG_SUST_PCT_24, "target": 75.0, "target_met": True,
    },
    "supplier_audit": {
        "suppliers_total": SUP_TOTAL, "should_audit": SUP_SHOULD, "audited": SUP_DONE,
        "pending": SUP_SHOULD - SUP_DONE, "coverage_pct": SUP_COVER,
        "coverage_2024_pct": SUP_COVER_24, "major_findings": int(SUP_MAJOR),
        "minor_findings": int(SUP_MINOR), "capa_on_time": CAPA_ON_TIME, "capa_total": CAPA_TOTAL,
        "capa_rate_pct": CAPA_RATE, "target": 80.0, "target_met": True,
        "pending_reasons": {k: reason_counts.get(k, 0) for k in ["新签排期", "CAPA复审", "档期顺延"]},
        "std_dist": {std: sum(1 for s in audited_list if s["audit_std"] == std) for std in AUDIT_STDS},
    },
    "workforce_community": {
        "headcount": EMP_TOTAL, "fte": EMP_FTE, "intern": EMP_INTERN, "outsourced_peak": EMP_OUTSOURCE_PEAK,
        "female": EMP_FEMALE, "female_pct": EMP_FEMALE_PCT,
        "mgmt_female_pct": EMP_FEMALE_PCT_MGMT, "tech_female_pct": EMP_FEMALE_PCT_TECH,
        "non_cn_pct": EMP_NONCN_PCT,
        "female_pct_2024": EMP_FEMALE_PCT_24, "mgmt_female_pct_2024": EMP_FEMALE_PCT_MGMT_24,
        "tech_female_pct_2024": EMP_FEMALE_PCT_TECH_24, "non_cn_pct_2024": EMP_NONCN_PCT_24,
        "community_total_wan": COMM_TOTAL_25, "community_cash_wan": COMM_CASH, "community_kind_wan": COMM_KIND,
        "community_2024_original": COMM_TOTAL_24_ORIG, "community_2024_restated": COMM_TOTAL_24_FIX,
        "community_yoy_pct": COMM_YOY, "community_rev_share_pct": COMM_SHARE_REV,
        "community_rev_share_pct_2024": pct(COMM_TOTAL_24_FIX * 10000, REVENUE_CNY_M_24 * 1000000),
        "community_per_capita_cny": COMM_PER_CAP, "volunteer_hours": VOL_HOURS,
        "target_wan": 180.0, "target_met": True,
    },
    "targets": [{"name": t[0], "target": t[1], "actual": t[2], "verdict": t[3]} for t in TARGETS],
    "targets_met": TARGET_MET, "targets_total": len(TARGETS),
}

stats_path = os.path.join(TMP, "stats.json")
with open(stats_path, "w", encoding="utf-8") as f:
    json.dump(stats, f, ensure_ascii=False, indent=1)

print("Generated attachments:", sorted(os.listdir(ATT)))
print("Generated deliverables:", sorted(os.listdir(DEL)))
print("Summary:")
print(f"  Carbon total(mkt)={G_T25} tCO2e (loc={G_T25_LOC}), YoY={G_YOY}%, intensity={INTENSITY_REV} t/MnCNY, {INTENSITY_UNIT} t/万件")
print(f"  Packaging={PACK_25}t, sustainable={PKG_SUST_PCT}%, recycle_or_bio={PKG_RECYCLE_OR_BIO_PCT}%")
print(f"  Supplier audit={SUP_DONE}/{SUP_SHOULD}={SUP_COVER}%, CAPA={CAPA_RATE}%")
print(f"  Female={EMP_FEMALE_PCT}%, mgmt={EMP_FEMALE_PCT_MGMT}%, tech={EMP_FEMALE_PCT_TECH}%, nonCN={EMP_NONCN_PCT}%")
print(f"  Community={COMM_TOTAL_25}万 (YoY={COMM_YOY}%), per-capita={COMM_PER_CAP}元")
print(f"  Targets: {TARGET_MET}/{len(TARGETS)} met")
