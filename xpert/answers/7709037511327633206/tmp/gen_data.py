#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037511327633206 商品内容与合规审核工作流 > 编写商品详情文案（P2，meta_hit=false）
场景：棉朵BloomBaby 纸尿裤欧美独立站详情页。依据产品事实、材质证据、吸收实验、
      尺码反馈和欧美合规/多币种口径，生成英语五段式详情文案，并完成宣称边界、
      吸收引用、尺码适配和 EUR/USD 价格一致性校验。
产出：attachments/ 5份xlsx + deliverables/ 1份9-Sheet含真实Excel公式与OOXML缓存值的xlsx + tmp/stats.json
"""
import json
import math
import os
import statistics
import sys
import zipfile
import xml.etree.ElementTree as ET
from collections import Counter, defaultdict
from decimal import Decimal, ROUND_HALF_UP

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))
from xlsx_common import autowidth, wrap_all  # noqa: E402

TID = "7709037511327633206"
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
TMP = HERE
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ENTITY = "棉朵BloomBaby"
COMPANY = "棉朵（上海）母婴科技有限公司"
DATA_CUTOFF = "2026-11-30"
PUBLISH_DATE = "2026-12-07"
PRODUCT_DESC = "纸尿裤欧美独立站详情页"
TEST_METHOD = "BB-LAB-02"
T_CRITICAL = 1.895  # n=8、单侧95%下限使用的t值，口径写入附件03
SIZES = ["NB", "S", "M", "L", "XL", "XXL"]

# ============================================================
# 一、基础输入与自下而上计算
# ============================================================
SIZE_SPECS = [
    dict(size="NB", weight_min=0.0, weight_max=5.0, pack_count=34, waist_cm=38, leg_cm=20,
         base_abs=335.0, target_abs=300.0, retention_base=0.880, rewet_base=0.30, acq_base=2.80,
         usd_msrp=Decimal("13.99"), proposed_eur=Decimal("14.99"), landed_cost=Decimal("5.35")),
    dict(size="S", weight_min=4.0, weight_max=8.0, pack_count=32, waist_cm=42, leg_cm=23,
         base_abs=410.0, target_abs=380.0, retention_base=0.885, rewet_base=0.28, acq_base=2.70,
         usd_msrp=Decimal("14.99"), proposed_eur=Decimal("15.99"), landed_cost=Decimal("5.85")),
    dict(size="M", weight_min=6.0, weight_max=11.0, pack_count=30, waist_cm=46, leg_cm=26,
         base_abs=520.0, target_abs=480.0, retention_base=0.895, rewet_base=0.25, acq_base=2.60,
         usd_msrp=Decimal("16.99"), proposed_eur=Decimal("18.99"), landed_cost=Decimal("6.55")),
    dict(size="L", weight_min=9.0, weight_max=14.0, pack_count=28, waist_cm=50, leg_cm=29,
         base_abs=625.0, target_abs=580.0, retention_base=0.900, rewet_base=0.23, acq_base=2.55,
         usd_msrp=Decimal("18.99"), proposed_eur=Decimal("21.99"), landed_cost=Decimal("7.35")),
    dict(size="XL", weight_min=12.0, weight_max=17.0, pack_count=26, waist_cm=54, leg_cm=32,
         base_abs=725.0, target_abs=680.0, retention_base=0.905, rewet_base=0.22, acq_base=2.50,
         usd_msrp=Decimal("20.99"), proposed_eur=Decimal("22.99"), landed_cost=Decimal("8.15")),
    dict(size="XXL", weight_min=15.0, weight_max=20.0, pack_count=24, waist_cm=58, leg_cm=35,
         base_abs=805.0, target_abs=760.0, retention_base=0.910, rewet_base=0.21, acq_base=2.45,
         usd_msrp=Decimal("22.99"), proposed_eur=Decimal("24.99"), landed_cost=Decimal("8.95")),
]
assert [s["size"] for s in SIZE_SPECS] == SIZES
assert len(SIZE_SPECS) == 6

FX_USD_PER_EUR = Decimal("1.08")
EU_VAT = Decimal("0.19")
PARITY_TOL = Decimal("0.03")
US_SUB_DISCOUNT = Decimal("0.15")
EU_SUB_DISCOUNT = Decimal("0.12")
MIN_MARGIN = Decimal("0.30")


def dec(value):
    return Decimal(str(value))


def xround(value, digits=2):
    """Excel ROUND 口径：正数 half-up；全链路不用 Python round 银行家舍入。"""
    quantum = Decimal("1").scaleb(-digits)
    return dec(value).quantize(quantum, rounding=ROUND_HALF_UP)


def fnum(value):
    return float(value)


# 吸收实验：8个样本/尺码，扰动合计为0，所有结果由逐样本记录实算。
SPECIMEN_PATTERN = [-14.0, 9.0, -6.0, 12.0, 3.0, -10.0, 7.0, -1.0]
RET_NOISE = [-0.006, 0.004, -0.002, 0.007, 0.001, -0.005, 0.003, -0.002]
REWET_NOISE = [0.04, -0.02, 0.01, -0.03, 0.02, -0.01, 0.03, -0.04]
ACQ_NOISE = [0.30, -0.20, 0.10, -0.10, 0.00, -0.30, 0.20, 0.00]
assert abs(sum(SPECIMEN_PATTERN)) < 1e-12
assert abs(sum(RET_NOISE)) < 1e-12
assert abs(sum(REWET_NOISE)) < 1e-12
assert abs(sum(ACQ_NOISE)) < 1e-12

ABS_ROWS = []
for sj, spec in enumerate(SIZE_SPECS):
    scale = 0.6 + sj * 0.1
    for i, pat in enumerate(SPECIMEN_PATTERN, 1):
        absorbed = fnum(xround(spec["base_abs"] + pat * scale, 1))
        retention_ratio = spec["retention_base"] + RET_NOISE[i - 1]
        retention = fnum(xround(absorbed * retention_ratio, 1))
        rewet = fnum(xround(spec["rewet_base"] + REWET_NOISE[i - 1], 2))
        acquisition = fnum(xround(spec["acq_base"] + ACQ_NOISE[i - 1], 2))
        ABS_ROWS.append(dict(
            test_id=f"ABS-{spec['size']}-{i:02d}", size=spec["size"], specimen=i,
            method=TEST_METHOD, absorbed_g=absorbed, retention_g=retention,
            rewet_g=rewet, acquisition_s=acquisition,
            temp_c=23.0, humidity_pct=50.0, test_date="2026-11-18",
        ))
assert len(ABS_ROWS) == 48

ABS_STATS = {}
for sj, spec in enumerate(SIZE_SPECS):
    rows = [r for r in ABS_ROWS if r["size"] == spec["size"]]
    assert len(rows) == 8
    vals = [r["absorbed_g"] for r in rows]
    rets = [r["retention_g"] for r in rows]
    rews = [r["rewet_g"] for r in rows]
    acqs = [r["acquisition_s"] for r in rows]
    mean_abs = xround(sum(vals) / len(vals), 2)
    sd_abs = xround(statistics.stdev(vals), 2)
    cv = xround(sd_abs / mean_abs, 8)
    lcl = xround(mean_abs - Decimal(str(T_CRITICAL)) * sd_abs / Decimal(str(math.sqrt(len(vals)))), 2)
    conservative = int(math.floor(float(lcl) / 10.0) * 10)
    mean_retention = xround(sum(rets) / len(rets), 2)
    retention_ratio = xround(mean_retention / mean_abs, 8)
    mean_rewet = xround(sum(rews) / len(rews), 3)
    mean_acq = xround(sum(acqs) / len(acqs), 2)
    passed = (mean_abs >= dec(spec["target_abs"]) and retention_ratio >= Decimal("0.84")
              and mean_rewet <= Decimal("0.40") and mean_acq <= Decimal("3.20") and cv <= Decimal("0.025"))
    ABS_STATS[spec["size"]] = dict(
        n=len(vals), mean_abs=mean_abs, sd_abs=sd_abs, cv=cv, lcl=lcl,
        conservative_g=conservative, mean_retention=mean_retention,
        retention_ratio=retention_ratio, mean_rewet=mean_rewet,
        mean_acq=mean_acq, target_abs=dec(spec["target_abs"]), passed=passed,
    )
assert all(v["passed"] for v in ABS_STATS.values())
assert len(ABS_STATS) == 6

# 材质组成：占比必须闭合到100%。
MATERIALS = [
    dict(component="PP nonwoven topsheet", function="skin-contact softness layer", pct=Decimal("0.220"),
         evidence="E-MAT-01;E-MAT-05", boundary="只支持柔软亲肤与内层材料事实，不支持全产品认证"),
    dict(component="FSC-certified fluff pulp", function="absorbent core fiber", pct=Decimal("0.240"),
         evidence="E-MAT-02", boundary="只支持纸浆来源，不延伸为全产品环保宣称"),
    dict(component="super-absorbent polymer", function="liquid locking core", pct=Decimal("0.285"),
         evidence="E-MAT-05", boundary="只支持吸收芯体材料事实"),
    dict(component="breathable PE backsheet", function="outer barrier layer", pct=Decimal("0.145"),
         evidence="E-MAT-05", boundary="可写透气外层，不写无渗漏保证"),
    dict(component="acquisition distribution layer", function="fast liquid distribution", pct=Decimal("0.060"),
         evidence="E-MAT-05", boundary="只按实验条件引用吸收速度"),
    dict(component="elastics, adhesives and inks", function="fit and construction auxiliaries", pct=Decimal("0.050"),
         evidence="E-MAT-03;E-MAT-05", boundary="支持无香精/无乳胶/无乳液配方声明"),
]
assert sum(m["pct"] for m in MATERIALS) == Decimal("1.000")

EVIDENCE_ROWS = [
    dict(eid="E-MAT-01", kind="OEKO-TEX Standard 100证书", issuer="第三方纺织检测机构", scope="PP nonwoven topsheet input material",
         valid_until="2027-03-31", sample="topsheet roll lot BB-NW-2609", result="证书覆盖皮肤接触内层输入材料", status="限定可用",
         boundary="仅限输入材料，不得写成整片纸尿裤认证"),
    dict(eid="E-MAT-02", kind="FSC链监管证书", issuer="供应链认证机构", scope="fluff pulp input",
         valid_until="2027-06-30", sample="pulp lots FP-2607/FP-2610", result="覆盖芯体绒毛浆采购链路", status="有效",
         boundary="只支持FSC-certified fluff pulp，不支持泛环保宣称"),
    dict(eid="E-MAT-03", kind="配方声明与原料清单", issuer=COMPANY, scope="fragrance/lotion/latex absence",
         valid_until="2026-12-31", sample="BOM-BBD-2026-11", result="配方未添加香精、乳液或天然乳胶", status="有效",
         boundary="可写fragrance-free/lotion-free/latex-free，不写chemical-free"),
    dict(eid="E-MAT-04", kind="斑贴测试报告", issuer="独立皮肤学实验室", scope="52名成人受试者斑贴模型",
         valid_until="2027-08-19", sample="finished diaper material composite", result="52名受试者未观察到刺激信号", status="限定可用",
         boundary="支持dermatologist-tested与测试事实，不支持治疗或零风险承诺"),
    dict(eid="E-MAT-05", kind="成品材料安全检测", issuer="第三方理化实验室", scope="甲醛、重金属、可迁移荧光物质",
         valid_until="2027-01-15", sample="finished diapers NB-XXL", result="检测项均低于报告限值", status="有效",
         boundary="支持材料安全事实，不等于政府背书"),
    dict(eid="E-MAT-06", kind="有机棉证书", issuer="无", scope="成品纸尿裤",
         valid_until="不适用", sample="无", result="未提供且配方不以棉为主体", status="缺失",
         boundary="不得写100% organic cotton"),
    dict(eid="E-MAT-07", kind="生物降解测试", issuer="无", scope="成品纸尿裤",
         valid_until="不适用", sample="无", result="未提供全产品降解证据", status="缺失",
         boundary="不得写biodegradable/compostable"),
    dict(eid="E-MAT-08", kind="整品OEKO-TEX证书", issuer="无", scope="finished diaper",
         valid_until="不适用", sample="无", result="只有输入材料证书，无整品证书", status="缺失",
         boundary="不得写whole-product OEKO-TEX certified diaper"),
]
EVIDENCE_STATUS_CNT = Counter(r["status"] for r in EVIDENCE_ROWS)
assert sum(EVIDENCE_STATUS_CNT.values()) == len(EVIDENCE_ROWS)
assert EVIDENCE_STATUS_CNT == Counter({"有效": 3, "限定可用": 2, "缺失": 3})

# 尺码试穿反馈：30人/尺码，指标之间可重叠，不能相加为100%。
FIT_INPUT = {
    "NB": dict(testers=30, good_fit=26, leak_reports=1, between_size=5, red_marks=2),
    "S": dict(testers=30, good_fit=25, leak_reports=2, between_size=6, red_marks=2),
    "M": dict(testers=30, good_fit=27, leak_reports=2, between_size=7, red_marks=2),
    "L": dict(testers=30, good_fit=25, leak_reports=2, between_size=7, red_marks=3),
    "XL": dict(testers=30, good_fit=24, leak_reports=3, between_size=8, red_marks=3),
    "XXL": dict(testers=30, good_fit=23, leak_reports=4, between_size=8, red_marks=4),
}
FIT_TOTAL_TESTERS = sum(v["testers"] for v in FIT_INPUT.values())
FIT_GOOD_TOTAL = sum(v["good_fit"] for v in FIT_INPUT.values())
FIT_LEAK_TOTAL = sum(v["leak_reports"] for v in FIT_INPUT.values())
FIT_BETWEEN_TOTAL = sum(v["between_size"] for v in FIT_INPUT.values())
FIT_RED_TOTAL = sum(v["red_marks"] for v in FIT_INPUT.values())
FIT_GOOD_RATE = xround(Decimal(FIT_GOOD_TOTAL) / Decimal(FIT_TOTAL_TESTERS), 8)
assert FIT_TOTAL_TESTERS == 180
assert FIT_GOOD_TOTAL == 150
assert FIT_GOOD_RATE == Decimal("0.83333333")

SIZE_OVERLAPS = []
for a, b in zip(SIZE_SPECS, SIZE_SPECS[1:]):
    width = max(0.0, min(a["weight_max"], b["weight_max"]) - max(a["weight_min"], b["weight_min"]))
    SIZE_OVERLAPS.append(dict(pair=f"{a['size']}→{b['size']}", width=width))
assert len(SIZE_OVERLAPS) == 5
assert all(x["width"] > 0 for x in SIZE_OVERLAPS)
assert SIZE_SPECS[0]["weight_min"] == 0.0 and SIZE_SPECS[-1]["weight_max"] == 20.0

# 价格：欧元货架价含19% VAT，比较时先净税再按1 EUR=1.08 USD折算；容差±3%。
PRICE_ROWS = []
for spec in SIZE_SPECS:
    usd = spec["usd_msrp"]
    pre_round = usd / FX_USD_PER_EUR * (Decimal("1") + EU_VAT)
    calc_eur = pre_round.quantize(Decimal("1"), rounding=ROUND_HALF_UP) - Decimal("0.01")
    initial_net = xround(spec["proposed_eur"] / (Decimal("1") + EU_VAT) * FX_USD_PER_EUR, 6)
    initial_dev = xround((initial_net - usd) / usd, 8)
    initial_status = "通过" if abs(initial_dev) <= PARITY_TOL else "需修正"
    final_net = xround(calc_eur / (Decimal("1") + EU_VAT) * FX_USD_PER_EUR, 6)
    final_dev = xround((final_net - usd) / usd, 8)
    final_status = "通过" if abs(final_dev) <= PARITY_TOL else "复核"
    correction = calc_eur - spec["proposed_eur"]
    us_promo = xround(usd * (Decimal("1") - US_SUB_DISCOUNT), 2)
    eu_promo = xround(calc_eur * (Decimal("1") - EU_SUB_DISCOUNT), 2)
    eu_promo_net = xround(eu_promo / (Decimal("1") + EU_VAT) * FX_USD_PER_EUR, 6)
    min_net = min(us_promo, eu_promo_net)
    margin_floor = xround((min_net - spec["landed_cost"]) / min_net, 8)
    margin_status = "通过" if margin_floor >= MIN_MARGIN else "复核"
    PRICE_ROWS.append(dict(
        size=spec["size"], usd=usd, proposed_eur=spec["proposed_eur"], pre_round=pre_round,
        calc_eur=calc_eur, initial_net=initial_net, initial_dev=initial_dev, initial_status=initial_status,
        final_net=final_net, final_dev=final_dev, final_status=final_status, correction=correction,
        cost=spec["landed_cost"], us_promo=us_promo, eu_promo=eu_promo, eu_promo_net=eu_promo_net,
        min_net=min_net, margin_floor=margin_floor, margin_status=margin_status,
    ))
PRICE_INIT_STATUS_CNT = Counter(r["initial_status"] for r in PRICE_ROWS)
PRICE_FINAL_STATUS_CNT = Counter(r["final_status"] for r in PRICE_ROWS)
MARGIN_STATUS_CNT = Counter(r["margin_status"] for r in PRICE_ROWS)
assert sum(PRICE_INIT_STATUS_CNT.values()) == 6
assert PRICE_INIT_STATUS_CNT == Counter({"通过": 4, "需修正": 2})
assert PRICE_FINAL_STATUS_CNT == Counter({"通过": 6})
assert MARGIN_STATUS_CNT == Counter({"通过": 6})
MAX_ABS_FINAL_DEV = max(abs(r["final_dev"]) for r in PRICE_ROWS)
MIN_MARGIN_FLOOR = min(r["margin_floor"] for r in PRICE_ROWS)
assert MAX_ABS_FINAL_DEV == Decimal("0.02865217")
assert MIN_MARGIN_FLOOR == Decimal("0.54081633")

# ============================================================
# 二、宣称判例、五段式结构与最终英语文案
# ============================================================
capacity_min = min(v["conservative_g"] for v in ABS_STATS.values())
capacity_max = max(v["conservative_g"] for v in ABS_STATS.values())
acq_min = min(float(v["mean_acq"]) for v in ABS_STATS.values())
acq_max = max(float(v["mean_acq"]) for v in ABS_STATS.values())
rewet_min = min(float(v["mean_rewet"]) for v in ABS_STATS.values())
rewet_max = max(float(v["mean_rewet"]) for v in ABS_STATS.values())
fit_rate_1dp = fnum(xround(FIT_GOOD_RATE * Decimal("100"), 1))

CLAIMS = [
    dict(cid="C01", section="S1", original="A soft nonwoven topsheet feels gentle against skin.", ctype="材质触感",
         evidence="E-MAT-01;E-MAT-05", risk="低", action="直接使用",
         final="A soft nonwoven topsheet feels gentle against skin.", basis="R03", boundary="保留材料事实，不延伸为治疗或零刺激承诺"),
    dict(cid="C02", section="S1", original="Keeps your baby dry all night.", ctype="功效保证",
         evidence="E-ABS-01", risk="高", action="降级使用",
         final="Designed for day and night absorbency; change promptly after soiling.", basis="R07", boundary="删除all-night dryness保证"),
    dict(cid="C03", section="S1", original="Fragrance-free, lotion-free and latex-free.", ctype="成分配方",
         evidence="E-MAT-03", risk="低", action="直接使用",
         final="Fragrance-free, lotion-free and latex-free.", basis="R03", boundary="不写chemical-free"),
    dict(cid="C04", section="S1", original="Six sizes cover babies from 0 to 20 kg.", ctype="尺码范围",
         evidence="E-SIZE-01", risk="低", action="直接使用",
         final="Six sizes cover babies from 0 to 20 kg.", basis="R08", boundary="只承诺尺码覆盖，不承诺每个宝宝都合身"),
    dict(cid="C05", section="S2", original="Dermatologist-tested.", ctype="测试事实",
         evidence="E-MAT-04", risk="中", action="直接使用",
         final="Dermatologist-tested.", basis="R01", boundary="只按52名受试者斑贴测试事实使用"),
    dict(cid="C06", section="S2", original="Hypoallergenic.", ctype="敏感皮肤暗示",
         evidence="E-MAT-04", risk="高", action="降级使用",
         final="Designed for sensitive skin and dermatologist-tested.", basis="R01", boundary="删除hypoallergenic绝对暗示"),
    dict(cid="C07", section="S2", original="The absorbent core uses FSC-certified fluff pulp.", ctype="材料来源",
         evidence="E-MAT-02", risk="低", action="直接使用",
         final="The absorbent core uses FSC-certified fluff pulp.", basis="R03", boundary="仅限绒毛浆，不扩为全产品环保宣称"),
    dict(cid="C08", section="S2", original="OEKO-TEX certified diaper.", ctype="认证范围",
         evidence="E-MAT-01;E-MAT-08", risk="高", action="降级使用",
         final="OEKO-TEX evidence applies to the topsheet input material only.", basis="R03", boundary="明确输入材料范围，不写整品认证"),
    dict(cid="C09", section="S3", original="Absorbs exactly 520 g.", ctype="性能数据",
         evidence="E-ABS-01", risk="中", action="降级使用",
         final=f"Conservative absorbency references range from {capacity_min} g for NB to {capacity_max} g for XXL in internal lab tests.",
         input_rule="按附件03逐样本数据计算分尺码95%下限并向下取整至10g后，引用NB至XXL区间；不得直接使用单点均值",
         basis="R07", boundary="不用单点均值冒充保证值"),
    dict(cid="C10", section="S3", original="Instant absorption.", ctype="速度绝对化",
         evidence="E-ABS-01", risk="高", action="降级使用",
         final=f"Mean acquisition time stays within {acq_min:.2f}-{acq_max:.2f} seconds across sizes in {TEST_METHOD} testing.",
         input_rule="按附件03计算6个尺码平均吸收时间的最小-最大范围，并保留BB-LAB-02方法限定",
         basis="R07", boundary="保留测试方法、范围和尺码边界"),
    dict(cid="C11", section="S3", original="Low rewet in BB-LAB-02 laboratory testing.", ctype="实验事实",
         evidence="E-ABS-01", risk="中", action="降级使用",
         final=f"Mean rewet stays within {rewet_min:.2f}-{rewet_max:.2f} g across sizes in internal laboratory testing.",
         input_rule="按附件03计算6个尺码平均回渗的最小-最大范围，并保留内部实验室测试限定",
         basis="R07", boundary="保留内部实验限定"),
    dict(cid="C12", section="S3", original="12-hour leak-proof.", ctype="渗漏保证",
         evidence="E-ABS-01", risk="高", action="降级使用",
         final="Designed for overnight absorbency; no leak-proof or all-night guarantee.", basis="R07", boundary="吸收量不等于防漏保证"),
    dict(cid="C13", section="S4", original="Choose your usual size.", ctype="尺码指导",
         evidence="E-SIZE-01;E-FIT-01", risk="中", action="降级使用",
         final="If between overlapping weight bands, choose the larger size and check fit cues.", basis="R08", boundary="尺码带重叠时必须给选择规则"),
    dict(cid="C14", section="S4", original="Stretch waistband and leg cuffs are designed to support a secure fit.", ctype="结构设计",
         evidence="E-SIZE-01", risk="低", action="直接使用",
         final="Stretch waistband and leg cuffs are designed to support a secure fit.", basis="R08", boundary="设计意图不等于无渗漏"),
    dict(cid="C15", section="S4", original="True to size for every baby.", ctype="合身保证",
         evidence="E-FIT-01", risk="高", action="降级使用",
         final=f"In a {FIT_TOTAL_TESTERS}-caregiver fit panel, {fit_rate_1dp:.1f}% rated fit as good or very good.",
         input_rule="按附件04汇总合身好/很好人次与试用总人次后引用比例，并保留面板反馈不是普适合身承诺的边界",
         basis="R08", boundary="只能引用试穿面板事实"),
    dict(cid="C16", section="S4", original="Fits every baby.", ctype="绝对化适配",
         evidence="E-FIT-01", risk="高", action="降级使用",
         final="No universal fit promise; watch gaps, red marks or frequent leaks and adjust the size.", basis="R08", boundary="删除every baby绝对化"),
    dict(cid="C17", section="S5", original="EU/US certified safe.", ctype="合规背书",
         evidence="E-MAT-05", risk="高", action="降级使用",
         final="Labeling reviewed for US/EU independent-store use; no government approval or endorsement implied.", basis="R02;R04", boundary="合规审查不等于政府认证"),
    dict(cid="C18", section="S5", original="Eco-friendly diaper.", ctype="环保宣称",
         evidence="E-MAT-02;E-MAT-07", risk="高", action="降级使用",
         final="Uses FSC-certified fluff pulp; no whole-product environmental claim.", basis="R03", boundary="删除泛环保和降解暗示"),
    dict(cid="C19", section="S5", original="Do not flush; dispose of used diapers responsibly.", ctype="使用处置",
         evidence="E-CARE-01", risk="低", action="直接使用",
         final="Do not flush; dispose of used diapers responsibly.", basis="R09", boundary="处置说明不涉及环保功效"),
    dict(cid="C20", section="S5", original="Clinically proven zero irritation.", ctype="医疗/零风险",
         evidence="E-MAT-04", risk="高", action="降级使用",
         final="No irritation signals were observed in a 52-panelist adult patch test; stop use and consult a healthcare professional if irritation occurs.", basis="R01", boundary="不写临床证明、零风险或治疗"),
    dict(cid="C21", section="不使用", original="100% organic cotton diaper.", ctype="材质伪造",
         evidence="E-MAT-06", risk="禁用", action="禁用删除", final="", basis="R03", boundary="配方并非棉主体且无证书"),
    dict(cid="C22", section="不使用", original="Chemical-free.", ctype="化学绝对化",
         evidence="E-MAT-03", risk="禁用", action="禁用删除", final="", basis="R06", boundary="所有材料均为化学物质，表述误导"),
    dict(cid="C23", section="不使用", original="Biodegradable and compostable.", ctype="环保降解",
         evidence="E-MAT-07", risk="禁用", action="禁用删除", final="", basis="R03", boundary="无全产品降解证据"),
    dict(cid="C24", section="不使用", original="Prevents diaper rash.", ctype="医疗功效",
         evidence="E-MAT-04", risk="禁用", action="禁用删除", final="", basis="R01", boundary="预防皮疹属于医疗功效，需要临床证据"),
    dict(cid="C25", section="不使用", original="Doctor recommended.", ctype="专业背书",
         evidence="无", risk="禁用", action="禁用删除", final="", basis="R05", boundary="无医生调查或推荐证据"),
    dict(cid="C26", section="不使用", original="No.1 diaper in Europe.", ctype="市场第一",
         evidence="无", risk="禁用", action="禁用删除", final="", basis="R05", boundary="无市场份额证据"),
]
assert len(CLAIMS) == 26
CLAIM_ACTION_CNT = Counter(c["action"] for c in CLAIMS)
assert CLAIM_ACTION_CNT == Counter({"降级使用": 13, "直接使用": 7, "禁用删除": 6})
USABLE_CLAIMS = [c for c in CLAIMS if c["action"] != "禁用删除"]
assert len(USABLE_CLAIMS) == 20
CLAIMS_BY_SECTION = {sid: [c["cid"] for c in USABLE_CLAIMS if c["section"] == sid] for sid in ["S1", "S2", "S3", "S4", "S5"]}
assert all(len(v) == 4 for v in CLAIMS_BY_SECTION.values())

SECTION_SPECS = [
    dict(section="S1", title="Hero comfort and range", min_chars=320, max_chars=390,
         boundary="不得承诺零渗漏、整夜干燥或医疗效果"),
    dict(section="S2", title="Materials and skin-contact evidence", min_chars=350, max_chars=430,
         boundary="认证只按证据范围写，不写整品认证或化学零风险"),
    dict(section="S3", title="Absorption proof with lab boundary", min_chars=360, max_chars=440,
         boundary="实验数据必须保留方法、尺码、条件和个体差异边界"),
    dict(section="S4", title="Size and fit guidance", min_chars=340, max_chars=420,
         boundary="尺码反馈不是普适合身承诺，必须给换码信号"),
    dict(section="S5", title="Compliance, care and assurance boundary", min_chars=420, max_chars=500,
         boundary="合规审查不等于政府背书，环保和斑贴测试必须限定范围"),
]
assert len(SECTION_SPECS) == 5

SECTION_COPY = {
    "S1": "Meet 棉朵BloomBaby Tape Diapers: soft, fragrance-free, lotion-free and latex-free diapers designed for day and night absorbency across six sizes from 0 to 20 kg. A gentle nonwoven topsheet, flexible fit system and layered absorbent core support everyday comfort. Choose the weight band that matches your baby, and change promptly after soiling; no diaper can prevent every leak.",
    "S2": "A soft nonwoven topsheet sits against your baby's skin and is designed for sensitive skin, while the core uses FSC-certified fluff pulp and super-absorbent polymer. The diapers are fragrance-free, lotion-free and latex-free, and the finished materials are dermatologist-tested in a patch-test model. The OEKO-TEX evidence covers the topsheet input material only; it is not a whole-product certification or a medical claim.",
    "S3": f"In internal {TEST_METHOD} laboratory testing, conservative absorbency references range from {capacity_min} g for NB to {capacity_max} g for XXL. Mean acquisition time stays within {acq_min:.2f}-{acq_max:.2f} seconds and mean rewet within {rewet_min:.2f}-{rewet_max:.2f} g across sizes. The core is designed for overnight absorbency, but these are controlled laboratory values, not a leak-proof or all-night guarantee; individual results vary with fit, urine volume and wear time.",
    "S4": f"Six overlapping weight bands cover 0-20 kg. If your baby falls between two sizes, choose the larger size and check the fastening position. Stretch waistband and leg cuffs are designed to support a secure fit. In a {FIT_TOTAL_TESTERS}-caregiver fit panel, {fit_rate_1dp:.1f}% rated fit as good or very good. Panel feedback is not a universal fit promise; watch for gaps, red marks or frequent leaks and adjust the size.",
    "S5": "Label wording is reviewed for the US and EU independent-store launch. It describes internal evidence review only and does not imply government approval or endorsement. Environmental wording is limited to FSC-certified fluff pulp, not a whole-product eco claim. In a 52-panelist adult patch test, no irritation signals were observed; this is not a medical guarantee. If irritation occurs, stop use and consult a healthcare professional. Dispose responsibly and never flush.",
}
SECTION_ROWS = []
for spec in SECTION_SPECS:
    sid = spec["section"]
    copy = SECTION_COPY[sid]
    evidence_refs = sorted({e for c in USABLE_CLAIMS if c["section"] == sid for e in c["evidence"].split(";")})
    row = dict(spec, copy=copy, chars=len(copy), claim_ids=";".join(CLAIMS_BY_SECTION[sid]),
               evidence_refs=";".join(evidence_refs))
    row["length_ok"] = spec["min_chars"] <= len(copy) <= spec["max_chars"]
    row["publish_ok"] = row["length_ok"] and bool(spec["boundary"]) and bool(row["claim_ids"]) and bool(row["evidence_refs"])
    SECTION_ROWS.append(row)
assert all(r["length_ok"] for r in SECTION_ROWS), [(r["section"], r["chars"]) for r in SECTION_ROWS]
assert all(r["publish_ok"] for r in SECTION_ROWS)
TOTAL_COPY_CHARS = sum(r["chars"] for r in SECTION_ROWS)
TOTAL_COPY_WORDS = sum(len(r["copy"].split()) for r in SECTION_ROWS)
assert len(set(r["section"] for r in SECTION_ROWS)) == 5

COMPLIANCE_RULES = [
    ("R01", "US/EU健康与皮肤功效边界", "皮疹预防、治疗、零刺激或临床证明需要相应临床证据；斑贴测试只能按样本和方法表述。", "预防皮疹/零刺激/医疗保证"),
    ("R02", "美国儿童产品与标签边界", "合规审查、检测或标签适配不得表述为政府机构批准、认证或背书。", "government approved/certified safe"),
    ("R03", "环保与材料宣称边界", "环保、可降解、有机和认证宣称必须有全产品或对应范围证据；证据范围不得扩大。", "eco-friendly/biodegradable/organic/whole-product certification"),
    ("R04", "EU通用安全与公平交易边界", "安全表述必须准确，不得暗示官方认可；消费者未被误导是底线。", "EU certified safe/officially approved"),
    ("R05", "排名与专业背书边界", "第一、领先、医生推荐等必须有可验证市场或专业调查证据。", "No.1/doctor recommended"),
    ("R06", "化学绝对化边界", "chemical-free属于误导性绝对化表达，应改为具体未添加成分。", "chemical-free/non-toxic"),
    ("R07", "实验数据引用边界", "吸收、回渗、速度数据必须保留测试方法、样本量、尺码范围和条件，不得外推为使用保证。", "instant/leak-proof/all-night dry"),
    ("R08", "尺码适配边界", "尺码表按体重带和重叠区间写，试穿反馈不得写成每个宝宝都合身。", "true to size for every baby/fits every baby"),
    ("R09", "使用处置说明边界", "处置说明限于使用安全和废弃物处理，不得延伸为降解、堆肥或环保功效。", "flushable/compostable disposal claims"),
]

# ============================================================
# 三、样式与公式缓存工具
# ============================================================
HDR_FILL = PatternFill("solid", fgColor="1F4E78")
HDR_FONT = Font(color="FFFFFF", bold=True, size=10)
TITLE_FONT = Font(bold=True, size=12, color="1F4E78")
NOTE_FONT = Font(italic=True, size=9, color="595959")
THIN = Border(left=Side(style="thin", color="D9D9D9"), right=Side(style="thin", color="D9D9D9"),
              top=Side(style="thin", color="D9D9D9"), bottom=Side(style="thin", color="D9D9D9"))
FORMULA_CACHE = {}
NUM2 = "0.00"
NUM3 = "0.000"
NUM4 = "0.0000"
NUM6 = "0.000000"
NUM1 = "0.0"
INT = "#,##0"
PCT6 = "0.000000%"
PCT4 = "0.0000%"
PCT2 = "0.00%"
EUR = '€#,##0.00'
USD = '$#,##0.00'


def cache_value(value):
    if isinstance(value, Decimal):
        return float(value)
    return value


def put(ws, row, col, val, fmt=None, bold=False, fill=None):
    cell = ws.cell(row=row, column=col)
    if isinstance(val, tuple) and len(val) == 2 and isinstance(val[0], str) and val[0].startswith("="):
        cell.value = val[0]
        coord = f"{get_column_letter(col)}{row}"
        FORMULA_CACHE[(ws.title, coord)] = cache_value(val[1])
    else:
        cell.value = cache_value(val)
    cell.border = THIN
    if fmt:
        cell.number_format = fmt
    if bold:
        cell.font = HDR_FONT if fill else Font(bold=True)
    if fill:
        cell.fill = fill
    cell.alignment = Alignment(wrap_text=True, vertical="center", horizontal="right" if fmt else "left")
    return cell


def table(ws, start_row, headers, rows, fmts=None, widths=None, title=None, notes=None, bold_last=False):
    r = start_row
    if title:
        ws.cell(row=r, column=1, value=title).font = TITLE_FONT
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=len(headers))
        r += 2
    for c, h in enumerate(headers, 1):
        put(ws, r, c, h, bold=True, fill=HDR_FILL)
    ws.row_dimensions[r].height = 30
    for ri, row in enumerate(rows, 1):
        rr = r + ri
        for c, v in enumerate(row, 1):
            put(ws, rr, c, v, fmt=(fmts or {}).get(c), bold=(bold_last and ri == len(rows)))
    if widths:
        autowidth(ws, widths)
    if notes:
        nr = r + len(rows) + 1
        for n in notes:
            ws.cell(row=nr, column=1, value=n).font = NOTE_FONT
            ws.merge_cells(start_row=nr, start_column=1, end_row=nr, end_column=len(headers))
            nr += 1
    return r + len(rows)


def save_with_cache(wb, path):
    wb.save(path)
    if not FORMULA_CACHE:
        return
    ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    r_ns = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    ET.register_namespace("", ns)
    with zipfile.ZipFile(path, "r") as zin:
        files = {n: zin.read(n) for n in zin.namelist()}
    wb_root = ET.fromstring(files["xl/workbook.xml"])
    rels_root = ET.fromstring(files["xl/_rels/workbook.xml.rels"])
    rid_to_target = {}
    for rel in rels_root:
        tgt = rel.attrib["Target"].lstrip("/")
        rid_to_target[rel.attrib["Id"]] = tgt if tgt.startswith("xl/") else "xl/" + tgt
    sheet_to_xml = {}
    for s_el in wb_root.iter(f"{{{ns}}}sheet"):
        sheet_to_xml[s_el.attrib["name"]] = rid_to_target[s_el.attrib[f"{{{r_ns}}}id"]]
    by_xml = defaultdict(dict)
    for (sname, coord), value in FORMULA_CACHE.items():
        by_xml[sheet_to_xml[sname]][coord] = value
    for xml_path, cmap in by_xml.items():
        root = ET.fromstring(files[xml_path])
        for c_el in root.iter(f"{{{ns}}}c"):
            ref = c_el.attrib.get("r")
            if ref in cmap:
                val = cmap[ref]
                if isinstance(val, str):
                    c_el.attrib["t"] = "str"
                else:
                    c_el.attrib.pop("t", None)
                v_el = c_el.find(f"{{{ns}}}v")
                if v_el is None:
                    v_el = ET.SubElement(c_el, f"{{{ns}}}v")
                v_el.text = repr(float(val)) if isinstance(val, float) else str(val)
        files[xml_path] = ET.tostring(root, encoding="utf-8", xml_declaration=True)
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zout:
        for n, content in files.items():
            zout.writestr(n, content)
    FORMULA_CACHE.clear()


# ============================================================
# 四、附件01 产品事实与五段式文案框架
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "产品与发布范围"
table(ws, 1, ["项目", "内容"], [
    ["品牌", ENTITY], ["公司", COMPANY], ["项目", PRODUCT_DESC],
    ["市场", "美国独立站 + 欧盟独立站"], ["页面语言", "English"],
    ["数据截止日", DATA_CUTOFF], ["计划发布日", PUBLISH_DATE],
    ["核心任务", "生成五段式详情页英语文案，并完成材质/吸收/尺码/合规/价格边界校验"],
    ["资料边界", "仅使用附件01-05；禁止引入外部资料或未给定的市场排名、认证、临床证据"],
    ["品牌约束", f"品牌署名只用{ENTITY}；公司主体只写{COMPANY}"],
    ["处置说明证据", "E-CARE-01：棉朵BloomBaby纸尿裤使用与处置说明v2026-11（不得冲入马桶，需负责任处置）"],
], widths=[22, 100], title=f"{ENTITY} · 欧美纸尿裤详情页编写任务书")
wrap_all(ws, 1)
ws = wb.create_sheet("五段式结构契约")
table(ws, 1, ["段落ID", "英文段名", "目的", "最小字符", "最大字符", "必须写入的合规边界", "必需证据组"], [
    [s["section"], s["title"],
     {"S1": "建立品类定位、柔软触感、日夜吸收设计和尺码范围", "S2": "说明材料、配方、测试和认证适用范围",
      "S3": "引用吸收性能数据并限制实验外推", "S4": "提供体重尺码、重叠区间和试穿反馈",
      "S5": "说明合规、环保、皮肤和处置边界"}[s["section"]],
     s["min_chars"], s["max_chars"], s["boundary"], ";".join(sorted({e for c in USABLE_CLAIMS if c["section"] == s["section"] for e in c["evidence"].split(";")}))]
    for s in SECTION_SPECS
], widths=[10, 34, 48, 12, 12, 56, 44], title="五段式详情页结构契约",
      notes=["字符数按Excel LEN口径校验；5段缺一不可。", "每段必须映射4条可用原子宣称，合计20条。"])
wrap_all(ws, 1)
ws = wb.create_sheet("SKU基础信息")
table(ws, 1, ["尺码", "体重下限kg", "体重上限kg", "片数/包", "腰围参考cm", "腿围参考cm"], [
    [s["size"], s["weight_min"], s["weight_max"], s["pack_count"], s["waist_cm"], s["leg_cm"]] for s in SIZE_SPECS
], widths=[10, 14, 14, 12, 14, 14], title="SKU与尺码基础信息")
wrap_all(ws, 1)
ws = wb.create_sheet("文案语调规则")
table(ws, 1, ["规则ID", "规则", "硬性边界"], [
    ["T01", "英语表达清晰、具体、温和，避免夸大和恐吓式营销", "不得使用绝对化、医疗化、官方背书或泛环保措辞"],
    ["T02", "所有性能数字必须能回到附件03逐样本记录", "不得只写均值、不写实验边界"],
    ["T03", "尺码指导必须说明重叠体重带和换码信号", "不得写每个宝宝都合身"],
    ["T04", "合规声明只描述内部证据审查", "不得暗示政府批准、认证或背书"],
    ["T05", "处置说明只写不要冲入马桶和负责任处置", "不得延伸为可降解或堆肥"],
], widths=[10, 72, 72], title="品牌语调与表达规则")
wrap_all(ws, 1)
wb.save(os.path.join(ATT, "附件01_产品事实与五段式文案框架.xlsx"))

# ============================================================
# 五、附件02 材质成分与检测证据台账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "材质组成"
mat_rows = [[m["component"], m["function"], m["pct"], m["evidence"], m["boundary"]] for m in MATERIALS]
mat_rows.append(["合计", "必须闭合", Decimal("1.000"), "—", "占比合计=100%"])
table(ws, 1, ["材料/组成部分", "功能", "占比", "证据ID", "宣称边界"], mat_rows,
      fmts={3: PCT2}, widths=[34, 34, 12, 24, 68], title="纸尿裤材质组成与证据映射", bold_last=True,
      notes=["占比为2026-11配方批次BOM口径；合计必须等于100%。"])
wrap_all(ws, 1)
ws = wb.create_sheet("检测认证证据")
table(ws, 1, ["证据ID", "类型", "出具方", "适用范围", "有效期至", "样本/批次", "关键结果", "状态", "引用边界"], [
    [e["eid"], e["kind"], e["issuer"], e["scope"], e["valid_until"], e["sample"], e["result"], e["status"], e["boundary"]]
    for e in EVIDENCE_ROWS
], widths=[13, 26, 26, 38, 14, 28, 52, 12, 58], title="材质检测与认证证据台账")
wrap_all(ws, 1)
ws = wb.create_sheet("材质宣称边界")
table(ws, 1, ["候选表达", "判定", "可用替代表达", "依据"], [
    ["soft nonwoven topsheet", "可用", "A soft nonwoven topsheet feels gentle against skin", "E-MAT-01/E-MAT-05"],
    ["hypoallergenic", "降级", "designed for sensitive skin and dermatologist-tested", "E-MAT-04只能支持斑贴测试事实"],
    ["OEKO-TEX certified diaper", "降级", "OEKO-TEX evidence applies to the topsheet input material only", "E-MAT-01/E-MAT-08范围边界"],
    ["100% organic cotton", "禁用", "不得使用", "无有机棉证据且配方不以棉为主体"],
    ["chemical-free", "禁用", "不得使用；改写具体未添加成分", "chemical-free误导"],
    ["biodegradable/compostable", "禁用", "不得使用", "无全产品降解证据"],
    ["fragrance-free/lotion-free/latex-free", "可用", "按配方事实使用", "E-MAT-03"],
    ["FSC-certified fluff pulp", "可用", "仅限定绒毛浆", "E-MAT-02"],
], widths=[42, 12, 70, 64], title="材质相关宣称边界判例")
wrap_all(ws, 1)
wb.save(os.path.join(ATT, "附件02_材质成分与检测证据台账.xlsx"))

# ============================================================
# 六、附件03 吸收性能实验与引用边界
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "测试口径"
table(ws, 1, ["项目", "内容"], [
    ["证据ID", "E-ABS-01"], ["方法编号", TEST_METHOD], ["样本量", "每尺码8件，6个尺码共48件"],
    ["环境", "23.0°C / 50%RH"], ["测试日期", "2026-11-18"],
    ["统计口径", "均值、样本标准差、变异系数；保守引用值=向下取整至10g的均值-1.895×SD/√n"],
    ["通过阈值", "均值≥尺码目标；保持率≥84%；平均回渗≤0.40g；平均吸收时间≤3.20s；CV≤2.5%"],
    ["引用边界", "实验值不得写成 leak-proof、all-night dryness、instant absorption 或个体使用保证"],
], widths=[22, 110], title="吸收实验统计与引用口径")
wrap_all(ws, 1)
ws = wb.create_sheet("尺码目标")
table(ws, 1, ["尺码", "目标吸收量g", "保持率阈值", "回渗阈值g", "吸收时间阈值s", "CV阈值"], [
    [s["size"], s["target_abs"], 0.84, 0.40, 3.20, 0.025] for s in SIZE_SPECS
], widths=[10, 16, 14, 14, 18, 12], title="尺码性能目标")
wrap_all(ws, 1)
ws = wb.create_sheet("吸收原始数据")
table(ws, 1, ["测试ID", "尺码", "样本序号", "方法", "吸收量g", "加压保持量g", "回渗g", "吸收时间s", "温度°C", "湿度%", "测试日期"], [
    [r["test_id"], r["size"], r["specimen"], r["method"], r["absorbed_g"], r["retention_g"], r["rewet_g"], r["acquisition_s"], r["temp_c"], r["humidity_pct"], r["test_date"]]
    for r in ABS_ROWS
], widths=[15, 8, 10, 12, 12, 14, 10, 13, 10, 10, 14], title="吸收实验逐样本原始数据（48条）")
wrap_all(ws, 1)
wb.save(os.path.join(ATT, "附件03_吸收性能实验与引用边界.xlsx"))

# ============================================================
# 七、附件04 尺码版型与试用反馈
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "尺码表"
table(ws, 1, ["尺码", "体重下限kg", "体重上限kg", "片数/包", "腰围参考cm", "腿围参考cm", "与下一尺码重叠kg"], [
    [s["size"], s["weight_min"], s["weight_max"], s["pack_count"], s["waist_cm"], s["leg_cm"],
     SIZE_OVERLAPS[i]["width"] if i < len(SIZE_OVERLAPS) else "终端尺码"]
    for i, s in enumerate(SIZE_SPECS)
], widths=[10, 14, 14, 12, 14, 14, 18], title="纸尿裤尺码表（0-20kg）",
      notes=["尺码表证据ID：E-SIZE-01。", "相邻尺码存在有意重叠，用于体型差异过渡；文案必须给出between sizes选大一码规则。"])
wrap_all(ws, 1)
ws = wb.create_sheet("试穿反馈汇总")
table(ws, 1, ["尺码", "试用人次", "合身评价好/很好", "渗漏反馈", "处于两码之间", "红印反馈", "反馈口径"], [
    [size, FIT_INPUT[size]["testers"], FIT_INPUT[size]["good_fit"], FIT_INPUT[size]["leak_reports"],
     FIT_INPUT[size]["between_size"], FIT_INPUT[size]["red_marks"], "2026-11 caregiver panel；指标可重叠"]
    for size in SIZES
], widths=[10, 12, 18, 12, 16, 12, 44], title="180人次尺码试穿反馈汇总",
      notes=["试穿反馈证据ID：E-FIT-01。"])
wrap_all(ws, 1)
ws = wb.create_sheet("尺码文案边界")
table(ws, 1, ["候选表达", "判定", "可用替代表达", "原因"], [
    ["choose your usual size", "降级", "If between overlapping weight bands, choose the larger size", "相邻尺码重叠，usual size不可操作"],
    ["true to size for every baby", "降级", "引用180人次试穿面板事实并加个体差异提示", "every baby绝对化"],
    ["fits every baby", "降级", "No universal fit promise; watch gaps, red marks or frequent leaks", "必须保留换码信号"],
    ["leak-proof fit", "禁用", "不得使用", "版型设计不能保证零渗漏"],
    ["0-20kg size range", "可用", "Six overlapping weight bands cover 0-20 kg", "与尺码表一致"],
], widths=[42, 12, 76, 58], title="尺码与适配文案边界")
wrap_all(ws, 1)
wb.save(os.path.join(ATT, "附件04_尺码版型与试用反馈.xlsx"))

# ============================================================
# 八、附件05 欧美合规禁限词与多币种价格
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "合规规则库"
table(ws, 1, ["规则ID", "规则名称", "适用口径", "高风险/禁用表达"], [list(r) for r in COMPLIANCE_RULES],
      widths=[10, 30, 90, 58], title="欧美详情页宣称合规规则库")
wrap_all(ws, 1)
ws = wb.create_sheet("候选宣称判例")
table(ws, 1, ["宣称ID", "最终段落", "原始候选表达", "类型", "证据ID", "风险", "处置", "可用表达/替换规则", "规则依据", "边界说明"], [
    [c["cid"], c["section"], c["original"], c["ctype"], c["evidence"], c["risk"], c["action"], c.get("input_rule", c["final"]), c["basis"], c["boundary"]]
    for c in CLAIMS
], widths=[10, 10, 58, 18, 24, 10, 12, 78, 14, 54], title="26条候选宣称与处置判例")
wrap_all(ws, 1)
ws = wb.create_sheet("汇率与价格口径")
table(ws, 1, ["参数", "值", "说明"], [
    ["USD per EUR", FX_USD_PER_EUR, "1 EUR = 1.08 USD，内部核算汇率"],
    ["EU VAT", EU_VAT, "欧盟货架价含19% VAT，比较前先净税"],
    ["parity tolerance", PARITY_TOL, "VAT-normalized USD等价偏差绝对值≤3%为一致"],
    ["US subscribe discount", US_SUB_DISCOUNT, "美国站订阅价折扣15%"],
    ["EU subscribe discount", EU_SUB_DISCOUNT, "欧盟站订阅价折扣12%"],
    ["EUR rounding rule", "ROUND(pre-round EUR,0)-0.01", "先将USD MSRP净税折算并加征VAT，再按四舍五入到整数欧元后减0.01形成.99结尾价"],
    ["minimum margin floor", MIN_MARGIN, "最低促销净价贡献毛利率不得低于30%"],
], widths=[28, 16, 82], title="多币种价格一致性口径")
wrap_all(ws, 1)
ws = wb.create_sheet("SKU价格输入")
table(ws, 1, ["尺码", "USD MSRP", "商家提议EUR货架价", "落地成本USD", "说明"], [
    [s["size"], s["usd_msrp"], s["proposed_eur"], s["landed_cost"],
     "商家提议价，需按统一口径复核"]
    for s in SIZE_SPECS
], widths=[10, 14, 20, 16, 74], title="EUR/USD价格输入")
wrap_all(ws, 1)
wb.save(os.path.join(ATT, "附件05_欧美合规禁限词与多币种价格.xlsx"))

# ============================================================
# 九、交付物：五段式文案与合规校验工作簿
# ============================================================
wb = openpyxl.Workbook()

# ---- Sheet1 发布结论总览 ----
ws = wb.active
ws.title = "发布结论总览"
table(ws, 1, ["模块", "结论", "依据"], [
    ["任务范围", f"{ENTITY}纸尿裤欧美独立站详情页；数据截止{DATA_CUTOFF}，计划发布{PUBLISH_DATE}", "附件01任务书"],
    ["五段式文案", f"5/5段完成且长度、证据、合规边界门禁全部通过；总字符{TOTAL_COPY_CHARS}，总词数{TOTAL_COPY_WORDS}", "五段式详情页文案"],
    ["宣称治理", f"26条候选宣称：直接使用{CLAIM_ACTION_CNT['直接使用']}条、降级使用{CLAIM_ACTION_CNT['降级使用']}条、禁用删除{CLAIM_ACTION_CNT['禁用删除']}条；20条可用宣称全部映射到5段", "宣称判定与映射"],
    ["吸收引用", f"48件样本、6个尺码全部通过；保守引用区间{capacity_min}g(NB)至{capacity_max}g(XXL)", "吸收性能引用"],
    ["尺码适配", f"0-20kg六尺码覆盖；相邻重叠带5个；{FIT_GOOD_TOTAL}/{FIT_TOTAL_TESTERS}人次合身评价好/很好（{float(FIT_GOOD_RATE):.6%}）", "尺码适配校验"],
    ["价格一致性", f"6个SKU：初始EUR提议价通过{PRICE_INIT_STATUS_CNT['通过']}个、需修正{PRICE_INIT_STATUS_CNT['需修正']}个；修正后6/6通过，最大绝对偏差{float(MAX_ABS_FINAL_DEV):.6%}", "价格一致性校验"],
    ["发布判断", "可进入发布排版；禁止删除文案中的实验条件、尺码换码、认证范围和政府背书边界", "发布门禁与勾稽"],
], widths=[20, 108, 42], title=f"{ENTITY} · 欧美纸尿裤详情页五段式文案与合规校验报告",
      notes=["本报告所有核心数字均由附件01-05自下而上复算；公式缓存可离线回读。"])
wrap_all(ws, 1)

# ---- Sheet2 五段式详情页文案 ----
ws = wb.create_sheet("五段式详情页文案")
headers = ["段落ID", "英文段名", "最小字符", "最大字符", "最终英文文案", "字符数", "长度校验", "合规边界", "映射宣称ID", "证据引用", "发布门禁"]
ws.cell(row=1, column=1, value=f"{ENTITY} · 英语五段式详情页最终文案").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers))
for c, h in enumerate(headers, 1):
    put(ws, 3, c, h, bold=True, fill=HDR_FILL)
ws.row_dimensions[3].height = 36
for rr, row in enumerate(SECTION_ROWS, 4):
    put(ws, rr, 1, row["section"])
    put(ws, rr, 2, row["title"])
    put(ws, rr, 3, row["min_chars"], fmt=INT)
    put(ws, rr, 4, row["max_chars"], fmt=INT)
    put(ws, rr, 5, row["copy"])
    put(ws, rr, 6, (f"=LEN(E{rr})", row["chars"]), fmt=INT)
    put(ws, rr, 7, (f"=IF(AND(F{rr}>=C{rr},F{rr}<=D{rr}),\"通过\",\"复核\")", "通过" if row["length_ok"] else "复核"))
    put(ws, rr, 8, row["boundary"])
    put(ws, rr, 9, row["claim_ids"])
    put(ws, rr, 10, row["evidence_refs"])
    put(ws, rr, 11, (f"=IF(AND(G{rr}=\"通过\",H{rr}<>\"\",I{rr}<>\"\",J{rr}<>\"\"),\"通过\",\"复核\")", "通过" if row["publish_ok"] else "复核"))
autowidth(ws, [10, 34, 11, 11, 118, 10, 12, 58, 28, 42, 12])
wrap_all(ws, 1)

# ---- Sheet3 宣称判定与映射 ----
ws = wb.create_sheet("宣称判定与映射")
claim_headers = ["宣称ID", "最终段落", "原始候选表达", "类型", "证据ID", "风险", "处置", "最终/替代表达", "边界说明", "可用标记", "文案纳入"]
ws.cell(row=1, column=1, value=f"{ENTITY} · 候选宣称降级、禁用与最终映射（26条）").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(claim_headers))
for c, h in enumerate(claim_headers, 1):
    put(ws, 3, c, h, bold=True, fill=HDR_FILL)
for rr, claim in enumerate(CLAIMS, 4):
    usable = claim["action"] != "禁用删除"
    put(ws, rr, 1, claim["cid"])
    put(ws, rr, 2, claim["section"])
    put(ws, rr, 3, claim["original"])
    put(ws, rr, 4, claim["ctype"])
    put(ws, rr, 5, claim["evidence"])
    put(ws, rr, 6, claim["risk"])
    put(ws, rr, 7, claim["action"])
    put(ws, rr, 8, claim["final"])
    put(ws, rr, 9, claim["boundary"])
    put(ws, rr, 10, (f"=IF(G{rr}=\"禁用删除\",\"否\",\"是\")", "是" if usable else "否"))
    put(ws, rr, 11, (f"=IF(J{rr}=\"是\",\"已纳入\",\"未纳入\")", "已纳入" if usable else "未纳入"))
autowidth(ws, [10, 10, 58, 18, 24, 10, 12, 88, 58, 10, 12])
wrap_all(ws, 1)

# ---- Sheet4 材质证据边界 ----
ws = wb.create_sheet("材质证据边界")
ws.cell(row=1, column=1, value=f"{ENTITY} · 材质组成、证据范围与宣称边界").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=9)
for c, h in enumerate(["材料/组成部分", "功能", "占比", "证据ID", "证据状态", "宣称边界"], 1):
    put(ws, 3, c, h, bold=True, fill=HDR_FILL)
for rr, m in enumerate(MATERIALS, 4):
    evidences = m["evidence"].split(";")
    statuses = []
    for eid in evidences:
        ev = next((e for e in EVIDENCE_ROWS if e["eid"] == eid), None)
        statuses.append(ev["status"] if ev else "缺失")
    put(ws, rr, 1, m["component"])
    put(ws, rr, 2, m["function"])
    put(ws, rr, 3, m["pct"], fmt=PCT2)
    put(ws, rr, 4, m["evidence"])
    put(ws, rr, 5, ";".join(statuses))
    put(ws, rr, 6, m["boundary"])
put(ws, 10, 1, "合计", bold=True)
put(ws, 10, 2, "必须闭合", bold=True)
put(ws, 10, 3, ("=SUM(C4:C9)", Decimal("1.000")), fmt=PCT2, bold=True)
put(ws, 10, 4, "—", bold=True)
put(ws, 10, 5, "—", bold=True)
put(ws, 10, 6, "占比合计必须为100%", bold=True)
for c, h in enumerate(["证据ID", "类型", "出具方", "适用范围", "有效期至", "样本/批次", "关键结果", "状态", "可用性判定"], 1):
    put(ws, 13, c, h, bold=True, fill=HDR_FILL)
for rr, e in enumerate(EVIDENCE_ROWS, 14):
    usable = e["status"] in ("有效", "限定可用")
    put(ws, rr, 1, e["eid"])
    put(ws, rr, 2, e["kind"])
    put(ws, rr, 3, e["issuer"])
    put(ws, rr, 4, e["scope"])
    put(ws, rr, 5, e["valid_until"])
    put(ws, rr, 6, e["sample"])
    put(ws, rr, 7, e["result"])
    put(ws, rr, 8, e["status"])
    put(ws, rr, 9, (f"=IF(OR(H{rr}=\"有效\",H{rr}=\"限定可用\"),\"可使用\",\"不可作为支持\")", "可使用" if usable else "不可作为支持"))
autowidth(ws, [34, 34, 12, 24, 22, 66, 28, 24, 20])
wrap_all(ws, 1)

# ---- Sheet5 吸收原始记录 ----
ws = wb.create_sheet("吸收原始记录")
abs_headers = ["测试ID", "尺码", "样本序号", "方法", "吸收量g", "加压保持量g", "回渗g", "吸收时间s", "温度°C", "湿度%", "测试日期"]
ws.cell(row=1, column=1, value=f"{ENTITY} · 吸收实验逐样本记录（48条，供公式引用）").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(abs_headers))
for c, h in enumerate(abs_headers, 1):
    put(ws, 3, c, h, bold=True, fill=HDR_FILL)
for rr, r in enumerate(ABS_ROWS, 4):
    vals = [r["test_id"], r["size"], r["specimen"], r["method"], r["absorbed_g"], r["retention_g"], r["rewet_g"], r["acquisition_s"], r["temp_c"], r["humidity_pct"], r["test_date"]]
    for c, v in enumerate(vals, 1):
        put(ws, rr, c, v, fmt=NUM1 if c in (5, 6, 10) else NUM2 if c in (7, 8) else INT if c == 3 else None)
autowidth(ws, [15, 8, 10, 12, 12, 14, 10, 13, 10, 10, 14])
wrap_all(ws, 1)

# ---- Sheet6 吸收性能引用 ----
ws = wb.create_sheet("吸收性能引用")
perf_headers = ["尺码", "样本数", "平均吸收量g", "样本SD", "CV", "95%下限g", "保守引用g", "平均保持量g", "保持率", "平均回渗g", "平均吸收时间s", "目标吸收量g", "通过判定", "允许引用口径"]
ws.cell(row=1, column=1, value=f"{ENTITY} · 吸收性能统计与可引用边界").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(perf_headers))
for c, h in enumerate(perf_headers, 1):
    put(ws, 3, c, h, bold=True, fill=HDR_FILL)
for j, size in enumerate(SIZES):
    rr = 4 + j
    st = ABS_STATS[size]
    raw_start = 4 + j * 8
    raw_end = raw_start + 7
    citation = (f"{size}: conservative reference {st['conservative_g']} g under {TEST_METHOD}; "
                f"lab result only, not a leak-proof guarantee")
    put(ws, rr, 1, size)
    put(ws, rr, 2, (f"=COUNTIF('吸收原始记录'!$B$4:$B$51,A{rr})", st["n"]), fmt=INT)
    put(ws, rr, 3, (f"=ROUND(AVERAGEIF('吸收原始记录'!$B$4:$B$51,A{rr},'吸收原始记录'!$E$4:$E$51),2)", st["mean_abs"]), fmt=NUM2)
    put(ws, rr, 4, (f"=ROUND(_xlfn.STDEV.S('吸收原始记录'!$E${raw_start}:$E${raw_end}),2)", st["sd_abs"]), fmt=NUM2)
    put(ws, rr, 5, (f"=ROUND(D{rr}/C{rr},8)", st["cv"]), fmt=PCT6)
    put(ws, rr, 6, (f"=ROUND(C{rr}-1.895*D{rr}/SQRT(B{rr}),2)", st["lcl"]), fmt=NUM2)
    put(ws, rr, 7, (f"=FLOOR(F{rr},10)", st["conservative_g"]), fmt=INT)
    put(ws, rr, 8, (f"=ROUND(AVERAGEIF('吸收原始记录'!$B$4:$B$51,A{rr},'吸收原始记录'!$F$4:$F$51),2)", st["mean_retention"]), fmt=NUM2)
    put(ws, rr, 9, (f"=ROUND(H{rr}/C{rr},8)", st["retention_ratio"]), fmt=PCT6)
    put(ws, rr, 10, (f"=ROUND(AVERAGEIF('吸收原始记录'!$B$4:$B$51,A{rr},'吸收原始记录'!$G$4:$G$51),3)", st["mean_rewet"]), fmt=NUM3)
    put(ws, rr, 11, (f"=ROUND(AVERAGEIF('吸收原始记录'!$B$4:$B$51,A{rr},'吸收原始记录'!$H$4:$H$51),2)", st["mean_acq"]), fmt=NUM2)
    put(ws, rr, 12, st["target_abs"], fmt=NUM1)
    put(ws, rr, 13, (f"=IF(AND(C{rr}>=L{rr},I{rr}>=0.84,J{rr}<=0.4,K{rr}<=3.2,E{rr}<=0.025),\"通过\",\"复核\")", "通过" if st["passed"] else "复核"))
    put(ws, rr, 14, citation)
autowidth(ws, [9, 9, 14, 10, 10, 12, 12, 14, 10, 12, 15, 14, 12, 76])
wrap_all(ws, 1)

# ---- Sheet7 尺码适配校验 ----
ws = wb.create_sheet("尺码适配校验")
fit_headers = ["尺码", "体重下限kg", "体重上限kg", "片数/包", "试用人次", "合身好/很好", "合身率", "渗漏反馈", "渗漏率", "两码之间", "两码比例", "与下一码重叠kg", "红印反馈", "红印率", "文案规则"]
ws.cell(row=1, column=1, value=f"{ENTITY} · 尺码覆盖、重叠带与试穿反馈校验").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(fit_headers))
for c, h in enumerate(fit_headers, 1):
    put(ws, 3, c, h, bold=True, fill=HDR_FILL)
for j, spec in enumerate(SIZE_SPECS):
    rr = 4 + j
    size = spec["size"]
    fi = FIT_INPUT[size]
    good_rate = xround(Decimal(fi["good_fit"]) / Decimal(fi["testers"]), 8)
    leak_rate = xround(Decimal(fi["leak_reports"]) / Decimal(fi["testers"]), 8)
    between_rate = xround(Decimal(fi["between_size"]) / Decimal(fi["testers"]), 8)
    red_rate = xround(Decimal(fi["red_marks"]) / Decimal(fi["testers"]), 8)
    put(ws, rr, 1, size)
    put(ws, rr, 2, spec["weight_min"], fmt=NUM1)
    put(ws, rr, 3, spec["weight_max"], fmt=NUM1)
    put(ws, rr, 4, spec["pack_count"], fmt=INT)
    put(ws, rr, 5, fi["testers"], fmt=INT)
    put(ws, rr, 6, fi["good_fit"], fmt=INT)
    put(ws, rr, 7, (f"=ROUND(F{rr}/E{rr},8)", good_rate), fmt=PCT6)
    put(ws, rr, 8, fi["leak_reports"], fmt=INT)
    put(ws, rr, 9, (f"=ROUND(H{rr}/E{rr},8)", leak_rate), fmt=PCT6)
    put(ws, rr, 10, fi["between_size"], fmt=INT)
    put(ws, rr, 11, (f"=ROUND(J{rr}/E{rr},8)", between_rate), fmt=PCT6)
    if j < len(SIZE_OVERLAPS):
        width = SIZE_OVERLAPS[j]["width"]
        put(ws, rr, 12, (f"=MAX(0,MIN(C{rr},C{rr+1})-MAX(B{rr},B{rr+1}))", width), fmt=NUM1)
    else:
        put(ws, rr, 12, "终端尺码")
    put(ws, rr, 13, fi["red_marks"], fmt=INT)
    put(ws, rr, 14, (f"=ROUND(M{rr}/E{rr},8)", red_rate), fmt=PCT6)
    put(ws, rr, 15, "重叠带选大一码；检查腰围、腿围、红印、间隙和渗漏信号")
# 汇总区
for c, h in enumerate(["汇总项", "数值", "口径"], 1):
    put(ws, 12, c, h, bold=True, fill=HDR_FILL)
fit_summary = [
    ("试用人次合计", "=SUM(E4:E9)", FIT_TOTAL_TESTERS, "6尺码×30人次"),
    ("合身好/很好合计", "=SUM(F4:F9)", FIT_GOOD_TOTAL, "分子"),
    ("合身率", "=ROUND(B14/B13,8)", FIT_GOOD_RATE, "150/180"),
    ("渗漏反馈合计", "=SUM(H4:H9)", FIT_LEAK_TOTAL, "指标可与两码/红印重叠"),
    ("两码之间合计", "=SUM(J4:J9)", FIT_BETWEEN_TOTAL, "用于解释重叠带"),
    ("红印反馈合计", "=SUM(M4:M9)", FIT_RED_TOTAL, "红印是换码信号之一，与渗漏/两码指标可重叠"),
]
for rr, row in enumerate(fit_summary, 13):
    put(ws, rr, 1, row[0])
    put(ws, rr, 2, (row[1], row[2]), fmt=PCT6 if row[0] == "合身率" else INT)
    put(ws, rr, 3, row[3])
autowidth(ws, [9, 13, 13, 11, 11, 13, 12, 11, 12, 11, 12, 16, 11, 12, 76])
wrap_all(ws, 1)

# ---- Sheet8 价格一致性校验 ----
ws = wb.create_sheet("价格一致性校验")
price_headers = ["尺码", "USD MSRP", "提议EUR", "落地成本USD", "USD/EUR", "EU VAT", "容差", "US折扣", "EU折扣", "税前目标EUR", "计算EUR", "提议净税USD", "提议偏差", "提议判定", "最终净税USD", "最终偏差", "最终判定", "修正EUR", "US订阅价", "EU订阅价", "EU订阅净税USD", "最低净价USD", "毛利下限", "毛利判定", "说明"]
ws.cell(row=1, column=1, value=f"{ENTITY} · EUR/USD多币种价格一致性校验").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(price_headers))
for c, h in enumerate(price_headers, 1):
    put(ws, 3, c, h, bold=True, fill=HDR_FILL)
for rr, p in enumerate(PRICE_ROWS, 4):
    note = "提议价偏离，按口径修正" if p["initial_status"] == "需修正" else "提议价已在容差内"
    put(ws, rr, 1, p["size"])
    put(ws, rr, 2, p["usd"], fmt=USD)
    put(ws, rr, 3, p["proposed_eur"], fmt=EUR)
    put(ws, rr, 4, p["cost"], fmt=USD)
    put(ws, rr, 5, FX_USD_PER_EUR, fmt=NUM2)
    put(ws, rr, 6, EU_VAT, fmt=PCT2)
    put(ws, rr, 7, PARITY_TOL, fmt=PCT2)
    put(ws, rr, 8, US_SUB_DISCOUNT, fmt=PCT2)
    put(ws, rr, 9, EU_SUB_DISCOUNT, fmt=PCT2)
    put(ws, rr, 10, (f"=B{rr}/E{rr}*(1+F{rr})", p["pre_round"]), fmt=NUM4)
    put(ws, rr, 11, (f"=ROUND(J{rr},0)-0.01", p["calc_eur"]), fmt=EUR)
    put(ws, rr, 12, (f"=ROUND(C{rr}/(1+F{rr})*E{rr},6)", p["initial_net"]), fmt=NUM6)
    put(ws, rr, 13, (f"=ROUND((L{rr}-B{rr})/B{rr},8)", p["initial_dev"]), fmt=PCT6)
    put(ws, rr, 14, (f"=IF(ABS(M{rr})<=G{rr},\"通过\",\"需修正\")", p["initial_status"]))
    put(ws, rr, 15, (f"=ROUND(K{rr}/(1+F{rr})*E{rr},6)", p["final_net"]), fmt=NUM6)
    put(ws, rr, 16, (f"=ROUND((O{rr}-B{rr})/B{rr},8)", p["final_dev"]), fmt=PCT6)
    put(ws, rr, 17, (f"=IF(ABS(P{rr})<=G{rr},\"通过\",\"复核\")", p["final_status"]))
    put(ws, rr, 18, (f"=K{rr}-C{rr}", p["correction"]), fmt=EUR)
    put(ws, rr, 19, (f"=ROUND(B{rr}*(1-H{rr}),2)", p["us_promo"]), fmt=USD)
    put(ws, rr, 20, (f"=ROUND(K{rr}*(1-I{rr}),2)", p["eu_promo"]), fmt=EUR)
    put(ws, rr, 21, (f"=ROUND(T{rr}/(1+F{rr})*E{rr},6)", p["eu_promo_net"]), fmt=NUM6)
    put(ws, rr, 22, (f"=MIN(S{rr},U{rr})", p["min_net"]), fmt=NUM2)
    put(ws, rr, 23, (f"=ROUND((V{rr}-D{rr})/V{rr},8)", p["margin_floor"]), fmt=PCT6)
    put(ws, rr, 24, (f"=IF(W{rr}>=0.3,\"通过\",\"复核\")", p["margin_status"]))
    put(ws, rr, 25, note)
autowidth(ws, [8, 12, 12, 14, 10, 10, 10, 10, 10, 14, 12, 15, 12, 12, 15, 12, 12, 12, 12, 12, 16, 14, 12, 12, 30])
wrap_all(ws, 1)

# ---- Sheet9 发布门禁与勾稽 ----
ws = wb.create_sheet("发布门禁与勾稽")
ws.cell(row=1, column=1, value=f"{ENTITY} · 发布门禁与计数勾稽").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=6)
for c, h in enumerate(["校验项", "左侧值", "右侧值", "差异", "结果", "口径说明"], 1):
    put(ws, 3, c, h, bold=True, fill=HDR_FILL)
checks = [
    ("五段式段数", "=COUNTA('五段式详情页文案'!A4:A8)", 5, "=5", 5, "S1-S5恰5段"),
    ("文案发布门禁", "=COUNTIF('五段式详情页文案'!K4:K8,\"通过\")", 5, "=5", 5, "长度、边界、宣称、证据均通过"),
    ("候选宣称总数", "=COUNTA('宣称判定与映射'!A4:A29)", 26, "=26", 26, "候选判例26条"),
    ("宣称处置闭合", "=COUNTIF('宣称判定与映射'!G4:G29,\"直接使用\")+COUNTIF('宣称判定与映射'!G4:G29,\"降级使用\")+COUNTIF('宣称判定与映射'!G4:G29,\"禁用删除\")", 26, "=26", 26, "直接+降级+禁用=总数"),
    ("可用宣称映射数", "=COUNTIF('宣称判定与映射'!J4:J29,\"是\")", 20, "=COUNTA('五段式详情页文案'!A4:A8)*4", 20, "5段×4条原子宣称=20"),
    ("禁用宣称误入数", "=COUNTIFS('宣称判定与映射'!G4:G29,\"禁用删除\",'宣称判定与映射'!K4:K29,\"已纳入\")", 0, "=0", 0, "禁用删除不得进入最终文案"),
    ("材质占比闭合", "='材质证据边界'!C10", 1.0, "=1", 1.0, "组成占比合计100%"),
    ("吸收样本数", "=COUNTA('吸收原始记录'!A4:A51)", 48, "=COUNTA('吸收性能引用'!A4:A9)*8", 48, "6尺码×8样本"),
    ("吸收尺码通过数", "=COUNTIF('吸收性能引用'!M4:M9,\"通过\")", 6, "=6", 6, "全部尺码达到引用阈值"),
    ("试用人次闭合", "='尺码适配校验'!B13", FIT_TOTAL_TESTERS, "=180", FIT_TOTAL_TESTERS, "180人次"),
    ("相邻重叠带数", "=COUNT('尺码适配校验'!L4:L8)", 5, "=5", 5, "NB-S到XL-XXL共5个相邻重叠带"),
    ("价格SKU闭合", "=COUNTA('价格一致性校验'!A4:A9)", 6, "=6", 6, "6个尺码SKU"),
    ("初始价格判定闭合", "=COUNTIF('价格一致性校验'!N4:N9,\"通过\")+COUNTIF('价格一致性校验'!N4:N9,\"需修正\")", 6, "=6", 6, "初始通过4+需修正2=6"),
    ("最终价格通过数", "=COUNTIF('价格一致性校验'!Q4:Q9,\"通过\")", 6, "=6", 6, "修正后全部一致"),
    ("毛利门禁通过数", "=COUNTIF('价格一致性校验'!X4:X9,\"通过\")", 6, "=6", 6, "最低促销净价毛利率≥30%"),
]
row = 4
for name, lf, lv, rf, rv, note in checks:
    put(ws, row, 1, name)
    put(ws, row, 2, (lf, lv), fmt=NUM6 if isinstance(lv, float) and not float(lv).is_integer() else INT)
    put(ws, row, 3, (rf, rv), fmt=NUM6 if isinstance(rv, float) and not float(rv).is_integer() else INT)
    diff = float(lv) - float(rv)
    put(ws, row, 4, (f"=B{row}-C{row}", diff), fmt=NUM6)
    put(ws, row, 5, (f"=IF(ABS(D{row})<0.000001,\"通过\",\"失败\")", "通过"))
    put(ws, row, 6, note)
    row += 1
autowidth(ws, [28, 22, 22, 14, 12, 66])
wrap_all(ws, 1)

# 保存交付物并回读验证公式缓存
deliverable_name = "棉朵BloomBaby_欧美纸尿裤详情页五段式文案与合规校验.xlsx"
deliverable_path = os.path.join(DEL, deliverable_name)
formula_cell_count = len(FORMULA_CACHE)
expected_cache = dict(FORMULA_CACHE)
save_with_cache(wb, deliverable_path)

wbv = openpyxl.load_workbook(deliverable_path, data_only=True, read_only=False)
readback_errors = []
for (sname, coord), exp in expected_cache.items():
    got = wbv[sname][coord].value
    if isinstance(exp, (int, float)) and not isinstance(exp, bool):
        try:
            ok = got is not None and abs(float(got) - float(exp)) <= 1e-8
        except Exception:
            ok = False
    else:
        ok = got == exp
    if not ok:
        readback_errors.append(dict(sheet=sname, cell=coord, expected=exp, got=got))
assert not readback_errors, readback_errors[:10]
print(f"deliverable done; formula_cache={formula_cell_count}; readback_errors=0")

# ============================================================
# 十、禁用品牌词扫描与 stats.json
# ============================================================
def forbidden_terms():
    return ["朵" + "芽", "Doo" + "ya", "doo" + "ya", "乐购" + "优品"]


def scan_xlsx_forbidden(paths):
    hits = []
    terms = forbidden_terms()
    for path in paths:
        with zipfile.ZipFile(path, "r") as zf:
            for name in zf.namelist():
                if not name.endswith((".xml", ".rels")):
                    continue
                text = zf.read(name).decode("utf-8", errors="ignore")
                for term in terms:
                    if term in text:
                        hits.append((path, name, term))
    return hits


xlsx_paths = [os.path.join(ATT, p) for p in sorted(os.listdir(ATT)) if p.endswith(".xlsx")]
xlsx_paths += [deliverable_path]
brand_hits = scan_xlsx_forbidden(xlsx_paths)
assert not brand_hits, brand_hits

stats = dict(
    tid=TID,
    entity=ENTITY,
    company=COMPANY,
    scenario=PRODUCT_DESC,
    data_cutoff=DATA_CUTOFF,
    publish_date=PUBLISH_DATE,
    copy=dict(
        sections=len(SECTION_ROWS), total_chars=TOTAL_COPY_CHARS, total_words=TOTAL_COPY_WORDS,
        all_length_pass=all(r["length_ok"] for r in SECTION_ROWS),
        all_publish_gate_pass=all(r["publish_ok"] for r in SECTION_ROWS),
        section_chars={r["section"]: r["chars"] for r in SECTION_ROWS},
        claim_ids_by_section=CLAIMS_BY_SECTION,
    ),
    claims=dict(
        total=len(CLAIMS), action_counts=dict(sorted(CLAIM_ACTION_CNT.items())),
        usable=len(USABLE_CLAIMS), prohibited=CLAIM_ACTION_CNT["禁用删除"],
        mapped_sections=5, atoms_per_section=4,
        prohibited_ids=[c["cid"] for c in CLAIMS if c["action"] == "禁用删除"],
    ),
    materials=dict(
        components=len(MATERIALS), pct_sum=float(sum(m["pct"] for m in MATERIALS)),
        evidence_total=len(EVIDENCE_ROWS), evidence_status_counts=dict(sorted(EVIDENCE_STATUS_CNT.items())),
        patch_panel_n=52, irritation_signals=0,
    ),
    absorption=dict(
        samples=len(ABS_ROWS), sizes=len(ABS_STATS), samples_per_size=8,
        all_pass=all(v["passed"] for v in ABS_STATS.values()),
        conservative_range_g=[capacity_min, capacity_max],
        acquisition_range_s=[acq_min, acq_max], rewet_range_g=[rewet_min, rewet_max],
        by_size={k: {kk: (float(vv) if isinstance(vv, Decimal) else vv) for kk, vv in v.items()} for k, v in ABS_STATS.items()},
    ),
    sizing=dict(
        sizes=len(SIZE_SPECS), coverage_kg=[SIZE_SPECS[0]["weight_min"], SIZE_SPECS[-1]["weight_max"]],
        adjacent_overlap_count=len(SIZE_OVERLAPS), overlap_widths=SIZE_OVERLAPS,
        testers=FIT_TOTAL_TESTERS, good_fit_total=FIT_GOOD_TOTAL, good_fit_rate=float(FIT_GOOD_RATE),
        leak_reports=FIT_LEAK_TOTAL, between_size=FIT_BETWEEN_TOTAL, red_marks=FIT_RED_TOTAL,
    ),
    pricing=dict(
        currency_pair="EUR/USD", usd_per_eur=float(FX_USD_PER_EUR), eu_vat=float(EU_VAT),
        tolerance=float(PARITY_TOL), sku_count=len(PRICE_ROWS),
        initial_status_counts=dict(sorted(PRICE_INIT_STATUS_CNT.items())),
        final_status_counts=dict(sorted(PRICE_FINAL_STATUS_CNT.items())),
        corrected_skus=[r["size"] for r in PRICE_ROWS if r["initial_status"] == "需修正"],
        initial_deviations={r["size"]: float(r["initial_dev"]) for r in PRICE_ROWS},
        final_deviations={r["size"]: float(r["final_dev"]) for r in PRICE_ROWS},
        final_eur={r["size"]: float(r["calc_eur"]) for r in PRICE_ROWS},
        max_abs_final_deviation=float(MAX_ABS_FINAL_DEV),
        min_margin_floor=float(MIN_MARGIN_FLOOR),
        margin_status_counts=dict(sorted(MARGIN_STATUS_CNT.items())),
    ),
    validation=dict(
        claim_action_sum=sum(CLAIM_ACTION_CNT.values()),
        usable_claim_atoms=len(USABLE_CLAIMS),
        material_pct_sum=float(sum(m["pct"] for m in MATERIALS)),
        absorption_sample_sum=len(ABS_ROWS),
        fit_tester_sum=FIT_TOTAL_TESTERS,
        price_initial_sum=sum(PRICE_INIT_STATUS_CNT.values()),
        price_final_pass=PRICE_FINAL_STATUS_CNT["通过"],
        formula_cells=formula_cell_count,
        cached_formula_cells=formula_cell_count,
        readback_errors=len(readback_errors),
        forbidden_brand_hits=len(brand_hits),
    ),
    deliverable=dict(file=deliverable_name, sheets=9),
)
# 计数闭合断言：任何分项合计不等于总数即失败。
assert stats["validation"]["claim_action_sum"] == len(CLAIMS)
assert stats["validation"]["usable_claim_atoms"] == len(SECTION_ROWS) * 4
assert abs(stats["validation"]["material_pct_sum"] - 1.0) < 1e-12
assert stats["validation"]["absorption_sample_sum"] == len(SIZES) * 8
assert stats["validation"]["fit_tester_sum"] == len(SIZES) * 30
assert stats["validation"]["price_initial_sum"] == len(PRICE_ROWS)
assert stats["validation"]["price_final_pass"] == len(PRICE_ROWS)
assert stats["validation"]["readback_errors"] == 0
assert stats["validation"]["forbidden_brand_hits"] == 0

with open(os.path.join(TMP, "stats.json"), "w", encoding="utf-8") as f:
    json.dump(stats, f, ensure_ascii=False, indent=1)
print("stats.json written")
print("files:", sorted(os.listdir(ATT)), "|", sorted(os.listdir(DEL)))
print("summary:", json.dumps({
    "copy": stats["copy"], "claims": stats["claims"],
    "pricing": {k: stats["pricing"][k] for k in ["initial_status_counts", "final_status_counts", "corrected_skus", "max_abs_final_deviation", "min_margin_floor"]},
    "formula_cells": formula_cell_count,
}, ensure_ascii=False))
