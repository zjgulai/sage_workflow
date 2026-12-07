#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037446717706020 采购谈判与合同工作流 > 分析采购成本结构（P1，meta_hit=true，[6/6]）
业务场景：棉朵BloomBaby 2026款旗舰双向高景观折叠婴儿推车（BB-1200）与 360° 旋转 i-Size 智能安全座椅（CS-360）
          6 家核心供应商报价 BOM 成本分解核验、标准成本差异测算、成本占比基准比对、质量与资金成本纳入 TCO
          及谈判优先级与目标价测算（CNY 人民币口径，含 13% 增值税与未税净成本双对照）。
产出：
  - answers/7709037446717706020/attachments/ 5 份输入 .xlsx
  - answers/7709037446717706020/deliverables/ 1 份多 Sheet 含真实 Excel 公式交付 .xlsx
  - answers/7709037446717706020/tmp/stats.json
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
from xlsx_common import autowidth, style_header, write_title

TID = "7709037446717706020"
BASE = os.path.join(ROOT, "answers", TID)
ATT = os.path.join(BASE, "attachments")
DEL = os.path.join(BASE, "deliverables")
TMP = os.path.join(BASE, "tmp")
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ASOF = "2026-01-12"
VAT_RATE = Decimal("0.13")
WACC_ANNUAL = Decimal("0.06")
BASE_PAY_DAYS = 60


# ============ 精度工具 ============
def d2(val):
    return Decimal(str(val)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def f2(val):
    return float(d2(val))


def d4(val):
    return float(Decimal(str(val)).quantize(Decimal("0.0001"), rounding=ROUND_HALF_UP))


def d1(val):
    return float(Decimal(str(val)).quantize(Decimal("0.1"), rounding=ROUND_HALF_UP))


def sum2(vals):
    return float(sum((Decimal(str(x)) for x in vals), Decimal("0.00")).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))


def to_vat(ex_vat):
    return float((Decimal(str(ex_vat)) * (Decimal("1.00") + VAT_RATE)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))


# ============ 1. 原始主数据定义（生成 附件01 ~ 附件05） ============

# 1.1 采购SKU需求（附件01）
SKU_DEMANDS = [
    {
        "sku": "BB-1200",
        "name": "2026款旗舰双向高景观折叠婴儿推车",
        "category": "婴童出行耐用品-婴儿车",
        "annual_vol": 18000,
        "delivery_wh": "杭州总仓(含全国分拨)",
        "safety_flag": "是(GB 14748 / EN 1888 出行安全敏感)",
        "std_ex_vat": 450.00,
        "std_in_vat": 508.50,
        "walk_away_ex": 477.00,
        "walk_away_tco": 485.00,
        "dual_source_rule": "合格TCO第1主供60% + 合格二供40%（质检/索赔>=2.0%红线方0%不授标）",
        "claim_unit_std": 320.00,
    },
    {
        "sku": "CS-360",
        "name": "2026款旗舰360°旋转i-Size智能安全座椅",
        "category": "婴童出行耐用品-安全座椅",
        "annual_vol": 15000,
        "delivery_wh": "杭州总仓(含全国分拨)",
        "safety_flag": "是(3C / ECE R129 i-Size 高敏安全件)",
        "std_ex_vat": 600.00,
        "std_in_vat": 678.00,
        "walk_away_ex": 636.00,
        "walk_away_tco": 646.00,
        "dual_source_rule": "现役大产能主供55%(需压至红线内) + 合格TCO第1二供45%（红线方0%）",
        "claim_unit_std": 380.00,
    },
]
SKU_MAP = {x["sku"]: x for x in SKU_DEMANDS}

# 1.2 核心供应商主档（附件01）
SUPPLIERS = [
    {
        "sup_id": "SUP-01",
        "sup_name": "昆山童翼精密机械有限公司",
        "city": "江苏昆山",
        "sku": "BB-1200",
        "role": "现役主供",
        "role_weight": 20,
        "cur_share": 0.75,
        "lead_days": 18,
        "moq": 500,
        "pay_term_desc": "月结30天(100%票到30天电汇)",
        "pre_ratio": 0.00,
        "pre_days": 0,
        "tail_ratio": 1.00,
        "tail_days": 30,
        "nre_contract": "NRE-2025-BB01",
        "rec_alloc": 0.40,
        "trade_term": "含运到杭州总仓(未税列报)",
        "note": "现役主供，主车架铝模已由棉朵买断；报价含惯性溢价与重复摊销",
    },
    {
        "sup_id": "SUP-02",
        "sup_name": "宁波嘉贝童车科技有限公司",
        "city": "浙江宁波",
        "sku": "BB-1200",
        "role": "主力二供候选",
        "role_weight": 15,
        "cur_share": 0.25,
        "lead_days": 16,
        "moq": 500,
        "pay_term_desc": "月结90天(100%票到90天银承/电汇)",
        "pre_ratio": 0.00,
        "pre_days": 0,
        "tail_ratio": 1.00,
        "tail_days": 90,
        "nre_contract": "无(仅常规通用塑模小额摊销)",
        "rec_alloc": 0.60,
        "trade_term": "含运到杭州总仓(部分行混入13%税)",
        "note": "精益制造与账期优势显著；部分五金外购件单价误按含13%税填入",
    },
    {
        "sup_id": "SUP-03",
        "sup_name": "慈溪乐途出行用品有限公司",
        "city": "浙江慈溪",
        "sku": "BB-1200",
        "role": "质量待整改备选",
        "role_weight": 5,
        "cur_share": 0.00,
        "lead_days": 22,
        "moq": 800,
        "pay_term_desc": "40%预付(提前30天)+60%货到即付",
        "pre_ratio": 0.40,
        "pre_days": 30,
        "tail_ratio": 0.60,
        "tail_days": 0,
        "nre_contract": "无",
        "rec_alloc": 0.00,
        "trade_term": "EXW出厂自提(漏报运费与辅材)",
        "note": "表面裸价最低但存在EXW漏运费、漏辅材、重复报废损耗及严重质量账期隐患",
    },
    {
        "sup_id": "SUP-04",
        "sup_name": "镇江安驰汽车安全系统有限公司",
        "city": "江苏镇江",
        "sku": "CS-360",
        "role": "现役主供",
        "role_weight": 20,
        "cur_share": 0.80,
        "lead_days": 20,
        "moq": 400,
        "pay_term_desc": "月结30天(100%票到30天电汇)",
        "pre_ratio": 0.00,
        "pre_days": 0,
        "tail_ratio": 1.00,
        "tail_days": 30,
        "nre_contract": "NRE-2025-CS01(专模已归属，仅余通用模摊销)",
        "rec_alloc": 0.55,
        "trade_term": "含运到杭州总仓(未税列报)",
        "note": "具i-Size动态实验室及高产能，但管费与利润率严重超行业基准上限",
    },
    {
        "sup_id": "SUP-05",
        "sup_name": "台州护航高分子模塑股份有限公司",
        "city": "浙江台州",
        "sku": "CS-360",
        "role": "主力二供候选",
        "role_weight": 15,
        "cur_share": 0.20,
        "lead_days": 17,
        "moq": 400,
        "pay_term_desc": "月结75天(100%票到75天电汇)",
        "pre_ratio": 0.00,
        "pre_days": 0,
        "tail_ratio": 1.00,
        "tail_days": 75,
        "nre_contract": "NRE-2025-CS02(通用旋转模18万元按15000台/年摊销)",
        "rec_alloc": 0.45,
        "trade_term": "含运到杭州总仓(未税列报)",
        "note": "注塑自制成本优势大、品质最佳、账期优；但传感模块外购溢价且模具分母错按10000台摊销",
    },
    {
        "sup_id": "SUP-06",
        "sup_name": "东莞智安儿童安全科技有限公司",
        "city": "广东东莞",
        "sku": "CS-360",
        "role": "质量待整改备选",
        "role_weight": 5,
        "cur_share": 0.00,
        "lead_days": 25,
        "moq": 600,
        "pay_term_desc": "月结15天(100%票到15天电汇)",
        "pre_ratio": 0.00,
        "pre_days": 0,
        "tail_ratio": 1.00,
        "tail_days": 15,
        "nre_contract": "无",
        "rec_alloc": 0.00,
        "trade_term": "含运到杭州总仓(漏计外箱包装)",
        "note": "电子传感成本全组最低，但漏计外箱包装、华南长途运费高且卡扣/质保不良率超红线",
    },
]
SUP_MAP = {s["sup_id"]: s for s in SUPPLIERS}

# 1.3 已买断/协议模具资产台账（附件01）
MOLD_ASSETS = [
    ("NRE-2025-BB01", "BB-1200", "SUP-01", "BB-1200主车架铝管折弯与压铸模组", 420000.00, "2025-10-15已全额买断", 0.00,
     "模具产权100%归属棉朵，2026量产报价严禁再列报主车架模具摊销（常规塑胶通用辅模标准上限¥4.50/台）"),
    ("NRE-2025-CS02", "CS-360", "SUP-05", "CS-360通用底座与旋转盘共享改造模", 180000.00, "协议约定按年度规划15,000台摊销", 12.00,
     "单台模具摊销上限 = 180,000 / 15,000 = ¥12.00/台，禁止按10,000台小批量分母多摊¥18.00/台"),
]

# 1.4 标准BOM清单（附件03，未税CNY）
STD_BOM = {
    "BB-1200": [
        ("BB-M01", "航空铝镁合金主车架管材及焊接件", "车架结构件", 1.0, "套", 95.00, "核心A类"),
        ("BB-M02", "一键换向转向旋转底座总成", "车架结构件", 1.0, "套", 28.00, "核心A类"),
        ("BB-M03", "PU免充气四轮避震模组含轴承", "轮组与避震五金", 4.0, "组", 13.00, "核心A类"),
        ("BB-M04", "一踩双刹连动制动踏板机构", "轮组与避震五金", 1.0, "套", 15.00, "B类重点"),
        ("BB-M05", "单手秒收折叠联锁安全卡扣件", "轮组与避震五金", 2.0, "套", 9.00, "核心A类"),
        ("BB-M06", "600D阳离子防泼水外篷布及遮阳网", "纺织面料与睡篮", 1.1, "米", 20.00, "B类重点"),
        ("BB-M07", "A类亲肤有机棉睡垫及五点式安全带", "纺织面料与睡篮", 1.0, "套", 26.00, "核心A类"),
        ("BB-M08", "透气3D蜂窝靠背支撑板及置物篮", "纺织面料与睡篮", 1.0, "套", 15.00, "C类常规"),
        ("BB-M09", "PP+玻纤增强关节护套及扶手注塑件", "塑胶注塑件", 1.0, "套", 16.00, "B类重点"),
        ("BB-M10", "植鞣超纤皮手把套与前护栏套", "塑胶注塑件", 1.0, "套", 11.00, "C类常规"),
        ("BB-M11", "不锈钢紧固铆钉弹簧与3C标识包", "包装与标识辅材", 1.0, "包", 5.00, "合规必需"),
        ("BB-M12", "五层AB瓦楞彩箱+EPE防撞护角", "包装与标识辅材", 1.0, "套", 12.00, "C类常规"),
    ],
    "CS-360": [
        ("CS-M01", "高强度HDPE+PP一体注塑主壳体及底座", "注塑与金属骨架", 1.0, "套", 110.00, "核心A类"),
        ("CS-M02", "ISOFIX刚性双锁锚栓与碳钢支撑腿", "注塑与金属骨架", 1.0, "套", 66.00, "核心A类"),
        ("CS-M03", "360度钢珠无极旋转盘及调角机构", "注塑与金属骨架", 1.0, "套", 42.00, "核心A类"),
        ("CS-M04", "高密度EPP头枕与侧面SIP吸能护翼", "吸能缓冲材料", 1.0, "套", 33.00, "核心A类"),
        ("CS-M05", "慢回弹记忆海绵新生儿内衬垫", "吸能缓冲材料", 1.0, "套", 21.00, "B类重点"),
        ("CS-M06", "车规级五点式高强织带与金属卡扣", "安全带与五金", 1.0, "套", 30.00, "核心A类"),
        ("CS-M07", "防滑肩带硅胶护套与磁吸收纳扣", "安全带与五金", 1.0, "套", 8.00, "C类常规"),
        ("CS-M08", "FMVSS302阻燃亲肤透气温控针织布套", "阻燃亲肤面料", 1.0, "套", 35.00, "B类重点"),
        ("CS-M09", "BLE智能防遗忘压力传感及报警模组", "智能电子与传感", 1.0, "套", 24.00, "核心A类"),
        ("CS-M10", "铝合金防翻转抗反冲护栏", "注塑与金属骨架", 1.0, "件", 18.00, "B类重点"),
        ("CS-M11", "防锈销轴紧固件与阻燃警示标签包", "辅材与包装", 1.0, "包", 5.00, "合规必需"),
        ("CS-M12", "加厚五层瓦楞防压外箱+PE袋吸塑托", "辅材与包装", 1.0, "套", 16.00, "包装必需"),
    ],
}

# 标准非BOM成本（附件03，未税CNY）
STD_NONBOM = {
    "BB-1200": {"加工制造": 54.00, "模具摊销": 4.50, "到仓物流": 13.50, "管理研发": 27.00, "合理利润": 36.00, "废品损耗": 0.00},
    "CS-360":  {"加工制造": 72.00, "模具摊销": 12.00, "到仓物流": 18.00, "管理研发": 39.00, "合理利润": 51.00, "废品损耗": 0.00},
}

# 6大成本桶行业健康占比基准与预警上限（附件03）
COST_BUCKETS = ["直接材料", "加工制造", "模具摊销", "到仓物流", "管理研发", "合理利润"]
BENCHMARK_SHARES = {
    "BB-1200": {
        "直接材料": (0.700, 0.660, 0.720, "偏离基准下限<-3.0pct提示非BOM费用挤压物料空间"),
        "加工制造": (0.120, 0.105, 0.135, "超过13.5%触发工时/工艺效率异常预警"),
        "模具摊销": (0.010, 0.000, 0.015, "超过1.5%触发模具重复/超额摊销预警"),
        "到仓物流": (0.030, 0.020, 0.040, "超过4.0%触发远程运距或包材物流冗余预警"),
        "管理研发": (0.060, 0.045, 0.065, "严格上限<=6.5%，超6.5%触发管费膨胀预警"),
        "合理利润": (0.080, 0.060, 0.085, "严格上限<=8.5%，超8.5%触发超额利润预警"),
    },
    "CS-360": {
        "直接材料": (0.680, 0.645, 0.710, "低于64.5%提示管费利润挤压核心材料占比"),
        "加工制造": (0.120, 0.100, 0.135, "超过13.5%触发装配工时溢价预警"),
        "模具摊销": (0.020, 0.000, 0.025, "超过2.5%触发模具分母低估或重复摊销预警"),
        "到仓物流": (0.030, 0.020, 0.035, "超过3.5%触发跨区大件干线运费劣势预警"),
        "管理研发": (0.065, 0.045, 0.065, "严格上限<=6.5%，超6.5%触发管费膨胀预警"),
        "合理利润": (0.085, 0.060, 0.085, "严格上限<=8.5%，超8.5%触发超额利润预警"),
    },
}

# 1.5 供应商原始BOM报价明细（附件02源数据）
# (qty_q, price_q, tax_flag, decl_amt_override_or_None, note)
RAW_BOM_QUOTES = {
    "SUP-01": [
        (1.0, 99.00, "未税", 105.50, "声明行金额错填105.50，实算1.0*99.00=99.00（算术多计6.50）"),
        (1.0, 30.00, "未税", None, "老牌常规报价"),
        (4.0, 14.00, "未税", None, "轴承外购单价偏高"),
        (1.0, 16.00, "未税", None, "常规报价"),
        (2.0, 9.50, "未税", None, "常规报价"),
        (1.2, 21.00, "未税", None, "裁剪损耗偏高，报价用量1.20m vs 标准1.10m"),
        (1.0, 28.00, "未税", None, "常规报价"),
        (1.0, 16.00, "未税", None, "常规报价"),
        (1.0, 17.50, "未税", None, "常规报价"),
        (1.0, 11.50, "未税", None, "常规报价"),
        (1.0, 5.50, "未税", None, "常规报价"),
        (1.0, 13.50, "未税", None, "常规报价"),
    ],
    "SUP-02": [
        (1.0, 93.00, "未税", None, "铝镁管材直采压铸优势，低于标准2.00"),
        (1.0, 28.00, "未税", None, "精准对标标准"),
        (4.0, 15.82, "含13%税", None, "误按含13%税单价15.82填入未税表，还原未税=14.00"),
        (1.0, 15.00, "未税", None, "精准对标标准"),
        (2.0, 11.30, "含13%税", None, "误按含13%税单价11.30填入未税表，还原未税=10.00"),
        (1.1, 20.00, "未税", None, "精准对标标准"),
        (1.0, 25.00, "未税", None, "面料直采优势，低于标准1.00"),
        (1.0, 15.00, "未税", None, "精准对标标准"),
        (1.0, 16.00, "未税", None, "精准对标标准"),
        (1.0, 11.00, "未税", None, "精准对标标准"),
        (1.0, 5.00, "未税", None, "精准对标标准"),
        (1.0, 14.00, "未税", None, "纸箱印刷小幅溢价"),
    ],
    "SUP-03": [
        (1.0, 99.00, "未税", None, "外购车架管材无议价权"),
        (1.0, 29.00, "未税", None, "常规报价"),
        (4.0, 13.00, "未税", None, "低价轮组存在轴承异响不良隐患"),
        (1.0, 15.50, "未税", None, "常规报价"),
        (2.0, 9.00, "未税", None, "常规报价"),
        (1.3, 20.00, "未税", None, "裁切工艺落后，用量含高损耗1.30m vs 标准1.10m"),
        (1.0, 26.00, "未税", None, "对标标准"),
        (1.0, 15.50, "未税", None, "常规报价"),
        (1.0, 16.50, "未税", None, "常规报价"),
        (1.0, 11.50, "未税", None, "常规报价"),
        (0.0, 0.00, "未税", 0.00, "漏报紧固包与3C标识，核验须按标准¥5.00补齐"),
        (1.0, 13.00, "未税", None, "常规报价"),
    ],
    "SUP-04": [
        (1.0, 115.00, "未税", None, "外协注塑溢价"),
        (1.0, 72.00, "未税", None, "ISOFIX锚栓溢价"),
        (1.0, 44.00, "未税", None, "旋转盘小幅溢价"),
        (1.1, 35.00, "未税", None, "EPP切料损耗超标，报价用量1.10 vs 1.00"),
        (1.0, 22.00, "未税", None, "小幅溢价"),
        (1.0, 32.00, "未税", None, "小幅溢价"),
        (1.0, 8.50, "未税", None, "小幅溢价"),
        (1.0, 37.00, "未税", None, "小幅溢价"),
        (1.0, 26.00, "未税", None, "小幅溢价"),
        (1.0, 19.00, "未税", None, "小幅溢价"),
        (1.0, 5.50, "未税", None, "小幅溢价"),
        (1.0, 17.00, "未税", None, "小幅溢价"),
    ],
    "SUP-05": [
        (1.0, 102.00, "未税", None, "自有大型双色注塑机自制，低于标准8.00"),
        (1.0, 65.00, "未税", None, "优势五金报价"),
        (1.0, 41.00, "未税", None, "优势结构件报价"),
        (1.0, 32.00, "未税", None, "自有发泡产线，低于标准1.00"),
        (1.0, 21.00, "未税", None, "精准对标标准"),
        (1.0, 30.00, "未税", None, "精准对标标准"),
        (1.0, 8.00, "未税", None, "精准对标标准"),
        (1.0, 35.00, "未税", None, "精准对标标准"),
        (1.0, 34.00, "未税", None, "传感模组经中间商外购严重溢价+10.00(+41.7%)，重点谈判项"),
        (1.0, 18.00, "未税", None, "精准对标标准"),
        (1.0, 5.00, "未税", None, "精准对标标准"),
        (1.0, 16.00, "未税", None, "精准对标标准"),
    ],
    "SUP-06": [
        (1.0, 114.00, "未税", None, "华南外协注塑成本高"),
        (1.0, 68.00, "未税", None, "常规报价"),
        (1.0, 43.00, "未税", None, "小幅溢价"),
        (1.0, 34.00, "未税", None, "小幅溢价"),
        (1.0, 21.50, "未税", None, "常规报价"),
        (1.0, 31.00, "未税", None, "小幅溢价"),
        (1.0, 8.00, "未税", None, "常规报价"),
        (1.0, 36.00, "未税", None, "小幅溢价"),
        (1.0, 21.00, "未税", None, "自有SMT电子产线，传感模组全组最低21.00"),
        (1.0, 19.00, "未税", None, "小幅溢价"),
        (1.0, 5.50, "未税", None, "常规报价"),
        (0.0, 0.00, "未税", 0.00, "漏计外箱吸塑包装（备注实报实销），核验须按标准¥16.00补齐"),
    ],
}

# 1.6 非BOM费用原始报价（附件02源数据）
RAW_NONBOM = {
    "SUP-01": [
        ("加工制造", 58.00, "老产线人工与装配工费偏高"),
        ("模具摊销", 10.50, "含常规塑胶辅模¥4.50 + 重复列报已买断主车架模NRE-2025-BB01 ¥6.00"),
        ("到仓物流", 14.00, "昆山至杭州总仓干线配送"),
        ("管理研发", 41.00, "管理费分摊率偏高（>8%）"),
        ("合理利润", 49.50, "现役主供惯性毛利诉求高（~10%）"),
        ("废品损耗", 0.00, "未单列"),
    ],
    "SUP-02": [
        ("加工制造", 54.00, "精益自动化产线，对标标准"),
        ("模具摊销", 4.50, "常规通用辅模摊销，符合标准"),
        ("到仓物流", 13.50, "宁波至杭州短途直达，符合标准"),
        ("管理研发", 29.00, "精益管控，低于基准上限6.5%"),
        ("合理利润", 38.00, "诚意挑战报价，低于基准上限8.5%"),
        ("废品损耗", 0.00, "未单列"),
    ],
    "SUP-03": [
        ("加工制造", 60.00, "手工装配比重高，工费偏高"),
        ("模具摊销", 4.50, "常规通用辅模摊销"),
        ("到仓物流", 0.00, "报价口径为EXW慈溪出厂自提，未含至杭州总仓运费（核验补标准¥14.00）"),
        ("管理研发", 31.00, "一般管理费分摊"),
        ("合理利润", 45.00, "隐性目标利润偏高"),
        ("废品损耗", 4.80, "BOM布套用量已按1.30m计入高损耗，又单列废品损耗补差属双重计提，应剔除"),
    ],
    "SUP-04": [
        ("加工制造", 72.00, "精准对标标准装配工费"),
        ("模具摊销", 12.00, "通用旋转模合理摊销"),
        ("到仓物流", 16.00, "镇江至杭州干线运费"),
        ("管理研发", 66.00, "管理与实验室折旧摊销严重虚高（9.70% >> 6.5%上限）"),
        ("合理利润", 78.00, "独占优势索取高额利润（11.46% >> 8.5%上限）"),
        ("废品损耗", 0.00, "未单列"),
    ],
    "SUP-05": [
        ("加工制造", 64.00, "高效注塑产线人工工费低于标准8.00"),
        ("模具摊销", 18.00, "NRE-2025-CS02错按10,000台小批摊销，应按协议15,000台摊销¥12.00"),
        ("到仓物流", 18.00, "台州至杭州总仓运费，对标标准"),
        ("管理研发", 40.00, "管费占6.72%，微超6.5%上限"),
        ("合理利润", 54.00, "利润占9.08%，略超8.5%上限"),
        ("废品损耗", 0.00, "未单列"),
    ],
    "SUP-06": [
        ("加工制造", 68.00, "组装人工费"),
        ("模具摊销", 12.00, "通用模摊销"),
        ("到仓物流", 24.00, "东莞至杭州跨省长途大件运费劣势（+6.00高于标准）"),
        ("管理研发", 38.00, "一般管理费"),
        ("合理利润", 50.00, "一般利润诉求"),
        ("废品损耗", 0.00, "未单列"),
    ],
}

# 1.7 2025 Q1~Q4 质量来料检验与售后质保索赔原始台账（附件04，24行 = 6家×4季度）
QUALITY_LOGS = [
    # SUP-01: 12,000抽检 -> 108不良 (0.90%), 84索赔 (0.70%)
    ("QL-01", "SUP-01", "BB-1200", "2025-Q1", 2800, 27, 21, "常规抽检合格，偶发漆面划痕"),
    ("QL-02", "SUP-01", "BB-1200", "2025-Q2", 3000, 27, 21, "稳定交付"),
    ("QL-03", "SUP-01", "BB-1200", "2025-Q3", 3200, 28, 22, "618后批次稳定"),
    ("QL-04", "SUP-01", "BB-1200", "2025-Q4", 3000, 26, 20, "双11大促交付平稳"),
    # SUP-02: 8,000抽检 -> 52不良 (0.65%), 40索赔 (0.50%)
    ("QL-05", "SUP-02", "BB-1200", "2025-Q1", 1500, 12, 9, "二供试产表现优良"),
    ("QL-06", "SUP-02", "BB-1200", "2025-Q2", 2000, 13, 10, "自动化焊接良率提升"),
    ("QL-07", "SUP-02", "BB-1200", "2025-Q3", 2200, 14, 11, "批间一致性佳"),
    ("QL-08", "SUP-02", "BB-1200", "2025-Q4", 2300, 13, 10, "连续两季不良率<0.65%"),
    # SUP-03: 5,000抽检 -> 210不良 (4.20%), 175索赔 (3.50%)
    ("QL-09", "SUP-03", "BB-1200", "2025-Q1", 1000, 40, 34, "轮组轴承异响触发IQC预警"),
    ("QL-10", "SUP-03", "BB-1200", "2025-Q2", 1200, 50, 42, "折叠卡扣阻滞退货上升"),
    ("QL-11", "SUP-03", "BB-1200", "2025-Q3", 1300, 56, 46, "升级加严全检，返工频繁"),
    ("QL-12", "SUP-03", "BB-1200", "2025-Q4", 1500, 64, 53, "黑五/双11高负荷下不良率突破4.2%"),
    # SUP-04: 12,000抽检 -> 132不良 (1.10%), 96索赔 (0.80%)
    ("QL-13", "SUP-04", "CS-360", "2025-Q1", 2500, 28, 20, "常规抽检通过"),
    ("QL-14", "SUP-04", "CS-360", "2025-Q2", 2800, 31, 22, "EPP边角偶有毛刺"),
    ("QL-15", "SUP-04", "CS-360", "2025-Q3", 3200, 35, 26, "整体质量可控"),
    ("QL-16", "SUP-04", "CS-360", "2025-Q4", 3500, 38, 28, "大促期良率维持98.9%"),
    # SUP-05: 8,000抽检 -> 44不良 (0.55%), 32索赔 (0.40%)
    ("QL-17", "SUP-05", "CS-360", "2025-Q1", 1400, 9, 6, "注塑壳体尺寸精度极高"),
    ("QL-18", "SUP-05", "CS-360", "2025-Q2", 1800, 10, 7, "稳定量产表现优异"),
    ("QL-19", "SUP-05", "CS-360", "2025-Q3", 2200, 12, 9, "全场最低不良率与索赔率"),
    ("QL-20", "SUP-05", "CS-360", "2025-Q4", 2600, 13, 10, "Q4爬坡零批量客诉"),
    # SUP-06: 5,000抽检 -> 140不良 (2.80%), 110索赔 (2.20%)
    ("QL-21", "SUP-06", "CS-360", "2025-Q1", 1000, 26, 21, "安全带卡扣回弹偏紧"),
    ("QL-22", "SUP-06", "CS-360", "2025-Q2", 1200, 33, 26, "外协注塑件色差与毛边"),
    ("QL-23", "SUP-06", "CS-360", "2025-Q3", 1300, 38, 30, "索赔率超2.0%触发安全敏感加严全检"),
    ("QL-24", "SUP-06", "CS-360", "2025-Q4", 1500, 43, 33, "长途运输压损叠加卡扣客诉上升"),
]

# 质量与资金参数（附件04）
TCO_PARAMS = [
    ("IQC常规抽检费", 1.20, "元/台", "当来料不良率 < 2.00% 时适用"),
    ("IQC加严全检费", 6.00, "元/台", "当来料不良率 >= 2.00% 或售后索赔率 >= 2.00% 时强制升级全检"),
    ("加严全检与质量红线阈值", 0.02, "2.00%", "来料不良率>=2.00% 或 售后索赔率>=2.00% 即触发质量预警红线"),
    ("来料不良单台返工处置费", 180.00, "元/不良台", "含拆包返工工时、重测与退换调度费；单台分摊 = 来料不良率 × 180.00"),
    ("BB-1200售后质保赔付标准", 320.00, "元/索赔台", "含终端退换、逆向物流与客诉补偿"),
    ("CS-360售后质保赔付标准", 380.00, "元/索赔台", "含安全座椅逆向物流、换新与专项安抚"),
    ("安全敏感类目质量惩戒系数", 1.50, "倍", "高敏婴童出行件触发质量红线(不良或索赔>=2.00%)时售后赔付乘1.50，达标取1.00"),
    ("企业标准基准账期", 60, "天", "棉朵标准应付账款信用期为月结60天"),
    ("企业年化资金成本率(WACC)", 0.06, "6.00%/年", "按365天计，资金成本基数=核验含13%税采购单价(真实现金流出)"),
    ("增值税率(进项专用发票)", 0.13, "13.00%", "一般纳税人未税口径作成本/TCO主体核算，含税合同价 = ROUND(未税×1.13, 2)"),
]


# ============ 2. 通用表格样式助手 ============
HDR_FILL = PatternFill("solid", fgColor="1F4E78")
HDR_FONT = Font(color="FFFFFF", bold=True, size=10)
TITLE_FONT = Font(bold=True, size=13, color="1F4E78")
NOTE_FONT = Font(size=9, color="595959", italic=True)
SECT_FONT = Font(bold=True, size=11, color="1F4E78")
TOT_FILL = PatternFill("solid", fgColor="EAF1FB")
TOT_FONT = Font(bold=True, size=10, color="1F4E78")
WARN_FILL = PatternFill("solid", fgColor="FCE4D6")
OK_FILL = PatternFill("solid", fgColor="E2EFDA")
THIN = Border(*[Side(style="thin", color="D0D0D0")] * 4)
WRAP_TOP = Alignment(wrap_text=True, vertical="top")
WRAP_CTR = Alignment(wrap_text=True, vertical="center")


def put_note(ws, row, text, span=8):
    c = ws.cell(row=row, column=1, value=text)
    c.font = NOTE_FONT
    c.alignment = WRAP_TOP
    if span > 1:
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=span)
    return row + 1


def put_table(ws, start_row, headers, rows, fmts=None, widths=None, bold_last=False, freeze=True):
    for j, h in enumerate(headers, 1):
        c = ws.cell(row=start_row, column=j, value=h)
        c.fill = HDR_FILL
        c.font = HDR_FONT
        c.border = THIN
        c.alignment = WRAP_CTR
    for i, row in enumerate(rows):
        is_last = bold_last and (i == len(rows) - 1)
        for j, v in enumerate(row, 1):
            c = ws.cell(row=start_row + 1 + i, column=j, value=v)
            c.border = THIN
            c.alignment = WRAP_TOP
            if is_last:
                c.fill = TOT_FILL
                c.font = TOT_FONT
            if fmts and j in fmts:
                c.number_format = fmts[j]
    if widths:
        autowidth(ws, widths)
    if freeze:
        ws.freeze_panes = ws.cell(row=start_row + 1, column=1)
    return start_row + 1 + len(rows)


# ============ 3. 核心业务计算引擎（自下而上从原始数据汇总） ============

# 3.1 核验 BOM 72行与 非BOM 36行
BOM_AUDITED = []
for sup in SUPPLIERS:
    sid = sup["sup_id"]
    sku = sup["sku"]
    for std_item, q_item in zip(STD_BOM[sku], RAW_BOM_QUOTES[sid]):
        mid, mname, mcat, q_s, unit, p_s, cls = std_item
        q_q, p_q, tax_flag, decl_ov, note = q_item
        decl_amt = decl_ov if decl_ov is not None else f2(q_q * p_q)
        std_amt = f2(q_s * p_s)

        if q_q == 0 and p_q == 0:
            # 漏报项按标准用量与标准单价补齐
            q_eff = q_s
            p_eff = p_s
            audit_tag = "漏报补齐"
        elif tax_flag == "含13%税":
            q_eff = q_q
            p_eff = f2(Decimal(str(p_q)) / (Decimal("1.00") + VAT_RATE))
            audit_tag = "含税剔除(÷1.13)"
        else:
            q_eff = q_q
            p_eff = p_q
            calc_amt = f2(q_eff * p_eff)
            audit_tag = "算术纠偏" if calc_amt != decl_amt else "核验一致"

        aud_amt = f2(q_eff * p_eff)
        adj_amt = f2(aud_amt - decl_amt)
        mpv = f2((p_eff - p_s) * q_s)
        muv = f2((q_eff - q_s) * p_eff)
        assert f2(mpv + muv) == f2(aud_amt - std_amt), f"Variance mismatch {sid} {mid}"
        tgt_mat = min(aud_amt, std_amt)

        BOM_AUDITED.append({
            "row_id": f"{sid}-{mid}",
            "sup_id": sid,
            "sup_name": sup["sup_name"],
            "sku": sku,
            "mat_id": mid,
            "mat_name": mname,
            "mat_cat": mcat,
            "unit": unit,
            "std_qty": q_s,
            "std_price": p_s,
            "std_amt": std_amt,
            "q_qty": q_q,
            "q_price": p_q,
            "tax_flag": tax_flag,
            "decl_amt": decl_amt,
            "aud_qty": q_eff,
            "aud_price": p_eff,
            "aud_amt": aud_amt,
            "adj_amt": adj_amt,
            "audit_tag": audit_tag,
            "mpv": mpv,
            "muv": muv,
            "mat_var": f2(aud_amt - std_amt),
            "tgt_mat": tgt_mat,
            "note": note,
        })

NONBOM_AUDITED = []
for sup in SUPPLIERS:
    sid = sup["sup_id"]
    sku = sup["sku"]
    std_nb = STD_NONBOM[sku]
    for idx_nb, (item_name, decl_val, nb_note) in enumerate(RAW_NONBOM[sid], 1):
        std_val = std_nb[item_name]
        if sid == "SUP-01" and item_name == "模具摊销":
            aud_val = 4.50
            tag = "买断模重复摊销剔除(-6.00)"
        elif sid == "SUP-03" and item_name == "到仓物流":
            aud_val = 14.00
            tag = "EXW漏报到仓运费补齐(+14.00)"
        elif sid == "SUP-03" and item_name == "废品损耗":
            aud_val = 0.00
            tag = "重复计提废品损耗剔除(-4.80)"
        elif sid == "SUP-05" and item_name == "模具摊销":
            aud_val = 12.00
            tag = "模具分母错按10k摊销重算(-6.00)"
        else:
            aud_val = decl_val
            tag = "口径一致"
        NONBOM_AUDITED.append({
            "nb_id": f"{sid}-NB{idx_nb:02d}",
            "sup_id": sid,
            "sku": sku,
            "item_name": item_name,
            "std_val": std_val,
            "decl_val": decl_val,
            "aud_val": aud_val,
            "adj_val": f2(aud_val - decl_val),
            "var_val": f2(aud_val - std_val),
            "tag": tag,
            "note": nb_note,
        })

# 3.2 质量台账按供应商聚合
QUAL_AGG = {}
for sup in SUPPLIERS:
    sid = sup["sup_id"]
    q_rows = [q for q in QUALITY_LOGS if q[1] == sid]
    tot_insp = sum(q[4] for q in q_rows)
    tot_def = sum(q[5] for q in q_rows)
    tot_clm = sum(q[6] for q in q_rows)
    def_rate = d4(tot_def / tot_insp)
    clm_rate = d4(tot_clm / tot_insp)
    trig = (def_rate >= 0.02) or (clm_rate >= 0.02)
    QUAL_AGG[sid] = {
        "insp_units": tot_insp,
        "def_units": tot_def,
        "clm_units": tot_clm,
        "def_rate": def_rate,
        "clm_rate": clm_rate,
        "quality_redflag": trig,
    }

# 3.3 汇总 6 家供应商全部核心指标（核验/差异/占比/TCO/目标价/优先级）
SUP_SUMMARY = []
for sup in SUPPLIERS:
    sid = sup["sup_id"]
    sku = sup["sku"]
    sku_info = SKU_MAP[sku]
    vol = sku_info["annual_vol"]
    b_rows = [r for r in BOM_AUDITED if r["sup_id"] == sid]
    nb_rows = [r for r in NONBOM_AUDITED if r["sup_id"] == sid]
    nb_map = {r["item_name"]: r for r in nb_rows}

    decl_bom = sum2(r["decl_amt"] for r in b_rows)
    aud_bom = sum2(r["aud_amt"] for r in b_rows)
    std_bom = sum2(r["std_amt"] for r in b_rows)
    tgt_bom = sum2(r["tgt_mat"] for r in b_rows)
    mpv_tot = sum2(r["mpv"] for r in b_rows)
    muv_tot = sum2(r["muv"] for r in b_rows)

    decl_nonbom = sum2(r["decl_val"] for r in nb_rows)
    aud_nonbom = sum2(r["aud_val"] for r in nb_rows)
    decl_total = sum2([decl_bom, decl_nonbom])
    decl_vat = to_vat(decl_total)
    aud_total = sum2([aud_bom, aud_nonbom])
    aud_vat = to_vat(aud_total)
    audit_adj = f2(aud_total - decl_total)

    std_total = sku_info["std_ex_vat"]
    total_var = f2(aud_total - std_total)
    mat_var = f2(aud_bom - std_bom)
    proc_var = nb_map["加工制造"]["var_val"]
    tool_var = nb_map["模具摊销"]["var_val"]
    log_var = nb_map["到仓物流"]["var_val"]
    mgmt_var = nb_map["管理研发"]["var_val"]
    prof_var = nb_map["合理利润"]["var_val"]
    assert f2(mat_var + proc_var + tool_var + log_var + mgmt_var + prof_var) == total_var

    # 6大成本桶金额与占比
    buckets = {
        "直接材料": aud_bom,
        "加工制造": nb_map["加工制造"]["aud_val"],
        "模具摊销": nb_map["模具摊销"]["aud_val"],
        "到仓物流": nb_map["到仓物流"]["aud_val"],
        "管理研发": nb_map["管理研发"]["aud_val"],
        "合理利润": nb_map["合理利润"]["aud_val"],
    }
    bucket_shares = {k: buckets[k] / aud_total for k in COST_BUCKETS}

    # 质量与资金成本 -> TCO
    qa = QUAL_AGG[sid]
    iqc_unit = 6.00 if qa["quality_redflag"] else 1.20
    rework_unit = f2(qa["def_rate"] * 180.0)
    safe_mult = 1.50 if qa["quality_redflag"] else 1.00
    warranty_unit = f2(qa["clm_rate"] * sku_info["claim_unit_std"] * safe_mult)
    quality_cost = sum2([iqc_unit, rework_unit, warranty_unit])

    eq_pay_days = f2(sup["tail_ratio"] * sup["tail_days"] - sup["pre_ratio"] * sup["pre_days"])
    net_fin_days = f2(BASE_PAY_DAYS - eq_pay_days)
    capital_cost = f2(aud_vat * float(WACC_ANNUAL) * net_fin_days / 365.0)
    extra_tco_cost = sum2([quality_cost, capital_cost])
    tco_unit = sum2([aud_total, quality_cost, capital_cost])
    tco_annual = f2(tco_unit * vol)

    # 目标价测算 (R-06): 按目标直接成本 / (1 - MIN(实际管理占比, 6.5%) - MIN(实际利润占比, 8.5%))
    tgt_proc = min(buckets["加工制造"], STD_NONBOM[sku]["加工制造"])
    tgt_tool = min(buckets["模具摊销"], STD_NONBOM[sku]["模具摊销"])
    tgt_log = buckets["到仓物流"]
    tgt_direct = sum2([tgt_bom, tgt_proc, tgt_tool, tgt_log])
    tgt_mg_rate = min(bucket_shares["管理研发"], 0.065)
    tgt_pr_rate = min(bucket_shares["合理利润"], 0.085)
    tgt_ex_vat = f2(tgt_direct / (1.0 - tgt_mg_rate - tgt_pr_rate))
    tgt_in_vat = to_vat(tgt_ex_vat)
    tgt_mgmt_amt = f2(tgt_ex_vat * tgt_mg_rate)
    tgt_prof_amt = f2(tgt_ex_vat - tgt_direct - tgt_mgmt_amt)

    opt_tgt_cap = f2(tgt_in_vat * float(WACC_ANNUAL) * net_fin_days / 365.0)
    opt_tgt_tco = sum2([tgt_ex_vat, quality_cost, opt_tgt_cap])

    # 降本空间拆解
    audit_squeeze_u = f2(decl_total - aud_total)  # 正数=挤掉虚增水份；负数=补回漏项后上调
    neg_sav_u = f2(aud_total - tgt_ex_vat)        # 商务谈判对核验价的可压降空间
    full_sav_u = f2(decl_total - tgt_ex_vat)      # 相对声明报价的全口径降本
    neg_sav_ann = f2(neg_sav_u * vol)

    # 成本占比超限预警统计
    over_limit_items = []
    for b in COST_BUCKETS:
        _, lo_s, hi_s, _ = BENCHMARK_SHARES[sku][b]
        sh_v = bucket_shares[b]
        if sh_v > hi_s:
            over_limit_items.append(f"{b}({sh_v*100:.2f}%>{hi_s*100:.1f}%)")

    SUP_SUMMARY.append({
        "sup_id": sid,
        "sup_name": sup["sup_name"],
        "sku": sku,
        "vol": vol,
        "role": sup["role"],
        "role_weight": sup["role_weight"],
        "cur_share": sup["cur_share"],
        "rec_alloc": sup["rec_alloc"],
        "pay_term_desc": sup["pay_term_desc"],
        "eq_pay_days": eq_pay_days,
        "net_fin_days": net_fin_days,
        "decl_bom": decl_bom,
        "decl_nonbom": decl_nonbom,
        "decl_total": decl_total,
        "decl_vat": decl_vat,
        "aud_bom": aud_bom,
        "aud_nonbom": aud_nonbom,
        "aud_total": aud_total,
        "aud_vat": aud_vat,
        "audit_adj": audit_adj,
        "std_bom": std_bom,
        "std_total": std_total,
        "total_var": total_var,
        "var_pct": d4(total_var / std_total),
        "mat_var": mat_var,
        "mpv": mpv_tot,
        "muv": muv_tot,
        "proc_var": proc_var,
        "tool_var": tool_var,
        "log_var": log_var,
        "mgmt_var": mgmt_var,
        "prof_var": prof_var,
        "buckets": buckets,
        "bucket_shares": {k: d4(v) for k, v in bucket_shares.items()},
        "raw_shares": bucket_shares,
        "over_limit_items": over_limit_items,
        "def_rate": qa["def_rate"],
        "clm_rate": qa["clm_rate"],
        "quality_redflag": qa["quality_redflag"],
        "iqc_unit": iqc_unit,
        "rework_unit": rework_unit,
        "safe_mult": safe_mult,
        "warranty_unit": warranty_unit,
        "quality_cost": quality_cost,
        "capital_cost": capital_cost,
        "extra_tco_cost": extra_tco_cost,
        "tco_unit": tco_unit,
        "tco_annual": tco_annual,
        "tgt_bom": tgt_bom,
        "tgt_proc": tgt_proc,
        "tgt_tool": tgt_tool,
        "tgt_log": tgt_log,
        "tgt_direct": tgt_direct,
        "tgt_mgmt_amt": tgt_mgmt_amt,
        "tgt_prof_amt": tgt_prof_amt,
        "tgt_ex_vat": tgt_ex_vat,
        "tgt_in_vat": tgt_in_vat,
        "tgt_cap_cost": opt_tgt_cap,
        "tgt_tco_unit": opt_tgt_tco,
        "audit_squeeze_u": audit_squeeze_u,
        "neg_sav_u": neg_sav_u,
        "full_sav_u": full_sav_u,
        "neg_sav_ann": neg_sav_ann,
        "walk_away_ex": sku_info["walk_away_ex"],
        "walk_away_tco": sku_info["walk_away_tco"],
        "tco_pass_walkaway": tco_unit <= sku_info["walk_away_tco"],
    })

SUP_SUM_MAP = {s["sup_id"]: s for s in SUP_SUMMARY}

# 3.4 同SKU声明裸价排名、核验价排名、TCO排名、与优先级评分 (R-07)
for sku in ("BB-1200", "CS-360"):
    grp = [s for s in SUP_SUMMARY if s["sku"] == sku]
    for rank_i, s in enumerate(sorted(grp, key=lambda x: x["decl_total"]), 1):
        s["rank_decl"] = rank_i
    for rank_i, s in enumerate(sorted(grp, key=lambda x: x["aud_total"]), 1):
        s["rank_aud"] = rank_i
    for rank_i, s in enumerate(sorted(grp, key=lambda x: x["tco_unit"]), 1):
        s["rank_tco"] = rank_i

max_sav_ann = max(s["neg_sav_ann"] for s in SUP_SUMMARY)
max_sav_u = max(s["neg_sav_u"] for s in SUP_SUMMARY)
for s in SUP_SUMMARY:
    s1 = d1(35.0 * s["neg_sav_ann"] / max_sav_ann)
    s2 = d1(25.0 * s["neg_sav_u"] / max_sav_u)
    s3 = 0.0 if s["quality_redflag"] else (20.0 if s["rank_tco"] == 1 else 12.0)
    s4 = float(s["role_weight"])
    tot_prio = d1(s1 + s2 + s3 + s4)
    if tot_prio >= 70.0:
        tier = "P0(一轮主谈压价)"
    elif tot_prio >= 40.0:
        tier = "P1(二轮扩量协同锁价)"
    else:
        tier = "P2(红线整改/对比锚)"
    s["prio_s1"] = s1
    s["prio_s2"] = s2
    s["prio_s3"] = s3
    s["prio_s4"] = s4
    s["prio_score"] = tot_prio
    s["prio_tier"] = tier

# 3.5 Should-Cost 理想极限标杆价（按SKU逐颗取3家合规最低BOM价）
SHOULD_COST = {}
BOM_BENCHMARK_24 = []
for sku in ("BB-1200", "CS-360"):
    sku_sup_ids = [s["sup_id"] for s in SUP_SUMMARY if s["sku"] == sku]
    sc_bom_sum = 0.0
    for std_item in STD_BOM[sku]:
        mid, mname, mcat, q_s, unit, p_s, cls = std_item
        std_amt = f2(q_s * p_s)
        sup_vals = {}
        for sid in sku_sup_ids:
            row = next(r for r in BOM_AUDITED if r["sup_id"] == sid and r["mat_id"] == mid)
            sup_vals[sid] = row["aud_amt"]
        min_amt = min(sup_vals.values())
        best_sid = min(sku_sup_ids, key=lambda x: sup_vals[x])
        sc_bom_sum = sum2([sc_bom_sum, min_amt])
        BOM_BENCHMARK_24.append({
            "sku": sku,
            "mat_id": mid,
            "mat_name": mname,
            "mat_cat": mcat,
            "std_amt": std_amt,
            "sup_ids": sku_sup_ids,
            "sup_amts": [sup_vals[x] for x in sku_sup_ids],
            "min_amt": min_amt,
            "best_sup": best_sid,
            "spread_amt": f2(max(sup_vals.values()) - min_amt),
        })
    nb = STD_NONBOM[sku]
    sc_direct = sum2([sc_bom_sum, nb["加工制造"], nb["模具摊销"], nb["到仓物流"]])
    sc_ex_vat = f2(sc_direct / (1.0 - 0.06 - 0.08))
    SHOULD_COST[sku] = {
        "sc_bom": sc_bom_sum,
        "sc_direct": sc_direct,
        "sc_ex_vat": sc_ex_vat,
        "sc_in_vat": to_vat(sc_ex_vat),
    }

# 3.6 2026 年度总支出与双源优化节省测算 (R-08)
# 口径1：按现役主供(SUP-01 100% BB-1200 + SUP-04 100% CS-360)声明报价延续口径
base_incumbent_decl_ex = f2(SUP_SUM_MAP["SUP-01"]["decl_total"] * 18000 + SUP_SUM_MAP["SUP-04"]["decl_total"] * 15000)
base_incumbent_aud_ex = f2(SUP_SUM_MAP["SUP-01"]["aud_total"] * 18000 + SUP_SUM_MAP["SUP-04"]["aud_total"] * 15000)
base_incumbent_tco = f2(SUP_SUM_MAP["SUP-01"]["tco_unit"] * 18000 + SUP_SUM_MAP["SUP-04"]["tco_unit"] * 15000)

# 口径2：按当前份额加权（BB-1200: SUP-01 75%+SUP-02 25%; CS-360: SUP-04 80%+SUP-05 20%）的核验与TCO基准
cur_weighted_decl_ex = sum2(s["decl_total"] * s["vol"] * s["cur_share"] for s in SUP_SUMMARY)
cur_weighted_aud_ex = sum2(s["aud_total"] * s["vol"] * s["cur_share"] for s in SUP_SUMMARY)
cur_weighted_tco = sum2(s["tco_unit"] * s["vol"] * s["cur_share"] for s in SUP_SUMMARY)

# 口径3：优化双源配额（按核验未税价 & 当前TCO，未计入后续谈判降价）
opt_shift_aud_ex = sum2(s["aud_total"] * s["vol"] * s["rec_alloc"] for s in SUP_SUMMARY)
opt_shift_tco = sum2(s["tco_unit"] * s["vol"] * s["rec_alloc"] for s in SUP_SUMMARY)

# 口径4：优化双源配额 + 全部达成务实目标价（含质量与资金不变口径）
opt_target_ex = sum2(s["tgt_ex_vat"] * s["vol"] * s["rec_alloc"] for s in SUP_SUMMARY)
opt_target_vat = sum2(s["tgt_in_vat"] * s["vol"] * s["rec_alloc"] for s in SUP_SUMMARY)
opt_target_tco = sum2((s["tgt_ex_vat"] + s["quality_cost"] + f2(s["tgt_in_vat"] * float(WACC_ANNUAL) * s["net_fin_days"] / 365.0)) * s["vol"] * s["rec_alloc"] for s in SUP_SUMMARY)

sav_vs_cur_shift_tco = f2(cur_weighted_tco - opt_shift_tco)
sav_vs_cur_target_tco = f2(cur_weighted_tco - opt_target_tco)
sav_vs_inc_target_tco = f2(base_incumbent_tco - opt_target_tco)
sav_vs_cur_target_ex = f2(cur_weighted_aud_ex - opt_target_ex)
sav_vs_cur_decl_full = f2(cur_weighted_decl_ex - opt_target_ex)


# ============ 4. 生成 5 份输入附件 ============

# --- 附件01：供应商主档与采购需求清单 ---
wb1 = openpyxl.Workbook()
ws1_0 = wb1.active
ws1_0.title = "口径说明"
write_title(ws1_0, "附件01 · 棉朵BloomBaby 2026 核心出行品类采购需求与供应商主档", 7)
r = put_note(ws1_0, 3, f"基准时间：{ASOF} | 适用主体：棉朵（上海）母婴科技有限公司（一般纳税人，13%增值税专用发票）。", 7)
r = put_note(ws1_0, r, "本次招标聚焦2026年Q2-Q4核心出行耐用品（BB-1200旗舰婴儿推车 18,000台/年、CS-360 360°旋转安全座椅 15,000台/年）6家核心候选供应商年度核价与定标。", 7)
r = put_note(ws1_0, r, "重要约束：凡棉朵已通过NRE协议买断或约定摊销分母的模具资产（见Sheet4），供应商在2026量产报价中严禁重复或超额列报摊销费用。", 7)

ws1_sku = wb1.create_sheet("采购SKU需求明细")
write_title(ws1_sku, "表1A：2026 核心出行品类采购需求与标准控制线", 9)
put_table(ws1_sku, 3,
          ["SKU编码", "商品名称", "品类归属", "2026规划年需求(台)", "交付仓库", "安全合规属性",
           "标准未税成本(元/台)", "标准13%含税(元/台)", "TCO止损红线(元/台)", "售后单台赔付标准(元)"],
          [[x["sku"], x["name"], x["category"], x["annual_vol"], x["delivery_wh"], x["safety_flag"],
            x["std_ex_vat"], x["std_in_vat"], x["walk_away_tco"], x["claim_unit_std"]] for x in SKU_DEMANDS],
          fmts={4: "#,##0", 7: "#,##0.00", 8: "#,##0.00", 9: "#,##0.00", 10: "#,##0.00"},
          widths=[10, 36, 22, 16, 20, 32, 16, 16, 16, 18])

ws1_sup = wb1.create_sheet("核心供应商主档")
write_title(ws1_sup, "表1B：6家核心候选供应商档案、账期条款与角色权重", 15)
put_table(ws1_sup, 3,
          ["供应商ID", "供应商全称", "所在地", "报价SKU", "供应角色", "战略权重分", "现役配额", "建议优化配额",
           "交期(天)", "MOQ(台)", "付款条款说明", "预付比例", "预付提前天数", "尾款比例", "尾款账期天数", "关联模具协议"],
          [[s["sup_id"], s["sup_name"], s["city"], s["sku"], s["role"], s["role_weight"], s["cur_share"], s["rec_alloc"],
            s["lead_days"], s["moq"], s["pay_term_desc"], s["pre_ratio"], s["pre_days"], s["tail_ratio"], s["tail_days"], s["nre_contract"]]
           for s in SUPPLIERS],
          fmts={7: "0%", 8: "0%", 12: "0%", 14: "0%"},
          widths=[10, 30, 10, 10, 14, 11, 10, 12, 9, 9, 28, 9, 12, 9, 12, 26])

ws1_mold = wb1.create_sheet("已买断模具资产台账")
write_title(ws1_mold, "表1C：棉朵已买断/协议约定模具资产台账（核价核减依据）", 8)
put_table(ws1_mold, 3,
          ["协议编号", "SKU编码", "供应商ID", "模具资产名称", "协议金额(元)", "买断/摊销状态", "允许单台摊销(元)", "核价审计约束说明"],
          MOLD_ASSETS,
          fmts={5: "#,##0.00", 7: "#,##0.00"},
          widths=[15, 10, 10, 32, 14, 24, 16, 56])
wb1.save(os.path.join(ATT, "附件01_供应商主档与采购需求清单.xlsx"))

# --- 附件02：供应商报价BOM分解明细 ---
wb2 = openpyxl.Workbook()
ws2_0 = wb2.active
ws2_0.title = "口径说明"
write_title(ws2_0, "附件02 · 6家供应商首轮正式报价单与BOM成本分解明细", 7)
r = put_note(ws2_0, 3, "本表汇集6家供应商于2026年1月提交的首轮报价原件数据（声明汇总、72行BOM物料明细、36行非BOM费用明细）。", 7)
r = put_note(ws2_0, r, "重要提示：经初步合规扫描，各家报价表可能包含算术加总/行金额错误、部分单价含税混填、已买断模具重复摊销、EXW漏报运费或漏计包装件及重复废品损耗，须逐行核验还原。", 7)

ws2_hdr = wb2.create_sheet("供应商声明报价汇总")
write_title(ws2_hdr, "表2A：供应商报价单封面声明汇总（核验前原始报价）", 9)
put_table(ws2_hdr, 3,
          ["供应商ID", "供应商全称", "报价SKU", "声明BOM物料小计(元)", "声明非BOM费用小计(元)",
           "声明未税总报价(元)", "声明13%含税报价(元)", "报价贸易与交付口径", "备注说明"],
          [[s["sup_id"], s["sup_name"], s["sku"], s["decl_bom"], s["decl_nonbom"],
            s["decl_total"], s["decl_vat"], SUP_MAP[s["sup_id"]]["trade_term"], SUP_MAP[s["sup_id"]]["note"]]
           for s in SUP_SUMMARY],
          fmts={4: "#,##0.00", 5: "#,##0.00", 6: "#,##0.00", 7: "#,##0.00"},
          widths=[10, 30, 10, 18, 19, 18, 18, 26, 48])

ws2_bom = wb2.create_sheet("BOM物料报价明细")
write_title(ws2_bom, "表2B：6家供应商BOM物料分解报价原始明细（72行 = 6家×12颗物料）", 12)
put_table(ws2_bom, 3,
          ["明细行ID", "供应商ID", "SKU编码", "物料编码", "物料名称", "物料大类",
           "报价用量", "单位", "报价单价(元)", "报价含税状态", "供应商声明行金额(元)", "报价备注"],
          [[r["row_id"], r["sup_id"], r["sku"], r["mat_id"], r["mat_name"], r["mat_cat"],
            r["q_qty"], r["unit"], r["q_price"], r["tax_flag"], r["decl_amt"], r["note"]]
           for r in BOM_AUDITED],
          fmts={7: "0.00", 9: "#,##0.00", 11: "#,##0.00"},
          widths=[14, 10, 10, 10, 34, 16, 10, 7, 13, 12, 18, 46])

ws2_nb = wb2.create_sheet("非BOM费用明细")
write_title(ws2_nb, "表2C：6家供应商非BOM制费、模具、物流、管费与利润报价明细（36行 = 6家×6项）", 7)
put_table(ws2_nb, 3,
          ["费用ID", "供应商ID", "SKU编码", "费用项目", "供应商声明金额(元)", "计提/分摊说明"],
          [[r["nb_id"], r["sup_id"], r["sku"], r["item_name"], r["decl_val"], r["note"]] for r in NONBOM_AUDITED],
          fmts={5: "#,##0.00"},
          widths=[14, 10, 10, 14, 18, 56])
wb2.save(os.path.join(ATT, "附件02_供应商报价BOM分解明细.xlsx"))

# --- 附件03：标准BOM与成本结构基准表 ---
wb3 = openpyxl.Workbook()
ws3_0 = wb3.active
ws3_0.title = "口径说明"
write_title(ws3_0, "附件03 · 棉朵BloomBaby 标准BOM工程核价表与行业成本占比基准", 7)
r = put_note(ws3_0, 3, "标准成本全部采用「未税出厂/标准到杭州仓（CNY/台）」口径，由商品工程IE团队联合历史大宗料价测算确定。", 7)
r = put_note(ws3_0, r, "成本结构基准比对以「核验后未税总报价」为分母，将6大成本桶实际占比对照行业健康上下限，识别管理费/利润/运费结构性溢价。", 7)

ws3_bom = wb3.create_sheet("标准BOM明细")
write_title(ws3_bom, "表3A：BB-1200 与 CS-360 标准BOM物料清单（24行，未税CNY）", 9)
std_bom_rows = []
for sku in ("BB-1200", "CS-360"):
    for mid, mname, mcat, q_s, unit, p_s, cls in STD_BOM[sku]:
        std_bom_rows.append([sku, mid, mname, mcat, q_s, unit, p_s, f2(q_s * p_s), cls])
put_table(ws3_bom, 3,
          ["SKU编码", "物料编码", "物料名称", "物料大类", "标准用量", "单位", "标准未税单价(元)", "标准金额(元)", "重要度分级"],
          std_bom_rows,
          fmts={5: "0.00", 7: "#,##0.00", 8: "#,##0.00"},
          widths=[10, 10, 36, 16, 10, 7, 16, 14, 12])

ws3_cost = wb3.create_sheet("标准制造成本汇总")
write_title(ws3_cost, "表3B：两款旗舰产品标准成本结构汇总（未税与13%含税）", 9)
std_sum_rows = []
for sku in ("BB-1200", "CS-360"):
    bom_s = sum2(q * p for _, _, _, q, _, p, _ in STD_BOM[sku])
    nb = STD_NONBOM[sku]
    tot_s = sum2([bom_s, nb["加工制造"], nb["模具摊销"], nb["到仓物流"], nb["管理研发"], nb["合理利润"]])
    std_sum_rows.append([sku, SKU_MAP[sku]["name"], bom_s, nb["加工制造"], nb["模具摊销"], nb["到仓物流"],
                         nb["管理研发"], nb["合理利润"], tot_s, to_vat(tot_s)])
put_table(ws3_cost, 3,
          ["SKU编码", "商品名称", "标准直接材料", "标准加工制造", "标准模具摊销", "标准到仓物流",
           "标准管理研发", "标准合理利润", "标准未税总成本", "标准13%含税成本"],
          std_sum_rows,
          fmts={3: "#,##0.00", 4: "#,##0.00", 5: "#,##0.00", 6: "#,##0.00", 7: "#,##0.00", 8: "#,##0.00", 9: "#,##0.00", 10: "#,##0.00"},
          widths=[10, 34, 13, 13, 13, 13, 13, 13, 15, 16])

ws3_bench = wb3.create_sheet("成本占比基准与预警阈值")
write_title(ws3_bench, "表3C：2026 出行耐用品成本占比健康基准与结构预警阈值（12行）", 6)
bench_rows = []
for sku in ("BB-1200", "CS-360"):
    for b in COST_BUCKETS:
        tgt_s, lo_s, hi_s, b_note = BENCHMARK_SHARES[sku][b]
        bench_rows.append([sku, b, tgt_s, lo_s, hi_s, b_note])
put_table(ws3_bench, 3,
          ["SKU编码", "成本结构大类", "行业基准目标占比", "健康下限", "健康上限(超限预警)", "预警判定说明"],
          bench_rows,
          fmts={3: "0.0%", 4: "0.0%", 5: "0.0%"},
          widths=[10, 14, 18, 12, 18, 52])
wb3.save(os.path.join(ATT, "附件03_标准BOM与成本结构基准表.xlsx"))

# --- 附件04：质量表现与资金账期台账 ---
wb4 = openpyxl.Workbook()
ws4_0 = wb4.active
ws4_0.title = "口径说明"
write_title(ws4_0, "附件04 · 2025 供应商来料质检、售后索赔台账与TCO资金质量参数", 7)
r = put_note(ws4_0, 3, "表4A记录2025年Q1-Q4杭州总仓IQC抽检/收货台数、IQC不良台数及全渠道售后质保索赔台数（24条原始季度流水）。", 7)
r = put_note(ws4_0, r, "表4B锁定质量检验/返工/售后赔付单价、2.00%质量预警红线（触发全检+1.50x安全敏感惩戒）、基准账期60天及年化资金成本率6.00%。", 7)

ws4_ql = wb4.create_sheet("质量检验与售后索赔明细")
write_title(ws4_ql, "表4A：2025 Q1~Q4 分供应商来料检验与售后质保索赔明细（24行）", 8)
put_table(ws4_ql, 3,
          ["记录ID", "供应商ID", "SKU编码", "统计季度", "收货抽检台数", "IQC不良台数", "售后索赔台数", "质量异常记录"],
          QUALITY_LOGS,
          fmts={5: "#,##0", 6: "#,##0", 7: "#,##0"},
          widths=[10, 10, 10, 11, 14, 13, 13, 42])

ws4_pm = wb4.create_sheet("TCO质量与资金参数")
write_title(ws4_pm, "表4B：TCO 质量成本与资金成本测算权威参数表", 4)
put_table(ws4_pm, 3,
          ["参数名称", "参数数值", "单位", "口径说明与适用条件"],
          TCO_PARAMS,
          widths=[26, 14, 14, 62])
wb4.save(os.path.join(ATT, "附件04_质量表现与资金账期台账.xlsx"))

# --- 附件05：成本核价口径与规则标准 ---
wb5 = openpyxl.Workbook()
ws5_0 = wb5.active
ws5_0.title = "口径说明"
write_title(ws5_0, "附件05 · 采购成本结构分析与TCO谈判核价口径与规则标准（R-01~R-08）", 5)
put_note(ws5_0, 3, f"基准日期：{ASOF} | 主核算口径：未税净成本（CNY/台），同步换算13%含税合同价。本附件为全部核价与排序公式的唯一权威定义。", 5)

RULES = [
    ("R-01", "币种与税制统一口径",
     "全部成本分析、标准成本差异对比与TCO核算均采用未税净成本（CNY元/台，四舍五入至分ROUND_HALF_UP），因棉朵为一般纳税人，13%专票进项税可全额抵扣。"
     "同步提供13%含税合同单价：含税价 = ROUND(未税价 × 1.13, 2)。严禁将含13%税单价直接混入未税BOM求和。",
     "全流程价格与成本"),
    ("R-02", "供应商报价BOM分解核验",
     "逐行核验附件02的72行BOM与36行非BOM费用，按以下五条刚性纠偏规则还原「核验未税报价」：\n"
     "①含税剔除：若BOM明细标注含13%税，还原未税单价 = ROUND(报价单价 / 1.13, 2)；\n"
     "②算术复核：核验行金额 = ROUND(核验用量 × 还原未税单价, 2)，修正行金额多计/少计误差（如SUP-01 BB-M01）；\n"
     "③漏项补齐：漏报必需BOM件（SUP-03 BB-M11、SUP-06 CS-M12）或EXW漏报至杭州总仓运费（SUP-03到仓物流）按标准单价/运费（¥14.00）补齐；\n"
     "④重复摊销剔除：已买断NRE模具严禁重复摊销（SUP-01主车架模剔除¥6.00仅留通用辅模¥4.50）；协议模具分母错按10,000台（SUP-05）须重算为180,000/15,000=¥12.00；\n"
     "⑤双重损耗剔除：BOM用量已含损耗又在非BOM单列废品损耗（SUP-03 ¥4.80）须全额剔除。",
     "附件02 -> 核验未税报价"),
    ("R-03", "标准成本差异拆解（MPV/MUV）",
     "总标准成本差异 = 核验未税报价 - 标准未税总成本，严格分解为6大成本桶差异且加总恒等于总差异：\n"
     "直接材料差异 = 材料价格差异(MPV) + 材料用量差异(MUV)，其中：\n"
     "  MPV = Σ ROUND((核验未税单价 - 标准单价) × 标准用量, 2)\n"
     "  MUV = Σ ROUND((核验用量 - 标准用量) × 核验未税单价, 2)\n"
     "加上 加工制造差异 + 模具摊销差异 + 到仓物流差异 + 管理研发差异 + 合理利润差异 = 总标准成本差异（校验差额=0.00）。",
     "6家供应商 × 24标准BOM"),
    ("R-04", "成本占比基准比对与预警",
     "以各供应商「核验未税报价」为100%分母，计算6大成本桶占比 = 核验分项金额 / 核验未税报价。"
     "逐项对照附件03「健康上限与下限」：超过健康上限（如管理研发>6.5%、合理利润>8.5%、到仓物流>4.0%/3.5%、模具摊销>1.5%/2.5%）"
     "即标记结构预警（超限值 = 实际占比 - 健康上限），锁定商务谈判压价主靶区。",
     "6家供应商 × 6大成本桶"),
    ("R-05", "质量与资金成本纳入TCO",
     "单台TCO = 核验未税报价 + 单台质量失败成本 + 单台净资金占用成本：\n"
     "①由附件04汇总4季度得来料不良率(=Σ不良/Σ抽检)与售后索赔率(=Σ索赔/Σ抽检)；若任一指标 >= 2.00% 即触发质量红线亮灯；\n"
     "②质量成本 = IQC检验费(亮灯全检¥6.00/否则常规¥1.20) + ROUND(来料不良率×180, 2) + ROUND(售后索赔率×单台赔付标准×安全敏感系数[亮灯1.50/否则1.00], 2)；\n"
     "③等效账期天数 = 尾款比例×尾款账期 - 预付比例×预付提前天数；净资金占用天数 = 60 - 等效账期；\n"
     "④单台资金成本 = ROUND(核验13%含税价 × 6.00% × 净资金占用天数 / 365, 2)（长于60天得负值即资金节约）。",
     "全链路TCO与排名对比"),
    ("R-06", "三档目标价测算与降本拆分",
     "①Should-Cost极限标杆价：同SKU各BOM颗取三家合规核验最低价求和 + 标准加工/模具/物流，按理想管理费6.0%+利润8.0%折算：ROUND(标杆直接成本/(1-0.06-0.08), 2)；\n"
     "②务实谈判目标价：目标BOM = Σ MIN(核验行金额, 标准行金额)（保留供应商强项低价、压平溢价件），目标加工/模具 = MIN(核验, 标准)，目标物流保留物理运费；"
     "目标管费率 = MIN(核验管费占比, 6.5%)，目标利润率 = MIN(核验利润占比, 8.5%)；\n"
     "  目标未税单价 = ROUND(目标直接成本 / (1 - 目标管费率 - 目标利润率), 2)，含税目标价 = ROUND(目标未税 × 1.13, 2)；\n"
     "③TCO Walk-Away止损红线：BB-1200 = ¥485.00/台，CS-360 = ¥646.00/台；\n"
     "④降本拆分：核验挤水份 = 声明未税 - 核验未税；谈判可压降空间 = 核验未税 - 务实目标价；年度谈判降本池 = 单台谈判降本 × SKU年需求量。",
     "三档价格锚与降本池"),
    ("R-07", "谈判优先级量化评分模型",
     "100分制确定性加权：\n"
     "①年度可压降金额权重(35分) = ROUND(35 × 单供全量年度降本池 / MAX(年度降本池), 1)；\n"
     "②单台溢价可压降深度(25分) = ROUND(25 × 单台谈判降本 / MAX(单台谈判降本), 1)；\n"
     "③TCO与质量准入度(20分) = 若触发质量红线(>=2.00%)得0分，否则同SKU TCO第1得20分、其余合格方得12分；\n"
     "④供应角色战略权重(20分) = 现役主供20分 / 主力二供候选15分 / 质量待整改备选5分。\n"
     "分级标准：>=70.0分 = P0(一轮主谈压价)；40.0~69.9分 = P1(二轮扩量协同锁价)；<40.0分 = P2(红线整改/对比锚)。",
     "6家谈判顺序与行动队列"),
    ("R-08", "双源优化配额与年度TCO节省",
     "为保障供应链安全并消除单一主供溢价与质量红线风险，质量红线方(SUP-03/SUP-06)2026暂授0%配额；"
     "BB-1200配置SUP-02(60%,10800台)+SUP-01(40%,7200台)，CS-360配置SUP-04(55%,8250台)+SUP-05(45%,6750台)。"
     "分别核算「现役份额基准TCO」vs「仅切量按核验TCO」vs「切量+达成目标价后TCO」的三阶年度节省闭环。",
     "年度采购预算与节支"),
]
ws5_r = wb5.create_sheet("核价规则(R-01~R-08)")
put_table(ws5_r, 1, ["规则编号", "规则名称", "规则与公式全文", "适用范围"], RULES, widths=[10, 22, 110, 22])

ACCS = [
    ("AC-01", "底层明细可复算与公式化", "交付物7个Sheet须使用真实Excel公式(=SUM/=SUMIFS/=ROUND/=MIN/=MAX/=IF/=OR)跨表勾稽，附件01~05可独立复算全部数字"),
    ("AC-02", "报价核验五类异常全命中", "精准纠偏SUP-01(-12.50)、SUP-02(-9.88)、SUP-03(+14.20)、SUP-04(0.00)、SUP-05(-6.00)、SUP-06(+16.00)，净调整与分项明细零误差"),
    ("AC-03", "标准成本差异恒等闭环", "直接材料(MPV+MUV) + 加工 + 模具 + 物流 + 管理 + 利润 = 核验未税报价 - 标准未税成本，差额校验列全为0.00"),
    ("AC-04", "成本占比结构预警准确", "精确识别SUP-04管费(9.70%>6.5%)/利润(11.46%>8.5%)、SUP-01管费/利润超限、SUP-06远程物流(3.94%>3.5%)及SUP-05微超限"),
    ("AC-05", "TCO纳入与排名倒挂洞察", "完整重现双SKU裸价第1(SUP-03/SUP-06)在纳入质量+资金成本后被TCO反超的排名倒挂结论"),
    ("AC-06", "三档目标价严格序关系", "验证对两款SKU均严格满足 Should-Cost标杆价 < 所有供应商务实目标价 < 所有核验未税报价"),
    ("AC-07", "100分制优先级P0/P1/P2清晰", "准确算得SUP-04(92.0 P0)、SUP-01(71.1 P0)、SUP-05(47.5 P1)、SUP-02(42.5 P1)、SUP-03(26.0 P2)、SUP-06(15.1 P2)"),
    ("AC-08", "双源配额与年度节省自洽", "推荐双源配额合计100%（33,000台），现役基准 vs 切量核验 vs 切量+目标价三阶年度节省与分表公式100%一致"),
]
ws5_ac = wb5.create_sheet("验收标准(AC-01~AC-08)")
put_table(ws5_ac, 1, ["验收编号", "验收项", "验收标准"], ACCS, widths=[10, 24, 96])
wb5.save(os.path.join(ATT, "附件05_成本核价口径与规则标准.xlsx"))


# ============ 5. 构建交付物多 Sheet 公式工作簿 ============

DEL_FILENAME = "棉朵BloomBaby_2026核心出行品类采购成本结构与TCO谈判分析报告.xlsx"
DEL_PATH = os.path.join(DEL, DEL_FILENAME)

wb = openpyxl.Workbook()
ws1 = wb.active
ws1.title = "执行摘要与核心指标"
ws2 = wb.create_sheet("报价核验与BOM纠偏")
ws3 = wb.create_sheet("标准成本差异拆解")
ws4 = wb.create_sheet("成本占比基准比对")
ws5 = wb.create_sheet("TCO质量与资金成本测算")
ws6 = wb.create_sheet("目标价与谈判优先级")
ws7 = wb.create_sheet("BOM逐颗异常与对标明细")

# --- 先定位 Sheet 2（报价核验与BOM纠偏）所有表行号，供下游公式联动 ---
# 表2A: 供应商报价核验总表 (hdr row 4, data rows 5..10, total row 11)
r2a_hdr = 4
r2a_start = 5
r2a_end = 10
r2a_tot = 11

# 表2B: 72行BOM核验明细 (title row 13, hdr row 14, data rows 15..86, total row 87)
r2b_title = 13
r2b_hdr = 14
r2b_start = 15
r2b_end = r2b_start + len(BOM_AUDITED) - 1  # 86
r2b_tot = r2b_end + 1  # 87

# 表2C: 36行非BOM费用核验明细 (title row 89, hdr row 90, data rows 91..126, total row 127)
r2c_title = r2b_tot + 2  # 89
r2c_hdr = r2c_title + 1  # 90
r2c_start = r2c_hdr + 1  # 91
r2c_end = r2c_start + len(NONBOM_AUDITED) - 1  # 126
r2c_tot = r2c_end + 1  # 127

write_title(ws2, "表2 · 6家供应商报价单BOM分解核验与异常纠偏全表（R-02）", 15)
ws2.cell(row=3, column=1, value="表2A：6家供应商报价核验汇总（全部由下方表2B 72行BOM与表2C 36行非BOM公式汇总）").font = SECT_FONT

hdr_2a = [
    "供应商ID", "供应商全称", "SKU编码", "声明BOM物料", "声明非BOM费用",
    "声明未税总报价", "核验BOM物料", "核验非BOM费用", "核验未税总报价",
    "核验净调整(核验-声明)", "核验13%含税报价", "目标BOM物料(MIN)", "核心核验异常说明"
]
rows_2a = []
for idx, s in enumerate(SUP_SUMMARY):
    rr = r2a_start + idx
    rows_2a.append([
        s["sup_id"], s["sup_name"], s["sku"],
        f"=SUMIFS($K${r2b_start}:$K${r2b_end},$B${r2b_start}:$B${r2b_end},A{rr})",
        f"=SUMIFS($F${r2c_start}:$F${r2c_end},$B${r2c_start}:$B${r2c_end},A{rr})",
        f"=D{rr}+E{rr}",
        f"=SUMIFS($N${r2b_start}:$N${r2b_end},$B${r2b_start}:$B${r2b_end},A{rr})",
        f"=SUMIFS($G${r2c_start}:$G${r2c_end},$B${r2c_start}:$B${r2c_end},A{rr})",
        f"=G{rr}+H{rr}",
        f"=I{rr}-F{rr}",
        f"=ROUND(I{rr}*1.13,2)",
        f"=SUMIFS($S${r2b_start}:$S${r2b_end},$B${r2b_start}:$B${r2b_end},A{rr})",
        SUP_MAP[s["sup_id"]]["note"],
    ])
rows_2a.append([
    "AVG/SUM", "6家单台均值汇总(校核)", "ALL",
    f"=SUM(D{r2a_start}:D{r2a_end})", f"=SUM(E{r2a_start}:E{r2a_end})", f"=SUM(F{r2a_start}:F{r2a_end})",
    f"=SUM(G{r2a_start}:G{r2a_end})", f"=SUM(H{r2a_start}:H{r2a_end})", f"=SUM(I{r2a_start}:I{r2a_end})",
    f"=SUM(J{r2a_start}:J{r2a_end})", f"=SUM(K{r2a_start}:K{r2a_end})", f"=SUM(L{r2a_start}:L{r2a_end})",
    "6家声明未税之和 vs 核验未税之和对照校验"
])
put_table(ws2, r2a_hdr, hdr_2a, rows_2a,
          fmts={4: "#,##0.00", 5: "#,##0.00", 6: "#,##0.00", 7: "#,##0.00", 8: "#,##0.00",
                9: "#,##0.00", 10: "+#,##0.00;-#,##0.00;0.00", 11: "#,##0.00", 12: "#,##0.00"},
          bold_last=True)

# 表2B: 72行 BOM核验明细
ws2.cell(row=r2b_title, column=1, value="表2B：72行BOM物料逐行核验明细（含含税剔除、算术复核、漏报补齐及MPV/MUV差异）").font = SECT_FONT
hdr_2b = [
    "明细行ID", "供应商ID", "SKU编码", "物料编码", "物料名称", "物料大类",
    "标准用量", "标准单价", "标准金额", "报价用量", "声明行金额", "报价含税状态",
    "核验未税单价", "核验行金额", "核验调整额", "核验判定", "MPV价格差异", "MUV用量差异", "目标物料(MIN)"
]
rows_2b = []
for idx, r in enumerate(BOM_AUDITED):
    rr = r2b_start + idx
    # Cols: A=row_id, B=sup_id, C=sku, D=mat_id, E=mat_name, F=mat_cat, G=std_qty, H=std_price, I=std_amt,
    # J=q_qty, K=decl_amt, L=tax_flag, M=aud_price, N=aud_amt, O=adj_amt, P=audit_tag, Q=mpv, R=muv, S=tgt_mat
    rows_2b.append([
        r["row_id"], r["sup_id"], r["sku"], r["mat_id"], r["mat_name"], r["mat_cat"],
        r["std_qty"], r["std_price"], f"=ROUND(G{rr}*H{rr},2)",
        r["q_qty"], r["decl_amt"], r["tax_flag"],
        f'=IF(AND(J{rr}=0,{r["q_price"]}=0),H{rr},IF(L{rr}="含13%税",ROUND({r["q_price"]}/1.13,2),{r["q_price"]}))',
        f"=ROUND(IF(J{rr}=0,G{rr},J{rr})*M{rr},2)",
        f"=N{rr}-K{rr}",
        r["audit_tag"],
        f"=ROUND((M{rr}-H{rr})*G{rr},2)",
        f"=ROUND((IF(J{rr}=0,G{rr},J{rr})-G{rr})*M{rr},2)",
        f"=MIN(N{rr},I{rr})",
    ])
rows_2b.append([
    "TOTAL", "ALL", "72行", "", "72行BOM核验合计数", "",
    "", "", f"=SUM(I{r2b_start}:I{r2b_end})", "", f"=SUM(K{r2b_start}:K{r2b_end})", "",
    "", f"=SUM(N{r2b_start}:N{r2b_end})", f"=SUM(O{r2b_start}:O{r2b_end})", "",
    f"=SUM(Q{r2b_start}:Q{r2b_end})", f"=SUM(R{r2b_start}:R{r2b_end})", f"=SUM(S{r2b_start}:S{r2b_end})"
])
put_table(ws2, r2b_hdr, hdr_2b, rows_2b,
          fmts={7: "0.00", 8: "#,##0.00", 9: "#,##0.00", 10: "0.00", 11: "#,##0.00",
                13: "#,##0.00", 14: "#,##0.00", 15: "+#,##0.00;-#,##0.00;0.00",
                17: "+#,##0.00;-#,##0.00;0.00", 18: "+#,##0.00;-#,##0.00;0.00", 19: "#,##0.00"},
          widths=[16, 10, 10, 14, 32, 16, 10, 10, 11, 10, 12, 12, 13, 13, 12, 16, 12, 12, 14],
          bold_last=True, freeze=False)

# 表2C: 36行 非BOM费用核验明细
ws2.cell(row=r2c_title, column=1, value="表2C：36行非BOM费用核验明细（模具重复摊销/分母重算/EXW运费补齐/重复损耗剔除）").font = SECT_FONT
hdr_2c = ["费用ID", "供应商ID", "SKU编码", "费用项目", "标准参考额", "声明金额", "核验后金额", "核验调整额", "对标准差异", "核验处理判定", "原始备注"]
rows_2c = []
for idx, r in enumerate(NONBOM_AUDITED):
    rr = r2c_start + idx
    rows_2c.append([
        r["nb_id"], r["sup_id"], r["sku"], r["item_name"],
        r["std_val"], r["decl_val"], r["aud_val"],
        f"=G{rr}-F{rr}", f"=G{rr}-E{rr}", r["tag"], r["note"]
    ])
rows_2c.append([
    "TOTAL", "ALL", "36行", "非BOM费用合计",
    f"=SUM(E{r2c_start}:E{r2c_end})", f"=SUM(F{r2c_start}:F{r2c_end})",
    f"=SUM(G{r2c_start}:G{r2c_end})", f"=SUM(H{r2c_start}:H{r2c_end})",
    f"=SUM(I{r2c_start}:I{r2c_end})", "汇总校核", ""
])
put_table(ws2, r2c_hdr, hdr_2c, rows_2c,
          fmts={5: "#,##0.00", 6: "#,##0.00", 7: "#,##0.00", 8: "+#,##0.00;-#,##0.00;0.00", 9: "+#,##0.00;-#,##0.00;0.00"},
          bold_last=True, freeze=False)

# --- Sheet 3: 标准成本差异拆解 ---
write_title(ws3, "表3 · 标准成本差异拆解（MPV材料价差 + MUV量差 + 非BOM分项差异，R-03）", 15)
ws3.cell(row=3, column=1, value="表3A：6家供应商对内部标准成本总差异分解与恒等校验（差额全为0.00）").font = SECT_FONT
r3a_hdr = 4
r3a_start = 5
r3a_end = 10
hdr_3a = [
    "供应商ID", "供应商全称", "SKU编码", "标准未税成本", "核验未税报价", "标准成本总差异", "溢价率",
    "直接材料总差异", "材料价差(MPV)", "材料量差(MUV)", "加工制造差异", "模具摊销差异",
    "到仓物流差异", "管理研发差异", "合理利润差异", "分项累加校验差"
]
rows_3a = []
for idx, s in enumerate(SUP_SUMMARY):
    rr = r3a_start + idx
    r2_row = r2a_start + idx
    std_tot = s["std_total"]
    rows_3a.append([
        s["sup_id"], s["sup_name"], s["sku"],
        std_tot,
        f"='报价核验与BOM纠偏'!I{r2_row}",
        f"=E{rr}-D{rr}",
        f"=F{rr}/D{rr}",
        f"=I{rr}+J{rr}",
        f"=SUMIFS('报价核验与BOM纠偏'!$Q${r2b_start}:$Q${r2b_end},'报价核验与BOM纠偏'!$B${r2b_start}:$B${r2b_end},A{rr})",
        f"=SUMIFS('报价核验与BOM纠偏'!$R${r2b_start}:$R${r2b_end},'报价核验与BOM纠偏'!$B${r2b_start}:$B${r2b_end},A{rr})",
        f"=SUMIFS('报价核验与BOM纠偏'!$I${r2c_start}:$I${r2c_end},'报价核验与BOM纠偏'!$B${r2c_start}:$B${r2c_end},A{rr},'报价核验与BOM纠偏'!$D${r2c_start}:$D${r2c_end},\"加工制造\")",
        f"=SUMIFS('报价核验与BOM纠偏'!$I${r2c_start}:$I${r2c_end},'报价核验与BOM纠偏'!$B${r2c_start}:$B${r2c_end},A{rr},'报价核验与BOM纠偏'!$D${r2c_start}:$D${r2c_end},\"模具摊销\")",
        f"=SUMIFS('报价核验与BOM纠偏'!$I${r2c_start}:$I${r2c_end},'报价核验与BOM纠偏'!$B${r2c_start}:$B${r2c_end},A{rr},'报价核验与BOM纠偏'!$D${r2c_start}:$D${r2c_end},\"到仓物流\")",
        f"=SUMIFS('报价核验与BOM纠偏'!$I${r2c_start}:$I${r2c_end},'报价核验与BOM纠偏'!$B${r2c_start}:$B${r2c_end},A{rr},'报价核验与BOM纠偏'!$D${r2c_start}:$D${r2c_end},\"管理研发\")",
        f"=SUMIFS('报价核验与BOM纠偏'!$I${r2c_start}:$I${r2c_end},'报价核验与BOM纠偏'!$B${r2c_start}:$B${r2c_end},A{rr},'报价核验与BOM纠偏'!$D${r2c_start}:$D${r2c_end},\"合理利润\")",
        f"=ROUND((H{rr}+K{rr}+L{rr}+M{rr}+N{rr}+O{rr})-F{rr},2)",
    ])
end_3a = put_table(ws3, r3a_hdr, hdr_3a, rows_3a,
                   fmts={4: "#,##0.00", 5: "#,##0.00", 6: "+#,##0.00;-#,##0.00;0.00", 7: "+0.00%;-0.00%;0.00%",
                         8: "+#,##0.00;-#,##0.00;0.00", 9: "+#,##0.00;-#,##0.00;0.00", 10: "+#,##0.00;-#,##0.00;0.00",
                         11: "+#,##0.00;-#,##0.00;0.00", 12: "+#,##0.00;-#,##0.00;0.00", 13: "+#,##0.00;-#,##0.00;0.00",
                         14: "+#,##0.00;-#,##0.00;0.00", 15: "+#,##0.00;-#,##0.00;0.00", 16: "0.00"},
                   widths=[10, 28, 10, 13, 13, 14, 10, 14, 13, 13, 13, 13, 13, 13, 13, 14])

# 表3B: 按供应商 × 物料大类拆解材料差异
r3b_title = end_3a + 2
ws3.cell(row=r3b_title, column=1, value="表3B：分供应商 × 物料大类材料价格/用量差异结构定位").font = SECT_FONT
r3b_hdr = r3b_title + 1
r3b_start = r3b_hdr + 1
rows_3b = []
seen_pairs = []
for r in BOM_AUDITED:
    pair = (r["sup_id"], r["sku"], r["mat_cat"])
    if pair not in seen_pairs:
        seen_pairs.append(pair)
for idx, (sid, sku, mcat) in enumerate(seen_pairs):
    rr = r3b_start + idx
    rows_3b.append([
        sid, sku, mcat,
        f"=SUMIFS('报价核验与BOM纠偏'!$I${r2b_start}:$I${r2b_end},'报价核验与BOM纠偏'!$B${r2b_start}:$B${r2b_end},A{rr},'报价核验与BOM纠偏'!$F${r2b_start}:$F${r2b_end},C{rr})",
        f"=SUMIFS('报价核验与BOM纠偏'!$N${r2b_start}:$N${r2b_end},'报价核验与BOM纠偏'!$B${r2b_start}:$B${r2b_end},A{rr},'报价核验与BOM纠偏'!$F${r2b_start}:$F${r2b_end},C{rr})",
        f"=SUMIFS('报价核验与BOM纠偏'!$Q${r2b_start}:$Q${r2b_end},'报价核验与BOM纠偏'!$B${r2b_start}:$B${r2b_end},A{rr},'报价核验与BOM纠偏'!$F${r2b_start}:$F${r2b_end},C{rr})",
        f"=SUMIFS('报价核验与BOM纠偏'!$R${r2b_start}:$R${r2b_end},'报价核验与BOM纠偏'!$B${r2b_start}:$B${r2b_end},A{rr},'报价核验与BOM纠偏'!$F${r2b_start}:$F${r2b_end},C{rr})",
        f"=F{rr}+G{rr}",
        f"=H{rr}/D{rr}",
    ])
put_table(ws3, r3b_hdr,
          ["供应商ID", "SKU编码", "物料大类", "标准金额(元)", "核验金额(元)", "MPV价差(元)", "MUV量差(元)", "大类总差异(元)", "大类差异率"],
          rows_3b,
          fmts={4: "#,##0.00", 5: "#,##0.00", 6: "+#,##0.00;-#,##0.00;0.00", 7: "+#,##0.00;-#,##0.00;0.00",
                8: "+#,##0.00;-#,##0.00;0.00", 9: "+0.00%;-0.00%;0.00%"},
          freeze=False)

# --- Sheet 4: 成本占比基准比对 ---
write_title(ws4, "表4 · 6家供应商成本占比结构与行业健康基准比对及超限预警（R-04）", 14)
ws4.cell(row=3, column=1, value="表4A：6家供应商核验成本金额与占未税报价百分比（合计恒为100.0%）").font = SECT_FONT
r4a_hdr = 4
r4a_start = 5
r4a_end = 10
hdr_4a = [
    "供应商ID", "SKU编码", "核验未税报价",
    "直接材料额", "材料占比", "加工制造额", "加工占比", "模具摊销额", "模具占比",
    "到仓物流额", "物流占比", "管理研发额", "管费占比", "合理利润额", "利润率", "占比合计校验"
]
rows_4a = []
for idx, s in enumerate(SUP_SUMMARY):
    rr = r4a_start + idx
    r2_row = r2a_start + idx
    rows_4a.append([
        s["sup_id"], s["sku"],
        f"='报价核验与BOM纠偏'!I{r2_row}",
        f"='报价核验与BOM纠偏'!G{r2_row}", f"=D{rr}/C{rr}",
        f"=SUMIFS('报价核验与BOM纠偏'!$G${r2c_start}:$G${r2c_end},'报价核验与BOM纠偏'!$B${r2c_start}:$B${r2c_end},A{rr},'报价核验与BOM纠偏'!$D${r2c_start}:$D${r2c_end},\"加工制造\")", f"=F{rr}/C{rr}",
        f"=SUMIFS('报价核验与BOM纠偏'!$G${r2c_start}:$G${r2c_end},'报价核验与BOM纠偏'!$B${r2c_start}:$B${r2c_end},A{rr},'报价核验与BOM纠偏'!$D${r2c_start}:$D${r2c_end},\"模具摊销\")", f"=H{rr}/C{rr}",
        f"=SUMIFS('报价核验与BOM纠偏'!$G${r2c_start}:$G${r2c_end},'报价核验与BOM纠偏'!$B${r2c_start}:$B${r2c_end},A{rr},'报价核验与BOM纠偏'!$D${r2c_start}:$D${r2c_end},\"到仓物流\")", f"=J{rr}/C{rr}",
        f"=SUMIFS('报价核验与BOM纠偏'!$G${r2c_start}:$G${r2c_end},'报价核验与BOM纠偏'!$B${r2c_start}:$B${r2c_end},A{rr},'报价核验与BOM纠偏'!$D${r2c_start}:$D${r2c_end},\"管理研发\")", f"=L{rr}/C{rr}",
        f"=SUMIFS('报价核验与BOM纠偏'!$G${r2c_start}:$G${r2c_end},'报价核验与BOM纠偏'!$B${r2c_start}:$B${r2c_end},A{rr},'报价核验与BOM纠偏'!$D${r2c_start}:$D${r2c_end},\"合理利润\")", f"=N{rr}/C{rr}",
        f"=E{rr}+G{rr}+I{rr}+K{rr}+M{rr}+O{rr}",
    ])
end_4a = put_table(ws4, r4a_hdr, hdr_4a, rows_4a,
                   fmts={3: "#,##0.00", 4: "#,##0.00", 5: "0.00%", 6: "#,##0.00", 7: "0.00%", 8: "#,##0.00", 9: "0.00%",
                         10: "#,##0.00", 11: "0.00%", 12: "#,##0.00", 13: "0.00%", 14: "#,##0.00", 15: "0.00%", 16: "0.00%"},
                   widths=[10, 9, 13, 11, 9, 11, 9, 11, 9, 11, 9, 11, 9, 11, 9, 13])

# 表4B: 36行占比基准偏离与超限预警明晰表
r4b_title = end_4a + 2
ws4.cell(row=r4b_title, column=1, value="表4B：36项（供应商×成本桶）对行业基准占比偏离与超上限预警（R-04）").font = SECT_FONT
r4b_hdr = r4b_title + 1
r4b_start = r4b_hdr + 1
share_col_map = {"直接材料": "E", "加工制造": "G", "模具摊销": "I", "到仓物流": "K", "管理研发": "M", "合理利润": "O"}
rows_4b = []
row_idx_4b = r4b_start
for idx_s, s in enumerate(SUP_SUMMARY):
    r4a_r = r4a_start + idx_s
    for b in COST_BUCKETS:
        tgt_s, lo_s, hi_s, _ = BENCHMARK_SHARES[s["sku"]][b]
        scol = share_col_map[b]
        rows_4b.append([
            s["sup_id"], s["sku"], b,
            f"={scol}{r4a_r}", tgt_s, lo_s, hi_s,
            f"=D{row_idx_4b}-E{row_idx_4b}",
            f"=D{row_idx_4b}-G{row_idx_4b}",
            f'=IF(D{row_idx_4b}>G{row_idx_4b},"超健康上限预警",IF(D{row_idx_4b}<F{row_idx_4b},"低于健康下限提示","正常区间"))',
        ])
        row_idx_4b += 1
put_table(ws4, r4b_hdr,
          ["供应商ID", "SKU编码", "成本结构大类", "实际占比", "基准目标占比", "健康下限", "健康上限",
           "对目标偏离(pct)", "超上限幅度", "结构预警判定"],
          rows_4b,
          fmts={4: "0.00%", 5: "0.0%", 6: "0.0%", 7: "0.0%", 8: "+0.00%;-0.00%;0.00%", 9: "+0.00%;-0.00%;0.00%"},
          widths=[10, 10, 14, 11, 13, 11, 11, 15, 13, 20], freeze=False)

# --- Sheet 5: TCO质量与资金成本测算 ---
write_title(ws5, "表5 · 质量失败成本与资金账期成本纳入TCO全链路测算及排名对比（R-05）", 17)
ws5.cell(row=3, column=1, value="表5A：6家供应商单台与年度TCO测算表（揭示声明裸价Rank#1在TCO下的排名倒挂）").font = SECT_FONT
r5a_hdr = 4
r5a_start = 5
r5a_end = 10
# 先定位表5B (24行季度质量记录) 行号以便表5A用SUMIFS直接引用表5B！
r5b_title = 13
r5b_hdr = 14
r5b_start = 15
r5b_end = r5b_start + len(QUALITY_LOGS) - 1  # 38
r5b_tot = r5b_end + 1  # 39

hdr_5a = [
    "供应商ID", "SKU编码", "年需求(台)", "声明未税报价", "核验未税报价", "核验13%含税价",
    "来料不良率", "售后索赔率", "质量亮灯红线", "IQC检验费", "返工处置费", "售后赔付(含惩戒)",
    "单台质量成本", "等效账期(天)", "净占用天数", "单台资金成本", "单台TCO(未税)", "全量假设年度TCO(元)",
    "裸价SKU排名", "TCO SKU排名", "排名变化提示"
]
rows_5a = []
for idx, s in enumerate(SUP_SUMMARY):
    rr = r5a_start + idx
    r2_row = r2a_start + idx
    sup = SUP_MAP[s["sup_id"]]
    claim_std = SKU_MAP[s["sku"]]["claim_unit_std"]
    # Cols: A=sup_id, B=sku, C=vol, D=decl, E=aud, F=aud_vat, G=def_r, H=clm_r, I=redflag,
    # J=iqc, K=rework, L=warranty, M=qual_tot, N=eq_days, O=net_days, P=cap_cost, Q=tco_u, R=tco_ann, S=r_decl, T=r_tco, U=note
    rows_5a.append([
        s["sup_id"], s["sku"], s["vol"],
        f"='报价核验与BOM纠偏'!F{r2_row}",
        f"='报价核验与BOM纠偏'!I{r2_row}",
        f"='报价核验与BOM纠偏'!K{r2_row}",
        f"=SUMIFS($F${r5b_start}:$F${r5b_end},$B${r5b_start}:$B${r5b_end},A{rr})/SUMIFS($E${r5b_start}:$E${r5b_end},$B${r5b_start}:$B${r5b_end},A{rr})",
        f"=SUMIFS($G${r5b_start}:$G${r5b_end},$B${r5b_start}:$B${r5b_end},A{rr})/SUMIFS($E${r5b_start}:$E${r5b_end},$B${r5b_start}:$B${r5b_end},A{rr})",
        f'=IF(OR(G{rr}>=0.02,H{rr}>=0.02),"红线亮灯","达标正常")',
        f'=IF(I{rr}="红线亮灯",6.00,1.20)',
        f"=ROUND(G{rr}*180,2)",
        f'=ROUND(H{rr}*{claim_std}*IF(I{rr}="红线亮灯",1.5,1.0),2)',
        f"=J{rr}+K{rr}+L{rr}",
        round(sup["tail_ratio"] * sup["tail_days"] - sup["pre_ratio"] * sup["pre_days"], 2),
        f"=60-N{rr}",
        f"=ROUND(F{rr}*0.06*O{rr}/365,2)",
        f"=E{rr}+M{rr}+P{rr}",
        f"=ROUND(Q{rr}*C{rr},2)",
        s["rank_decl"],
        s["rank_tco"],
        f'=IF(T{rr}>S{rr},"排名下滑(裸价低但TCO高)",IF(T{rr}<S{rr},"排名跃升(TCO真最优)","排名不变"))',
    ])
put_table(ws5, r5a_hdr, hdr_5a, rows_5a,
          fmts={3: "#,##0", 4: "#,##0.00", 5: "#,##0.00", 6: "#,##0.00", 7: "0.00%", 8: "0.00%",
                10: "#,##0.00", 11: "#,##0.00", 12: "#,##0.00", 13: "#,##0.00", 14: "0.0", 15: "+0.0;-0.0;0.0",
                16: "+#,##0.00;-#,##0.00;0.00", 17: "#,##0.00", 18: "#,##0.00"},
          widths=[10, 9, 10, 12, 12, 13, 10, 10, 12, 10, 10, 13, 12, 11, 10, 12, 13, 17, 10, 10, 24])

ws5.cell(row=r5b_title, column=1, value="表5B：2025 Q1~Q4 杭州总仓来料质检与售后索赔明细（24行，表5A汇总数据源）").font = SECT_FONT
put_table(ws5, r5b_hdr,
          ["记录ID", "供应商ID", "SKU编码", "统计季度", "收货抽检台数", "IQC不良台数", "售后索赔台数", "当季不良率", "当季索赔率", "异常记录"],
          [[q[0], q[1], q[2], q[3], q[4], q[5], q[6],
            f"=F{r5b_start+i}/E{r5b_start+i}", f"=G{r5b_start+i}/E{r5b_start+i}", q[7]]
           for i, q in enumerate(QUALITY_LOGS)] + [[
               "TOTAL", "ALL", "24行", "2025全年",
               f"=SUM(E{r5b_start}:E{r5b_end})", f"=SUM(F{r5b_start}:F{r5b_end})", f"=SUM(G{r5b_start}:G{r5b_end})",
               f"=F{r5b_tot}/E{r5b_tot}", f"=G{r5b_tot}/E{r5b_tot}", "全盘质量明细合计"
           ]],
          fmts={5: "#,##0", 6: "#,##0", 7: "#,##0", 8: "0.00%", 9: "0.00%"},
          bold_last=True, freeze=False)

# --- Sheet 7: BOM逐颗异常与对标明细 (先写Sheet7以获取Should-Cost行号供Sheet6引用) ---
write_title(ws7, "表7 · BOM逐颗成本对标、最低合规价(Should-Cost)与核心降本靶点锁定", 12)
ws7.cell(row=3, column=1, value="表7A：BB-1200（推车）12颗BOM三家核验单品金额横向对标").font = SECT_FONT
r7a_hdr = 4
r7a_start = 5
bb_items = [b for b in BOM_BENCHMARK_24 if b["sku"] == "BB-1200"]
r7a_end = r7a_start + len(bb_items) - 1  # 16
r7a_tot = r7a_end + 1  # 17
rows_7a = []
for idx, b in enumerate(bb_items):
    rr = r7a_start + idx
    # 指向 Sheet2 BOM 表对应行号
    def bom_ref(sup_id, mid):
        pos = next(k for k, x in enumerate(BOM_AUDITED) if x["sup_id"] == sup_id and x["mat_id"] == mid)
        return f"='报价核验与BOM纠偏'!N{r2b_start + pos}"
    rows_7a.append([
        b["sku"], b["mat_id"], b["mat_name"], b["mat_cat"], b["std_amt"],
        bom_ref("SUP-01", b["mat_id"]), bom_ref("SUP-02", b["mat_id"]), bom_ref("SUP-03", b["mat_id"]),
        f"=MIN(F{rr}:H{rr})", f"=MAX(F{rr}:H{rr})-I{rr}", b["best_sup"]
    ])
rows_7a.append([
    "BB-1200", "SUM", "BB-1200直接材料合计(12颗)", "ALL",
    f"=SUM(E{r7a_start}:E{r7a_end})", f"=SUM(F{r7a_start}:F{r7a_end})", f"=SUM(G{r7a_start}:G{r7a_end})",
    f"=SUM(H{r7a_start}:H{r7a_end})", f"=SUM(I{r7a_start}:I{r7a_end})", f"=SUM(J{r7a_start}:J{r7a_end})", "Should-Cost材料底价"
])
end_7a = put_table(ws7, r7a_hdr,
                   ["SKU编码", "物料编码", "物料名称", "物料大类", "标准金额",
                    "SUP-01核验", "SUP-02核验", "SUP-03核验", "行业最低(MIN)", "三家极差", "最低来源"],
                   rows_7a,
                   fmts={5: "#,##0.00", 6: "#,##0.00", 7: "#,##0.00", 8: "#,##0.00", 9: "#,##0.00", 10: "#,##0.00"},
                   widths=[10, 10, 34, 16, 12, 13, 13, 13, 14, 12, 18], bold_last=True)

r7b_title = end_7a + 2
ws7.cell(row=r7b_title, column=1, value="表7B：CS-360（安全座椅）12颗BOM三家核验单品金额横向对标").font = SECT_FONT
r7b_hdr = r7b_title + 1
r7b_start = r7b_hdr + 1
cs_items = [b for b in BOM_BENCHMARK_24 if b["sku"] == "CS-360"]
r7b_end = r7b_start + len(cs_items) - 1
r7b_tot = r7b_end + 1
rows_7b = []
for idx, b in enumerate(cs_items):
    rr = r7b_start + idx
    def bom_ref2(sup_id, mid):
        pos = next(k for k, x in enumerate(BOM_AUDITED) if x["sup_id"] == sup_id and x["mat_id"] == mid)
        return f"='报价核验与BOM纠偏'!N{r2b_start + pos}"
    rows_7b.append([
        b["sku"], b["mat_id"], b["mat_name"], b["mat_cat"], b["std_amt"],
        bom_ref2("SUP-04", b["mat_id"]), bom_ref2("SUP-05", b["mat_id"]), bom_ref2("SUP-06", b["mat_id"]),
        f"=MIN(F{rr}:H{rr})", f"=MAX(F{rr}:H{rr})-I{rr}", b["best_sup"]
    ])
rows_7b.append([
    "CS-360", "SUM", "CS-360直接材料合计(12颗)", "ALL",
    f"=SUM(E{r7b_start}:E{r7b_end})", f"=SUM(F{r7b_start}:F{r7b_end})", f"=SUM(G{r7b_start}:G{r7b_end})",
    f"=SUM(H{r7b_start}:H{r7b_end})", f"=SUM(I{r7b_start}:I{r7b_end})", f"=SUM(J{r7b_start}:J{r7b_end})", "Should-Cost材料底价"
])
put_table(ws7, r7b_hdr,
          ["SKU编码", "物料编码", "物料名称", "物料大类", "标准金额",
           "SUP-04核验", "SUP-05核验", "SUP-06核验", "行业最低(MIN)", "三家极差", "最低来源"],
          rows_7b,
          fmts={5: "#,##0.00", 6: "#,##0.00", 7: "#,##0.00", 8: "#,##0.00", 9: "#,##0.00", 10: "#,##0.00"},
          bold_last=True, freeze=False)

# --- Sheet 6: 目标价与谈判优先级 ---
write_title(ws6, "表6 · 三档目标价测算、100分制谈判优先级排序与2026双源定标方案（R-06 / R-07 / R-08）", 16)
ws6.cell(row=3, column=1, value="表6A：6家供应商三档目标价与降本空间拆分（Should-Cost < 务实目标价 < 核验未税报价）").font = SECT_FONT
r6a_hdr = 4
r6a_start = 5
r6a_end = 10

hdr_6a = [
    "供应商ID", "SKU编码", "年需求(台)", "声明未税报价", "核验未税报价",
    "目标直接成本", "Should-Cost极限价", "务实目标未税价", "务实目标13%含税价", "TCO止损红线",
    "核验挤水份(元/台)", "谈判压降空间(元/台)", "全口径降本(元/台)", "全量年度谈判降本池(元)"
]
rows_6a = []
for idx, s in enumerate(SUP_SUMMARY):
    rr = r6a_start + idx
    r2_row = r2a_start + idx
    r4_row = r4a_start + idx
    r5_row = r5a_start + idx
    sku = s["sku"]
    std_nb = STD_NONBOM[sku]
    sc_bom_ref = f"'BOM逐颗异常与对标明细'!I{r7a_tot}" if sku == "BB-1200" else f"'BOM逐颗异常与对标明细'!I{r7b_tot}"
    sc_nonbom_std = sum2([std_nb["加工制造"], std_nb["模具摊销"], std_nb["到仓物流"]])
    # 目标直接成本 = 报价核验表L列(目标BOM) + MIN(加工,标准加工) + MIN(模具,标准模具) + 核验物流
    tgt_dir_formula = (
        f"='报价核验与BOM纠偏'!L{r2_row}"
        f"+MIN('成本占比基准比对'!F{r4_row},{std_nb['加工制造']})"
        f"+MIN('成本占比基准比对'!H{r4_row},{std_nb['模具摊销']})"
        f"+'成本占比基准比对'!J{r4_row}"
    )
    rows_6a.append([
        s["sup_id"], sku, s["vol"],
        f"='报价核验与BOM纠偏'!F{r2_row}",
        f"='报价核验与BOM纠偏'!I{r2_row}",
        tgt_dir_formula,
        f"=ROUND(({sc_bom_ref}+{sc_nonbom_std})/(1-0.06-0.08),2)",
        f"=ROUND(F{rr}/(1-MIN('成本占比基准比对'!M{r4_row},0.065)-MIN('成本占比基准比对'!O{r4_row},0.085)),2)",
        f"=ROUND(H{rr}*1.13,2)",
        s["walk_away_tco"],
        f"=D{rr}-E{rr}",
        f"=E{rr}-H{rr}",
        f"=D{rr}-H{rr}",
        f"=ROUND(L{rr}*C{rr},2)",
    ])
end_6a = put_table(ws6, r6a_hdr, hdr_6a, rows_6a,
                   fmts={3: "#,##0", 4: "#,##0.00", 5: "#,##0.00", 6: "#,##0.00", 7: "#,##0.00", 8: "#,##0.00",
                         9: "#,##0.00", 10: "#,##0.00", 11: "+#,##0.00;-#,##0.00;0.00", 12: "#,##0.00", 13: "#,##0.00", 14: "#,##0.00"},
                   widths=[10, 10, 11, 13, 13, 13, 16, 15, 16, 13, 15, 16, 15, 19])

# 表6B: 100分制谈判优先级排序（按优先级得分降序输出，公式引用表6A对应供应商行）
r6b_title = end_6a + 2
ws6.cell(row=r6b_title, column=1, value="表6B：100分制商业谈判优先级排序（R-07确定性加权：年度降本35 + 单台压价25 + TCO准入20 + 战略权重20）").font = SECT_FONT
r6b_hdr = r6b_title + 1
r6b_start = r6b_hdr + 1
sup_order_prio = sorted(SUP_SUMMARY, key=lambda x: (-x["prio_score"], x["sup_id"]))
r6b_end = r6b_start + len(sup_order_prio) - 1
rows_6b = []
for rank_i, s in enumerate(sup_order_prio, 1):
    rr = r6b_start + rank_i - 1
    orig_idx = next(k for k, x in enumerate(SUP_SUMMARY) if x["sup_id"] == s["sup_id"])
    r6a_r = r6a_start + orig_idx
    r5a_r = r5a_start + orig_idx
    if s["sup_id"] == "SUP-04":
        lever = "以SUP-05(¥597.05 TCO)为切量筹码，强压管费9.7%→6.5%与利润11.5%→8.5%，压降EPP切料损耗，目标未税¥597.65"
    elif s["sup_id"] == "SUP-01":
        lever = "立即核减算术多计¥6.50与买断模重复摊销¥6.00，以SUP-02(60%切量)为杠杆压车架/管费/利润，目标未税¥455.88"
    elif s["sup_id"] == "SUP-05":
        lever = "授予45%扩量承诺换取电子传感CS-M09由棉朵直采/对标SUP-06(¥34→¥24)，重算模具15k分母(-¥6.00)，锁月结75天"
    elif s["sup_id"] == "SUP-02":
        lever = "授予60%主力配额锁定月结90天资金红利(-¥2.56/台)，纠偏含税混填(-¥9.88)并微压纸箱与轴承5%，目标¥449.65"
    elif s["sup_id"] == "SUP-03":
        lever = "来料4.20%/索赔3.50%双超2%红线，TCO反升至¥518.30全场最差；暂授0%配额并要求限期完成8D改善与EXW转到仓"
    else:
        lever = "卡扣/质保双超2%红线且长途运费高，暂授0%整机配额；仅保留其CS-M09(¥21.00)作为向SUP-05压价的二级基准锚"

    rows_6b.append([
        rank_i, s["sup_id"], s["sup_name"], s["sku"], s["role"],
        f"=ROUND(35*N{r6a_r}/MAX($N${r6a_start}:$N${r6a_end}),1)",
        f"=ROUND(25*L{r6a_r}/MAX($L${r6a_start}:$L${r6a_end}),1)",
        f"=IF('TCO质量与资金成本测算'!I{r5a_r}=\"红线亮灯\",0,IF('TCO质量与资金成本测算'!T{r5a_r}=1,20,12))",
        s["role_weight"],
        f"=F{rr}+G{rr}+H{rr}+I{rr}",
        f'=IF(J{rr}>=70,"P0(一轮主谈压价)",IF(J{rr}>=40,"P1(二轮扩量协同锁价)","P2(红线整改/对比锚)"))',
        lever
    ])
end_6b = put_table(ws6, r6b_hdr,
                   ["谈判顺位", "供应商ID", "供应商全称", "SKU", "供应角色",
                    "年度降本分(35)", "单台深度分(25)", "TCO准入分(20)", "战略角色分(20)",
                    "综合优先级得分", "优先级梯队", "核心谈判筹码与行动策略"],
                   rows_6b,
                   fmts={6: "0.0", 7: "0.0", 8: "0.0", 9: "0.0", 10: "0.0"},
                   freeze=False)

# 表6C: 2026 双源优化配额方案与全盘预算对比闭环
r6c_title = end_6b + 2
ws6.cell(row=r6c_title, column=1, value="表6C：2026 年度双源推荐配额分配与三阶年度节省闭环（R-08）").font = SECT_FONT
r6c_hdr = r6c_title + 1
r6c_start = r6c_hdr + 1
r6c_end = r6c_start + len(SUP_SUMMARY) - 1
r6c_tot = r6c_end + 1
rows_6c = []
for idx, s in enumerate(SUP_SUMMARY):
    rr = r6c_start + idx
    r6a_r = r6a_start + idx
    r5a_r = r5a_start + idx
    # 计算达成目标价后的单台TCO（质量保持，资金随目标含税价小幅重算）
    # tgt_tco = tgt_ex_vat + quality_cost + ROUND(tgt_in_vat*0.06*net_fin_days/365, 2)
    rows_6c.append([
        s["sup_id"], s["sku"], s["vol"], s["cur_share"], s["rec_alloc"],
        f"=ROUND(C{rr}*E{rr},0)",
        f"=ROUND(C{rr}*D{rr}*'TCO质量与资金成本测算'!Q{r5a_r},2)",
        f"=ROUND(F{rr}*'TCO质量与资金成本测算'!Q{r5a_r},2)",
        f"=ROUND(F{rr}*H{r6a_r},2)",
        f"=H{r6a_r}+'TCO质量与资金成本测算'!M{r5a_r}+ROUND(I{r6a_r}*0.06*'TCO质量与资金成本测算'!O{r5a_r}/365,2)",
        f"=ROUND(F{rr}*J{rr},2)",
        f"=G{rr}-H{rr}",
        f"=G{rr}-K{rr}",
    ])
rows_6c.append([
    "TOTAL", "全品类33,000台", "=SUM(C{s}:C{e})".format(s=r6c_start, e=r6c_end),
    "", "", f"=SUM(F{r6c_start}:F{r6c_end})",
    f"=SUM(G{r6c_start}:G{r6c_end})", f"=SUM(H{r6c_start}:H{r6c_end})",
    f"=SUM(I{r6c_start}:I{r6c_end})", "",
    f"=SUM(K{r6c_start}:K{r6c_end})", f"=SUM(L{r6c_start}:L{r6c_end})", f"=SUM(M{r6c_start}:M{r6c_end})"
])
# Fix total annual demand in C total cell: 2 SKUs = 18000+15000 = 33000 (not 3x18000 + 3x15000 = 99000!)
rows_6c[-1][2] = f"=F{r6c_tot}"  # Allocated units = 33,000 exact!
put_table(ws6, r6c_hdr,
          ["供应商ID", "SKU编码", "SKU总需求", "现役配额", "推荐配额", "推荐授标台数",
           "现役份额年度TCO(元)", "切量后核验TCO(元)", "切量+目标价未税采购额", "目标价下达标单台TCO",
           "切量+目标价年度TCO(元)", "仅切量立省TCO(元)", "切量+谈判全口径TCO节省(元)"],
          rows_6c,
          fmts={3: "#,##0", 4: "0%", 5: "0%", 6: "#,##0", 7: "#,##0.00", 8: "#,##0.00", 9: "#,##0.00",
                10: "#,##0.00", 11: "#,##0.00", 12: "+#,##0.00;-#,##0.00;0.00", 13: "+#,##0.00;-#,##0.00;0.00"},
          bold_last=True, freeze=False)

# --- Sheet 1: 执行摘要与核心指标 (最后填充，公式动态链接 Sheet 2~7) ---
write_title(ws1, f"棉朵BloomBaby · 2026 核心出行品类采购成本结构与TCO谈判执行摘要（基准{ASOF}，CNY口径）", 5)
put_note(ws1, 2, "主口径：未税净成本（CNY/台，一般纳税人13%专票进项可抵扣），同步列示13%含税合同价。所有核心汇总指标均由Excel公式动态联动下游Sheet 2~7。", 5)

ws1.cell(row=4, column=1, value="表1A：全盘核心审计与谈判降本总览（动态联动校验）").font = SECT_FONT
exec_rows = [
    ["规划年度总采购规模", f"='目标价与谈判优先级'!F{r6c_tot}", "台", "BB-1200推车 18,000台 + CS-360安全座椅 15,000台", "附件01/表6C"],
    ["6家供应商报价核验净调整范围", f"=MIN('报价核验与BOM纠偏'!J{r2a_start}:J{r2a_end})", "元/台(最大核减)", "最大核增为 +¥16.00/台（SUP-06漏计外箱包装），最大核减为 -¥12.50/台（SUP-01算术与模具纠偏）", "表2A"],
    ["BB-1200 Should-Cost 标杆未税价", f"='目标价与谈判优先级'!G{r6a_start}", "元/台", "vs 内部标准成本¥450.00/台（含13%税¥505.87）", "表6A/表7A"],
    ["CS-360 Should-Cost 标杆未税价", f"='目标价与谈判优先级'!G{r6a_start+3}", "元/台", "vs 内部标准成本¥600.00/台（含13%税¥651.72）", "表6A/表7B"],
    ["现役份额基准年度总TCO", f"='目标价与谈判优先级'!G{r6c_tot}", "元/年", "BB-1200(SUP-01 75%+SUP-02 25%) + CS-360(SUP-04 80%+SUP-05 20%)", "表6C"],
    ["优化双源切量后年度TCO(未降价)", f"='目标价与谈判优先级'!H{r6c_tot}", "元/年", "仅靠优胜劣汰切量(60/40与55/45)即锁定节支", "表6C"],
    ["仅双源切量立省年度TCO", f"='目标价与谈判优先级'!L{r6c_tot}", "元/年", "无需苛刻压价仅靠配额切换即可落地的保守节省", "表6C"],
    ["切量+达成目标价后年度未税采购额", f"='目标价与谈判优先级'!I{r6c_tot}", "元/年", f"对应13%含税年度合同总额 ¥{opt_target_vat:,.2f}", "表6C"],
    ["切量+达成目标价后年度总TCO", f"='目标价与谈判优先级'!K{r6c_tot}", "元/年", "达成务实目标价且维持最优TCO二供账期与质量", "表6C"],
    ["全口径年度TCO净节省(vs现役份额)", f"='目标价与谈判优先级'!M{r6c_tot}", "元/年", f"相对现役份额总TCO降幅 {sav_vs_cur_target_tco/cur_weighted_tco*100:.2f}%", "表6C"],
    ["质量红线亮灯供应商数(>=2.00%)", f"=COUNTIF('TCO质量与资金成本测算'!I{r5a_start}:I{r5a_end},\"红线亮灯\")", "家", "SUP-03(4.20%/3.50%) 与 SUP-06(2.80%/2.20%) 均暂授0%配额", "表5A"],
    ["P0第一梯队主谈供应商数(>=70分)", f"=COUNTIF('目标价与谈判优先级'!K{r6b_start}:K{r6b_end},\"P0*\")", "家", "SUP-04(92.0分) 与 SUP-01(71.1分)，合占全量可压降池主导", "表6B"],
]
end_1a = put_table(ws1, 5, ["核心指标", "公式计算值", "单位", "业务口径与核心洞察", "勾稽来源"], exec_rows,
                   widths=[32, 18, 16, 56, 14])
for rr in (6, 16, 17):
    ws1.cell(row=rr, column=2).number_format = "#,##0"
for rr in (7, 8, 9, 10, 11, 12, 13, 14, 15):
    ws1.cell(row=rr, column=2).number_format = "#,##0.00"

# 表1B: 6家供应商一站式全景决策总表（全部引用下游Sheet）
r1b_title = end_1a + 2
ws1.cell(row=r1b_title, column=1, value="表1B：6家核心供应商全维度审计与定标全景总表（动态链接下游工作表）").font = SECT_FONT
r1b_hdr = r1b_title + 1
r1b_start = r1b_hdr + 1
rows_1b = []
for idx, s in enumerate(SUP_SUMMARY):
    r2_r = r2a_start + idx
    r3_r = r3a_start + idx
    r5_r = r5a_start + idx
    r6a_r = r6a_start + idx
    r6c_r = r6c_start + idx
    rows_1b.append([
        s["sup_id"], s["sup_name"], s["sku"], s["role"],
        f"='报价核验与BOM纠偏'!F{r2_r}",
        f"='报价核验与BOM纠偏'!J{r2_r}",
        f"='报价核验与BOM纠偏'!I{r2_r}",
        f"='标准成本差异拆解'!F{r3_r}",
        f"='TCO质量与资金成本测算'!M{r5_r}",
        f"='TCO质量与资金成本测算'!P{r5_r}",
        f"='TCO质量与资金成本测算'!Q{r5_r}",
        f"='目标价与谈判优先级'!H{r6a_r}",
        f"='目标价与谈判优先级'!L{r6a_r}",
        s["prio_score"],
        s["prio_tier"],
        f"='目标价与谈判优先级'!E{r6c_r}",
    ])
put_table(ws1, r1b_hdr,
          ["供应商ID", "供应商全称", "SKU", "角色", "声明未税", "核验调整", "核验未税",
           "对标准差异", "质量成本", "资金成本", "单台TCO", "务实目标价", "谈判压降/台",
           "优先级得分", "梯队", "推荐配额"],
          rows_1b,
          fmts={5: "#,##0.00", 6: "+#,##0.00;-#,##0.00;0.00", 7: "#,##0.00", 8: "+#,##0.00;-#,##0.00;0.00",
                9: "#,##0.00", 10: "+#,##0.00;-#,##0.00;0.00", 11: "#,##0.00", 12: "#,##0.00", 13: "#,##0.00",
                14: "0.0", 16: "0%"},
          widths=[10, 28, 9, 14, 11, 10, 11, 11, 10, 10, 11, 12, 12, 11, 20, 10], freeze=False)

wb.save(DEL_PATH)


# ============ 6. 独立落盘回读验证 & 公式语义完整性审计 ============
def verify_from_disk():
    w1 = openpyxl.load_workbook(os.path.join(ATT, "附件01_供应商主档与采购需求清单.xlsx"), data_only=True)
    w2 = openpyxl.load_workbook(os.path.join(ATT, "附件02_供应商报价BOM分解明细.xlsx"), data_only=True)
    w3 = openpyxl.load_workbook(os.path.join(ATT, "附件03_标准BOM与成本结构基准表.xlsx"), data_only=True)
    w4 = openpyxl.load_workbook(os.path.join(ATT, "附件04_质量表现与资金账期台账.xlsx"), data_only=True)
    w5 = openpyxl.load_workbook(os.path.join(ATT, "附件05_成本核价口径与规则标准.xlsx"), data_only=True)
    wd = openpyxl.load_workbook(DEL_PATH, data_only=False)

    # 1. 回读附件02 72行BOM与36行非BOM重算核验值
    bom_disk = list(w2["BOM物料报价明细"].iter_rows(min_row=4, max_row=75, values_only=True))
    nb_disk = list(w2["非BOM费用明细"].iter_rows(min_row=4, max_row=39, values_only=True))
    std_disk = list(w3["标准BOM明细"].iter_rows(min_row=4, max_row=27, values_only=True))
    ql_disk = list(w4["质量检验与售后索赔明细"].iter_rows(min_row=4, max_row=27, values_only=True))
    sup_disk = list(w1["核心供应商主档"].iter_rows(min_row=4, max_row=9, values_only=True))
    assert len(bom_disk) == 72 and len(nb_disk) == 36 and len(std_disk) == 24 and len(ql_disk) == 24 and len(sup_disk) == 6
    assert len(list(w5["核价规则(R-01~R-08)"].iter_rows(min_row=2, values_only=True))) == 8

    # 回读重算 BOM 声明与核验小计
    std_lookup = {(r[0], r[1]): (float(r[4]), float(r[6])) for r in std_disk}
    disk_decl_bom = defaultdict(float)
    disk_aud_bom = defaultdict(float)
    for r in bom_disk:
        sid, sku, mid, q_q, p_q, tax_f, d_amt = r[1], r[2], r[3], float(r[6]), float(r[8]), r[9], float(r[10])
        disk_decl_bom[sid] = sum2([disk_decl_bom[sid], d_amt])
        q_s, p_s = std_lookup[(sku, mid)]
        if q_q == 0 and p_q == 0:
            q_e, p_e = q_s, p_s
        elif tax_f == "含13%税":
            q_e, p_e = q_q, f2(Decimal(str(p_q)) / Decimal("1.13"))
        else:
            q_e, p_e = q_q, p_q
        disk_aud_bom[sid] = sum2([disk_aud_bom[sid], f2(q_e * p_e)])
    for s in SUP_SUMMARY:
        sid = s["sup_id"]
        assert disk_decl_bom[sid] == s["decl_bom"], f"{sid} decl_bom mismatch"
        assert disk_aud_bom[sid] == s["aud_bom"], f"{sid} aud_bom mismatch"

    # 回读重算质量率
    disk_q = defaultdict(lambda: [0, 0, 0])
    for q in ql_disk:
        disk_q[q[1]][0] += int(q[4])
        disk_q[q[1]][1] += int(q[5])
        disk_q[q[1]][2] += int(q[6])
    for sid, qa in QUAL_AGG.items():
        assert d4(disk_q[sid][1] / disk_q[sid][0]) == qa["def_rate"]
        assert d4(disk_q[sid][2] / disk_q[sid][0]) == qa["clm_rate"]

    # 2. 检查交付物 7 个 Sheet 均含真实 Excel 公式且无括号不配对或错误标记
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
                    for err_tok in ("#REF!", "#NAME?", "#VALUE!", "#DIV/0!"):
                        assert err_tok not in val, f"Error token in {sname}: {val}"
        assert fcnt > 0, f"Sheet {sname} has no Excel formulas!"
        formula_counts[sname] = fcnt

    # 3. 校验全部 .xlsx 文件字节大小 >= 3000B
    for p in [os.path.join(ATT, fn) for fn in os.listdir(ATT) if fn.endswith(".xlsx")] + [DEL_PATH]:
        sz = os.path.getsize(p)
        assert sz >= 3000, f"File too small ({sz}B): {p}"

    return formula_counts


FORMULA_COUNTS = verify_from_disk()


# ============ 7. 写入 stats.json ============
stats = {
    "scenario": {
        "brand": "棉朵BloomBaby",
        "legal_entity": "棉朵（上海）母婴科技有限公司",
        "asof": ASOF,
        "currency": "CNY",
        "vat_rate": float(VAT_RATE),
        "wacc_annual": float(WACC_ANNUAL),
        "base_pay_days": BASE_PAY_DAYS,
        "skus": SKU_DEMANDS,
        "total_annual_units": sum(x["annual_vol"] for x in SKU_DEMANDS),
        "bom_rows": len(BOM_AUDITED),
        "nonbom_rows": len(NONBOM_AUDITED),
        "quality_log_rows": len(QUALITY_LOGS),
    },
    "should_cost": SHOULD_COST,
    "suppliers": SUP_SUMMARY,
    "rank_inversions": {
        "BB-1200": {
            "decl_order": [s["sup_id"] for s in sorted([x for x in SUP_SUMMARY if x["sku"] == "BB-1200"], key=lambda x: x["decl_total"])],
            "aud_order": [s["sup_id"] for s in sorted([x for x in SUP_SUMMARY if x["sku"] == "BB-1200"], key=lambda x: x["aud_total"])],
            "tco_order": [s["sup_id"] for s in sorted([x for x in SUP_SUMMARY if x["sku"] == "BB-1200"], key=lambda x: x["tco_unit"])],
        },
        "CS-360": {
            "decl_order": [s["sup_id"] for s in sorted([x for x in SUP_SUMMARY if x["sku"] == "CS-360"], key=lambda x: x["decl_total"])],
            "aud_order": [s["sup_id"] for s in sorted([x for x in SUP_SUMMARY if x["sku"] == "CS-360"], key=lambda x: x["aud_total"])],
            "tco_order": [s["sup_id"] for s in sorted([x for x in SUP_SUMMARY if x["sku"] == "CS-360"], key=lambda x: x["tco_unit"])],
        },
    },
    "priority_ranking": [
        {"rank": i + 1, "sup_id": s["sup_id"], "sup_name": s["sup_name"], "sku": s["sku"],
         "prio_score": s["prio_score"], "prio_tier": s["prio_tier"],
         "s1": s["prio_s1"], "s2": s["prio_s2"], "s3": s["prio_s3"], "s4": s["prio_s4"],
         "neg_sav_u": s["neg_sav_u"], "neg_sav_ann": s["neg_sav_ann"]}
        for i, s in enumerate(sorted(SUP_SUMMARY, key=lambda x: (-x["prio_score"], x["sup_id"])))
    ],
    "annual_portfolio": {
        "incumbent_100_decl_ex": base_incumbent_decl_ex,
        "incumbent_100_aud_ex": base_incumbent_aud_ex,
        "incumbent_100_tco": base_incumbent_tco,
        "cur_weighted_decl_ex": cur_weighted_decl_ex,
        "cur_weighted_aud_ex": cur_weighted_aud_ex,
        "cur_weighted_tco": cur_weighted_tco,
        "opt_shift_aud_ex": opt_shift_aud_ex,
        "opt_shift_tco": opt_shift_tco,
        "opt_target_ex": opt_target_ex,
        "opt_target_vat": opt_target_vat,
        "opt_target_tco": opt_target_tco,
        "sav_vs_cur_shift_tco": sav_vs_cur_shift_tco,
        "sav_vs_cur_target_tco": sav_vs_cur_target_tco,
        "sav_vs_inc_target_tco": sav_vs_inc_target_tco,
        "sav_vs_cur_target_ex": sav_vs_cur_target_ex,
        "sav_vs_cur_decl_full": sav_vs_cur_decl_full,
        "sav_pct_vs_cur_tco": d4(sav_vs_cur_target_tco / cur_weighted_tco),
    },
    "formula_counts_by_sheet": FORMULA_COUNTS,
    "deliverable_file": DEL_FILENAME,
}

with open(os.path.join(TMP, "stats.json"), "w", encoding="utf-8") as f:
    json.dump(stats, f, ensure_ascii=False, indent=1)

print("Attachments:", sorted(os.listdir(ATT)))
print("Deliverables:", sorted(os.listdir(DEL)))
print("Formula counts:", FORMULA_COUNTS)
for s in SUP_SUMMARY:
    print(f"  {s['sup_id']} ({s['sku']}): decl={s['decl_total']:.2f}, adj={s['audit_adj']:+.2f}, aud={s['aud_total']:.2f} (vat={s['aud_vat']:.2f}), "
          f"var={s['total_var']:+.2f} (MPV={s['mpv']:+.2f}, MUV={s['muv']:+.2f}), "
          f"qual={s['quality_cost']:.2f}, cap={s['capital_cost']:+.2f}, TCO={s['tco_unit']:.2f} (#{s['rank_tco']}), "
          f"tgt={s['tgt_ex_vat']:.2f} (vat={s['tgt_in_vat']:.2f}), sav/u={s['neg_sav_u']:.2f}, prio={s['prio_score']} {s['prio_tier']}")
print("Should-Cost:", SHOULD_COST)
print("Annual Portfolio:", stats["annual_portfolio"])
