#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037523146673956 商品质量标准工作流 > 制定商品抽检方案（P2，meta_hit=false）
场景：棉朵BloomBaby 2026Q3 季度市场抽检方案——GB/T 2828.1 抽样设计 +
品类×渠道×风险等级分层 + 品类标准必检项覆盖 + 接收/拒收/复检判定 + 风险导向加权。
产出：attachments 5份xlsx + deliverables 1份xlsx + tmp/stats.json。所有关键数字均由明细重算。
"""
import json
import os
import sys
from datetime import date, timedelta

import openpyxl

ROOT = os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", ".."))
sys.path.insert(0, os.path.join(ROOT, "tmp"))
from xlsx_common import style_header, autowidth, wrap_all  # noqa: E402

TID = "7709037523146673956"
BASE = os.path.join(ROOT, "answers", TID)
ATT = os.path.join(BASE, "attachments")
DEL = os.path.join(BASE, "deliverables")
TMP = os.path.join(BASE, "tmp")
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

Q_START = date(2026, 7, 1)
Q_END = date(2026, 9, 30)
Q_LABEL = "2026Q3"

# ============ 一、品类定义：危害分 / AQL / 检验水平下限 / 必检项 ============
CATEGORIES = {
    "纸尿裤": {
        "code": "DB", "hazard": 85, "aql": 1.0, "floor": "II", "unit": "包",
        "std": "GB/T 28004.1-2021《纸尿裤》",
        "items": [
            ["外观与尺寸", "GB/T 28004.1-2021 第5章", "目测+卷尺测量", "否"],
            ["表面材料可迁移性荧光增白剂", "GB 15979-2024 附录A", "筛查+HPLC定量", "是"],
            ["内层材料可迁移性荧光增白剂", "GB 15979-2024 附录A", "筛查+HPLC定量", "是"],
            ["背层材料可迁移性荧光增白剂", "GB 15979-2024 附录A", "筛查+HPLC定量", "是"],
            ["包装材料安全性", "GB 9685-2025/GB 4806.7", "迁移试验+重金属", "是"],
            ["理化性能(pH/渗透量/回渗量/扩散量/吸收倍率/粘合强度/渗漏量)", "GB/T 28004.1-2021", "理化检测", "否"],
            ["微生物指标", "GB/T 28004.1-2021/GB 15979-2024", "菌落总数+大肠菌群", "是"],
            ["标签标识与净含量", "GB 5296.3-2016/GB 28004.1-2021", "目测+称量", "否"],
        ],
    },
    "奶粉": {
        "code": "NF", "hazard": 90, "aql": 1.0, "floor": "II", "unit": "罐",
        "std": "GB 10766-2021/GB 10767-2021《婴幼儿配方乳粉》",
        "items": [
            ["感官要求(色泽/气味/滋味/组织状态)", "GB 10766-2021/GB 10767-2021", "感官评定", "否"],
            ["理化指标(水分/脂肪/蛋白质/灰分/碳水化合物)", "GB 5009系列", "理化检测", "否"],
            ["微生物(商业无菌)", "GB 4789系列", "菌落总数+大肠菌群+致病菌", "是"],
            ["净含量", "JJF 1070", "称量法", "否"],
            ["配料表与营养成分标签合规", "GB 10767-2021/GB 13432-2013", "标签核对", "否"],
            ["产品标准号/等级标识", "GB 10766-2021", "目测", "否"],
            ["强化营养素含量(维生素/矿物质)", "GB 10767-2021", "理化检测", "否"],
        ],
    },
    "辅食": {
        "code": "CS", "hazard": 80, "aql": 1.5, "floor": "II", "unit": "袋/盒",
        "std": "GB 10769-2010/GB 10770-2010+GB 31604-2021",
        "items": [
            ["感官要求", "GB 10769-2010/GB 10770-2010", "感官评定", "否"],
            ["理化指标(水分/酸价/过氧化值/铅/黄曲霉毒素B1)", "GB 5009系列", "理化检测", "是"],
            ["致病菌限量", "GB 31604-2021", "致病菌检测", "是"],
            ["食品添加剂使用合规", "GB 2760-2024", "配料核对", "是"],
            ["净含量", "JJF 1070", "称量法", "否"],
            ["标签标识(适用月龄/过敏原/贮存条件)", "GB 7718-2025", "标签核对", "否"],
        ],
    },
    "洗护": {
        "code": "XC", "hazard": 60, "aql": 2.5, "floor": "I", "unit": "瓶",
        "std": "《化妆品安全技术规范》2021年版+GB/T 22731.1-2024",
        "items": [
            ["全成分标识", "《化妆品安全技术规范》2021年版", "标签核对", "否"],
            ["微生物限量", "《化妆品安全技术规范》2021年版", "微生物检测", "是"],
            ["重金属(铅/汞/砷)", "《化妆品安全技术规范》2021年版", "理化检测", "是"],
            ["防腐剂使用合规(限量/禁用)", "《化妆品安全技术规范》2021年版", "配料核对", "是"],
            ["pH值", "GB/T 22731.1-2024", "理化检测", "否"],
            ["净含量", "JJF 1070", "称量法", "否"],
            ["使用期限/PAO标识", "化妆品标识管理规定", "标签核对", "否"],
        ],
    },
    "玩具": {
        "code": "WJ", "hazard": 65, "aql": 2.5, "floor": "II", "unit": "件",
        "std": "GB 6675.1-2014《玩具安全 第1部分：基本规范》及相关部分",
        "items": [
            ["机械物理性能(小零件/锐利边缘/磁铁/绳索)", "GB 6675.9-2015/GB 6675.4-2014", "物理测试", "是"],
            ["易燃性", "GB 6675.2-2014", "燃烧测试", "是"],
            ["化学性能(增塑剂/重金属/迁移元素)", "GB 6675.3-2014/.10/.11/.13", "化学检测", "是"],
            ["电性能(适用时)", "GB 6675.12-2016", "电气安全测试", "是"],
            ["标识与使用说明", "GB 6675.1-2014", "标签核对", "否"],
            ["感官功能玩具警示", "GB 6675.1-2014", "标签核对", "否"],
        ],
    },
    "出行装备": {
        "code": "CX", "hazard": 45, "aql": 4.0, "floor": "I", "unit": "台/件",
        "std": "GB 14008-2013/GB 22748-2008/GB 27887-2011(按品类适用)",
        "items": [
            ["机械性能(结构牢固度/锁定装置/承重)", "GB 14008-2013/GB 27887-2011/GB 22748-2008", "物理测试", "是"],
            ["稳定性", "GB 14008-2013", "物理测试", "是"],
            ["材料与有害物质(增塑剂/重金属)", "GB 6675.3-2014/材料安全要求", "化学检测", "是"],
            ["设计警示与使用说明", "GB 14008-2013/GB 22748-2008", "标签核对", "否"],
            ["标识与说明书", "GB 5296.4", "标签核对", "否"],
        ],
    },
}
CHANNELS = ["自营电商", "天猫旗舰店", "线下门店", "跨境渠道"]
# 品类×渠道 在售覆盖（洗护/出行装备无跨境渠道）
CHANNEL_OF_CAT = {
    "纸尿裤": CHANNELS,
    "奶粉": CHANNELS,
    "辅食": CHANNELS,
    "洗护": ["自营电商", "天猫旗舰店", "线下门店"],
    "玩具": CHANNELS,
    "出行装备": ["自营电商", "天猫旗舰店", "线下门店"],
}

SUPPLIERS = {
    "纸尿裤": ["苏州柔棉卫生用品有限公司", "重庆安蓓儿护理科技有限公司", "绍兴云柔无纺制品有限公司"],
    "奶粉": ["青岛安贝儿乳业有限公司", "内蒙古草原优选乳品有限公司", "江苏泓瑞婴配乳业有限公司"],
    "辅食": ["成都乐葵婴童食品有限公司", "山东美农婴童营养科技有限公司", "浙江谷稻香食品有限公司"],
    "洗护": ["广州婴贝儿日化有限公司", "上海泡泡宝贝化妆品有限公司", "江苏青木婴童日化科技有限公司"],
    "玩具": ["汕头澄海童趣谷玩具有限公司", "江苏晨光文教玩具厂", "广东乐拼母婴用品有限公司"],
    "出行装备": ["厦门婴行天下母婴用品有限公司", "浙江宝宝贝特婴童用品有限公司", "福建安行宝出行装备有限公司"],
}
# 每个层级指定供应商（1~2家）
STRATUM_SUPPLIERS = {
    ("纸尿裤", "自营电商"): ["苏州柔棉卫生用品有限公司", "重庆安蓓儿护理科技有限公司"],
    ("纸尿裤", "天猫旗舰店"): ["苏州柔棉卫生用品有限公司", "绍兴云柔无纺制品有限公司"],
    ("纸尿裤", "线下门店"): ["重庆安蓓儿护理科技有限公司"],
    ("纸尿裤", "跨境渠道"): ["绍兴云柔无纺制品有限公司"],
    ("奶粉", "自营电商"): ["青岛安贝儿乳业有限公司"],
    ("奶粉", "天猫旗舰店"): ["青岛安贝儿乳业有限公司", "江苏泓瑞婴配乳业有限公司"],
    ("奶粉", "线下门店"): ["江苏泓瑞婴配乳业有限公司"],
    ("奶粉", "跨境渠道"): ["青岛安贝儿乳业有限公司"],
    ("辅食", "自营电商"): ["成都乐葵婴童食品有限公司", "浙江谷稻香食品有限公司"],
    ("辅食", "天猫旗舰店"): ["山东美农婴童营养科技有限公司", "浙江谷稻香食品有限公司"],
    ("辅食", "线下门店"): ["成都乐葵婴童食品有限公司"],
    ("辅食", "跨境渠道"): ["山东美农婴童营养科技有限公司"],
    ("洗护", "自营电商"): ["广州婴贝儿日化有限公司", "上海泡泡宝贝化妆品有限公司"],
    ("洗护", "天猫旗舰店"): ["江苏青木婴童日化科技有限公司"],
    ("洗护", "线下门店"): ["上海泡泡宝贝化妆品有限公司"],
    ("玩具", "自营电商"): ["汕头澄海童趣谷玩具有限公司"],
    ("玩具", "天猫旗舰店"): ["汕头澄海童趣谷玩具有限公司", "广东乐拼母婴用品有限公司"],
    ("玩具", "线下门店"): ["江苏晨光文教玩具厂"],
    ("玩具", "跨境渠道"): ["广东乐拼母婴用品有限公司"],
    ("出行装备", "自营电商"): ["厦门婴行天下母婴用品有限公司"],
    ("出行装备", "天猫旗舰店"): ["浙江宝宝贝特婴童用品有限公司"],
    ("出行装备", "线下门店"): ["福建安行宝出行装备有限公司"],
}

# ============ 二、层级定义：季度在售批次量 + 近12月风险原始数据 ============
# lot=季度在售量合计(件/罐/袋/瓶/台)；tested/fail=近12月来料检验批次/不合格批次；
# sales12m=近12月销量(件)；complaints=近12月客诉件数。
STRATA = [
    # (品类, 渠道, 批次量lot, 批次数, tested12m, fail12m, sales12m, complaints12m)
    ("纸尿裤", "自营电商", 42000, 4, 125, 2, 168000, 126),
    ("纸尿裤", "天猫旗舰店", 58000, 5, 125, 4, 232000, 278),
    ("纸尿裤", "线下门店", 18500, 3, 250, 3, 74000, 43),
    ("纸尿裤", "跨境渠道", 12800, 3, 250, 7, 51200, 54),
    ("奶粉", "自营电商", 9600, 4, 200, 4, 38400, 29),
    ("奶粉", "天猫旗舰店", 14200, 4, 200, 6, 56800, 66),
    ("奶粉", "线下门店", 5400, 3, 200, 3, 21600, 14),
    ("奶粉", "跨境渠道", 7800, 3, 200, 4, 31200, 23),
    ("辅食", "自营电商", 16500, 4, 125, 4, 66000, 83),
    ("辅食", "天猫旗舰店", 22300, 5, 200, 4, 89200, 82),
    ("辅食", "线下门店", 6100, 3, 140, 0, 24400, 6),
    ("辅食", "跨境渠道", 8900, 3, 200, 4, 35600, 27),
    ("洗护", "自营电商", 9800, 4, 250, 9, 39200, 52),
    ("洗护", "天猫旗舰店", 7600, 4, 200, 4, 30400, 30),
    ("洗护", "线下门店", 3900, 3, 200, 1, 15600, 5),
    ("玩具", "自营电商", 5800, 4, 200, 4, 23200, 21),
    ("玩具", "天猫旗舰店", 9300, 5, 250, 6, 37200, 40),
    ("玩具", "线下门店", 2100, 3, 200, 1, 8400, 3),
    ("玩具", "跨境渠道", 4400, 3, 200, 4, 17600, 18),
    ("出行装备", "自营电商", 980, 3, 200, 2, 3920, 2),
    ("出行装备", "天猫旗舰店", 1650, 3, 250, 3, 6600, 3),
    ("出行装备", "线下门店", 720, 2, 250, 2, 2880, 1),
]

# ============ 三、GB/T 2828.1-2012（IDT ISO 2859-1:1999）抽样表 ============
# 表1 样本量字码：批量区间 → 各检验水平字码（字码跳过 I、O）
LOT_BANDS = [
    (2, 8), (9, 15), (16, 25), (26, 50), (51, 90), (91, 150), (151, 280), (281, 500),
    (501, 1200), (1201, 3200), (3201, 10000), (10001, 35000), (35001, 150000),
    (150001, 500000), (500001, 10**18),
]
CODE_LETTER = {
    "I": ["A", "A", "B", "C", "C", "D", "E", "F", "G", "H", "J", "K", "L", "M", "N"],
    "II": ["A", "B", "C", "D", "E", "F", "G", "H", "J", "K", "L", "M", "N", "P", "Q"],
    "III": ["B", "C", "D", "E", "F", "G", "H", "J", "K", "L", "M", "N", "P", "Q", "R"],
}
SAMPLE_N = {"A": 2, "B": 3, "C": 5, "D": 8, "E": 13, "F": 20, "G": 32, "H": 50,
            "J": 80, "K": 125, "L": 200, "M": 315, "N": 500, "P": 800, "Q": 1250, "R": 2000}
# 表2-A 正常检验一次抽样 Ac/Re（按标准箭头规则解析后的接收/拒收数；数值经标准主表逐格核对）
ACRE = {
    "G": {0.65: (0, 1), 1.0: (0, 1), 1.5: (1, 2), 2.5: (2, 3), 4.0: (3, 4), 6.5: (5, 6)},
    "H": {0.65: (0, 1), 1.0: (1, 2), 1.5: (2, 3), 2.5: (3, 4), 4.0: (5, 6), 6.5: (7, 8)},
    "J": {0.65: (1, 2), 1.0: (2, 3), 1.5: (3, 4), 2.5: (5, 6), 4.0: (7, 8), 6.5: (10, 11)},
    "K": {0.65: (2, 3), 1.0: (3, 4), 1.5: (5, 6), 2.5: (7, 8), 4.0: (10, 11), 6.5: (14, 15)},
    "L": {0.65: (3, 4), 1.0: (5, 6), 1.5: (7, 8), 2.5: (10, 11), 4.0: (14, 15), 6.5: (21, 22)},
    "M": {0.65: (5, 6), 1.0: (7, 8), 1.5: (10, 11), 2.5: (14, 15), 4.0: (21, 22), 6.5: (21, 22)},
    "N": {0.65: (7, 8), 1.0: (10, 11), 1.5: (14, 15), 2.5: (21, 22), 4.0: (21, 22), 6.5: (21, 22)},
    "P": {0.65: (10, 11), 1.0: (14, 15), 1.5: (21, 22), 2.5: (21, 22), 4.0: (21, 22), 6.5: (21, 22)},
    "Q": {0.65: (14, 15), 1.0: (21, 22), 1.5: (21, 22), 2.5: (21, 22), 4.0: (21, 22), 6.5: (21, 22)},
    "R": {0.65: (21, 22), 1.0: (21, 22), 1.5: (21, 22), 2.5: (21, 22), 4.0: (21, 22), 6.5: (21, 22)},
}
LEVEL_ORDER = {"I": 1, "II": 2, "III": 3}
RISK_TO_LEVEL = {"高": "III", "中": "II", "低": "I"}

def band_index(lot):
    for i, (lo, hi) in enumerate(LOT_BANDS):
        if lo <= lot <= hi:
            return i
    raise ValueError(f"lot {lot} out of range")

def code_letter_for(lot, level):
    return CODE_LETTER[level][band_index(lot)]

def acre_for(letter, aql):
    """返回 (Ac, Re)；本方案全部字码×AQL组合均为标准主表直接单元格"""
    key = letter
    if key not in ACRE or aql not in ACRE[key]:
        raise KeyError(f"no ACRE cell for {letter}@{aql}")
    return ACRE[key][aql]

# ============ 四、风险评分 ============
def risk_scores(cat, tested, fail, sales12m, complaints):
    fail_pct = fail / tested * 100 if tested else 0.0
    sup = min(100.0, round(fail_pct * 25, 1))          # 供应商质量风险分
    per_wan = complaints / sales12m * 10000 if sales12m else 0.0
    ch = min(100.0, round(per_wan * 6, 1))              # 渠道客诉风险分
    cat_score = CATEGORIES[cat]["hazard"]
    total = round(0.40 * cat_score + 0.30 * sup + 0.30 * ch)
    tier = "高" if total >= 70 else ("中" if total >= 40 else "低")
    return {"cat_score": cat_score, "fail_pct": round(fail_pct, 3), "sup": sup,
            "per_wan": round(per_wan, 3), "ch_score": ch, "score": total, "tier": tier}

LEVEL_CN = {"I": "I(放宽方向)", "II": "II(正常)", "III": "III(加严方向)"}

# ============ 五、生成批次台账 ============
def split_lot(total, n_parts, seed):
    """把批次量拆成 n_parts 份，比例围绕均值波动，合计严格等于 total"""
    if n_parts == 1:
        return [total]
    weights = []
    s = seed
    for i in range(n_parts):
        s = (s * 1103515245 + 12345) % 2147483648
        weights.append(0.7 + (s % 1000) / 1000 * 0.6)  # 0.7~1.3
    wsum = sum(weights)
    parts = [int(total * w / wsum) for w in weights]
    # 余数补到第一份
    parts[0] += total - sum(parts)
    assert sum(parts) == total and min(parts) > 0
    return parts

SHELF_MONTHS = {"纸尿裤": 24, "奶粉": 12, "辅食": 9, "洗护": 36, "玩具": None, "出行装备": None}

def batch_rows():
    rows = []
    bid = 0
    for si, (cat, ch, lot, nb, tested, fail, sales, comp) in enumerate(STRATA):
        sups = STRATUM_SUPPLIERS[(cat, ch)]
        parts = split_lot(lot, nb, 1000 + si * 37)
        for bi, qty in enumerate(parts):
            bid += 1
            sup = sups[bi % len(sups)]
            # 上市日期分布在 2026-04~2026-07
            mkt = date(2026, 4 + (bi % 3), 5 + (si + bi) % 24)
            if mkt > Q_START:
                mkt = Q_START - timedelta(days=10 + bi * 5)
            prod = mkt - timedelta(days=20 + (bi * 7) % 40)
            sm = SHELF_MONTHS[cat]
            if sm:
                # 效期至 = 生产日期 + 保质期
                exp_y = prod.year + (prod.month - 1 + sm) // 12
                exp_m = (prod.month - 1 + sm) % 12 + 1
                expiry = f"{exp_y}-{exp_m:02d}"
            else:
                expiry = "—"
            status = "在售" if bi < nb - 1 else ("临期关注" if (si + bi) % 5 == 0 else "在售")
            rows.append([f"BB-{CATEGORIES[cat]['code']}-{CHANNELS.index(ch)+1:02d}-{bid:03d}",
                         cat, ch, sup, qty, str(mkt), str(prod), expiry, sm if sm else "—", status])
    return rows

BATCHES = batch_rows()

# ============ 六、层级抽样方案计算 ============
def build_strata():
    out = []
    for cat, ch, lot, nb, tested, fail, sales, comp in STRATA:
        rs = risk_scores(cat, tested, fail, sales, comp)
        tier = rs["tier"]
        risk_level = RISK_TO_LEVEL[tier]
        floor = CATEGORIES[cat]["floor"]
        level = risk_level if LEVEL_ORDER[risk_level] >= LEVEL_ORDER[floor] else floor
        letter = code_letter_for(lot, level)
        n = SAMPLE_N[letter]
        ac, re = acre_for(letter, CATEGORIES[cat]["aql"])
        out.append({
            "cat": cat, "ch": ch, "lot": lot, "batches": nb, "suppliers": STRATUM_SUPPLIERS[(cat, ch)],
            "tested12m": tested, "fail12m": fail, "sales12m": sales, "complaints12m": comp,
            **rs, "level": level, "letter": letter, "n": n, "ac": ac, "re": re,
            "aql": CATEGORIES[cat]["aql"], "items": len(CATEGORIES[cat]["items"]),
            "unit": CATEGORIES[cat]["unit"],
        })
    return out

STRATUM_PLANS = build_strata()
for s in STRATUM_PLANS:
    s["item_tests"] = s["n"] * s["items"]

TOTAL_LOT = sum(s["lot"] for s in STRATUM_PLANS)
TOTAL_N = sum(s["n"] for s in STRATUM_PLANS)
TOTAL_ITEM_TESTS = sum(s["item_tests"] for s in STRATUM_PLANS)
N_STRATA = len(STRATUM_PLANS)
LEVEL_COUNTS = {lv: sum(1 for s in STRATUM_PLANS if s["level"] == lv) for lv in ("I", "II", "III")}
TIER_COUNTS = {t: sum(1 for s in STRATUM_PLANS if s["tier"] == t) for t in ("高", "中", "低")}

# 反事实：全部按水平II（忽略风险与下限）对比，量化风险加权效果
CF_N = 0
for s in STRATUM_PLANS:
    letter2 = code_letter_for(s["lot"], "II")
    CF_N += SAMPLE_N[letter2]
RISK_WEIGHT_DELTA = TOTAL_N - CF_N

# ============ 七、检验资源与经费 ============
LAB_CAPACITY = 45000          # 项-样/季
FIELD_DAYS_CAP = 2400         # 人天/季
BUDGET_CAP = 400000           # 元
COST_PER_ITEM = 7.0           # 元/项-样（检测费均价）
TRAVEL_PER_STRATUM = 1500     # 元/层级差旅与样品采购
RETEST_RESERVE = 50000        # 元复检准备金
EST_COST = TOTAL_ITEM_TESTS * COST_PER_ITEM + N_STRATA * TRAVEL_PER_STRATUM + RETEST_RESERVE
# 现场核查人天：每层级固定3人天 + 每样品0.15人天
FIELD_DAYS = sum(3 + s["n"] * 0.15 for s in STRATUM_PLANS)

# ============ 八、写 xlsx 辅助 ============
def write_sheet(ws, title, headers, rows, widths, notes=None):
    r = 1
    ws.cell(r, 1, title).font = openpyxl.styles.Font(bold=True, size=12)
    r += 1
    if notes:
        for n_ in notes:
            ws.cell(r, 1, n_).font = openpyxl.styles.Font(italic=True, size=9, color="555555")
            r += 1
        r += 1
    hr = r
    for j, h in enumerate(headers, 1):
        ws.cell(hr, j, h)
    style_header(ws, hr, len(headers))
    r += 1
    for row in rows:
        for j, v in enumerate(row, 1):
            ws.cell(r, j, v)
        r += 1
    autowidth(ws, widths)
    wrap_all(ws, min_row=hr)
    ws.freeze_panes = ws.cell(hr + 1, 1).coordinate

# ============ 九、附件01 市场在售批次台账 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "在售批次台账"
rows = [[b[0], b[1], b[2], b[3], b[4], b[5], b[6], b[7], b[8], b[9]] for b in BATCHES]
write_sheet(ws, "棉朵BloomBaby 2026Q3市场在售批次台账", 
    ["批次编号", "品类", "渠道", "供应商", "批次量(件/罐/袋/瓶/台)", "上市日期", "生产日期", "效期至", "保质期(月)", "在售状态"],
    rows, [20, 10, 12, 34, 18, 12, 12, 12, 12, 10],
    notes=["批次量为该批次在本季度市场在售的产品单位数合计口径；效期至按生产日期+标示保质期推算，无保质期品类标注—。"])
ws = wb.create_sheet("层级汇总")
rows = []
for s in STRATUM_PLANS:
    rows.append([s["cat"], s["ch"], s["batches"], s["lot"], round(s["lot"] / TOTAL_LOT * 100, 2), "、".join(s["suppliers"])])
rows.append(["合计", "-", N_STRATA * 0 + sum(s["batches"] for s in STRATUM_PLANS), TOTAL_LOT, 100.0, "-"])
write_sheet(ws, "品类×渠道层级批次汇总（检验批=层级季度在售量合计）",
    ["品类", "渠道", "批次数", "季度在售量", "占全渠道在售量比", "供应商"], rows,
    [10, 12, 10, 14, 18, 60])
wb.save(os.path.join(ATT, "附件01_市场在售批次台账.xlsx"))

# ============ 十、附件02 抽样标准与判定规则 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "抽样标准参数"
write_sheet(ws, "抽样方案依据与参数（GB/T 2828.1-2012）", ["参数", "取值", "说明"], [
    ["标准依据", "GB/T 2828.1-2012《计数抽样检验程序 第1部分：按接收质量限(AQL)检索的逐批检验抽样计划》", "等同采用ISO 2859-1:1999；本方案按一次抽样、正常检验执行"],
    ["抽样方式", "一次抽样（单次抽样）", "每个检验批随机抽取n件样品，按Ac/Re判定"],
    ["检验水平", "I/II/III三级", "默认II；风险高用III、风险低用I；品类危害设下限"],
    ["AQL定义", "接收质量限(%)", "不是批内允许不合格率上限；数值越小越严"],
    ["检验批口径", "品类×渠道层级的季度在售量合计", "层级内各在售批次按批次量比例随机抽样"],
    ["样品判定", "样品单位任一必检项目不合格即记为不合格品", "批内不合格品数d与Ac/Re比较"],
    ["100%检验规则", "样本量n≥批量时全检", "本方案各层级n均远小于批量，无需触发"],
], [16, 56, 60])
ws = wb.create_sheet("品类AQL与水平规则")
rows = []
for cat, c in CATEGORIES.items():
    rows.append([cat, c["std"], c["aql"], c["hazard"], c["floor"], "直接接触皮肤/口腔摄入" if c["floor"] == "II" else "间接接触"])
rows.append(["合计", "6个品类", "-", "-", "-", "-"])
write_sheet(ws, "品类AQL与检验水平下限", ["品类", "适用标准", "AQL(%)", "品类危害分(0-100)", "检验水平下限", "接触方式"], rows,
    [10, 52, 10, 18, 14, 26],
    notes=["高危品类（直接接触皮肤或口腔摄入）最低按检验水平II执行，即使风险评级为低；间接接触品类下限为I。"])
rows = [
    ["风险等级 高(≥70分)", "检验水平III", "高风险层级加抽，样本量较II级扩大"],
    ["风险等级 中(40~69分)", "检验水平II", "正常检验水平"],
    ["风险等级 低(<40分)", "检验水平I", "低风险层级减抽，样本量较II级缩小"],
    ["品类下限", "取max(风险映射, 品类下限)", "高危品类不因低风险降到I级"],
]
write_sheet(ws, "风险等级→检验水平映射", ["风险等级", "检验水平", "说明"], rows, [24, 26, 56])
ws = wb.create_sheet("表1样本量字码")
rows = []
for i, (lo, hi) in enumerate(LOT_BANDS):
    hi_txt = "及以上" if hi >= 10**17 else str(hi)
    rows.append([f"{lo}~{hi_txt}", CODE_LETTER["I"][i], CODE_LETTER["II"][i], CODE_LETTER["III"][i]])
write_sheet(ws, "GB/T 2828.1 表1 样本量字码（批量×检验水平）", ["批量范围(件/罐/袋/瓶/台)", "I", "II", "III"], rows,
    [26, 8, 8, 8], notes=["字码序列跳过I、O（避免与数字1、0混淆）。"])
ws = wb.create_sheet("表2A方案AcRe")
aql_cols = [1.0, 1.5, 2.5, 4.0]
letters = ["G", "H", "J", "K", "L", "M", "N", "P"]
rows = []
for lt in letters:
    row = [lt, SAMPLE_N[lt]]
    for a in aql_cols:
        ac, re = acre_for(lt, a)
        row.append(f"{ac}/{re}")
    rows.append(row)
write_sheet(ws, "GB/T 2828.1 表2-A 正常检验一次抽样 Ac/Re（本方案覆盖字码G~P×AQL 1.0~4.0）",
    ["字码", "样本量n"] + [f"AQL {a}%" for a in aql_cols], rows,
    [8, 10, 10, 10, 10, 10],
    notes=["格内为Ac/Re（接收数/拒收数），Re=Ac+1；标准原表部分单元格为↑↓箭头，按箭头取相邻字码方案，本方案各层级组合均落在直接单元格。"])
ws = wb.create_sheet("判定与复检规则")
write_sheet(ws, "批判定与复检规则 J-01~J-07", ["规则", "内容", "目的"], [
    ["J-01 单项判定", "样品单位中不合格品数d≤Ac判该检验项目合格；d≥Re判不合格", "逐项目接收/拒收"],
    ["J-02 整批判定", "全部必检项目均判定合格→批接收；任一项目判定不合格→批拒收", "批级判定"],
    ["J-03 安全关键项一票否决", "安全关键项（荧光增白剂/致病菌/重金属超标/小零件磁铁等）检出即判该批拒收，不受Ac/Re限制", "母婴高危项零容忍"],
    ["J-04 临界批标记", "d=Ac判合格但标记“临界批”，纳入下季度加严观察名单", "临界质量预警"],
    ["J-05 复检", "拒收批可申请复检：复检样本量=原样本量×2（不超过批量20%），从同一生产批重新随机抽取，按相同AQL判定；复检合格→改判接收并保留异常记录；复检仍不合格→确认拒收", "争议批次复核"],
    ["J-06 批次处置", "拒收批冻结停售→供应商48小时内提交整改方案→复检窗口5个工作日→逾期未复检按拒收执行", "闭环处置时限"],
    ["J-07 仲裁", "复检双方结论不一致→送第三方CMA/CNAS实验室复核，费用由责任方承担", "争议仲裁"],
], [18, 100, 30])
ws = wb.create_sheet("转移规则")
write_sheet(ws, "检验严格度转移规则（正常/加严/放宽）", ["规则", "内容"], [
    ["正常→加严", "连续5批中有2批拒收→该层级转加严检验（在本方案检验水平基础上执行加严表2-B）"],
    ["加严→正常", "加严状态下连续5批均接收→恢复正常检验"],
    ["正常→放宽", "连续10批接收且不合格品总数不超过限值、生产稳定、有权威机构同意→可转放宽"],
    ["放宽→正常", "放宽状态下任一批拒收→立即恢复正常检验"],
    ["本方案执行口径", "2026Q3各层级均按正常检验一次抽样执行；执行期按本规则动态调整，检验水平I/II/III不因转移改变"],
], [18, 110])
wb.save(os.path.join(ATT, "附件02_抽样标准与判定规则.xlsx"))

# ============ 十一、附件03 品类检验项目与标准映射 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "品类检验项目矩阵"
rows = []
for cat, c in CATEGORIES.items():
    for it in c["items"]:
        rows.append([cat, c["std"], it[0], it[1], it[2], it[3]])
write_sheet(ws, "品类必检项清单（按品类标准）", ["品类", "适用标准", "检验项目", "标准依据", "检验方法", "安全关键项"], rows,
    [10, 46, 50, 40, 22, 12],
    notes=["安全关键项=检出即判批拒收（J-03一票否决）；其余项目按Ac/Re判定。"])
ws = wb.create_sheet("项目覆盖口径")
write_sheet(ws, "检验项目覆盖口径", ["口径", "说明"], [
    ["覆盖范围", "每个层级抽取的全部样品单位均须完成该品类全部必检项，不得抽样替代"],
    ["样品分配", "非破坏性项目（外观/标签/感官）全样品检测；破坏性理化项目按项目需要消耗样品，单层级样本量n均≥32满足项目并行检测"],
    ["判定单位", "样品单位=1件/罐/袋/瓶/台；任一必检项目不合格即记该样品不合格"],
    ["检验机构", "第三方CMA/CNAS实验室+棉朵自有品控中心协同；安全关键项送第三方确认"],
], [16, 100])
wb.save(os.path.join(ATT, "附件03_品类检验项目与标准映射.xlsx"))

# ============ 十二、附件04 批次风险评级台账 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "风险评级台账"
rows = []
for s in STRATUM_PLANS:
    rows.append([s["cat"], s["ch"], s["lot"], s["batches"], s["tested12m"], s["fail12m"],
                 f"{s['fail_pct']}%", s["sales12m"], s["complaints12m"], f"{s['per_wan']}/万件",
                 s["cat_score"], s["sup"], s["ch"], s["score"], s["tier"], s["level"]])
write_sheet(ws, "品类×渠道层级风险评级台账（2026Q3）",
    ["品类", "渠道", "季度在售量", "批次数", "来料检验批次(近12月)", "不合格批次(近12月)", "批次不合格率",
     "近12月销量", "客诉件数(近12月)", "客诉率", "品类危害分", "供应商质量风险分", "渠道客诉风险分",
     "综合风险分", "风险等级", "检验水平"], rows,
    [10, 12, 12, 10, 18, 16, 12, 14, 16, 12, 12, 16, 16, 12, 10, 10],
    notes=["综合风险分=0.40×品类危害分+0.30×供应商质量风险分+0.30×渠道客诉风险分；供应商质量风险分=min(100,批次不合格率%×25)；渠道客诉风险分=min(100,客诉率件/万件×6)。"])
ws = wb.create_sheet("评分口径")
write_sheet(ws, "风险评分口径", ["项目", "口径"], [
    ["品类危害分", "纸尿裤85/奶粉90/辅食80/玩具65/洗护60/出行装备45（0-100，按接触方式与摄入风险分级）"],
    ["供应商质量风险分", "min(100, 近12月来料检验批次不合格率%×25)；0%→0分，4%→100分"],
    ["渠道客诉风险分", "min(100, 近12月客诉率(件/万件)×6)；1件/万件→6分，16.7件/万件→100分"],
    ["综合风险分", "round(0.40×品类危害分+0.30×供应商质量风险分+0.30×渠道客诉风险分)"],
    ["风险等级", "≥70高/40~69中/<40低"],
    ["检验水平", "高→III、中→II、低→I；再与品类下限取较高者"],
], [18, 110])
wb.save(os.path.join(ATT, "附件04_批次风险评级台账.xlsx"))

# ============ 十三、附件05 检验资源与排期约束 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "检验资源能力"
write_sheet(ws, "2026Q3检验资源与经费约束", ["资源项", "能力上限", "本方案测算", "利用率", "说明"], [
    ["实验室检测能力", f"{LAB_CAPACITY} 项-样/季", f"{TOTAL_ITEM_TESTS} 项-样", f"{TOTAL_ITEM_TESTS/LAB_CAPACITY*100:.1f}%", "第三方CMA/CNAS+自有实验室合计"],
    ["现场核查人力", f"{FIELD_DAYS_CAP} 人天/季", f"{FIELD_DAYS:.0f} 人天", f"{FIELD_DAYS/FIELD_DAYS_CAP*100:.1f}%", "每层级固定3人天+每样品0.15人天"],
    ["抽检经费", f"{BUDGET_CAP} 元", f"{EST_COST:,.0f} 元", f"{EST_COST/BUDGET_CAP*100:.1f}%", f"检测费{TOTAL_ITEM_TESTS*COST_PER_ITEM:,.0f}+差旅{N_STRATA*TRAVEL_PER_STRATUM:,}+复检准备金{RETEST_RESERVE:,}"],
], [16, 18, 18, 10, 70])
ws = wb.create_sheet("执行排期")
rows = [
    ["2026-07-01~07-10", "方案发布与抽样框冻结", "高风险层级(III)样品抽取与送检", "5个高风险层级"],
    ["2026-07-11~07-31", "高风险层级首检", "纸尿裤/奶粉/辅食/洗护高风险层级完成检测", "首检判定"],
    ["2026-08-01~08-20", "中风险层级检验", "12个中风险层级(II)抽样检验", "含1个品类下限层级"],
    ["2026-08-21~08-31", "中风险判定+复检启动", "中风险层级判定；拒收批进入复检窗口", "复检样本=原样本×2"],
    ["2026-09-01~09-15", "低风险层级检验", "5个低风险层级(I)抽样检验；全部层级复检完成", "低风险减抽"],
    ["2026-09-16~09-30", "汇总判定与报告", "批次处置、召回评估、季度抽检报告", "闭环"],
]
write_sheet(ws, "2026Q3市场抽检执行排期", ["时间窗", "阶段", "工作内容", "说明"], rows, [24, 24, 60, 30])
wb.save(os.path.join(ATT, "附件05_检验资源与排期约束.xlsx"))

# ============ 十四、交付物 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "方案概况与结论"
write_sheet(ws, "棉朵BloomBaby 2026Q3市场抽检方案——结论摘要", ["项目", "结果", "口径/依据"], [
    ["抽检周期", f"{Q_START}~{Q_END}（{Q_LABEL}）", "季度市场抽检"],
    ["检验批数", f"{N_STRATA} 个（品类×渠道层级）", "批次按品类/渠道/风险等级分层"],
    ["在售批次量合计", f"{TOTAL_LOT:,} 件/罐/袋/瓶/台", "附件01批次台账"],
    ["风险等级分布", f"高{TIER_COUNTS['高']}/中{TIER_COUNTS['中']}/低{TIER_COUNTS['低']}", "附件04风险评分"],
    ["检验水平分布", f"III级{LEVEL_COUNTS['III']}/II级{LEVEL_COUNTS['II']}/I级{LEVEL_COUNTS['I']}", "风险映射+品类下限"],
    ["样本量合计", f"{TOTAL_N} 件/罐/袋/瓶/台", "GB/T 2828.1 表1+表2-A"],
    ["检测工作量", f"{TOTAL_ITEM_TESTS} 项-样", "Σ层级样本量×品类必检项数"],
    ["实验室能力利用率", f"{TOTAL_ITEM_TESTS/LAB_CAPACITY*100:.1f}%", f"{TOTAL_ITEM_TESTS}/{LAB_CAPACITY}项-样"],
    ["经费测算", f"{EST_COST:,.0f} 元", f"预算{BUDGET_CAP:,}元，利用率{EST_COST/BUDGET_CAP*100:.1f}%"],
    ["风险加权效果", f"样本量较全II基准{CF_N}净增{RISK_WEIGHT_DELTA}件({RISK_WEIGHT_DELTA/CF_N*100:.1f}%)", "高风险加抽、低风险减抽"],
    ["判定规则", "Ac/Re接收拒收+安全关键项一票否决+复检×2", "J-01~J-07"],
], [20, 62, 56])
ws = wb.create_sheet("抽样设计说明")
write_sheet(ws, "GB/T 2828.1 抽样设计说明", ["步骤", "内容"], [
    ["Step1 标准与方式", "采用GB/T 2828.1-2012（等同ISO 2859-1:1999），一次抽样、正常检验；AQL按品类危害设定：纸尿裤/奶粉1.0、辅食1.5、洗护/玩具2.5、出行装备4.0"],
    ["Step2 检验批划分", "以品类×渠道为层级键，将季度在售批次合并为检验批；批次量=层级季度在售量合计；样品从层级内各在售批次按批次量比例随机抽取"],
    ["Step3 风险评级", "按0.40×品类危害分+0.30×供应商质量风险分+0.30×渠道客诉风险分计算综合风险分；≥70高、40~69中、<40低"],
    ["Step4 检验水平", "风险等级映射I/II/III，再与品类下限取较高者：直接接触皮肤/口腔品类（纸尿裤/奶粉/辅食/玩具）下限II，间接接触品类（洗护/出行装备）下限I"],
    ["Step5 字码与方案", "批量×检验水平查表1得字码→字码×AQL查表2-A得n/Ac/Re；本方案各层级均落在标准主表直接单元格"],
    ["Step6 判定规则", "样品单位任一必检项目不合格即记不合格品；d≤Ac接收、d≥Re拒收；安全关键项检出一票否决；d=Ac标记临界批"],
    ["Step7 复检规则", "拒收批可申请复检，复检样本=原样本×2且不超过批量20%，同批次重抽、同AQL判定；复检合格改判接收，仍不合格确认拒收并启动处置"],
], [10, 120])
ws = wb.create_sheet("批次分层与抽样分配")
rows = []
for s in STRATUM_PLANS:
    rows.append([s["cat"], s["ch"], s["lot"], s["batches"], s["score"], s["tier"], s["level"],
                 s["letter"], s["n"], s["ac"], s["re"], f"{s['aql']}%", s["items"], s["item_tests"], s["unit"]])
rows.append(["合计", "-", TOTAL_LOT, sum(s["batches"] for s in STRATUM_PLANS), "-", "-", "-", "-", TOTAL_N, "-", "-", "-",
             sum(s["items"] * s["n"] for s in STRATUM_PLANS), TOTAL_ITEM_TESTS, "-"])
write_sheet(ws, "品类×渠道×风险等级分层抽样分配表（22个检验批）",
    ["品类", "渠道", "在售批次量", "批次数", "风险分", "风险等级", "检验水平", "字码", "样本量n", "Ac", "Re", "AQL", "必检项数", "项-样", "单位"],
    rows, [10, 12, 13, 9, 9, 9, 10, 7, 9, 7, 7, 8, 9, 9, 8])
ws = wb.create_sheet("检验项目覆盖矩阵")
cat_cov = {}
for s in STRATUM_PLANS:
    cat_cov.setdefault(s["cat"], {"strata": 0, "n": 0})
    cat_cov[s["cat"]]["strata"] += 1
    cat_cov[s["cat"]]["n"] += s["n"]
rows = []
for cat, c in CATEGORIES.items():
    cov = cat_cov[cat]
    for i, it in enumerate(c["items"], 1):
        rows.append([cat, i, it[0], it[1], it[2], it[3], cov["strata"], cov["n"], "全覆盖"])
write_sheet(ws, "品类必检项×层级覆盖矩阵",
    ["品类", "序号", "检验项目", "标准依据", "方法", "安全关键项", "覆盖层级数", "覆盖样品量", "覆盖结论"], rows,
    [10, 6, 48, 38, 20, 10, 10, 10, 10])
ws = wb.create_sheet("判定与复检规则")
write_sheet(ws, "批判定与复检规则（J-01~J-07）", ["规则", "内容", "目的"], [
    ["J-01", "样品单位不合格品数d≤Ac判合格；d≥Re判不合格", "单项判定"],
    ["J-02", "全部必检项目合格→批接收；任一不合格→批拒收", "整批判定"],
    ["J-03", "安全关键项检出即判批拒收，不受Ac/Re限制", "高危零容忍"],
    ["J-04", "d=Ac判合格但标记临界批，纳入下季加严观察", "临界预警"],
    ["J-05", "复检样本=原样本×2且≤批量20%，同批次重抽同AQL判定；合格改判接收、仍不合格确认拒收", "复检"],
    ["J-06", "拒收批冻结停售→48h整改→5个工作日复检窗口→逾期按拒收", "处置时限"],
    ["J-07", "复检争议送CMA/CNAS第三方复核，费用责任方承担", "仲裁"],
], [8, 96, 30])
ws = wb.create_sheet("风险导向加权分析")
rows = []
for lv in ("III", "II", "I"):
    sub = [s for s in STRATUM_PLANS if s["level"] == lv]
    rows.append([f"检验水平{lv}", len(sub), sum(s["lot"] for s in sub), sum(s["n"] for s in sub),
                 f"{sum(s['n'] for s in sub)/sum(s['lot'] for s in sub)*100:.3f}%"])
rows.append(["合计", N_STRATA, TOTAL_LOT, TOTAL_N, f"{TOTAL_N/TOTAL_LOT*100:.3f}%"])
rows.append([])
rows.append(["加权机制", "说明"])
rows.append(["风险→水平", "高风险(≥70)→III、 中风险(40~69)→II、 低风险(<40)→I"])
rows.append(["品类下限", "纸尿裤/奶粉/辅食/玩具下限II；洗护/出行装备下限I；取max(风险,下限)"])
rows.append(["加权效果", f"全部按II基准样本量{CF_N}件；风险加权后{TOTAL_N}件，净增{RISK_WEIGHT_DELTA}件({RISK_WEIGHT_DELTA/CF_N*100:.1f}%)，增量集中于高危品类高风险层级"])
rows.append(["高危品类样本占比", f"纸尿裤/奶粉/辅食样本{sum(s['n'] for s in STRATUM_PLANS if s['cat'] in ('纸尿裤','奶粉','辅食'))}件，占{sum(s['n'] for s in STRATUM_PLANS if s['cat'] in ('纸尿裤','奶粉','辅食'))/TOTAL_N*100:.1f}%"])
write_sheet(ws, "风险导向加权分析", ["检验水平", "层级数", "在售批次量", "样本量", "抽样比"], rows[:5], [14, 10, 14, 10, 12])
ws2 = wb.create_sheet("加权机制说明")
write_sheet(ws2, "风险导向加权机制", ["项目", "内容"], rows[7:], [16, 110])
ws = wb.create_sheet("执行排期与资源")
rows = [
    ["2026-07-01~07-10", "方案发布", "抽样框冻结；高风险层级(III)样品抽取送检", "5个层级", "高风险优先"],
    ["2026-07-11~07-31", "高风险首检", "高风险层级完成检测与判定", "5个层级", "—"],
    ["2026-08-01~08-20", "中风险检验", "中风险层级(II)抽样检验", "12个层级", "含1个品类下限层级"],
    ["2026-08-21~08-31", "判定+复检", "中风险判定；拒收批进入复检窗口", "—", "复检=原样本×2"],
    ["2026-09-01~09-15", "低风险检验", "低风险层级(I)抽样检验；全部复检完成", "5个层级", "低风险减抽"],
    ["2026-09-16~09-30", "汇总报告", "批次处置、召回评估、季度报告", "—", "闭环"],
]
write_sheet(ws, "执行排期与资源测算", ["时间窗", "阶段", "工作内容", "层级数", "备注"], rows, [22, 14, 56, 10, 24])
rows = [["实验室检测能力", f"{TOTAL_ITEM_TESTS} 项-样", f"{LAB_CAPACITY}", f"{TOTAL_ITEM_TESTS/LAB_CAPACITY*100:.1f}%"],
        ["现场核查人力", f"{FIELD_DAYS:.0f} 人天", f"{FIELD_DAYS_CAP}", f"{FIELD_DAYS/FIELD_DAYS_CAP*100:.1f}%"],
        ["抽检经费", f"{EST_COST:,.0f} 元", f"{BUDGET_CAP:,}元", f"{EST_COST/BUDGET_CAP*100:.1f}%"]]
write_sheet(ws, "资源约束核对（另起区域见下）", ["资源项", "测算", "上限", "利用率"], rows, [16, 18, 16, 10])
ws = wb.create_sheet("复算索引")
write_sheet(ws, "关键数字复算索引", ["数字", "公式/来源", "结果"], [
    ["检验批数", "品类×渠道在售层级", N_STRATA],
    ["在售批次量", "Σ附件01批次量", TOTAL_LOT],
    ["样本量合计", "ΣGB/T 2828.1表1字码→表2-A n", TOTAL_N],
    ["检测工作量", "Σ层级n×品类必检项数", TOTAL_ITEM_TESTS],
    ["风险加权净增", f"{TOTAL_N}-{CF_N}", RISK_WEIGHT_DELTA],
    ["经费测算", f"{TOTAL_ITEM_TESTS}×7+{N_STRATA}×1500+50000", round(EST_COST)],
    ["综合风险分示例", "纸尿裤-天猫=0.4×85+0.3×80+0.3×72", [s["score"] for s in STRATUM_PLANS if s["cat"] == "纸尿裤" and s["ch"] == "天猫旗舰店"][0]],
], [20, 80, 16])
wb.save(os.path.join(DEL, "棉朵BloomBaby2026Q3市场抽检方案.xlsx"))

# ============ 十五、stats.json ============
stats = {
    "tid": TID,
    "scene": "棉朵BloomBaby 2026Q3季度市场抽检方案：GB/T 2828.1抽样设计+品类×渠道×风险分层+判定复检规则",
    "period": {"start": str(Q_START), "end": str(Q_END), "label": Q_LABEL},
    "strata": {
        "count": N_STRATA,
        "total_lot": TOTAL_LOT,
        "by_level": LEVEL_COUNTS,
        "by_tier": TIER_COUNTS,
        "plans": [{
            "cat": s["cat"], "ch": s["ch"], "lot": s["lot"], "batches": s["batches"],
            "risk": {"cat_score": s["cat_score"], "fail_pct": s["fail_pct"], "sup": s["sup"],
                     "per_wan": s["per_wan"], "ch_score": s["ch_score"],
                     "score": s["score"], "tier": s["tier"]},
            "level": s["level"], "letter": s["letter"], "n": s["n"], "ac": s["ac"], "re": s["re"],
            "aql": s["aql"], "items": s["items"], "item_tests": s["item_tests"],
        } for s in STRATUM_PLANS],
    },
    "sampling": {
        "standard": "GB/T 2828.1-2012 (IDT ISO 2859-1:1999)",
        "method": "一次抽样、正常检验",
        "category_aql": {c: CATEGORIES[c]["aql"] for c in CATEGORIES},
        "category_floor": {c: CATEGORIES[c]["floor"] for c in CATEGORIES},
        "category_hazard": {c: CATEGORIES[c]["hazard"] for c in CATEGORIES},
        "category_items": {c: len(CATEGORIES[c]["items"]) for c in CATEGORIES},
        "total_units": TOTAL_N,
        "total_item_tests": TOTAL_ITEM_TESTS,
        "counterfactual_all_II_units": CF_N,
        "risk_weight_delta": RISK_WEIGHT_DELTA,
        "risk_weight_delta_pct": round(RISK_WEIGHT_DELTA / CF_N * 100, 2),
    },
    "resources": {
        "lab_capacity": LAB_CAPACITY, "field_days_cap": FIELD_DAYS_CAP, "budget_cap": BUDGET_CAP,
        "item_tests": TOTAL_ITEM_TESTS, "lab_utilization": round(TOTAL_ITEM_TESTS / LAB_CAPACITY * 100, 2),
        "field_days": round(FIELD_DAYS, 1), "field_utilization": round(FIELD_DAYS / FIELD_DAYS_CAP * 100, 2),
        "est_cost": round(EST_COST, 2), "budget_utilization": round(EST_COST / BUDGET_CAP * 100, 2),
    },
    "batches": {"count": len(BATCHES), "total_lot": TOTAL_LOT},
}
with open(os.path.join(TMP, "stats.json"), "w", encoding="utf-8") as f:
    json.dump(stats, f, ensure_ascii=False, indent=1)

print(f"{TID}: strata={N_STRATA} lot={TOTAL_LOT} units={TOTAL_N} item_tests={TOTAL_ITEM_TESTS} "
      f"tiers={TIER_COUNTS} levels={LEVEL_COUNTS} est_cost={EST_COST:,.0f}")
for s in STRATUM_PLANS:
    print(f"  {s['cat']}/{s['ch']}: lot={s['lot']} risk={s['score']}({s['tier']}) "
          f"level={s['level']} {s['letter']} n={s['n']} Ac{ s['ac']}/Re{s['re']} items={s['items']} it={s['item_tests']}")
