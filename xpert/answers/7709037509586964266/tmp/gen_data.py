#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037509586964266 东南亚进入前零基线品牌认知差距诊断。"""
import json, os, re, sys, zipfile, xml.etree.ElementTree as ET
from collections import Counter
from datetime import date, datetime
from decimal import Decimal, ROUND_HALF_UP
import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.utils.datetime import to_excel

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))
from xlsx_common import autowidth, wrap_all

TID = "7709037509586964266"
ENTITY, COMPANY = "棉朵BloomBaby", "棉朵（上海）母婴科技有限公司"
FREEZE = date(2026, 11, 15)
SOCIAL_START, SOCIAL_END = date(2026, 8, 1), date(2026, 10, 31)
SURVEY_START, SURVEY_END = date(2026, 10, 15), date(2026, 11, 5)
ATT, DEL = os.path.join(PKG, "attachments"), os.path.join(PKG, "deliverables")
for d in (ATT, DEL):
    os.makedirs(d, exist_ok=True)

D = lambda x: Decimal(str(x))
def q(x, nd="0.01"):
    return float(D(x).quantize(Decimal(nd), rounding=ROUND_HALF_UP))
def pct6(x):
    return f"{float(x)*100:.6f}%"
def pp2(x):
    return f"{float(x)*100:.2f}pp"
def pp6(x):
    return f"{float(x)*100:.6f}pp"
def reliability_coef(n):
    if n >= 60: return 1.00
    if n >= 45: return 0.95
    if n >= 30: return 0.90
    return 0.85

# ------------------------- source data -------------------------
COUNTRIES = [
    ("ID", "印度尼西亚", 0.40, "首发规模市场"),
    ("TH", "泰国", 0.35, "高客单试点市场"),
    ("VN", "越南", 0.25, "增长观察市场"),
]
AUDIENCES = [
    ("PREG", "孕期准妈妈", 0.30, 0.00, "备孕与待产包决策者"),
    ("INFANT", "0-6月龄照护者", 0.45, 0.04, "高频消耗品核心购买者"),
    ("TODDLER", "7-24月龄家长", 0.25, -0.04, "复购与进阶品类购买者"),
]
ATTRIBUTES = [
    ("A1", "安全温和", 0.25, 0.55, "无刺激、柔软、成分安全"),
    ("A2", "低敏专业", 0.25, 0.52, "低敏测试、皮肤科背书"),
    ("A3", "科学实证", 0.20, 0.48, "临床测试、检测数据"),
    ("A4", "亲子情感", 0.10, 0.45, "亲子陪伴、家庭共同决策"),
    ("A5", "本地可及", 0.20, 0.40, "本地有售、价格可负担、规格适配"),
]
COUNTRY_NAME = {x[0]: x[1] for x in COUNTRIES}
COUNTRY_WEIGHT = {x[0]: x[2] for x in COUNTRIES}
COUNTRY_ROLE = {x[0]: x[3] for x in COUNTRIES}
AUD_NAME = {x[0]: x[1] for x in AUDIENCES}
AUD_WEIGHT = {x[0]: x[2] for x in AUDIENCES}
AUD_RATE_MODIFIER = {x[0]: x[3] for x in AUDIENCES}
AUD_ROLE = {x[0]: x[4] for x in AUDIENCES}
ATTR_NAME = {x[0]: x[1] for x in ATTRIBUTES}
ATTR_WEIGHT = {x[0]: x[2] for x in ATTRIBUTES}
ATTR_TARGET = {x[0]: x[3] for x in ATTRIBUTES}
ATTR_SEMANTIC = {x[0]: x[4] for x in ATTRIBUTES}
assert abs(sum(COUNTRY_WEIGHT.values()) - 1) < 1e-10
assert abs(sum(AUD_WEIGHT.values()) - 1) < 1e-10
assert abs(sum(ATTR_WEIGHT.values()) - 1) < 1e-10

# 9个线上小样本面板。样本量刻意保留小样本约束；无提示回忆只在面板层级计一次。
PANEL_ROWS = [
    ("PN-ID-PREG", "ID", "PREG", 52, 3, "线上母婴社区配额样本"),
    ("PN-ID-INFANT", "ID", "INFANT", 64, 4, "线上母婴社区配额样本"),
    ("PN-ID-TODDLER", "ID", "TODDLER", 44, 2, "线上母婴社区配额样本"),
    ("PN-TH-PREG", "TH", "PREG", 48, 2, "线上母婴社区配额样本"),
    ("PN-TH-INFANT", "TH", "INFANT", 58, 3, "线上母婴社区配额样本"),
    ("PN-TH-TODDLER", "TH", "TODDLER", 36, 1, "线上母婴社区配额样本"),
    ("PN-VN-PREG", "VN", "PREG", 40, 1, "线上母婴社区配额样本"),
    ("PN-VN-INFANT", "VN", "INFANT", 56, 2, "线上母婴社区配额样本"),
    ("PN-VN-TODDLER", "VN", "TODDLER", 28, 0, "线上母婴社区配额样本"),
]
PANELS = {(p[1], p[2]): dict(panel_id=p[0], country=p[1], audience=p[2], sample_n=p[3], unaided=p[4], method=p[5]) for p in PANEL_ROWS}

# 概念卡接触后的属性联想率基数，仅用于生成可复算的整数人数；附件只保留人数与样本量。
ASSOC_RATE_BASE = {
    "ID": {"A1": 0.60, "A2": 0.39, "A3": 0.31, "A4": 0.39, "A5": 0.17},
    "TH": {"A1": 0.63, "A2": 0.43, "A3": 0.36, "A4": 0.45, "A5": 0.20},
    "VN": {"A1": 0.56, "A2": 0.35, "A3": 0.29, "A4": 0.36, "A5": 0.13},
}

# country, attr, total, positive, neutral, concern, semantic mismatch, context mismatch,
# evidence items, platform spread, theme, evidence ids, evidence strengthening action
SOCIAL_ROWS = [
    ("ID", "A1", 46, 14, 22, 10, 3, 2, 5, 2, "湿热气候下“棉柔=闷厚”联想", "ID-TT-014;ID-SH-032;ID-FB-107", "补采湿热气候试用前后对比贴"),
    ("ID", "A2", 38, 9, 18, 11, 4, 3, 5, 2, "低敏表述被误读为医疗功效", "ID-TT-027;ID-FB-066", "建立印尼语低敏术语对照表"),
    ("ID", "A3", 30, 6, 15, 9, 3, 3, 4, 2, "临床测试表述缺少本地背书", "ID-FB-041;ID-IG-019", "补采本地儿科与检测机构语境"),
    ("ID", "A4", 52, 18, 22, 12, 4, 3, 6, 3, "家庭共决策场景与单一妈妈画面错位", "ID-TT-052;ID-FB-083;ID-IG-025", "补采祖母/亲属共决策内容"),
    ("ID", "A5", 64, 10, 28, 26, 8, 7, 9, 3, "规格价格与本地购买路径不清", "ID-SH-011;ID-TT-071;ID-FB-120", "补充电商价格档与规格讨论样本"),
    ("TH", "A1", 42, 15, 19, 8, 2, 2, 5, 2, "柔软感知与夏季闷热顾虑并存", "TH-TT-018;TH-FB-044", "补采泰国夏季夜用场景贴"),
    ("TH", "A2", 36, 8, 17, 11, 4, 3, 5, 2, "低敏测试与药品级功效边界混淆", "TH-FB-052;TH-IG-021", "建立泰语低敏声明合规词库"),
    ("TH", "A3", 28, 5, 14, 9, 3, 3, 4, 2, "实验数据可信度依赖本地专家解释", "TH-FB-036;TH-TT-009", "补采泰国专家解读型内容"),
    ("TH", "A4", 48, 17, 20, 11, 3, 3, 6, 3, "送礼/祈福文化场景未进入品牌画面", "TH-FB-071;TH-IG-030;TH-TT-025", "补采礼赠和满月场景内容"),
    ("TH", "A5", 58, 9, 25, 24, 7, 6, 8, 3, "电商可买但线下试用触点不清晰", "TH-SH-016;TH-FB-096;TH-TT-063", "补充平台旗舰店与线下母婴店讨论"),
    ("VN", "A1", 34, 10, 16, 8, 3, 2, 4, 2, "轻薄与安全感之间存在语义拉扯", "VN-FB-022;VN-TT-013", "补采越南语轻薄安全组合表达"),
    ("VN", "A2", 26, 5, 13, 8, 3, 2, 3, 2, "低敏认证机构名称陌生", "VN-FB-018;VN-TT-006", "补采认证标识解释贴"),
    ("VN", "A3", 22, 4, 11, 7, 2, 2, 3, 1, "科学实证内容过少且证据链断裂", "VN-FB-011", "补采越南妈妈社群实证问答"),
    ("VN", "A4", 31, 9, 14, 8, 3, 2, 4, 2, "核心家庭画面与多代照护现实错位", "VN-FB-029;VN-TT-017", "补采多代照护与职场妈妈内容"),
    ("VN", "A5", 39, 5, 18, 16, 6, 5, 5, 2, "进口溢价、规格换算与配送可达性疑虑", "VN-SH-009;VN-FB-047;VN-TT-028", "补充价格带、配送与规格换算证据"),
]
SOCIAL = {}
for row in SOCIAL_ROWS:
    c, a, total, pos, neu, concern, sem, ctx, items, platforms, theme, ids, action = row
    assert pos + neu + concern == total
    assert sem + ctx <= concern
    key = f"{COUNTRY_NAME[c]}|{ATTR_NAME[a]}"
    grade = "强" if total >= 60 and items >= 8 and platforms >= 3 else "中" if total >= 35 and items >= 4 and platforms >= 2 else "弱"
    penalty = min(0.08, q((sem + ctx) / total * 0.30, "0.0001"))
    SOCIAL[(c, a)] = dict(key=key, country=c, attr=a, total=total, positive=pos, neutral=neu,
                          concern=concern, semantic=sem, context=ctx, other_concern=concern-sem-ctx,
                          items=items, platforms=platforms, theme=theme, evidence_ids=ids,
                          action=action, grade=grade, penalty=penalty,
                          mismatch_ratio=(sem+ctx)/total, concern_ratio=concern/total,
                          positive_ratio=pos/total)
KEY_ORDER = [(c, a) for c, _cn, _cw, _cr in COUNTRIES for a, _an, _aw, _t, _s in ATTRIBUTES]

COMPETITORS = [
    ("I1", "竞品I1", "国际母婴大牌", "欧美敏感肌护理路线", 1.18, 0.86),
    ("I2", "竞品I2", "国际母婴大牌", "日本低敏专业路线", 1.12, 0.82),
    ("L1", "竞品L1", "本土品牌", "印尼连锁母婴路线", 0.92, 0.78),
    ("L2", "竞品L2", "本土品牌", "泰越电商母婴路线", 0.88, 0.74),
]
COMP_NAME = {x[0]: x[1] for x in COMPETITORS}
COMP_TYPE = {x[0]: x[2] for x in COMPETITORS}
COMP_ROUTE = {x[0]: x[3] for x in COMPETITORS}
COMP_PRICE = {x[0]: x[4] for x in COMPETITORS}
COMP_DIST = {x[0]: x[5] for x in COMPETITORS}
SCORE_MATRIX = {
    ("ID", "A1"): {"I1": 0.78, "I2": 0.74, "L1": 0.68, "L2": 0.63},
    ("ID", "A2"): {"I1": 0.76, "I2": 0.79, "L1": 0.61, "L2": 0.58},
    ("ID", "A3"): {"I1": 0.81, "I2": 0.77, "L1": 0.55, "L2": 0.52},
    ("ID", "A4"): {"I1": 0.64, "I2": 0.62, "L1": 0.72, "L2": 0.69},
    ("ID", "A5"): {"I1": 0.58, "I2": 0.55, "L1": 0.76, "L2": 0.72},
    ("TH", "A1"): {"I1": 0.76, "I2": 0.73, "L1": 0.66, "L2": 0.64},
    ("TH", "A2"): {"I1": 0.74, "I2": 0.78, "L1": 0.60, "L2": 0.62},
    ("TH", "A3"): {"I1": 0.79, "I2": 0.75, "L1": 0.58, "L2": 0.55},
    ("TH", "A4"): {"I1": 0.63, "I2": 0.61, "L1": 0.70, "L2": 0.74},
    ("TH", "A5"): {"I1": 0.56, "I2": 0.54, "L1": 0.71, "L2": 0.77},
    ("VN", "A1"): {"I1": 0.77, "I2": 0.72, "L1": 0.65, "L2": 0.62},
    ("VN", "A2"): {"I1": 0.75, "I2": 0.77, "L1": 0.59, "L2": 0.57},
    ("VN", "A3"): {"I1": 0.80, "I2": 0.76, "L1": 0.54, "L2": 0.53},
    ("VN", "A4"): {"I1": 0.62, "I2": 0.60, "L1": 0.68, "L2": 0.73},
    ("VN", "A5"): {"I1": 0.55, "I2": 0.53, "L1": 0.69, "L2": 0.75},
}
MENTION_BASE = {
    "ID": {"I1": 220, "I2": 190, "L1": 210, "L2": 170},
    "TH": {"I1": 200, "I2": 185, "L1": 150, "L2": 220},
    "VN": {"I1": 180, "I2": 160, "L1": 140, "L2": 210},
}
MENTION_ATTR_ADJ = {"A1": 20, "A2": 10, "A3": 0, "A4": -10, "A5": 15}
COMP_ROWS = []
for c, _cn, _cw, _cr in COUNTRIES:
    for a, _an, _aw, _t, _s in ATTRIBUTES:
        for comp, _name, _typ, _route, _price, _dist in COMPETITORS:
            COMP_ROWS.append(dict(country=c, attr=a, comp=comp,
                                  score=SCORE_MATRIX[(c, a)][comp],
                                  mentions=MENTION_BASE[c][comp] + MENTION_ATTR_ADJ[a],
                                  price_index=COMP_PRICE[comp], distribution=COMP_DIST[comp]))
for key, scores in SCORE_MATRIX.items():
    assert len(set(scores.values())) == len(scores), f"竞品分数存在并列: {key}"

# ------------------------- calculations -------------------------
UNITS = []
for c, _cn, _cw, _cr in COUNTRIES:
    for au, _an, _aw, _mod, _role in AUDIENCES:
        panel = PANELS[(c, au)]
        n = panel["sample_n"]
        for a, _anm, _awt, _target, _sem in ATTRIBUTES:
            rate = ASSOC_RATE_BASE[c][a] + AUD_RATE_MODIFIER[au]
            cnt = int(D(n * rate).quantize(Decimal("1"), rounding=ROUND_HALF_UP))
            assert 0 <= cnt <= n
            soc = SOCIAL[(c, a)]
            raw = cnt / n
            rel = reliability_coef(n)
            pre = raw * rel
            effective = max(0.0, pre - soc["penalty"])
            target = ATTR_TARGET[a]
            gap = target - effective
            if gap <= 0: grade = "达标"
            elif gap < 0.08: grade = "轻微"
            elif gap < 0.15: grade = "中度"
            elif gap < 0.25: grade = "重度"
            else: grade = "极重"
            multiplier = q((ATTR_WEIGHT[a] / 0.20) * (AUD_WEIGHT[au] / (1/3)) * (COUNTRY_WEIGHT[c] / (1/3)))
            UNITS.append(dict(unit_id=f"U-{c}-{au}-{a}", country=c, audience=au, attr=a,
                              key=soc["key"], sample_n=n, assoc_count=cnt, raw=raw, reliability=rel,
                              pre_adjust=pre, bias_penalty=soc["penalty"], effective=effective,
                              target=target, gap=gap, positive_gap=max(gap, 0),
                              attr_weight=ATTR_WEIGHT[a], audience_weight=AUD_WEIGHT[au], country_weight=COUNTRY_WEIGHT[c],
                              strategic_multiplier=multiplier, weighted_contrib=effective*n,
                              evidence_grade=soc["grade"], grade=grade))

CA_BRAND = {}
for c, _cn, _cw, _cr in COUNTRIES:
    for a, _an, _aw, _t, _s in ATTRIBUTES:
        rows = [u for u in UNITS if u["country"] == c and u["attr"] == a]
        CA_BRAND[(c, a)] = sum(u["effective"] * u["sample_n"] for u in rows) / sum(u["sample_n"] for u in rows)

CA_COMP = {}
for key in KEY_ORDER:
    scores = SCORE_MATRIX[key]
    leader = max(scores, key=lambda x: scores[x])
    leader_score = scores[leader]
    brand = CA_BRAND[key]
    mentions = {comp: MENTION_BASE[key[0]][comp] + MENTION_ATTR_ADJ[key[1]] for comp, _n, _t, _r, _p, _d in COMPETITORS}
    total_comp_mentions = sum(mentions.values())
    brand_mentions = SOCIAL[key]["total"]
    CA_COMP[key] = dict(leader=leader, leader_name=f"{COMP_TYPE[leader]}{leader}",
                        leader_score=leader_score, brand_score=brand,
                        comp_gap=leader_score-brand, positive_comp_gap=max(leader_score-brand, 0),
                        mentions=mentions, total_comp_mentions=total_comp_mentions,
                        leader_mentions=mentions[leader], brand_mentions=brand_mentions,
                        brand_sov=brand_mentions/(brand_mentions+total_comp_mentions),
                        leader_sov=mentions[leader]/(brand_mentions+total_comp_mentions))

for u in UNITS:
    key = (u["country"], u["attr"])
    comp = CA_COMP[key]
    u["comp_gap"] = comp["comp_gap"]
    u["positive_comp_gap"] = comp["positive_comp_gap"]
    u["evidence_risk"] = {"强": 0, "中": 5, "弱": 10}[u["evidence_grade"]]
    u["base_priority"] = u["positive_gap"]*100*0.65 + u["positive_comp_gap"]*100*0.25 + u["evidence_risk"]
    u["priority"] = q(u["base_priority"] * u["strategic_multiplier"])
    if u["priority"] >= 50: tier = "P0 立即治理"
    elif u["priority"] >= 35: tier = "P1 上市前治理"
    elif u["priority"] >= 20: tier = "P2 上线后90天"
    else: tier = "P3 持续观察"
    u["tier"] = tier
for u in UNITS:
    u["rank"] = 1 + sum(1 for x in UNITS if x["priority"] > u["priority"])

ACTION_MAP = {
    "A1": ("湿热场景安全感知重塑", "品牌内容经理"),
    "A2": ("低敏术语与认证证据本地化", "消费者洞察分析师"),
    "A3": ("实证证据链与本地专家背书", "品牌策略专员"),
    "A4": ("多代共决策亲子场景本地化", "品牌内容经理"),
    "A5": ("价格规格与购买路径前置治理", "市场部经理"),
}
VALIDATION_MAP = {
    "A1": "湿热气候7天试用+语义A/B测试",
    "A2": "印尼语/泰语/越南语低敏术语理解测试+认证标识识别测试",
    "A3": "本地专家背书内容小规模投放+证据链完读率测试",
    "A4": "多代照护创意概念测试+家庭共决策访谈",
    "A5": "三国电商落地页点击/加购 pilot+价格规格联合分析",
}
for u in UNITS:
    u["action"], u["owner"] = ACTION_MAP[u["attr"]]

# aggregate facts
GRADE_ORDER = ["达标", "轻微", "中度", "重度", "极重"]
TIER_ORDER = ["P0 立即治理", "P1 上市前治理", "P2 上线后90天", "P3 持续观察"]
EVIDENCE_ORDER = ["强", "中", "弱"]
GRADE_CNT = Counter(u["grade"] for u in UNITS)
TIER_CNT = Counter(u["tier"] for u in UNITS)
EVIDENCE_CNT = Counter(SOCIAL[k]["grade"] for k in KEY_ORDER)
SAMPLE_TOTAL = sum(p[3] for p in PANEL_ROWS)
UNAIDED_TOTAL = sum(p[4] for p in PANEL_ROWS)
UNAIDED_RATE = UNAIDED_TOTAL / SAMPLE_TOTAL
TOTAL_MENTIONS = sum(SOCIAL[k]["total"] for k in KEY_ORDER)
POSITIVE_MENTIONS = sum(SOCIAL[k]["positive"] for k in KEY_ORDER)
NEUTRAL_MENTIONS = sum(SOCIAL[k]["neutral"] for k in KEY_ORDER)
CONCERN_MENTIONS = sum(SOCIAL[k]["concern"] for k in KEY_ORDER)
SEMANTIC_MENTIONS = sum(SOCIAL[k]["semantic"] for k in KEY_ORDER)
CONTEXT_MENTIONS = sum(SOCIAL[k]["context"] for k in KEY_ORDER)
OTHER_CONCERNS = sum(SOCIAL[k]["other_concern"] for k in KEY_ORDER)
EVIDENCE_ITEMS = sum(SOCIAL[k]["items"] for k in KEY_ORDER)
MEAN_RAW = sum(u["raw"] for u in UNITS) / len(UNITS)
MEAN_EFFECTIVE = sum(u["effective"] for u in UNITS) / len(UNITS)
MEAN_GAP = sum(u["gap"] for u in UNITS) / len(UNITS)
MEAN_POS_GAP = sum(u["positive_gap"] for u in UNITS) / len(UNITS)
MEAN_COMP_GAP = sum(u["positive_comp_gap"] for u in UNITS) / len(UNITS)
MEAN_BIAS = sum(SOCIAL[k]["penalty"] for k in KEY_ORDER) / len(KEY_ORDER)
MEAN_PRIORITY = sum(u["priority"] for u in UNITS) / len(UNITS)
MAX_PRIORITY = max(u["priority"] for u in UNITS)
MIN_PRIORITY = min(u["priority"] for u in UNITS)
ATTR_MEAN_GAP = {a: sum(u["gap"] for u in UNITS if u["attr"] == a) / 9 for a, _n, _w, _t, _s in ATTRIBUTES}
ATTR_MEAN_BIAS = {a: sum(SOCIAL[(c, a)]["penalty"] for c, _cn, _cw, _cr in COUNTRIES) / 3 for a, _n, _w, _t, _s in ATTRIBUTES}
COUNTRY_MEAN_GAP = {c: sum(u["gap"] for u in UNITS if u["country"] == c) / 15 for c, _cn, _cw, _cr in COUNTRIES}
AUD_MEAN_GAP = {au: sum(u["gap"] for u in UNITS if u["audience"] == au) / 15 for au, _n, _w, _m, _r in AUDIENCES}
TOP_UNITS = sorted(UNITS, key=lambda x: (-x["priority"], x["unit_id"]))
GAP_WEIGHTED_NUM = sum(u["positive_gap"] * u["strategic_multiplier"] for u in UNITS)
GAP_WEIGHTED_DEN = sum(u["strategic_multiplier"] for u in UNITS)
WEIGHTED_POS_GAP = GAP_WEIGHTED_NUM / GAP_WEIGHTED_DEN

assert len(UNITS) == 45 and len(PANEL_ROWS) == 9 and len(SOCIAL_ROWS) == 15 and len(COMP_ROWS) == 60
assert sum(GRADE_CNT.values()) == 45 and sum(TIER_CNT.values()) == 45 and sum(EVIDENCE_CNT.values()) == 15
assert POSITIVE_MENTIONS + NEUTRAL_MENTIONS + CONCERN_MENTIONS == TOTAL_MENTIONS
assert SEMANTIC_MENTIONS + CONTEXT_MENTIONS + OTHER_CONCERNS == CONCERN_MENTIONS
assert len({u["unit_id"] for u in UNITS}) == 45

# ------------------------- workbook helpers -------------------------
HDR = PatternFill("solid", fgColor="1F4E78")
HF = Font(color="FFFFFF", bold=True, size=10)
TF = Font(bold=True, size=12, color="1F4E78")
NF = Font(italic=True, size=9, color="595959")
CACHE, EXPECT = {}, {}
NUM2, NUM4, PCT6, INT = '0.00', '0.0000', '0.000000%', '#,##0'

def put(ws, row, col, val, fmt=None, bold=False, fill=None):
    c = ws.cell(row, col)
    if isinstance(val, tuple) and isinstance(val[0], str) and val[0].startswith("="):
        c.value = val[0]
        key = (ws.title, f"{get_column_letter(col)}{row}")
        CACHE[key] = val[1]
        EXPECT[key] = val[1]
    else:
        c.value = val
    if fmt: c.number_format = fmt
    if bold: c.font = HF if fill else Font(bold=True)
    if fill: c.fill = fill
    c.alignment = Alignment(wrap_text=True, vertical="center", horizontal="right" if fmt else "left")
    return c

def sheet_table(wb, name, title, headers, rows, widths=None, fmts=None, notes=None):
    ws = wb.create_sheet(name) if wb.sheetnames != ["Sheet"] or wb.active is None or wb.active.title != "Sheet" else wb.active
    if ws.title == "Sheet": ws.title = name
    ws.cell(1, 1, title).font = TF
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers))
    for j, h in enumerate(headers, 1): put(ws, 3, j, h, bold=True, fill=HDR)
    ws.row_dimensions[3].height = 32
    for i, row in enumerate(rows, 4):
        for j, v in enumerate(row, 1): put(ws, i, j, v, fmt=(fmts or {}).get(j))
    if widths: autowidth(ws, widths)
    if notes:
        for k, n in enumerate(notes, 5 + len(rows)):
            ws.cell(k, 1, n).font = NF
            ws.merge_cells(start_row=k, start_column=1, end_row=k, end_column=len(headers))
    wrap_all(ws, 1)
    ws.freeze_panes = "A4"
    return ws

def save_cached(wb, path):
    wb.save(path)
    if not CACHE: return
    ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    rn = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    ET.register_namespace("", ns)
    with zipfile.ZipFile(path) as z:
        files = {n: z.read(n) for n in z.namelist()}
    wr = ET.fromstring(files["xl/workbook.xml"])
    rel = ET.fromstring(files["xl/_rels/workbook.xml.rels"])
    targets = {}
    for e in rel:
        raw = e.attrib["Target"].lstrip("/")
        targets[e.attrib["Id"]] = raw if raw.startswith("xl/") else "xl/" + raw
    sm = {e.attrib["name"]: targets[e.attrib[f"{{{rn}}}id"]] for e in wr.iter(f"{{{ns}}}sheet")}
    byfile = {}
    for (s, coord), v in CACHE.items(): byfile.setdefault(sm[s], {})[coord] = v
    for fn, vals in byfile.items():
        root = ET.fromstring(files[fn])
        for c in root.iter(f"{{{ns}}}c"):
            if c.attrib.get("r") not in vals: continue
            v = vals[c.attrib["r"]]
            if isinstance(v, str): c.attrib["t"] = "str"
            else: c.attrib.pop("t", None)
            ve = c.find(f"{{{ns}}}v")
            if ve is None: ve = ET.SubElement(c, f"{{{ns}}}v")
            ve.text = str(v) if isinstance(v, str) else repr(float(v))
        files[fn] = ET.tostring(root, encoding="utf-8", xml_declaration=True)
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for n, v in files.items(): z.writestr(n, v)
    CACHE.clear()

# ------------------------- independent formula semantics validator -------------------------
class XRange:
    def __init__(self, rows): self.rows = rows; self.flat = [v for row in rows for v in row]
def flatten(value):
    if isinstance(value, XRange): return list(value.flat)
    if isinstance(value, (list, tuple)):
        out = []
        for item in value: out.extend(flatten(item))
        return out
    return [value]
def xl_round(value, ndigits):
    quantum = Decimal(1).scaleb(-int(ndigits))
    return float(Decimal(str(value)).quantize(quantum, rounding=ROUND_HALF_UP))
def criterion_match(value, criteria):
    if isinstance(criteria, str):
        for op in (">=", "<=", "<>", ">", "<", "="):
            if criteria.startswith(op):
                raw = criteria[len(op):]
                try:
                    num = float(raw)
                    left = float(value)
                    if op == ">=": return left >= num
                    if op == "<=": return left <= num
                    if op == "<>": return left != num
                    if op == ">": return left > num
                    if op == "<": return left < num
                    return left == num
                except (TypeError, ValueError):
                    sval = "" if value is None else str(value)
                    if op in ("=", ""): return sval == raw
                    if op == "<>": return sval != raw
                    return False
    return value == criteria
def xcountif(rng, criteria): return sum(1 for value in flatten(rng) if criterion_match(value, criteria))
def xcountifs(*args):
    ranges = [flatten(x) for x in args[0::2]]; criteria = args[1::2]
    return sum(1 for i in range(len(ranges[0])) if all(criterion_match(values[i], criterion) for values, criterion in zip(ranges, criteria)))
def xsumif(rng, criteria, sumrng):
    values = flatten(rng); sums = flatten(sumrng)
    return sum((s for value, s in zip(values, sums) if criterion_match(value, criteria)), 0)
def xsumifs(*args):
    sumrng = flatten(args[0]); ranges = [flatten(x) for x in args[1::2]]; criteria = args[2::2]
    return sum((sumrng[i] for i in range(len(sumrng)) if all(criterion_match(values[i], criterion) for values, criterion in zip(ranges, criteria))), 0)
def xvlookup(key, table, col_index, exact=False):
    for row in table.rows:
        if row and row[0] == key: return row[int(col_index)-1]
    raise ValueError(f"VLOOKUP missing key: {key!r}")
def excel_text(value):
    if value is None: return ""
    if isinstance(value, bool): return "TRUE" if value else "FALSE"
    if isinstance(value, (int, float)) and float(value).is_integer(): return str(int(value))
    return str(value)
def split_concat(expr):
    parts = []; depth = 0; in_string = False; start = 0; i = 0
    while i < len(expr):
        ch = expr[i]
        if ch == '"':
            if in_string and i + 1 < len(expr) and expr[i+1] == '"': i += 2; continue
            in_string = not in_string
        elif not in_string:
            if ch == '(': depth += 1
            elif ch == ')': depth -= 1
            elif ch == '&' and depth == 0: parts.append(expr[start:i]); start = i + 1
        i += 1
    parts.append(expr[start:])
    return parts
def eval_excel_formula(formula, wb, cache, stack=(), current_sheet=None):
    expr = formula[1:].strip(); parts = split_concat(expr)
    if len(parts) > 1: return ''.join(excel_text(eval_excel_expr(part, wb, cache, stack, current_sheet)) for part in parts)
    return eval_excel_expr(expr, wb, cache, stack, current_sheet)
def eval_excel_expr(expr, wb, cache, stack=(), current_sheet=None):
    literals = []
    def hold(match): literals.append(match.group(0)); return f'__L{len(literals)-1}__'
    expr = re.sub(r'"(?:[^"]|"")*"', hold, expr)
    expr = expr.replace('_xlfn.STDEV.S', 'STDEV_S')
    pattern = r"'([^']+)'!\$?([A-Z]+\$?\d+)(?::\$?([A-Z]+\$?\d+))?|(?<![A-Z0-9_])\$?([A-Z]+\$?\d+)(?::\$?([A-Z]+\$?\d+))?"
    def ref(match):
        sheet = match.group(1); first = (match.group(2) or match.group(4)).replace('$', ''); last = match.group(3) or match.group(5)
        if last: return f'CELL({sheet!r},{first!r},{last.replace("$", "")!r})'
        return f'CELL({sheet!r},{first!r})'
    expr = re.sub(pattern, ref, expr)
    expr = expr.replace('<>', '!=')
    expr = re.sub(r'(?<![<>!])=(?!=)', '==', expr)
    expr = re.sub(r'\bFALSE\b', 'False', expr); expr = re.sub(r'\bTRUE\b', 'True', expr)
    for i, literal in enumerate(literals): expr = expr.replace(f'__L{i}__', literal)
    expr = re.sub(r'">"\s*&\s*(CELL\([^()]*\))', r"('>'+EXCEL_TEXT(\1))", expr)
    def cell_value(sheet, address):
        sheet = sheet or current_sheet or wb.active.title; key = (sheet, address)
        if key in cache: return cache[key]
        raw = wb[sheet][address].value
        if isinstance(raw, str) and raw.startswith('='):
            if key in stack: raise ValueError('circular formula ' + repr(key))
            value = eval_excel_formula(raw, wb, cache, stack + (key,), sheet); cache[key] = value; return value
        if isinstance(raw, (date, datetime)): return float(to_excel(raw))
        return raw
    def cell(sheet, address, end=None):
        sheet = sheet or current_sheet or wb.active.title
        if end:
            return XRange([[cell_value(sheet, c.coordinate) for c in row] for row in wb[sheet][f'{address}:{end}']])
        return cell_value(sheet, address)
    def stdev_s(*args):
        values = [float(v) for v in flatten(args)]; mean = sum(values) / len(values)
        return (sum((v-mean)**2 for v in values) / (len(values)-1)) ** 0.5
    env = {'CELL': cell, 'IF': lambda condition, yes, no: yes if condition else no,
           'AND': lambda *args: all(flatten(args)), 'OR': lambda *args: any(flatten(args)), 'ROUND': xl_round,
           'SUM': lambda *args: sum((float(v) for v in flatten(args)), 0.0), 'COUNTIF': xcountif, 'COUNTIFS': xcountifs,
           'SUMIF': xsumif, 'SUMIFS': xsumifs, 'COUNTA': lambda *args: sum(1 for v in flatten(args) if v not in (None, '')),
           'AVERAGE': lambda *args: sum(float(v) for v in flatten(args)) / len(flatten(args)),
           'MIN': lambda *args: min(flatten(args)), 'MAX': lambda *args: max(flatten(args)), 'STDEV_S': stdev_s,
           'ABS': abs, 'VLOOKUP': xvlookup, 'LEN': lambda value: len(excel_text(value)), 'EXCEL_TEXT': excel_text}
    return eval(expr, {'__builtins__': {}}, env)
def validate_formula_semantics(wb):
    formulas = [(ws.title, c.coordinate, c.value) for ws in wb for row in ws for c in row if c.data_type == 'f']
    expected_keys = {(s, coord) for (s, coord) in EXPECT}; actual_keys = {(s, coord) for s, coord, _ in formulas}
    assert actual_keys == expected_keys, (sorted(actual_keys-expected_keys)[:5], sorted(expected_keys-actual_keys)[:5])
    cache = {}; errors = []; max_error = 0.0
    for sheet, coord, formula in formulas:
        got = eval_excel_formula(formula, wb, cache, current_sheet=sheet); expected = EXPECT[(sheet, coord)]
        if isinstance(got, str) or isinstance(expected, str):
            if got != expected: errors.append((sheet, coord, expected, got, formula))
            continue
        diff = abs(float(got)-float(expected)); max_error = max(max_error, diff)
        if diff > 1e-7: errors.append((sheet, coord, expected, got, formula))
    assert not errors, errors[:10]
    return max_error

# ------------------------- attachments -------------------------
wb = openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb, "诊断任务书", f"{ENTITY} · 东南亚进入前零基线认知诊断任务书", ["项目", "内容"], [
    ["诊断主体", f"{COMPANY}（品牌：{ENTITY}）"],
    ["市场范围", "印度尼西亚、泰国、越南；均为进入前候选市场"],
    ["基线性质", "零基线认知测绘；无历史品牌认知曲线，不做同比或趋势诊断"],
    ["数据冻结日", FREEZE.isoformat()],
    ["社媒聆听窗口", f"{SOCIAL_START.isoformat()}至{SOCIAL_END.isoformat()}"],
    ["小样本调研窗口", f"{SURVEY_START.isoformat()}至{SURVEY_END.isoformat()}"],
    ["调研单元", "3国×3类受众×5个心智属性=45个单元"],
    ["输出", "东南亚进入前品牌认知基线诊断报告.xlsx"],
    ["平台能力选项数量/顺序以领取时为准", "领题后按form_extra.json索引核对"],
], [28, 112], {4: "yyyy-mm-dd"})
sheet_table(wb, "心智目标与权重", f"{ENTITY} · 进入前心智目标与权重", ["属性ID", "心智属性", "属性权重", "进入后12个月目标认知", "核心语义"], [
    [a, ATTR_NAME[a], ATTR_WEIGHT[a], ATTR_TARGET[a], ATTR_SEMANTIC[a]] for a, _n, _w, _t, _s in ATTRIBUTES
], [12, 18, 12, 20, 72], {3: NUM2, 4: PCT6}, [
    "目标是进入后12个月的门槛型心智目标，不是历史基线；本任务只测进入前差距。"
])
sheet_table(wb, "市场与受众权重", f"{ENTITY} · 市场与受众优先级权重", ["类型", "代码", "名称", "权重", "角色说明"], [
    ["市场", c, COUNTRY_NAME[c], COUNTRY_WEIGHT[c], COUNTRY_ROLE[c]] for c, _cn, _cw, _cr in COUNTRIES
] + [
    ["受众", au, AUD_NAME[au], AUD_WEIGHT[au], AUD_ROLE[au]] for au, _n, _w, _m, _r in AUDIENCES
], [12, 14, 24, 12, 70], {4: NUM2}, [
    "市场权重、受众权重和属性权重分别闭合为1.00；优先级分只用于同一进入前批次内部排序。"
])
wb.save(os.path.join(ATT, "附件01_进入前诊断任务书与心智目标.xlsx"))

wb = openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb, "面板样本", f"{ENTITY} · 东南亚小样本调研面板", ["面板ID", "国家", "受众", "样本量", "无提示品牌回忆人数", "回收方式"], [
    [p[0], COUNTRY_NAME[p[1]], AUD_NAME[p[2]], p[3], p[4], p[5]] for p in PANEL_ROWS
], [18, 16, 22, 12, 20, 38], {4: INT, 5: INT}, [
    "无提示品牌回忆是面板级指标，不按5个心智属性重复计数。小样本只用于进入前方向性诊断。"
])
assoc_rows = []
for u in UNITS:
    assoc_rows.append([u["unit_id"], COUNTRY_NAME[u["country"]], AUD_NAME[u["audience"]], ATTR_NAME[u["attr"]], u["sample_n"], u["assoc_count"]])
sheet_table(wb, "属性联想明细", f"{ENTITY} · 概念卡接触后属性联想明细", ["单元ID", "国家", "受众", "心智属性", "样本量", "联想人数"], assoc_rows,
            [20, 16, 22, 16, 12, 12], {5: INT, 6: INT}, [
    "联想人数来自概念卡接触后的辅助联想题；不是无提示品牌知名度。附件只给原始人数，不预置联想率、差距或结论。"
])
sheet_table(wb, "调研质量说明", f"{ENTITY} · 小样本调研质量说明", ["项目", "说明"], [
    ["抽样约束", "线上母婴社区配额样本；单面板样本量28至64，不作全国人口推断"],
    ["可靠性分层", "样本量≥60系数1.00；45-59系数0.95；30-44系数0.90；<30系数0.85"],
    ["零基线约束", "品牌尚未正式进入三国，认知低不等于产品失败；重点是上市前心智建设缺口"],
    ["禁止用途", "不得用本小样本直接估算市场份额、GMV或全国渗透率"],
], [28, 104])
wb.save(os.path.join(ATT, "附件02_东南亚小样本认知调研明细.xlsx"))

wb = openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb, "声量证据台账", f"{ENTITY} · 东南亚社媒聆听声量证据台账", ["国家", "心智属性", "品牌提及量", "正向提及", "中性提及", "疑虑提及", "语义偏移提及", "情境误配提及", "证据条数", "平台覆盖数", "证据链编号"], [
    [COUNTRY_NAME[k[0]], ATTR_NAME[k[1]], SOCIAL[k]["total"], SOCIAL[k]["positive"], SOCIAL[k]["neutral"], SOCIAL[k]["concern"], SOCIAL[k]["semantic"], SOCIAL[k]["context"], SOCIAL[k]["items"], SOCIAL[k]["platforms"], SOCIAL[k]["evidence_ids"]] for k in KEY_ORDER
], [16, 16, 12, 12, 12, 12, 14, 14, 12, 12, 58], {3: INT, 4: INT, 5: INT, 6: INT, 7: INT, 8: INT, 9: INT, 10: INT}, [
    f"聆听窗口：{SOCIAL_START.isoformat()}至{SOCIAL_END.isoformat()}；来源为公开社媒与电商讨论，品牌尚未正式进入，声量低是预期现象。",
    "语义偏移与情境误配是疑虑提及的子集；剩余疑虑归入其他疑虑，不在附件中预置比率。"
])
sheet_table(wb, "疑虑主题词典", f"{ENTITY} · 跨文化疑虑主题与补强方向", ["国家", "心智属性", "主疑虑主题", "证据补强动作"], [
    [COUNTRY_NAME[k[0]], ATTR_NAME[k[1]], SOCIAL[k]["theme"], SOCIAL[k]["action"]] for k in KEY_ORDER
], [16, 16, 76, 58])
sheet_table(wb, "平台编码说明", f"{ENTITY} · 社媒证据平台编码", ["编码", "平台", "证据类型", "使用限制"], [
    ["TT", "TikTok", "短视频与评论", "只作公开文本证据，不作投放效果推断"],
    ["SH", "Shopee", "商品问答与评价", "只作购买路径和规格讨论证据"],
    ["FB", "Facebook", "母婴社群帖子与评论", "样本偏城市线上人群"],
    ["IG", "Instagram", "图文帖子与评论", "样本偏内容互动人群"],
], [10, 18, 34, 64], None, [
    "证据链编号由国家码、平台码和流水号组成；编号用于追溯证据链，不代表全国声量。"
])
wb.save(os.path.join(ATT, "附件03_社媒聆听声量证据台账.xlsx"))

wb = openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb, "竞品目录", f"{ENTITY} · 东南亚竞品集与类型", ["竞品ID", "竞品名称", "类型", "心智路线", "价格指数", "分销强度"], [
    [comp, COMP_NAME[comp], COMP_TYPE[comp], COMP_ROUTE[comp], COMP_PRICE[comp], COMP_DIST[comp]] for comp, _n, _t, _r, _p, _d in COMPETITORS
], [12, 16, 18, 42, 12, 12], {5: NUM2, 6: NUM2}, [
    "竞品集同时使用国际母婴大牌与本土品牌；与国内成熟市场诊断的竞品集不同。名称为脱敏编码。"
])
comp_rows = []
for r in COMP_ROWS:
    comp_rows.append([COUNTRY_NAME[r["country"]], ATTR_NAME[r["attr"]], r["comp"], COMP_TYPE[r["comp"]], r["score"], r["mentions"], r["price_index"], r["distribution"]])
sheet_table(wb, "竞品认知映射", f"{ENTITY} · 竞品属性认知与声量映射", ["国家", "心智属性", "竞品ID", "竞品类型", "竞品属性认知", "竞品提及量", "价格指数", "分销强度"], comp_rows,
            [16, 16, 12, 18, 16, 14, 12, 12], {5: PCT6, 6: INT, 7: NUM2, 8: NUM2}, [
    "竞品属性认知为同类概念卡调研的脱敏 benchmark；附件不计算领先者、差距或位次。"
])
wb.save(os.path.join(ATT, "附件04_竞品格局与认知映射.xlsx"))

wb = openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb, "诊断规则", f"{ENTITY} · 零基线认知差距诊断规则", ["规则ID", "规则", "口径"], [
    ["RULE-01", "样本可靠性校准", "校准前联想率=联想人数/样本量×可靠性系数；可靠性系数按附件02分层"],
    ["RULE-02", "跨文化偏差罚分", "偏差罚分比例=min(0.08,ROUND((语义偏移+情境误配)/品牌提及量×0.30,4))；展示时乘100为pp"],
    ["RULE-03", "校准后认知", "校准后认知=max(校准前联想率-偏差罚分,0)"],
    ["RULE-04", "目标-实际差距", "差距=进入后12个月目标认知-校准后认知；正值表示落后"],
    ["RULE-05", "差距分级", "≤0达标；0-8pp轻微；8-15pp中度；15-25pp重度；≥25pp极重"],
    ["RULE-06", "竞品差距", "国家×属性层面，竞品领先者认知-棉朵加权校准认知"],
    ["RULE-07", "证据等级", "强：提及≥60且证据≥8条且平台≥3；中：提及≥35且证据≥4条且平台≥2；其余为弱"],
    ["RULE-08", "优先级分", "(正向差距pp×0.65+正向竞品差距pp×0.25+证据风险分)×战略乘数；证据风险强0/中5/弱10"],
    ["RULE-09", "战略乘数", "(属性权重/0.20)×(受众权重/1/3)×(市场权重/1/3)，保留2位"],
    ["RULE-10", "优先级层级", "P0≥50；35≤P1<50；20≤P2<35；P3<20"],
], [12, 28, 112])
sheet_table(wb, "跨文化偏差框架", f"{ENTITY} · 跨文化心智偏差框架", ["偏差维度", "诊断含义", "典型证据", "治理方向"], [
    ["气候使用情境", "湿热气候改变柔软、轻薄、透气等词的使用含义", "棉柔被理解为闷厚；夜用场景担忧", "用本地气候试用证据重写利益点"],
    ["语言语义", "低敏、临床、实证等词的本地语义边界不同", "低敏被误读为医疗功效", "建立三语术语库并做理解测试"],
    ["家庭照护结构", "多代共决策与职场妈妈场景影响亲子情感画面", "祖母/亲属照护内容缺失", "创意画面覆盖多代照护与礼赠场景"],
    ["信任来源", "国际实验数据需要本地专家、认证或社群证据转译", "海外测试缺少本地背书", "本地专家解释与认证标识前置"],
    ["购买可及性", "进口溢价、规格换算、配送和线下触点影响可及心智", "价格档与购买路径不清", "上市前同步设计价格规格和渠道导航"],
], [18, 62, 56, 56])
sheet_table(wb, "治理动作库", f"{ENTITY} · 差距治理动作库", ["心智属性", "治理动作主题", "主责岗位", "验证实验"], [
    [ATTR_NAME[a], ACTION_MAP[a][0], ACTION_MAP[a][1], VALIDATION_MAP[a]] for a, _n, _w, _t, _s in ATTRIBUTES
], [16, 46, 22, 76])
wb.save(os.path.join(ATT, "附件05_跨文化偏差与诊断规则.xlsx"))

# ------------------------- deliverable workbook -------------------------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = "诊断结论总览"
ws.cell(1, 1, f"{ENTITY} · 东南亚进入前品牌认知基线诊断报告").font = TF; ws.merge_cells("A1:D1")
for row, label, val, fmt in [
    (3, "数据冻结日", FREEZE, "yyyy-mm-dd"),
    (4, "调研窗口", f"{SURVEY_START.isoformat()}至{SURVEY_END.isoformat()}", None),
    (5, "社媒窗口", f"{SOCIAL_START.isoformat()}至{SOCIAL_END.isoformat()}", None),
    (6, "基线性质", "零基线；无历史认知序列，不做趋势对比", None),
    (7, "覆盖范围", "3国×3类受众×5个心智属性", None),
]:
    put(ws, row, 1, label, bold=True); put(ws, row, 2, val, fmt=fmt)
for j, h in enumerate(["指标", "结果", "口径", "说明"], 1): put(ws, 9, j, h, bold=True, fill=HDR)
overview_rows = [
    ("诊断单元数", ("=COUNTA('调研单元复算'!A4:A48)", len(UNITS)), INT, "3×3×5", "国家×受众×属性"),
    ("覆盖样本量", ("=SUM('口径说明'!D37:D45)", SAMPLE_TOTAL), INT, "9个面板", "小样本方向性诊断"),
    ("无提示回忆人数", ("=SUM('口径说明'!E37:E45)", UNAIDED_TOTAL), INT, "面板级去重", "不按属性重复计数"),
    ("无提示回忆率", ("=B12/B11", UNAIDED_RATE), PCT6, "回忆人数/样本量", "零基线品牌存在感知"),
    ("平均校准后认知", ("=AVERAGE('调研单元复算'!L4:L48)", MEAN_EFFECTIVE), PCT6, "45单元算术均值", "已乘可靠性并扣偏差罚分"),
    ("平均目标-实际差距", ("=AVERAGE('调研单元复算'!N4:N48)", MEAN_GAP), PCT6, "目标-校准认知", "正值表示落后"),
    ("正向差距单元数", ('=COUNTIF(\'调研单元复算\'!N4:N48,">0")', sum(1 for u in UNITS if u["gap"] > 0)), INT, "差距>0", "需要治理或验证"),
]
for g in GRADE_ORDER:
    overview_rows.append((f"{g}单元数", (f'=COUNTIF(\'调研单元复算\'!Z4:Z48,"{g}")', GRADE_CNT[g]), INT, "差距五级分类", "互斥计数"))
for t in TIER_ORDER:
    overview_rows.append((f"{t}单元数", (f'=COUNTIF(\'调研单元复算\'!AA4:AA48,"{t}")', TIER_CNT[t]), INT, "优先级四级分类", "互斥计数"))
overview_rows += [
    ("品牌社媒提及总量", ("=SUM('声量证据映射'!D4:D18)", TOTAL_MENTIONS), INT, "15个国家×属性组", "进入前低声量"),
    ("疑虑提及量", ("=SUM('声量证据映射'!G4:G18)", CONCERN_MENTIONS), INT, "疑虑子集", "语义/情境/其他"),
    ("疑虑浓度", ("=B27/B26", CONCERN_MENTIONS/TOTAL_MENTIONS), PCT6, "疑虑/品牌提及", "声量证据链"),
    ("语义偏移提及", ("=SUM('声量证据映射'!H4:H18)", SEMANTIC_MENTIONS), INT, "跨文化偏差", "语言语义"),
    ("情境误配提及", ("=SUM('声量证据映射'!I4:I18)", CONTEXT_MENTIONS), INT, "跨文化偏差", "使用情境"),
    ("平均偏差罚分", ("=AVERAGE('声量证据映射'!O4:O18)", MEAN_BIAS), PCT6, "15组算术均值", "上限8pp"),
    ("强证据组数", ('=COUNTIF(\'声量证据映射\'!R4:R18,"强")', EVIDENCE_CNT["强"]), INT, "证据等级", "声量证据链"),
    ("中证据组数", ('=COUNTIF(\'声量证据映射\'!R4:R18,"中")', EVIDENCE_CNT["中"]), INT, "证据等级", "声量证据链"),
    ("弱证据组数", ('=COUNTIF(\'声量证据映射\'!R4:R18,"弱")', EVIDENCE_CNT["弱"]), INT, "证据等级", "声量证据链"),
    ("平均正向竞品差距", ("=AVERAGE('调研单元复算'!T4:T48)", MEAN_COMP_GAP), PCT6, "45单元均值", "领先者-棉朵"),
    ("最高优先级分", ("=MAX('调研单元复算'!X4:X48)", MAX_PRIORITY), NUM2, "优先级公式", "P0/P1排序依据"),
    ("P0/P1合计", ("=B22+B23", TIER_CNT["P0 立即治理"] + TIER_CNT["P1 上市前治理"]), INT, "上市前重点", "立即治理+上市前治理"),
    ("差距等级计数闭合", ("=SUM(B17:B21)", len(UNITS)), INT, "五级合计", "必须=45"),
    ("优先级层级计数闭合", ("=SUM(B22:B25)", len(UNITS)), INT, "四级合计", "必须=45"),
    ("声量闭合差", ("=SUM('声量证据映射'!L4:L18)", 0), INT, "正向+中性+疑虑-总量", "必须=0"),
]
for row, (label, val, fmt, basis, note) in enumerate(overview_rows, 10):
    put(ws, row, 1, label); put(ws, row, 2, val, fmt=fmt); put(ws, row, 3, basis); put(ws, row, 4, note)
autowidth(ws, [30, 18, 34, 54]); wrap_all(ws, 1); ws.freeze_panes = "A10"

# Survey calculation sheet.
ws = wb.create_sheet("调研单元复算")
headers = ["单元ID", "国家", "受众", "心智属性", "国家属性键", "样本量", "联想人数", "原始联想率", "可靠性系数", "校准前联想率", "偏差罚分", "校准后认知", "目标认知", "目标-实际差距", "正向差距", "属性权重", "受众权重", "市场权重", "战略乘数", "正向竞品差距", "证据等级", "证据风险分", "基础优先分", "优先级分", "优先级排名", "差距等级", "优先级层级", "校准认知×样本", "治理动作主题", "责任人"]
ws.cell(1, 1, f"{ENTITY} · 45个调研单元认知差距复算").font = TF; ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers))
for j, h in enumerate(headers, 1): put(ws, 3, j, h, bold=True, fill=HDR)
fmt_map = {6: INT, 7: INT, 8: PCT6, 9: NUM2, 10: PCT6, 11: PCT6, 12: PCT6, 13: PCT6, 14: PCT6, 15: PCT6, 16: NUM2, 17: NUM2, 18: NUM2, 19: NUM2, 20: PCT6, 22: INT, 23: NUM2, 24: NUM2, 25: INT, 28: NUM2}
for row, u in enumerate(UNITS, 4):
    vals = [
        u["unit_id"], COUNTRY_NAME[u["country"]], AUD_NAME[u["audience"]], ATTR_NAME[u["attr"]], u["key"], u["sample_n"], u["assoc_count"],
        (f"=G{row}/F{row}", u["raw"]),
        (f'=IF(F{row}>=60,1,IF(F{row}>=45,0.95,IF(F{row}>=30,0.9,0.85)))', u["reliability"]),
        (f"=H{row}*I{row}", u["pre_adjust"]),
        (f"=VLOOKUP(E{row},'声量证据映射'!$A$4:$U$18,15,FALSE)", u["bias_penalty"]),
        (f"=MAX(J{row}-K{row},0)", u["effective"]),
        u["target"],
        (f"=M{row}-L{row}", u["gap"]),
        (f"=MAX(N{row},0)", u["positive_gap"]),
        u["attr_weight"], u["audience_weight"], u["country_weight"],
        (f"=ROUND((P{row}/0.2)*(Q{row}/(1/3))*(R{row}/(1/3)),2)", u["strategic_multiplier"]),
        (f"=VLOOKUP(E{row},'竞品格局对比'!$A$4:$V$18,12,FALSE)", u["positive_comp_gap"]),
        (f"=VLOOKUP(E{row},'声量证据映射'!$A$4:$U$18,18,FALSE)", u["evidence_grade"]),
        (f'=IF(U{row}="强",0,IF(U{row}="中",5,10))', u["evidence_risk"]),
        (f"=O{row}*100*0.65+T{row}*100*0.25+V{row}", u["base_priority"]),
        (f"=ROUND(W{row}*S{row},2)", u["priority"]),
        (f'=COUNTIF($X$4:$X$48,">"&X{row})+1', u["rank"]),
        (f'=IF(N{row}<=0,"达标",IF(N{row}<0.08,"轻微",IF(N{row}<0.15,"中度",IF(N{row}<0.25,"重度","极重"))))', u["grade"]),
        (f'=IF(X{row}>=50,"P0 立即治理",IF(X{row}>=35,"P1 上市前治理",IF(X{row}>=20,"P2 上线后90天","P3 持续观察")))', u["tier"]),
        (f"=L{row}*F{row}", u["weighted_contrib"]),
        u["action"], u["owner"],
    ]
    for j, v in enumerate(vals, 1): put(ws, row, j, v, fmt=fmt_map.get(j))
autowidth(ws, [20, 14, 20, 14, 24, 10, 10, 13, 12, 13, 12, 13, 12, 15, 12, 11, 11, 11, 11, 14, 11, 11, 12, 11, 11, 11, 16, 14, 38, 20]); wrap_all(ws, 1); ws.freeze_panes = "A4"

# Social evidence sheet.
ws = wb.create_sheet("声量证据映射")
eh = ["国家属性键", "国家", "心智属性", "品牌提及量", "正向提及", "中性提及", "疑虑提及", "语义偏移提及", "情境误配提及", "证据条数", "平台覆盖数", "提及闭合差", "其他疑虑", "偏移合计率", "偏差罚分", "疑虑浓度", "正向率", "证据等级", "主疑虑主题", "证据链编号", "证据补强动作"]
ws.cell(1, 1, f"{ENTITY} · 社媒聆听声量证据链映射").font = TF; ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(eh))
for j, h in enumerate(eh, 1): put(ws, 3, j, h, bold=True, fill=HDR)
efmts = {4: INT, 5: INT, 6: INT, 7: INT, 8: INT, 9: INT, 10: INT, 11: INT, 12: INT, 13: INT, 14: PCT6, 15: PCT6, 16: PCT6, 17: PCT6}
for row, key in enumerate(KEY_ORDER, 4):
    s = SOCIAL[key]
    vals = [s["key"], COUNTRY_NAME[key[0]], ATTR_NAME[key[1]], s["total"], s["positive"], s["neutral"], s["concern"], s["semantic"], s["context"], s["items"], s["platforms"],
            (f"=D{row}-E{row}-F{row}-G{row}", 0),
            (f"=G{row}-H{row}-I{row}", s["other_concern"]),
            (f"=(H{row}+I{row})/D{row}", s["mismatch_ratio"]),
            (f"=MIN(0.08,ROUND((H{row}+I{row})/D{row}*0.3,4))", s["penalty"]),
            (f"=G{row}/D{row}", s["concern_ratio"]),
            (f"=E{row}/D{row}", s["positive_ratio"]),
            (f'=IF(AND(D{row}>=60,J{row}>=8,K{row}>=3),"强",IF(AND(D{row}>=35,J{row}>=4,K{row}>=2),"中","弱"))', s["grade"]),
            s["theme"], s["evidence_ids"], s["action"]]
    for j, v in enumerate(vals, 1): put(ws, row, j, v, fmt=efmts.get(j))
put(ws, 21, 1, "合计", bold=True)
for col, val in [(4, TOTAL_MENTIONS), (5, POSITIVE_MENTIONS), (6, NEUTRAL_MENTIONS), (7, CONCERN_MENTIONS), (8, SEMANTIC_MENTIONS), (9, CONTEXT_MENTIONS), (10, EVIDENCE_ITEMS), (12, 0), (13, OTHER_CONCERNS)]:
    L = get_column_letter(col); put(ws, 21, col, (f"=SUM({L}4:{L}18)", val), fmt=INT, bold=True)
put(ws, 23, 1, "声量闭合", bold=True)
put(ws, 23, 2, ("=D21-E21-F21-G21", 0), fmt=INT)
put(ws, 23, 3, ("=H21+I21+M21-G21", 0), fmt=INT)
put(ws, 23, 4, ("=IF(AND(B23=0,C23=0),\"通过\",\"失败\")", "通过"))
autowidth(ws, [24, 14, 14, 12, 10, 10, 10, 13, 13, 10, 11, 11, 10, 12, 12, 12, 12, 10, 58, 46, 46]); wrap_all(ws, 1); ws.freeze_panes = "A4"

# Competitor comparison sheet.
ws = wb.create_sheet("竞品格局对比")
ch = ["国家属性键", "国家", "心智属性", "I1认知", "I2认知", "L1认知", "L2认知", "领先者认知", "领先者", "棉朵加权认知", "竞品差距", "正向竞品差距", "I1提及", "I2提及", "L1提及", "L2提及", "竞品提及合计", "品牌提及量", "品牌SOV", "领先者提及", "领先者SOV", "格局说明"]
ws.cell(1, 1, f"{ENTITY} · 国际母婴大牌与本土品牌竞品格局对比").font = TF; ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(ch))
for j, h in enumerate(ch, 1): put(ws, 3, j, h, bold=True, fill=HDR)
cfmts = {4: PCT6, 5: PCT6, 6: PCT6, 7: PCT6, 8: PCT6, 10: PCT6, 11: PCT6, 12: PCT6, 13: INT, 14: INT, 15: INT, 16: INT, 17: INT, 18: INT, 19: PCT6, 20: INT, 21: PCT6}
for row, key in enumerate(KEY_ORDER, 4):
    c, a = key; comp = CA_COMP[key]; s = SOCIAL[key]
    cname, aname = COUNTRY_NAME[c], ATTR_NAME[a]
    scores = SCORE_MATRIX[key]; mentions = comp["mentions"]
    weighted_formula = (f"=SUMIFS('调研单元复算'!$AB$4:$AB$48,'调研单元复算'!$B$4:$B$48,\"{cname}\",'调研单元复算'!$D$4:$D$48,\"{aname}\")/"
                        f"SUMIFS('调研单元复算'!$F$4:$F$48,'调研单元复算'!$B$4:$B$48,\"{cname}\",'调研单元复算'!$D$4:$D$48,\"{aname}\")")
    leader_formula = f'=IF(D{row}=H{row},"国际母婴大牌I1",IF(E{row}=H{row},"国际母婴大牌I2",IF(F{row}=H{row},"本土品牌L1","本土品牌L2")))'
    leader_mention_formula = f'=IF(D{row}=H{row},M{row},IF(E{row}=H{row},N{row},IF(F{row}=H{row},O{row},P{row})))'
    vals = [s["key"], cname, aname, scores["I1"], scores["I2"], scores["L1"], scores["L2"],
            (f"=MAX(D{row}:G{row})", comp["leader_score"]),
            (leader_formula, comp["leader_name"]),
            (weighted_formula, comp["brand_score"]),
            (f"=H{row}-J{row}", comp["comp_gap"]),
            (f"=MAX(K{row},0)", comp["positive_comp_gap"]),
            mentions["I1"], mentions["I2"], mentions["L1"], mentions["L2"],
            (f"=SUM(M{row}:P{row})", comp["total_comp_mentions"]),
            (f"=VLOOKUP(A{row},'声量证据映射'!$A$4:$U$18,4,FALSE)", comp["brand_mentions"]),
            (f"=R{row}/(R{row}+Q{row})", comp["brand_sov"]),
            (leader_mention_formula, comp["leader_mentions"]),
            (f"=T{row}/(R{row}+Q{row})", comp["leader_sov"]),
            "国际大牌占安全/低敏/实证心智，本土品牌占亲子/可及心智" if a in ("A1", "A2", "A3") else "本土品牌在本土场景和购买路径上更接近用户"]
    for j, v in enumerate(vals, 1): put(ws, row, j, v, fmt=cfmts.get(j))
put(ws, 21, 1, "汇总校验", bold=True); ws.merge_cells("A21:H21")
put(ws, 22, 1, "国家×属性组数"); put(ws, 22, 2, ("=COUNTA(A4:A18)", len(KEY_ORDER)), fmt=INT)
put(ws, 22, 3, "平均品牌SOV"); put(ws, 22, 4, ("=AVERAGE(S4:S18)", sum(CA_COMP[k]["brand_sov"] for k in KEY_ORDER)/len(KEY_ORDER)), fmt=PCT6)
put(ws, 22, 5, "平均正向竞品差距"); put(ws, 22, 6, ("=AVERAGE(L4:L18)", sum(CA_COMP[k]["positive_comp_gap"] for k in KEY_ORDER)/len(KEY_ORDER)), fmt=PCT6)
put(ws, 24, 1, "竞品明细快照（输入只读镜像）", bold=True); ws.merge_cells("A24:H24")
for j, h in enumerate(["国家", "心智属性", "竞品ID", "类型", "属性认知", "提及量", "价格指数", "分销强度"], 1): put(ws, 25, j, h, bold=True, fill=HDR)
for row, r in enumerate(COMP_ROWS, 26):
    vals = [COUNTRY_NAME[r["country"]], ATTR_NAME[r["attr"]], r["comp"], COMP_TYPE[r["comp"]], r["score"], r["mentions"], r["price_index"], r["distribution"]]
    for j, v in enumerate(vals, 1): put(ws, row, j, v, fmt={5: PCT6, 6: INT, 7: NUM2, 8: NUM2}.get(j))
autowidth(ws, [24, 14, 14, 11, 11, 11, 11, 12, 20, 14, 12, 14, 10, 10, 10, 10, 14, 12, 12, 12, 12, 64]); wrap_all(ws, 1); ws.freeze_panes = "A4"

# Cross-cultural diagnosis sheet.
ws = wb.create_sheet("跨文化偏差诊断")
xh = ["国家属性键", "国家", "心智属性", "语义偏移提及", "情境误配提及", "疑虑提及", "品牌提及量", "偏差罚分", "主导偏差", "偏差严重度", "疑虑浓度", "证据等级", "解释风险", "修正信息", "验证方法"]
ws.cell(1, 1, f"{ENTITY} · 跨文化心智偏差诊断").font = TF; ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(xh))
for j, h in enumerate(xh, 1): put(ws, 3, j, h, bold=True, fill=HDR)
CULTURE_COPY = {
    "A1": ("湿热气候下柔软/轻薄/透气的语义边界", "把“棉柔安全”改写为湿热场景可验证的透气、干爽和柔软证据", VALIDATION_MAP["A1"]),
    "A2": ("低敏表述与医疗功效之间的合规边界", "用本地语言解释低敏测试、适用人群和非医疗属性", VALIDATION_MAP["A2"]),
    "A3": ("海外实验数据缺少本地信任转译", "把检测方法、样本、机构和本地专家解释放在同一证据链", VALIDATION_MAP["A3"]),
    "A4": ("多代照护与礼赠场景未进入品牌画面", "用家庭共决策、满月礼赠和职场妈妈场景重写创意", VALIDATION_MAP["A4"]),
    "A5": ("价格、规格、配送和触点共同影响可及心智", "先解决规格换算、价格带和购买路径，再放大传播", VALIDATION_MAP["A5"]),
}
sev_counts = Counter()
xfmts = {4: INT, 5: INT, 6: INT, 7: INT, 8: PCT6, 11: PCT6}
for row, key in enumerate(KEY_ORDER, 4):
    s = SOCIAL[key]; sev = "高" if s["penalty"] >= 0.06 else "中" if s["penalty"] >= 0.04 else "低"; sev_counts[sev] += 1
    dom = "语义偏移" if s["semantic"] >= s["context"] else "情境误配"
    risk, correction, validation = CULTURE_COPY[key[1]]
    vals = [s["key"], COUNTRY_NAME[key[0]], ATTR_NAME[key[1]],
            (f"='声量证据映射'!H{row}", s["semantic"]), (f"='声量证据映射'!I{row}", s["context"]),
            (f"='声量证据映射'!G{row}", s["concern"]), (f"='声量证据映射'!D{row}", s["total"]),
            (f"='声量证据映射'!O{row}", s["penalty"]),
            (f'=IF(D{row}>=E{row},"语义偏移","情境误配")', dom),
            (f'=IF(H{row}>=0.06,"高",IF(H{row}>=0.04,"中","低"))', sev),
            (f"=F{row}/G{row}", s["concern_ratio"]),
            (f"='声量证据映射'!R{row}", s["grade"]),
            risk, correction, validation]
    for j, v in enumerate(vals, 1): put(ws, row, j, v, fmt=xfmts.get(j))
put(ws, 21, 1, "严重度统计", bold=True); ws.merge_cells("A21:D21")
for row, sev in enumerate(["高", "中", "低"], 22):
    put(ws, row, 1, sev); put(ws, row, 2, (f'=COUNTIF($J$4:$J$18,"{sev}")', sev_counts[sev]), fmt=INT); put(ws, row, 3, (f"=B{row}/15", sev_counts[sev]/15), fmt=PCT6)
put(ws, 25, 1, "合计", bold=True); put(ws, 25, 2, ("=SUM(B22:B24)", len(KEY_ORDER)), fmt=INT, bold=True)
autowidth(ws, [24, 14, 14, 13, 13, 11, 12, 12, 13, 12, 12, 11, 56, 64, 52]); wrap_all(ws, 1); ws.freeze_panes = "A4"

# Priority queue sheet.
ws = wb.create_sheet("差距分级与优先级")
qh = ["优先级排名", "单元ID", "国家", "受众", "心智属性", "校准后认知", "目标-实际差距", "差距等级", "正向竞品差距", "证据等级", "优先级分", "优先级层级", "治理动作主题", "责任人", "治理时限"]
ws.cell(1, 1, f"{ENTITY} · 认知差距分级与治理优先级队列").font = TF; ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(qh))
for j, h in enumerate(qh, 1): put(ws, 3, j, h, bold=True, fill=HDR)
time_map = {"P0 立即治理": "冻结后30天内", "P1 上市前治理": "上市前", "P2 上线后90天": "上线后90天", "P3 持续观察": "季度复盘"}
qfmts = {1: INT, 6: PCT6, 7: PCT6, 9: PCT6, 11: NUM2}
for row, u in enumerate(TOP_UNITS, 4):
    vals = [
        (f"=VLOOKUP($B{row},'调研单元复算'!$A$4:$AD$48,25,FALSE)", u["rank"]), u["unit_id"],
        (f"=VLOOKUP($B{row},'调研单元复算'!$A$4:$AD$48,2,FALSE)", COUNTRY_NAME[u["country"]]),
        (f"=VLOOKUP($B{row},'调研单元复算'!$A$4:$AD$48,3,FALSE)", AUD_NAME[u["audience"]]),
        (f"=VLOOKUP($B{row},'调研单元复算'!$A$4:$AD$48,4,FALSE)", ATTR_NAME[u["attr"]]),
        (f"=VLOOKUP($B{row},'调研单元复算'!$A$4:$AD$48,12,FALSE)", u["effective"]),
        (f"=VLOOKUP($B{row},'调研单元复算'!$A$4:$AD$48,14,FALSE)", u["gap"]),
        (f"=VLOOKUP($B{row},'调研单元复算'!$A$4:$AD$48,26,FALSE)", u["grade"]),
        (f"=VLOOKUP($B{row},'调研单元复算'!$A$4:$AD$48,20,FALSE)", u["positive_comp_gap"]),
        (f"=VLOOKUP($B{row},'调研单元复算'!$A$4:$AD$48,21,FALSE)", u["evidence_grade"]),
        (f"=VLOOKUP($B{row},'调研单元复算'!$A$4:$AD$48,24,FALSE)", u["priority"]),
        (f"=VLOOKUP($B{row},'调研单元复算'!$A$4:$AD$48,27,FALSE)", u["tier"]),
        (f"=VLOOKUP($B{row},'调研单元复算'!$A$4:$AD$48,29,FALSE)", u["action"]),
        (f"=VLOOKUP($B{row},'调研单元复算'!$A$4:$AD$48,30,FALSE)", u["owner"]),
        time_map[u["tier"]],
    ]
    for j, v in enumerate(vals, 1): put(ws, row, j, v, fmt=qfmts.get(j))
put(ws, 51, 1, "层级闭合", bold=True); ws.merge_cells("A51:D51")
for j, h in enumerate(["优先级层级", "数量", "占比", "闭合说明"], 1): put(ws, 52, j, h, bold=True, fill=HDR)
for row, tier in enumerate(TIER_ORDER, 53):
    put(ws, row, 1, tier); put(ws, row, 2, (f'=COUNTIF($L$4:$L$48,"{tier}")', TIER_CNT[tier]), fmt=INT); put(ws, row, 3, (f"=B{row}/45", TIER_CNT[tier]/45), fmt=PCT6); put(ws, row, 4, "互斥层级")
put(ws, 57, 1, "合计", bold=True); put(ws, 57, 2, ("=SUM(B53:B56)", len(UNITS)), fmt=INT, bold=True); put(ws, 57, 3, ("=SUM(C53:C56)", 1.0), fmt=PCT6, bold=True)
put(ws, 59, 1, "差距等级闭合", bold=True); ws.merge_cells("A59:D59")
for row, grade in enumerate(GRADE_ORDER, 60):
    put(ws, row, 1, grade); put(ws, row, 2, (f'=COUNTIF($H$4:$H$48,"{grade}")', GRADE_CNT[grade]), fmt=INT); put(ws, row, 3, (f"=B{row}/45", GRADE_CNT[grade]/45), fmt=PCT6)
put(ws, 65, 1, "合计", bold=True); put(ws, 65, 2, ("=SUM(B60:B64)", len(UNITS)), fmt=INT, bold=True)
autowidth(ws, [12, 20, 14, 20, 14, 13, 15, 11, 14, 11, 11, 16, 42, 20, 16]); wrap_all(ws, 1); ws.freeze_panes = "A4"

# Governance recommendation sheet.
ws = wb.create_sheet("治理建议矩阵")
gh = ["心智属性", "平均目标差距", "重度及以上单元数", "P0/P1单元数", "平均偏差罚分", "平均正向竞品差距", "证据链短板", "根因假设", "上市前治理动作", "验证实验", "责任协同", "90天认知提升目标"]
ws.cell(1, 1, f"{ENTITY} · 认知差距治理建议矩阵").font = TF; ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(gh))
for j, h in enumerate(gh, 1): put(ws, 3, j, h, bold=True, fill=HDR)
ROOT_CAUSE = {
    "A1": "产品概念能激发安全联想，但湿热气候让柔软利益点产生闷厚反义",
    "A2": "低敏语义在三国语言中与医疗功效、认证权威之间边界不清",
    "A3": "海外实验数据未被本地专家和本地语境转译，证据链断裂",
    "A4": "现有亲子画面偏单一核心家庭，未覆盖多代照护、礼赠和职场妈妈场景",
    "A5": "价格、规格、配送和线下触点信息缺口共同放大进口品牌距离感",
}
EVIDENCE_SHORT = {}
GOV_TARGET = {"A1": 0.06, "A2": 0.12, "A3": 0.14, "A4": 0.08, "A5": 0.16}
gfmts = {2: PCT6, 3: INT, 4: INT, 5: PCT6, 6: PCT6, 12: PCT6}
attr_gap_heavy = {}
attr_p01 = {}
attr_comp_avg = {}
for row, (a, an, aw, target, semantic) in enumerate(ATTRIBUTES, 4):
    attr_units = [u for u in UNITS if u["attr"] == a]
    attr_gap_heavy[a] = sum(1 for u in attr_units if u["grade"] in ("重度", "极重"))
    attr_p01[a] = sum(1 for u in attr_units if u["tier"] in ("P0 立即治理", "P1 上市前治理"))
    attr_comp_avg[a] = sum(u["positive_comp_gap"] for u in attr_units) / len(attr_units)
    weak_or_mid = sum(1 for c, _cn, _cw, _cr in COUNTRIES if SOCIAL[(c, a)]["grade"] != "强")
    EVIDENCE_SHORT[a] = f"{weak_or_mid}/3个国家证据不足强级；需补强本地证据链"
    vals = [an,
        (f"=SUMIFS('调研单元复算'!$N$4:$N$48,'调研单元复算'!$D$4:$D$48,\"{an}\")/COUNTIFS('调研单元复算'!$D$4:$D$48,\"{an}\")", ATTR_MEAN_GAP[a]),
        (f"=COUNTIFS('调研单元复算'!$D$4:$D$48,\"{an}\",'调研单元复算'!$Z$4:$Z$48,\"重度\")+COUNTIFS('调研单元复算'!$D$4:$D$48,\"{an}\",'调研单元复算'!$Z$4:$Z$48,\"极重\")", attr_gap_heavy[a]),
        (f"=COUNTIFS('调研单元复算'!$D$4:$D$48,\"{an}\",'调研单元复算'!$AA$4:$AA$48,\"P0 立即治理\")+COUNTIFS('调研单元复算'!$D$4:$D$48,\"{an}\",'调研单元复算'!$AA$4:$AA$48,\"P1 上市前治理\")", attr_p01[a]),
        (f"=SUMIFS('调研单元复算'!$K$4:$K$48,'调研单元复算'!$D$4:$D$48,\"{an}\")/COUNTIFS('调研单元复算'!$D$4:$D$48,\"{an}\")", ATTR_MEAN_BIAS[a]),
        (f"=SUMIFS('调研单元复算'!$T$4:$T$48,'调研单元复算'!$D$4:$D$48,\"{an}\")/COUNTIFS('调研单元复算'!$D$4:$D$48,\"{an}\")", attr_comp_avg[a]),
        EVIDENCE_SHORT[a], ROOT_CAUSE[a], ACTION_MAP[a][0], VALIDATION_MAP[a], f"{ACTION_MAP[a][1]}牵头；品牌营销经理复核；VOC分析师补证据", GOV_TARGET[a]]
    for j, v in enumerate(vals, 1): put(ws, row, j, v, fmt=gfmts.get(j))
put(ws, 11, 1, "治理组合原则", bold=True); ws.merge_cells("A11:L11")
for j, h in enumerate(["原则", "说明"], 1): put(ws, 12, j, h, bold=True, fill=HDR)
gov_notes = [
    ("先验证再放大", "弱证据组不直接作为大规模传播结论；先做小样本验证和补采。"),
    ("先可及后心智", "本地可及是进入前门槛，价格规格与购买路径不清会抵消安全/低敏传播。"),
    ("国际与本土双锚点", "安全/低敏/实证对标国际大牌，亲子/可及必须同时对标本土品牌。"),
    ("零基线解释", "本报告不评价品牌衰退，只评估进入前起点、差距和治理顺序。"),
]
for row, (a, b) in enumerate(gov_notes, 13): put(ws, row, 1, a); put(ws, row, 2, b); ws.merge_cells(start_row=row, start_column=2, end_row=row, end_column=12)
autowidth(ws, [14, 14, 16, 14, 14, 16, 42, 66, 46, 58, 50, 14]); wrap_all(ws, 1); ws.freeze_panes = "A4"

# Method and source snapshot sheet.
ws = wb.create_sheet("口径说明")
ws.cell(1, 1, f"{ENTITY} · 诊断口径、权重与源数据快照").font = TF; ws.merge_cells("A1:H1")
for j, h in enumerate(["规则", "说明"], 1): put(ws, 3, j, h, bold=True, fill=HDR)
notes = [
    ("零基线", "进入前无历史认知序列；本报告只测起点，不做趋势、同比或衰退判断"),
    ("调研单元", "3国×3类受众×5个心智属性=45个单元；无提示回忆只在9个面板计一次"),
    ("可靠性", "样本量≥60系数1.00；45-59系数0.95；30-44系数0.90；<30系数0.85"),
    ("偏差罚分", "比例口径min(0.08,(语义偏移+情境误配)/品牌提及量×0.30)，Decimal+ROUND_HALF_UP保留4位；展示时乘100为pp"),
    ("差距分级", "≤0达标；0-8pp轻微；8-15pp中度；15-25pp重度；≥25pp极重"),
    ("竞品对比", "国家×属性层面取4家竞品最高认知为领先者；领先者-棉朵加权校准认知"),
    ("证据等级", "强：提及≥60且证据≥8条且平台≥3；中：提及≥35且证据≥4条且平台≥2；其余为弱"),
    ("优先级", "(正向差距pp×0.65+正向竞品差距pp×0.25+证据风险)×战略乘数；P0≥50/P1≥35/P2≥20/P3<20"),
    ("统计精度", "认知、差距、罚分与SOV均按0.000000%显示；计数闭合差必须为0"),
    ("平台能力选项数量/顺序以领取时为准", "按form_extra.json索引核对"),
]
for row, (a, b) in enumerate(notes, 4): put(ws, row, 1, a); put(ws, row, 2, b); ws.merge_cells(start_row=row, start_column=2, end_row=row, end_column=8)
ws.cell(15, 1, "心智属性目标快照").font = TF; ws.merge_cells("A15:H15")
for j, h in enumerate(["属性ID", "心智属性", "属性权重", "目标认知", "核心语义"], 1): put(ws, 16, j, h, bold=True, fill=HDR)
for row, (a, an, aw, target, semantic) in enumerate(ATTRIBUTES, 17):
    for j, v in enumerate([a, an, aw, target, semantic], 1): put(ws, row, j, v, fmt={3: NUM2, 4: PCT6}.get(j))
ws.cell(23, 1, "市场权重快照").font = TF; ws.merge_cells("A23:D23")
for j, h in enumerate(["国家ID", "国家", "市场权重", "进入角色"], 1): put(ws, 24, j, h, bold=True, fill=HDR)
for row, (c, cn, cw, role) in enumerate(COUNTRIES, 25):
    for j, v in enumerate([c, cn, cw, role], 1): put(ws, row, j, v, fmt=NUM2 if j == 3 else None)
ws.cell(29, 1, "受众权重快照").font = TF; ws.merge_cells("A29:D29")
for j, h in enumerate(["受众ID", "受众", "受众权重", "样本角色"], 1): put(ws, 30, j, h, bold=True, fill=HDR)
for row, (au, an, aw, mod, role) in enumerate(AUDIENCES, 31):
    for j, v in enumerate([au, an, aw, role], 1): put(ws, row, j, v, fmt=NUM2 if j == 3 else None)
ws.cell(35, 1, "面板样本快照（附件02只读镜像）").font = TF; ws.merge_cells("A35:H35")
for j, h in enumerate(["面板ID", "国家", "受众", "样本量", "无提示回忆人数", "回收方式"], 1): put(ws, 36, j, h, bold=True, fill=HDR)
for row, p in enumerate(PANEL_ROWS, 37):
    vals = [p[0], COUNTRY_NAME[p[1]], AUD_NAME[p[2]], p[3], p[4], p[5]]
    for j, v in enumerate(vals, 1): put(ws, row, j, v, fmt=INT if j in (4, 5) else None)
ws.cell(48, 1, "权重闭合校验").font = TF; ws.merge_cells("A48:E48")
for j, h in enumerate(["校验项", "合计", "目标", "差异", "结果"], 1): put(ws, 49, j, h, bold=True, fill=HDR)
weight_checks = [
    ("属性权重", "=SUM(C17:C21)", 1.0, "目标1.00"),
    ("市场权重", "=SUM(C25:C27)", 1.0, "目标1.00"),
    ("受众权重", "=SUM(C31:C33)", 1.0, "目标1.00"),
]
for row, (name, formula, val, note) in enumerate(weight_checks, 50):
    put(ws, row, 1, name); put(ws, row, 2, (formula, val), fmt=NUM2); put(ws, row, 3, 1.0, fmt=NUM2); put(ws, row, 4, (f"=ROUND(B{row}-C{row},2)", 0), fmt=INT); put(ws, row, 5, (f'=IF(D{row}=0,"通过","失败")', "通过"))
autowidth(ws, [28, 22, 14, 14, 22, 42, 18, 18]); wrap_all(ws, 1)

# Save and independent readback validation.
deliverable_name = "东南亚进入前品牌认知基线诊断报告.xlsx"
path = os.path.join(DEL, deliverable_name)
formula_count = len(EXPECT)
formula_semantics_max_error = validate_formula_semantics(wb)
save_cached(wb, path)
wv = openpyxl.load_workbook(path, data_only=True)
wf = openpyxl.load_workbook(path, data_only=False)
actual_formulas = sum(1 for s in wf for row in s for c in row if c.data_type == "f")
assert actual_formulas == formula_count, (actual_formulas, formula_count)
errors = []
for (s, coord), exp in EXPECT.items():
    got = wv[s][coord].value
    if isinstance(got, datetime): got = float(to_excel(got.date()))
    elif isinstance(got, date): got = float(to_excel(got))
    ok = (got == exp) if isinstance(exp, str) else (got is not None and abs(float(got)-float(exp)) < 1e-8)
    if not ok: errors.append((s, coord, exp, got))
assert not errors, errors[:10]
# Recompute priority tiers from read-back evidence fields.
detail = wv["调研单元复算"]
for idx, u in enumerate(UNITS, 4):
    assert detail.cell(idx, 24).value == u["priority"]
    assert detail.cell(idx, 26).value == u["grade"]
    assert detail.cell(idx, 27).value == u["tier"]
assert sum(wv["差距分级与优先级"].cell(r, 2).value for r in range(53, 57)) == len(UNITS)
assert sum(wv["差距分级与优先级"].cell(r, 2).value for r in range(60, 65)) == len(UNITS)
assert all(wv["声量证据映射"].cell(r, 12).value == 0 for r in range(4, 19))
# XML cache presence.
ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"; cached = 0
with zipfile.ZipFile(path) as z:
    for fn in z.namelist():
        if fn.startswith("xl/worksheets/sheet") and fn.endswith(".xml"):
            root = ET.fromstring(z.read(fn))
            for c in root.iter(f"{{{ns}}}c"):
                if c.find(f"{{{ns}}}f") is not None:
                    assert c.find(f"{{{ns}}}v") is not None, (fn, c.attrib)
                    cached += 1
assert cached == formula_count, (cached, formula_count)

# ------------------------- stats, spec, docs and forbidden-brand scan -------------------------
CLOSURE_DIFFS = {
    "survey_cells": len(UNITS) - len(COUNTRIES)*len(AUDIENCES)*len(ATTRIBUTES),
    "grade_count": sum(GRADE_CNT.values()) - len(UNITS),
    "tier_count": sum(TIER_CNT.values()) - len(UNITS),
    "evidence_group_count": sum(EVIDENCE_CNT.values()) - len(KEY_ORDER),
    "social_mentions": POSITIVE_MENTIONS + NEUTRAL_MENTIONS + CONCERN_MENTIONS - TOTAL_MENTIONS,
    "concern_split": SEMANTIC_MENTIONS + CONTEXT_MENTIONS + OTHER_CONCERNS - CONCERN_MENTIONS,
    "country_weight": sum(COUNTRY_WEIGHT.values()) - 1,
    "audience_weight": sum(AUD_WEIGHT.values()) - 1,
    "attribute_weight": sum(ATTR_WEIGHT.values()) - 1,
    "competitor_rows": len(COMP_ROWS) - len(KEY_ORDER)*len(COMPETITORS),
}
assert all(v == 0 for v in CLOSURE_DIFFS.values()), CLOSURE_DIFFS
TODAY = date.today().isoformat()

def ids_by(counter_key, value):
    return "、".join(u["unit_id"] for u in UNITS if u[counter_key] == value)
def pct6_count(n, den):
    return pct6(D(n) / D(den))
grade_text = "、".join(f"{g}{GRADE_CNT[g]}" for g in GRADE_ORDER)
tier_text = "、".join(f"{t}{TIER_CNT[t]}" for t in TIER_ORDER)
evidence_text = "、".join(f"{e}{EVIDENCE_CNT[e]}" for e in EVIDENCE_ORDER)
top5 = TOP_UNITS[:5]
top5_text = "；".join(f"{x['unit_id']}优先级{x['priority']:.2f}" for x in top5)
leader_type_counts = Counter("国际母婴大牌" if CA_COMP[k]["leader"].startswith("I") else "本土品牌" for k in KEY_ORDER)

skill_desc = "品牌定位与传播规划工作流是「品牌营销」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖品牌定位与心智目标设定、传播渠道策略规划、品牌认知差距诊断、传播内容与预算执行、效果复盘的全链路管理。"
roles = "品牌营销经理、品牌策略专员、消费者洞察分析师、VOC分析师、市场部经理"
ability_options = "品牌认知差距量化分析 ||| 目标-实际差距分级 ||| 优先级分排序 ||| 竞品认知对比 ||| 声量证据链映射 ||| 差距治理建议输出 [6/6]"

prompt = f"""你是{ENTITY}品牌策略专员。公司计划于2027年进入东南亚市场，数据冻结日为2026-11-15。管理层需要在进入前完成印度尼西亚、泰国、越南三国的零基线品牌认知测绘，输出《东南亚进入前品牌认知基线诊断报告.xlsx》，用于判断上市前心智建设重点、证据补强顺序和竞品对标口径。

现提供：附件01进入前诊断任务书与心智目标（3国、3类受众、5个心智属性、目标认知与权重）；附件02东南亚小样本认知调研明细（9个面板、45个单元、样本量、联想人数、无提示回忆）；附件03社媒聆听声量证据台账（15组国家×属性的提及、疑虑、语义偏移、情境误配和证据链编号）；附件04竞品格局与认知映射（2个国际母婴大牌+2个本土品牌）；附件05跨文化偏差与诊断规则。

请完成：①按3国×3类受众×5属性共45个单元复算原始联想率、样本可靠性校准、跨文化偏差罚分和校准后认知；②用进入后12个月目标认知减校准后认知，按≤0达标、0-8pp轻微、8-15pp中度、15-25pp重度、≥25pp极重完成目标-实际差距分级；③在国家×属性层面用样本量加权棉朵认知，与国际母婴大牌和本土品牌领先者对比，计算竞品差距与品牌SOV；④把语义偏移、情境误配、疑虑浓度、证据条数、平台覆盖和证据链编号映射到每个国家×属性组，判定强/中/弱证据等级；⑤按“正向差距pp×0.65+正向竞品差距pp×0.25+证据风险分”乘战略乘数计算优先级分并排序，层级为P0≥50、35≤P1<50、20≤P2<35、P3<20；⑥输出按属性聚合的治理建议、验证实验、责任协同和90天目标KPI，并完成计数、声量、权重、竞品行数和优先级层级勾稽。

注意：本题是进入前零基线诊断，不做历史趋势、同比或衰退判断；小样本调研只作方向性诊断，不得外推市场份额或GMV；所有比率用比例存储并保留6位小数百分比，优先级分保留2位，所有数字须可由附件01~05独立复算。"""

golden = f"""《东南亚进入前品牌认知基线诊断报告》目标结论
（{ENTITY} · 印度尼西亚/泰国/越南 · 数据冻结日2026-11-15）

一、零基线总体结论
45个调研单元覆盖3国×3类受众×5个心智属性，9个面板样本量合计{SAMPLE_TOTAL}人。无提示品牌回忆{UNAIDED_TOTAL}人，回忆率{pct6(UNAIDED_RATE)}，符合进入前零基线特征。概念卡接触后平均原始联想率{pct6(MEAN_RAW)}；经样本可靠性校准并扣跨文化偏差罚分后，平均校准后认知{pct6(MEAN_EFFECTIVE)}，平均目标-实际差距{pp6(MEAN_GAP)}，加权正向差距{pp2(WEIGHTED_POS_GAP)}。

二、目标-实际差距分级
差距分级闭合为{grade_text}，合计45个单元。安全温和因概念卡联想较强，出现{GRADE_CNT['达标']}个达标单元；低敏专业、科学实证和本地可及是主要缺口，属性平均差距分别为{pp2(ATTR_MEAN_GAP['A2'])}、{pp2(ATTR_MEAN_GAP['A3'])}、{pp2(ATTR_MEAN_GAP['A5'])}。越南平均差距{pp2(COUNTRY_MEAN_GAP['VN'])}高于印度尼西亚{pp2(COUNTRY_MEAN_GAP['ID'])}和泰国{pp2(COUNTRY_MEAN_GAP['TH'])}。

三、跨文化心智偏差
社媒聆听共捕获品牌提及{TOTAL_MENTIONS}条，其中正向{POSITIVE_MENTIONS}条、中性{NEUTRAL_MENTIONS}条、疑虑{CONCERN_MENTIONS}条，闭合差0。疑虑中语义偏移{SEMANTIC_MENTIONS}条、情境误配{CONTEXT_MENTIONS}条、其他疑虑{OTHER_CONCERNS}条。平均偏差罚分{pp6(MEAN_BIAS)}；高严重度{sev_counts['高']}组、中严重度{sev_counts['中']}组、低严重度{sev_counts['低']}组。主要偏差集中在低敏语义、实证背书、湿热使用情境、多代照护画面和价格规格/购买路径。

四、竞品格局对比
竞品集包含2个国际母婴大牌与2个本土品牌。15个国家×属性组中，国际母婴大牌领先{leader_type_counts['国际母婴大牌']}组，本土品牌领先{leader_type_counts['本土品牌']}组；国际大牌主导安全温和、低敏专业、科学实证，本土品牌主导亲子情感、本地可及。45单元平均正向竞品差距{pp6(MEAN_COMP_GAP)}。本地可及属性的棉朵国家层面校准认知仅约{pct6((CA_BRAND[('ID','A5')]+CA_BRAND[('TH','A5')]+CA_BRAND[('VN','A5')])/3)}，显著低于本土品牌领先者。

五、声量证据链与优先级
证据等级为{evidence_text}，合计15组；弱证据组不得直接放大为传播结论，应先补采和验证。优先级分布为{tier_text}，合计45个单元。优先级前五为{top5_text}。首要治理对象集中在印度尼西亚0-6月龄照护者的科学实证、本地可及与低敏专业，以及泰国/越南核心婴幼儿照护者的本地可及。

六、治理建议
上市前先处理本地可及的价格规格、购买路径与规格换算，再放大安全温和与低敏专业传播；低敏专业需建立三语术语库和认证标识解释，科学实证需补齐本地专家背书和检测证据链，亲子情感需覆盖多代照护、礼赠和职场妈妈场景。交付物必须保留45单元逐项复算、15组声量证据链、竞品领先者、跨文化偏差严重度、优先级队列和属性级治理矩阵；计数、声量、权重、竞品行数和层级分布勾稽差均为0。"""

steps = [
    "锁定零基线口径：确认三国、三类受众、五个心智属性、进入后12个月目标、数据冻结日和两个小样本/社媒窗口，明确不做历史趋势对比。",
    "复算调研单元：用联想人数/样本量得到原始联想率，按样本量分层乘可靠性系数，再扣语义偏移与情境误配形成的跨文化偏差罚分。",
    "执行差距分级：用目标认知减校准后认知，按0/8/15/25pp阈值分为达标、轻微、中度、重度、极重，并校验45个单元互斥闭合。",
    "完成竞品对比：在国家×属性层面按样本量加权棉朵认知，对2个国际母婴大牌和2个本土品牌取领先者，计算竞品差距、品牌SOV与领先者类型。",
    "映射声量证据链：核对提及闭合、疑虑拆分、证据条数、平台覆盖和证据链编号，判定强/中/弱证据等级并识别跨文化偏差严重度。",
    "排序并输出治理：按正向差距、正向竞品差距、证据风险和战略乘数计算优先级分，形成P0/P1/P2/P3队列、属性级根因、验证实验、责任协同和90天KPI。",
]

rubrics = [
    ["零基线认知测绘口径正确",f"必须明确本题是东南亚进入前零基线诊断；{len(UNITS)}个单元=3国×3类受众×5属性；{len(PANEL_ROWS)}面板样本量{SAMPLE_TOTAL}人；不得做历史趋势、同比或衰退判断","零基线决定目标设定、证据解释和治理语言；把进入前低认知误判为品牌衰退会导致错误结论","附件01任务书、交付物诊断结论总览/口径说明",f"单元数{len(UNITS)}、样本量{SAMPLE_TOTAL}、无提示回忆{UNAIDED_TOTAL}人，容差±0","允许调整市场或受众展示顺序，但不得改变国家、受众、属性和零基线口径","套用国内成熟市场存量诊断、引用历史基线或把低认知解释为品牌下滑——核心口径失败"],
    ["样本可靠性与校准后认知复算正确","每个单元须由联想人数/样本量得到原始联想率，按≥60/45-59/30-44/<30四档乘1.00/0.95/0.90/0.85，再扣偏差罚分","小样本不能直接当作稳定认知比例；可靠性校准体现数据可得性受限的专业处理","附件02调研明细、附件05 RULE-01/03、交付物调研单元复算",f"平均校准后认知{pct6(MEAN_EFFECTIVE)}；单单元比例容差±0.01pp，平均校准认知容差±0.01pp","允许用置信区间或贝塔二项校准替代，但必须说明小样本调整并保留复算路径","直接使用原始联想率、不处理样本量差异或把无提示回忆按属性重复计数——复算错误"],
    ["跨文化偏差量化正确","偏差罚分须由语义偏移+情境误配除以品牌提及量计算，乘30pp并以8pp封顶；高/中/低严重度阈值一致","东南亚进入前的关键不是单纯低声量，而是语言语义和使用情境造成的心智偏差","附件03声量台账、附件05 RULE-02、交付物跨文化偏差诊断",f"语义偏移{SEMANTIC_MENTIONS}条、情境误配{CONTEXT_MENTIONS}条、其他疑虑{OTHER_CONCERNS}条；罚分比例容差±0.01pp","允许增加开放题误读或专家编码，但不得脱离社媒疑虑子集闭合","只定性描述文化差异、不量化罚分，或把语义/情境计数超过疑虑总量——偏差诊断失败"],
    ["目标-实际差距分级正确","45个单元均须按目标-校准后认知分级；≤0达标、0-8pp轻微、8-15pp中度、15-25pp重度、≥25pp极重；五级互斥且合计45","分级把连续差距转化为治理优先级边界，阈值错误会改变所有后续排序","附件01心智目标、附件05 RULE-04/05、交付物调研单元复算/差距分级与优先级",f"等级分布{grade_text}；合计45，容差±0","允许增加颜色或标签，但数值阈值、正负号和互斥分类不得改变","把差距写成实际-目标、漏掉负差距达标、分级重叠或合计不为45——分级失败"],
    ["竞品格局对比正确","必须在国家×属性层面对2个国际母婴大牌和2个本土品牌取领先者，棉朵认知按三类受众样本量加权；计算竞品差距与品牌SOV","东南亚竞品格局同时受国际大牌专业心智和本土品牌可及心智影响，不能用国内竞品集替代","附件04竞品映射、交付物竞品格局对比",f"15组领先者类型为国际{leader_type_counts['国际母婴大牌']}组/本土{leader_type_counts['本土品牌']}组；平均正向竞品差距{pp6(MEAN_COMP_GAP)}，容差±0.01pp","允许补充更多竞品，但必须保留国际/本土双类型并说明领先者口径","只用单一大牌平均、不分国家属性、不做受众加权或沿用国内竞品集——竞品对比失败"],
    ["声量证据链映射完整","15组国家×属性均须关联提及量、正向/中性/疑虑、语义/情境、证据条数、平台覆盖、证据链编号和强/中/弱等级；正向+中性+疑虑=总量","进入前低声量下，证据链完整性决定结论能否支撑上市前投入","附件03声量证据台账、交付物声量证据映射",f"总提及{TOTAL_MENTIONS}条、疑虑{CONCERN_MENTIONS}条；证据等级{evidence_text}；闭合差0","允许增加平台拆分或帖子链接，但计数闭合和证据等级规则不得改变","只写‘社媒声量低’、无证据编号、不区分强中弱或计数不闭合——证据链失败"],
    ["优先级分排序正确","优先级分=(正向差距pp×0.65+正向竞品差距pp×0.25+证据风险分)×战略乘数；P0≥50、35≤P1<50、20≤P2<35、P3<20；45个单元排序","优先级必须同时反映心智缺口、竞品压力和证据不确定性，并受市场/受众/属性战略权重调节","附件05 RULE-08/09/10、交付物调研单元复算/差距分级与优先级",f"层级分布{tier_text}；最高优先级{MAX_PRIORITY:.2f}分；排序容差±0.01分","允许调整展示顺序或增加并列排名说明，但公式、阈值和权重不得改变","只按差距大小排序、忽略竞品/证据/战略权重，或层级计数不闭合——排序失败"],
    ["治理建议与证据链一致","建议必须按属性给出根因假设、上市前动作、验证实验、责任协同和90天KPI；弱证据组须先补证验证，不得直接放大传播","治理建议的价值在于把诊断结果转为可执行进入前动作，而不是复述差距","附件05跨文化偏差框架/治理动作库、交付物治理建议矩阵","五个属性均须有动作；P0/P1单元须能追溯到具体国家、受众、属性和证据链","允许等价动作组合，但必须引用具体数据、证据等级和验证实验","只写‘加强宣传/提升知名度’、无责任分工、无验证设计或建议绕过弱证据——治理失败"],
    ["计数闭合、舍入与精度正确","等级、层级、证据、声量、竞品行数和权重都必须闭合；比例按0.000000%显示，优先级保留2位，所有勾稽差为0","零基线诊断会被用于进入决策，任何计数或精度错误都会放大到资源分配","交付物诊断结论总览/声量证据映射/口径说明",f"{len(UNITS)}单元、{len(KEY_ORDER)}证据组、{len(COMP_ROWS)}竞品行、三类权重各=1.00；勾稽差=0，容差±0","允许增加更多校验表，但不得改变分母、互斥分类和百分比精度","百分比只保留2位、类别重叠、把pp和比例混用或勾稽差非零——统计失败"],
    ["进入前市场洞察与区隔说明（加分项）","提出至少1条基于实算结果的进入前洞察，并明确本题与国内成熟市场存量诊断不同：无历史基线、小样本+社媒聆听、竞品集和口径不同","加分项考察能否把零基线诊断转化为进入决策，而不是机械完成表格","交付物诊断结论总览/治理建议矩阵、docs任务档案","洞察须引用具体国家、属性、受众、差距pp、优先级或证据等级","允许等价洞察，如先补证据再投放、先可及后心智或分市场错峰治理","只复述总分、不说明零基线区隔，或把本题写成国内成熟市场趋势诊断——不构成加分"],
]

spec = {
    "tid": TID, "s2": "品牌定位与传播规划工作流", "s3": "分析品牌认知差距", "industry": "零售电商", "meta_hit": True,
    "skill_desc": skill_desc, "roles": roles, "ability_options": ability_options, "ability_pick": [0, 1, 2, 3, 4, 5],
    "qualification": "8年母婴品牌策略、跨境消费者洞察与东南亚市场进入研究经验，主导过零基线品牌认知测绘、小样本配额调研、社媒聆听证据链、跨文化语义偏差编码、国际/本土竞品对标和上市前心智治理优先级设计；熟悉目标-实际差距分级、样本可靠性校准、证据强弱分层和进入前验证实验设计。",
    "prompt": prompt,
    "attach_list": "附件01_进入前诊断任务书与心智目标.xlsx；附件02_东南亚小样本认知调研明细.xlsx；附件03_社媒聆听声量证据台账.xlsx；附件04_竞品格局与认知映射.xlsx；附件05_跨文化偏差与诊断规则.xlsx（5份）",
    "long_attach1": "本题需要5份附件，因为东南亚进入前零基线诊断不是单一调研表的描述统计。附件01固定市场、受众、心智属性、目标认知和权重；附件02提供9个面板与45个单元的小样本原始人数；附件03提供15组社媒聆听、疑虑拆分、跨文化偏差和证据链编号；附件04提供国际母婴大牌与本土品牌的属性认知、声量、价格和分销映射；附件05固化可靠性校准、偏差罚分、差距分级、竞品对比、证据等级、优先级公式和治理动作库。缺任一附件，校准后认知、跨文化罚分、竞品差距、证据等级或优先级排序均不能唯一复算。",
    "steps": steps,
    "golden": golden,
    "deliverable": "东南亚进入前品牌认知基线诊断报告.xlsx（deliverables/，8个工作表：诊断结论总览/调研单元复算/声量证据映射/竞品格局对比/跨文化偏差诊断/差距分级与优先级/治理建议矩阵/口径说明，真实公式含OOXML缓存）",
    "long_attach2": "交付物含8张工作表：总览汇总零基线、差距、竞品、证据和优先级核心指标；调研单元复算保留45个单元的原始人数、可靠性、偏差罚分、目标差距、竞品差距和优先级；声量证据映射保留15组计数闭合、证据等级和证据链编号；竞品格局对比保留国际/本土竞品领先者、SOV与60行明细快照；跨文化偏差诊断解释语义/情境严重度；差距分级与优先级形成45行治理队列；治理建议矩阵输出属性级根因、动作、验证实验、责任和KPI；口径说明保存权重、目标和面板快照。该底稿是上市前心智治理和补证排期依据，压缩会丢失证据链。",
    "rubrics": rubrics,
    "online": False, "difficulty": "high", "position": "品牌策略专员"
}
json.dump(spec, open(os.path.join(HERE, "spec.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)

ability_text = "品牌认知差距量化分析 \\|\\|\\| 目标-实际差距分级 \\|\\|\\| 优先级分排序 \\|\\|\\| 竞品认知对比 \\|\\|\\| 声量证据链映射 \\|\\|\\| 差距治理建议输出 [6/6]"
task_md = f'''---
title: 分析品牌认知差距 题目卡片
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 分析品牌认知差距 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 品牌定位与传播规划工作流 |
| 三级Skill | 分析品牌认知差距 |
| 对应岗位 | {roles} |
| 状态 | 待领取 |
| 能力选择 | {ability_text} |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

棉朵BloomBaby进入东南亚市场前的零基线认知基线诊断。范围是印度尼西亚、泰国、越南三国，对象是3类受众×5个心智属性共45个调研单元。任务链路为小样本联想复算→跨文化偏差罚分→目标-实际差距分级→国际/本土竞品对比→声量证据链映射→优先级排序→属性级治理建议。

## 与同波 T1 区隔

- 本题是**海外新市场进入前零基线测绘**，没有历史认知曲线，不做同比、趋势或衰退判断。
- T1是国内成熟市场存量诊断，存在历史基线、成熟渠道数据和国内竞品集；本题使用东南亚三国的小样本调研+社媒聆听，数据可得性受限。
- 本题竞品集为2个国际母婴大牌+2个本土品牌，重点比较跨文化心智与本地可及；T1的竞品集、口径和历史对比维度实质不同。
- 本题偏差罚分来自语义偏移与情境误配，目标是进入后12个月门槛型心智目标，不是国内年度目标。

## meta 说明

`skill_desc`、`roles`、`ability_options` 逐字采用权威 brief 的 P1 组一契约；`ability_pick=[0,1,2,3,4,5]`。能力串保持原文 `[6/6]` 后缀。**平台能力选项数量/顺序以领取时为准**，领题后按 `tmp/form_extra.json` 的索引核对。

## 关键数字（tmp/stats.json 实算）

- 调研单元：45个；面板：9个；样本量：{SAMPLE_TOTAL}人；无提示回忆：{UNAIDED_TOTAL}人，回忆率{pct6(UNAIDED_RATE)}。
- 平均校准后认知：{pct6(MEAN_EFFECTIVE)}；平均目标-实际差距：{pp6(MEAN_GAP)}；平均正向竞品差距：{pp6(MEAN_COMP_GAP)}。
- 差距分级：{grade_text}；合计{sum(GRADE_CNT.values())}。
- 优先级：{tier_text}；最高{MAX_PRIORITY:.2f}分，最低{MIN_PRIORITY:.2f}分。
- 声量：品牌提及{TOTAL_MENTIONS}条，疑虑{CONCERN_MENTIONS}条；语义偏移{SEMANTIC_MENTIONS}条，情境误配{CONTEXT_MENTIONS}条。
- 证据等级：{evidence_text}；平均偏差罚分{pp6(MEAN_BIAS)}。
- 竞品：15组领先者类型为国际母婴大牌{leader_type_counts['国际母婴大牌']}组、本土品牌{leader_type_counts['本土品牌']}组。
- 交付物：{len(wb.sheetnames)}个工作表，公式{formula_count}个，OOXML缓存{cached}个，回读零误差；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- `attachments/`（5）：附件01_进入前诊断任务书与心智目标.xlsx、附件02_东南亚小样本认知调研明细.xlsx、附件03_社媒聆听声量证据台账.xlsx、附件04_竞品格局与认知映射.xlsx、附件05_跨文化偏差与诊断规则.xlsx
- `deliverables/`（1）：东南亚进入前品牌认知基线诊断报告.xlsx（{len(wb.sheetnames)}表，真实Excel公式+OOXML缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- `attempt_input/`：不创建
'''
open(os.path.join(PKG, "TASK.md"), "w", encoding="utf-8").write(task_md)

doc_md = f'''---
title: 分析品牌认知差距 题目档案
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 分析品牌认知差距

## 基本信息

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 二级Skill | 品牌定位与传播规划工作流 |
| 三级Skill | 分析品牌认知差距 |
| 场景 | 东南亚进入前零基线认知测绘：跨文化心智偏差+国际/本土竞品格局+声量证据链+差距治理 |
| 状态 | 待领取（答案包已生成） |

## 作答配置

- 能力：品牌认知差距量化分析、目标-实际差距分级、优先级分排序、竞品认知对比、声量证据链映射、差距治理建议输出。
- ability_pick=[0,1,2,3,4,5]；difficulty=high；online=false；meta_hit=true。
- Rubric：10组×7，第10组加分项。
- **平台能力选项数量/顺序以领取时为准**。

## 场景要点

- 数据冻结日：2026-11-15；调研窗口：2026-10-15至2026-11-05；社媒窗口：2026-08-01至2026-10-31。
- 市场：印度尼西亚、泰国、越南；受众：孕期准妈妈、0-6月龄照护者、7-24月龄家长；属性：安全温和、低敏专业、科学实证、亲子情感、本地可及。
- 零基线：品牌尚未正式进入三国，无提示回忆率低是起点事实，不是衰退证据。
- 数据可得性受限：小样本调研只作方向性诊断；社媒聆听需要证据链强弱分级。
- 跨文化偏差：语义偏移与情境误配形成罚分，影响校准后认知与优先级。
- 竞品：同时使用国际母婴大牌和本土品牌；安全/低敏/实证多由国际大牌领先，亲子/可及多由本土品牌领先。

## 与同波 T1 的实质区隔

T1是国内成熟市场存量诊断，存在历史认知基线、成熟渠道反馈、国内竞品集和年度趋势对比。本题是海外新市场进入前零基线测绘，不使用历史序列；数据来自9个面板小样本调研与15组社媒聆听；口径包含样本可靠性校准、跨文化偏差罚分、证据强弱等级和进入后12个月门槛目标；竞品集为东南亚语境下的国际母婴大牌+本土品牌。两题虽然同 s3、同 meta，但数据基础、计算口径、竞品集和决策用途均实质不同。

## 关键数字（stats.json实算）

- 样本：{SAMPLE_TOTAL}人；无提示回忆{UNAIDED_TOTAL}人，回忆率{pct6(UNAIDED_RATE)}。
- 认知：平均原始联想率{pct6(MEAN_RAW)}；平均校准后认知{pct6(MEAN_EFFECTIVE)}。
- 差距：平均目标-实际差距{pp6(MEAN_GAP)}；加权正向差距{pp2(WEIGHTED_POS_GAP)}。
- 分级：{grade_text}；闭合差{CLOSURE_DIFFS['grade_count']}。
- 优先级：{tier_text}；最高{MAX_PRIORITY:.2f}分；前五{top5_text}。
- 声量：总提及{TOTAL_MENTIONS}条=正向{POSITIVE_MENTIONS}+中性{NEUTRAL_MENTIONS}+疑虑{CONCERN_MENTIONS}；闭合差{CLOSURE_DIFFS['social_mentions']}。
- 偏差：语义偏移{SEMANTIC_MENTIONS}条、情境误配{CONTEXT_MENTIONS}条、其他疑虑{OTHER_CONCERNS}条；拆分闭合差{CLOSURE_DIFFS['concern_split']}。
- 竞品：15组领先者国际{leader_type_counts['国际母婴大牌']}组/本土{leader_type_counts['本土品牌']}组；平均正向竞品差距{pp6(MEAN_COMP_GAP)}。
- 公式：{formula_count}个；OOXML缓存{cached}个；缓存回读误差0；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- attachments/：附件01_进入前诊断任务书与心智目标.xlsx、附件02_东南亚小样本认知调研明细.xlsx、附件03_社媒聆听声量证据台账.xlsx、附件04_竞品格局与认知映射.xlsx、附件05_跨文化偏差与诊断规则.xlsx
- deliverables/：东南亚进入前品牌认知基线诊断报告.xlsx（{len(wb.sheetnames)}表）
- tmp/：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- attempt_input/：不创建

## 生成与验证记录

- `python3 -B answers/{TID}/tmp/gen_data.py`
- `python3 -B tmp/package_template/build_form_assets.py answers/{TID}/tmp/spec.json`
- `python3 -B tmp/qa_package.py answers/{TID}`
- 豆包实验：未实测，待领取后按SUBMISSION_SOP执行。
'''
doc_dir = os.path.join(ROOT, "docs", "tasks"); os.makedirs(doc_dir, exist_ok=True)
doc_path = os.path.join(doc_dir, f"{TID}.md")
open(doc_path, "w", encoding="utf-8").write(doc_md)

BANNED = ['朵'+'芽', 'Do'+'oya', 'do'+'oya', '乐'+'购'+'优'+'品']
def scan_forbidden():
    hits = []; paths = []
    for base, dirs, files in os.walk(PKG):
        dirs[:] = [d for d in dirs if d != '__pycache__']
        for fn in files: paths.append(os.path.join(base, fn))
    if os.path.exists(doc_path): paths.append(doc_path)
    for p in dict.fromkeys(paths):
        if p.endswith('.xlsx'):
            with zipfile.ZipFile(p) as z:
                text = '\n'.join(z.read(n).decode('utf-8', 'ignore') for n in z.namelist() if n.endswith('.xml'))
        else:
            text = open(p, encoding='utf-8', errors='ignore').read()
        for word in BANNED:
            if word in text: hits.append((os.path.relpath(p, PKG), word))
    return hits
brand_hits = scan_forbidden()
assert not brand_hits, brand_hits

stats_core = {
    "survey_cell_total": len(UNITS), "country_count": len(COUNTRIES), "audience_count": len(AUDIENCES), "attribute_count": len(ATTRIBUTES),
    "panel_count": len(PANEL_ROWS), "sample_total": SAMPLE_TOTAL, "unaided_recall_count": UNAIDED_TOTAL, "unaided_recall_rate": UNAIDED_RATE,
    "mean_raw_association": MEAN_RAW, "mean_calibrated_recognition": MEAN_EFFECTIVE, "mean_target_actual_gap": MEAN_GAP,
    "mean_positive_gap": MEAN_POS_GAP, "weighted_positive_gap": WEIGHTED_POS_GAP,
    "gap_grade_counts": {g: GRADE_CNT[g] for g in GRADE_ORDER}, "priority_tier_counts": {t: TIER_CNT[t] for t in TIER_ORDER},
    "evidence_grade_counts": {e: EVIDENCE_CNT[e] for e in EVIDENCE_ORDER},
    "attribute_mean_gap": {ATTR_NAME[a]: ATTR_MEAN_GAP[a] for a in ATTR_MEAN_GAP},
    "country_mean_gap": {COUNTRY_NAME[c]: COUNTRY_MEAN_GAP[c] for c in COUNTRY_MEAN_GAP},
    "audience_mean_gap": {AUD_NAME[au]: AUD_MEAN_GAP[au] for au in AUD_MEAN_GAP},
    "social_total_mentions": TOTAL_MENTIONS, "social_positive_mentions": POSITIVE_MENTIONS, "social_neutral_mentions": NEUTRAL_MENTIONS,
    "social_concern_mentions": CONCERN_MENTIONS, "semantic_mismatch_mentions": SEMANTIC_MENTIONS,
    "context_mismatch_mentions": CONTEXT_MENTIONS, "other_concern_mentions": OTHER_CONCERNS,
    "evidence_items_total": EVIDENCE_ITEMS, "mean_bias_penalty": MEAN_BIAS,
    "mean_positive_competitor_gap": MEAN_COMP_GAP,
    "competitor_leader_type_counts": dict(leader_type_counts),
    "priority_min": MIN_PRIORITY, "priority_max": MAX_PRIORITY, "priority_mean": MEAN_PRIORITY,
    "top5_priority_units": [{k: u[k] for k in ("unit_id", "priority", "rank", "tier", "grade")} for u in top5],
    "country_attribute_brand_score": {SOCIAL[k]["key"]: CA_BRAND[k] for k in KEY_ORDER},
    "country_attribute_competitor_gap": {SOCIAL[k]["key"]: CA_COMP[k]["comp_gap"] for k in KEY_ORDER},
}
stats = dict(stats_core)
stats.update({
    "tid": TID, "generated_date": TODAY, "freeze_date": FREEZE.isoformat(),
    "survey_start": SURVEY_START.isoformat(), "survey_end": SURVEY_END.isoformat(),
    "social_start": SOCIAL_START.isoformat(), "social_end": SOCIAL_END.isoformat(),
    "baseline_type": "零基线进入前诊断", "data_availability": "小样本调研+社媒聆听；不外推市场份额或GMV",
    "unit_summary": {u["unit_id"]: dict(country=COUNTRY_NAME[u["country"]], audience=AUD_NAME[u["audience"]], attribute=ATTR_NAME[u["attr"]],
                                      sample_n=u["sample_n"], assoc_count=u["assoc_count"], raw=u["raw"], reliability=u["reliability"],
                                      bias_penalty=u["bias_penalty"], effective=u["effective"], target=u["target"], gap=u["gap"],
                                      grade=u["grade"], positive_comp_gap=u["positive_comp_gap"], evidence_grade=u["evidence_grade"],
                                      strategic_multiplier=u["strategic_multiplier"], priority=u["priority"], rank=u["rank"], tier=u["tier"],
                                      action=u["action"], owner=u["owner"]) for u in UNITS},
    "closure_differences": {k: float(v) for k, v in CLOSURE_DIFFS.items()},
    "formula_count": formula_count, "formula_cached_count": cached, "formula_readback_errors": 0,
    "formula_semantics_max_error": formula_semantics_max_error, "formula_semantics_errors": 0,
    "deliverable_sheet_count": len(wb.sheetnames), "deliverable_sheets": wb.sheetnames,
    "percentage_precision": 6, "rounding": "Decimal+ROUND_HALF_UP", "brand_scan_hits": brand_hits,
})
json.dump(stats, open(os.path.join(HERE, "stats.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=2)
print(json.dumps({
    "formulas": formula_count, "cached": cached, "readback_errors": 0, "formula_semantics_errors": 0,
    "stats": "tmp/stats.json", "sample_total": SAMPLE_TOTAL, "unaided_rate": UNAIDED_RATE,
    "mean_effective": MEAN_EFFECTIVE, "mean_gap": MEAN_GAP, "grade_counts": dict(GRADE_CNT),
    "tier_counts": dict(TIER_CNT), "social_total": TOTAL_MENTIONS, "mean_comp_gap": MEAN_COMP_GAP,
}, ensure_ascii=False))
