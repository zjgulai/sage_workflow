#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037506007846692 会员积分体系改革实验假设设计（P1 meta_hit=true）。

单实验深度假设设计：因果估计量、H1/H0、指标分层、MDE与样本量双向复算、
实验周期与成熟期、判定规则与合规核对。全部派生数字由本脚本重算并断言。
"""
import json
import math
import os
import re
import sys
import zipfile
import xml.etree.ElementTree as ET
from collections import Counter
from datetime import date, datetime, timedelta
from decimal import Decimal, ROUND_HALF_UP
from statistics import NormalDist

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.utils.datetime import to_excel

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))
from xlsx_common import autowidth, wrap_all  # noqa: E402

TID = "7709037506007846692"
BRAND = "棉朵BloomBaby"
COMPANY = "棉朵（上海）母婴科技有限公司"
EXP_ID = "EXP-POINTS-2026-02"
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
for d in (ATT, DEL):
    os.makedirs(d, exist_ok=True)

D = lambda x: Decimal(str(x))
def money(x):
    return D(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
def pct6(x):
    return f"{float(x) * 100:.6f}%"
def pp6(x):
    return f"{float(x) * 100:.6f}pp"

# ---------- 输入事实：会员复购基线、分层、流量、规则、统计与商业参数 ----------
BASELINE_START = date(2025, 11, 3)
BASELINE_END = date(2025, 12, 28)
ENROLL_START = date(2026, 2, 9)
AVAILABLE_END = date(2026, 3, 8)
WEEKLY_ROWS = [
    ("W1", date(2025, 11, 3), date(2025, 11, 9), 17120, 3150),
    ("W2", date(2025, 11, 10), date(2025, 11, 16), 17480, 3235),
    ("W3", date(2025, 11, 17), date(2025, 11, 23), 17920, 3270),
    ("W4", date(2025, 11, 24), date(2025, 11, 30), 17640, 3268),
    ("W5", date(2025, 12, 1), date(2025, 12, 7), 17080, 3120),
    ("W6", date(2025, 12, 8), date(2025, 12, 14), 18060, 3345),
    ("W7", date(2025, 12, 15), date(2025, 12, 21), 17500, 3195),
    ("W8", date(2025, 12, 22), date(2025, 12, 28), 17320, 3198),
]
TIER_ROWS = [
    ("普通会员", 63054, 10400, "近180天有购买且无付费等级"),
    ("银卡会员", 42036, 7734, "年消费门槛达到银卡"),
    ("金卡会员", 28024, 5885, "年消费门槛达到金卡"),
    ("黑卡会员", 7006, 1762, "年消费门槛达到黑卡"),
]
CHANNEL_ROWS = [
    ("APP", 77066, 14250, "APP首次合格触达"),
    ("小程序", 42036, 7650, "微信小程序首次合格触达"),
    ("Web", 21018, 3881, "Web首次合格触达"),
]
WEEKDAY_TRAFFIC = [
    ("周一", 2520), ("周二", 2480), ("周三", 2410), ("周四", 2550),
    ("周五", 2680), ("周六", 2760), ("周日", 2800),
]

ALPHA = 0.05
POWER = 0.80
SPLIT = 0.50
TARGET_REL_MDE = 0.06
MIN_WEEK_CYCLES = 3
OUTCOME_MATURITY_DAYS = 28
DATA_LATENCY_DAYS = 2
MAX_ENROLLMENT_DAYS = 28
SRM_ALPHA = 0.001
AOV_REPEAT = money("236.00")
CONTRIBUTION_MARGIN_RATE = 0.32
INCREMENTAL_POINTS_COST_PER_TREATED = money("0.42")
POINTS_LIABILITY_CAP_PER_TREATED = money("0.50")

RULE_ROWS = [
    ("获取规则-基础", "每实付1元累计1积分", "每实付1元累计1.2积分", "积分获取强度提升20%"),
    ("获取规则-品类加速", "无品类加速", "纸尿裤/奶粉/喂养用品周末1.5倍积分，单笔封顶300积分", "与基础获取共同构成干预包"),
    ("消耗规则-门槛", "满500积分可抵扣", "满400积分可抵扣", "降低首次使用门槛"),
    ("消耗规则-价值", "100积分=1元，单笔最高抵扣应付金额10%", "100积分=1元，单笔最高抵扣应付金额15%", "积分名义价值不变"),
    ("消耗规则-有效期", "积分24个月有效", "积分24个月有效", "不改变有效期，避免混入第二处理变量"),
    ("共同限制", "退款冲回积分；运费不计积分；员工价订单不参与", "同对照组", "两组一致"),
]
ELIGIBILITY_ROWS = [
    ("纳入", "会员ID已完成注册且近180天有至少1笔支付成功订单"),
    ("纳入", "实验纳排窗口内首次进入APP/小程序/Web会员中心或积分页"),
    ("排除", "员工、测试号、机器人、风控黑名单、售后专员代管账号"),
    ("排除", "随机化前已命中互斥实验或会员券补贴冲突活动"),
    ("保持", "随机化后无论是否查看规则、是否赚取或核销积分，均按ITT留组"),
]
ECON_INPUT_ROWS = [
    ("复购订单平均实付金额", float(AOV_REPEAT), "元/单", "财务口径输入"),
    ("复购订单贡献毛利率", CONTRIBUTION_MARGIN_RATE, "比例", "扣除履约与支付成本后"),
    ("实验组人均增量积分负债成本", float(INCREMENTAL_POINTS_COST_PER_TREATED), "元/会员", "财务计提输入"),
    ("实验组人均增量积分负债成本上限", float(POINTS_LIABILITY_CAP_PER_TREATED), "元/会员", "护栏阈值"),
]

METRIC_ROWS = [
    ("C1", "核心", "28日重复购买率", "随机化后28天内至少1笔支付成功订单的会员数÷随机化会员数", "主要因果结论", "28天", "双侧显著且方向为正"),
    ("C2", "核心", "28日重复购买订单数/会员", "随机化后28天内支付成功订单数均值", "次级效果", "28天", "只做层级化检验"),
    ("C3", "核心", "28日重复购买实付GMV/会员", "随机化后28天内支付成功实付金额均值", "商业效果", "28天", "只做层级化检验"),
    ("G1", "护栏", "贡献毛利/会员", "支付成功实付金额×贡献毛利率÷随机化会员数", "不得恶化", "28天", "实验组相对下降不得超过1.000000%"),
    ("G2", "护栏", "退款退货率", "28天内发生退款或退货的订单数÷支付成功订单数", "不得恶化", "28天", "绝对上升不得超过0.300000pp"),
    ("G3", "护栏", "会员投诉率", "积分相关投诉会员数÷随机化会员数", "不得恶化", "28天", "绝对上升不得超过0.100000pp"),
    ("G4", "护栏", "人均增量积分负债成本", "实验组新增积分负债计提÷实验组随机化会员数", "财务上限", "28天", "不得超过0.50元/会员"),
    ("G5", "护栏", "SRM样本比率检验", "对照/实验实际样本量相对50/50期望的卡方检验", "分流质量", "全周期", "p<0.001即暂停读数"),
    ("E1", "探索", "积分获取人数占比", "28天内至少获得1次积分的会员占比", "机制解释", "28天", "不作因果宣称"),
    ("E2", "探索", "积分核销率", "28天内至少核销1次积分的会员占比", "机制解释", "28天", "不作因果宣称"),
    ("E3", "探索", "首次复购间隔", "随机化到首次重复购买的小时数中位数", "成熟机制", "28天", "仅分层描述"),
    ("E4", "探索", "会员等级异质性", "普通/银卡/金卡/黑卡分层效果", "后续迭代", "28天", "不作确认性结论"),
    ("E5", "探索", "渠道异质性", "APP/小程序/Web分层效果", "后续迭代", "28天", "不作确认性结论"),
    ("E6", "探索", "新奇效应衰减", "按纳排周W1/W2/W3比较估计量稳定性", "诊断", "分周成熟后", "不作停表依据"),
]
assert Counter(r[1] for r in METRIC_ROWS) == Counter({"探索": 6, "护栏": 5, "核心": 3})

COMPLIANCE_ROWS = [
    ("CMP-01", "隐私最小化", "仅使用会员ID哈希、分层标签、订单聚合结果，不导出手机号或地址", "数据保护官", "已批准"),
    ("CMP-02", "会员规则公示", "新积分规则文案经法务评审，实验组展示规则版本号和生效日期", "法务经理", "已批准"),
    ("CMP-03", "财务负债计提", "积分负债模型、0.42元/会员输入与0.50元/会员上限经财务确认", "财务经理", "已批准"),
    ("CMP-04", "实验互斥", "会员积分实验与大促券实验互斥，互斥层在随机化前生效", "实验平台运营", "已批准"),
    ("CMP-05", "随机化审计", "member_id哈希加盐，分流快照每日归档，禁止人工改组", "数据工程负责人", "已批准"),
    ("CMP-06", "客服预案", "积分未到账、门槛差异和抵扣失败三类话术已入客服知识库", "会员运营经理", "已批准"),
    ("CMP-07", "监控熔断", "G1~G5任一越线即暂停新增纳排，已入组会员保留原组观察", "实验负责人", "已批准"),
    ("CMP-08", "数据保留", "明细数据保留180天后聚合匿名化，实验报告只保留聚合口径", "数据保护官", "已批准"),
]

# ---------- 实算统计与日历 ----------
BASE_TOTAL = sum(r[3] for r in WEEKLY_ROWS)
BASE_REPEAT = sum(r[4] for r in WEEKLY_ROWS)
P0 = BASE_REPEAT / BASE_TOTAL
WEEKLY_RATES = [r[4] / r[3] for r in WEEKLY_ROWS]
assert (BASE_TOTAL, BASE_REPEAT) == (140120, 25781)
assert sum(r[1] for r in TIER_ROWS) == BASE_TOTAL
assert sum(r[2] for r in TIER_ROWS) == BASE_REPEAT
assert sum(r[1] for r in CHANNEL_ROWS) == BASE_TOTAL
assert sum(r[2] for r in CHANNEL_ROWS) == BASE_REPEAT
assert sum(v for _w, v in WEEKDAY_TRAFFIC) == 18200
DAILY_VALID_TOTAL = sum(v for _w, v in WEEKDAY_TRAFFIC) / 7
assert DAILY_VALID_TOTAL == 2600.0

ND = NormalDist()
Z_ALPHA = ND.inv_cdf(1 - ALPHA / 2)
Z_POWER = ND.inv_cdf(POWER)
Z_SUM_SQ = (Z_ALPHA + Z_POWER) ** 2
TARGET_ABS_MDE = P0 * TARGET_REL_MDE
P1_DESIGN = P0 + TARGET_ABS_MDE
VAR_SUM = P0 * (1 - P0) + P1_DESIGN * (1 - P1_DESIGN)
N_EXACT = Z_SUM_SQ * VAR_SUM / (TARGET_ABS_MDE ** 2)
N_PER_ARM = math.ceil(N_EXACT)
TOTAL_REQUIRED_N = N_PER_ARM * 2
PER_ARM_DAILY = DAILY_VALID_TOTAL * SPLIT
STAT_DAYS_EXACT = N_PER_ARM / PER_ARM_DAILY
STAT_DAYS = math.ceil(STAT_DAYS_EXACT)
MIN_DURATION_DAYS = MIN_WEEK_CYCLES * 7
SELECTED_DAYS = max(STAT_DAYS, MIN_DURATION_DAYS)
EXPECTED_N_PER_ARM = PER_ARM_DAILY * SELECTED_DAYS
EXPECTED_TOTAL_N = EXPECTED_N_PER_ARM * 2

# 二次方程正根反解：n*d² = A[2p(1-p)+(1-2p)d-d²]
Q0 = P0 * (1 - P0)
B_LINEAR = 1 - 2 * P0
INVERSE_ABS_MDE = ((Z_SUM_SQ * B_LINEAR) + math.sqrt((Z_SUM_SQ * B_LINEAR) ** 2 + 8 * Z_SUM_SQ * Q0 * (EXPECTED_N_PER_ARM + Z_SUM_SQ))) / (2 * (EXPECTED_N_PER_ARM + Z_SUM_SQ))
INVERSE_REL_MDE = INVERSE_ABS_MDE / P0
INVERSE_CHECK_N = Z_SUM_SQ * (Q0 + (P0 + INVERSE_ABS_MDE) * (1 - P0 - INVERSE_ABS_MDE)) / (INVERSE_ABS_MDE ** 2)
INVERSE_DIFF_ROUND10 = round(INVERSE_CHECK_N - EXPECTED_N_PER_ARM, 10)
Z_ACTUAL_POWER = TARGET_ABS_MDE * math.sqrt(EXPECTED_N_PER_ARM) / math.sqrt(VAR_SUM) - Z_ALPHA
ACTUAL_POWER = ND.cdf(Z_ACTUAL_POWER)

MARGIN_PER_REPEAT_ORDER = money(AOV_REPEAT * D(str(CONTRIBUTION_MARGIN_RATE)))
BREAK_EVEN_ABS_MDE = float(INCREMENTAL_POINTS_COST_PER_TREATED) / float(MARGIN_PER_REPEAT_ORDER)
BREAK_EVEN_REL_MDE = BREAK_EVEN_ABS_MDE / P0
TARGET_INCREMENTAL_BUYERS = TARGET_ABS_MDE * EXPECTED_N_PER_ARM
TARGET_INCREMENTAL_GROSS_MARGIN = money(D(str(TARGET_INCREMENTAL_BUYERS)) * MARGIN_PER_REPEAT_ORDER)
TARGET_INCREMENTAL_POINTS_COST = money(D(str(EXPECTED_N_PER_ARM)) * INCREMENTAL_POINTS_COST_PER_TREATED)
TARGET_NET_INCREMENTAL_CONTRIBUTION = money(TARGET_INCREMENTAL_GROSS_MARGIN - TARGET_INCREMENTAL_POINTS_COST)

ENROLL_END = ENROLL_START + timedelta(days=SELECTED_DAYS - 1)
FIRST_MATURITY_DATE = ENROLL_START + timedelta(days=OUTCOME_MATURITY_DAYS)
LAST_MATURITY_DATE = ENROLL_END + timedelta(days=OUTCOME_MATURITY_DAYS)
DATA_FREEZE_DATE = LAST_MATURITY_DATE + timedelta(days=DATA_LATENCY_DAYS)
PRIMARY_READOUT_DATE = DATA_FREEZE_DATE + timedelta(days=1)

TRAFFIC_21 = []
for i in range(SELECTED_DAYS):
    wd_idx = (ENROLL_START + timedelta(days=i)).weekday()
    weekday, valid = WEEKDAY_TRAFFIC[wd_idx]
    TRAFFIC_21.append((i + 1, ENROLL_START + timedelta(days=i), weekday, valid))
TRAFFIC_21_TOTAL = sum(r[3] for r in TRAFFIC_21)
assert SELECTED_DAYS == 21 and MIN_DURATION_DAYS == 21 and STAT_DAYS == 16
assert EXPECTED_N_PER_ARM == 27300.0 and EXPECTED_TOTAL_N == 54600.0
assert TRAFFIC_21_TOTAL == int(EXPECTED_TOTAL_N)
assert INVERSE_DIFF_ROUND10 == 0

CLOSURE_DIFFS = {
    "baseline_weekly_members": sum(r[3] for r in WEEKLY_ROWS) - BASE_TOTAL,
    "baseline_weekly_repeat": sum(r[4] for r in WEEKLY_ROWS) - BASE_REPEAT,
    "tier_members": sum(r[1] for r in TIER_ROWS) - BASE_TOTAL,
    "tier_repeat": sum(r[2] for r in TIER_ROWS) - BASE_REPEAT,
    "channel_members": sum(r[1] for r in CHANNEL_ROWS) - BASE_TOTAL,
    "channel_repeat": sum(r[2] for r in CHANNEL_ROWS) - BASE_REPEAT,
    "metric_layers": sum(Counter(r[1] for r in METRIC_ROWS).values()) - len(METRIC_ROWS),
    "traffic_21d": TRAFFIC_21_TOTAL - int(EXPECTED_TOTAL_N),
    "sample_split": EXPECTED_N_PER_ARM * 2 - EXPECTED_TOTAL_N,
    "calendar_days": (ENROLL_END - ENROLL_START).days + 1 - SELECTED_DAYS,
    "mde_inverse_round10": INVERSE_DIFF_ROUND10,
    "economics_bridge": float(TARGET_INCREMENTAL_GROSS_MARGIN - TARGET_INCREMENTAL_POINTS_COST - TARGET_NET_INCREMENTAL_CONTRIBUTION),
}
assert all(v == 0 for v in CLOSURE_DIFFS.values()), CLOSURE_DIFFS

# ---------- workbook helpers ----------
HDR = PatternFill("solid", fgColor="1F4E78")
HF = Font(color="FFFFFF", bold=True, size=10)
TF = Font(bold=True, size=12, color="1F4E78")
NF = Font(italic=True, size=9, color="595959")
CACHE, EXPECT = {}, {}
NUM2, PCT6FMT, INT = "0.00", "0.000000%", "#,##0"
DATEFMT = "yyyy-mm-dd"


def put(ws, row, col, val, fmt=None, bold=False, fill=None):
    c = ws.cell(row, col)
    if isinstance(val, tuple) and isinstance(val[0], str) and val[0].startswith("="):
        c.value = val[0]
        key = (ws.title, f"{get_column_letter(col)}{row}")
        CACHE[key] = val[1]
        EXPECT[key] = val[1]
    else:
        c.value = val
    if fmt:
        c.number_format = fmt
    if bold:
        c.font = HF if fill else Font(bold=True)
    if fill:
        c.fill = fill
    c.alignment = Alignment(wrap_text=True, vertical="center", horizontal="right" if fmt else "left")
    return c


def sheet_table(wb, name, title, headers, rows, widths=None, fmts=None, notes=None):
    ws = wb.create_sheet(name) if wb.sheetnames != ["Sheet"] or wb.active is None or wb.active.title != "Sheet" else wb.active
    if ws.title == "Sheet":
        ws.title = name
    ws.cell(1, 1, title).font = TF
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers))
    for j, h in enumerate(headers, 1):
        put(ws, 3, j, h, bold=True, fill=HDR)
    ws.row_dimensions[3].height = 32
    for i, row in enumerate(rows, 4):
        for j, v in enumerate(row, 1):
            put(ws, i, j, v, fmt=(fmts or {}).get(j))
    if widths:
        autowidth(ws, widths)
    if notes:
        for k, n in enumerate(notes, 5 + len(rows)):
            ws.cell(k, 1, n).font = NF
            ws.merge_cells(start_row=k, start_column=1, end_row=k, end_column=len(headers))
    wrap_all(ws, 1)
    ws.freeze_panes = "A4"
    return ws


def save_cached(wb, path):
    wb.save(path)
    if not CACHE:
        return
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
    for (s, coord), v in CACHE.items():
        byfile.setdefault(sm[s], {})[coord] = v
    for fn, vals in byfile.items():
        root = ET.fromstring(files[fn])
        for c in root.iter(f"{{{ns}}}c"):
            if c.attrib.get("r") not in vals:
                continue
            v = vals[c.attrib["r"]]
            if isinstance(v, str):
                c.attrib["t"] = "str"
            else:
                c.attrib.pop("t", None)
            ve = c.find(f"{{{ns}}}v")
            if ve is None:
                ve = ET.SubElement(c, f"{{{ns}}}v")
            ve.text = str(v) if isinstance(v, str) else repr(float(v))
        files[fn] = ET.tostring(root, encoding="utf-8", xml_declaration=True)
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for n, v in files.items():
            z.writestr(n, v)
    CACHE.clear()

# ---------- independent formula semantics validator ----------
class XRange:
    def __init__(self, rows):
        self.rows = rows
        self.flat = [v for row in rows for v in row]

def flatten(value):
    if isinstance(value, XRange):
        return list(value.flat)
    if isinstance(value, (list, tuple)):
        out = []
        for item in value:
            out.extend(flatten(item))
        return out
    return [value]

def xl_round(value, ndigits):
    quantum = Decimal(1).scaleb(-int(ndigits))
    return float(Decimal(str(value)).quantize(quantum, rounding=ROUND_HALF_UP))

def xcountif(rng, criteria):
    return sum(1 for value in flatten(rng) if value == criteria)

def xcountifs(*args):
    ranges = [flatten(x) for x in args[0::2]]
    criteria = args[1::2]
    return sum(1 for i in range(len(ranges[0])) if all(values[i] == criterion for values, criterion in zip(ranges, criteria)))

def xsumif(rng, criteria, sumrng):
    values = flatten(rng)
    sums = flatten(sumrng)
    return sum((s for value, s in zip(values, sums) if value == criteria), 0)

def xsumifs(*args):
    sumrng = flatten(args[0])
    ranges = [flatten(x) for x in args[1::2]]
    criteria = args[2::2]
    return sum((sumrng[i] for i in range(len(sumrng)) if all(values[i] == criterion for values, criterion in zip(ranges, criteria))), 0)

def xvlookup(key, table, col_index, exact=False):
    for row in table.rows:
        if row and row[0] == key:
            return row[int(col_index) - 1]
    raise ValueError(f"VLOOKUP missing key: {key!r}")

def xceiling(value, significance=1):
    return math.ceil(float(value) / float(significance)) * float(significance)

def excel_text(value):
    if value is None:
        return ""
    if isinstance(value, bool):
        return "TRUE" if value else "FALSE"
    if isinstance(value, (int, float)) and float(value).is_integer():
        return str(int(value))
    return str(value)

def split_concat(expr):
    parts = []
    depth = 0
    in_string = False
    start = 0
    i = 0
    while i < len(expr):
        ch = expr[i]
        if ch == '"':
            if in_string and i + 1 < len(expr) and expr[i + 1] == '"':
                i += 2
                continue
            in_string = not in_string
        elif not in_string:
            if ch == '(':
                depth += 1
            elif ch == ')':
                depth -= 1
            elif ch == '&' and depth == 0:
                parts.append(expr[start:i])
                start = i + 1
        i += 1
    parts.append(expr[start:])
    return parts

def eval_excel_formula(formula, wb, cache, stack=(), current_sheet=None):
    expr = formula[1:].strip()
    parts = split_concat(expr)
    if len(parts) > 1:
        return ''.join(excel_text(eval_excel_expr(part, wb, cache, stack, current_sheet)) for part in parts)
    return eval_excel_expr(expr, wb, cache, stack, current_sheet)

def eval_excel_expr(expr, wb, cache, stack=(), current_sheet=None):
    literals = []
    def hold(match):
        literals.append(match.group(0))
        return f'__L{len(literals) - 1}__'
    expr = re.sub(r'"(?:[^"]|"")*"', hold, expr)
    expr = expr.replace('NORM.S.INV', 'NORM_S_INV').replace('NORM.S.DIST', 'NORM_S_DIST')
    pattern = r"'([^']+)'!\$?([A-Z]+\$?\d+)(?::\$?([A-Z]+\$?\d+))?|(?<![A-Z0-9_])\$?([A-Z]+\$?\d+)(?::\$?([A-Z]+\$?\d+))?"
    def ref(match):
        sheet = match.group(1)
        first = (match.group(2) or match.group(4)).replace('$', '')
        last = match.group(3) or match.group(5)
        if last:
            return f'CELL({sheet!r},{first!r},{last.replace("$", "")!r})'
        return f'CELL({sheet!r},{first!r})'
    expr = re.sub(pattern, ref, expr)
    expr = expr.replace('<>', '!=')
    expr = re.sub(r'(?<![<>!])=(?!=)', '==', expr)
    expr = re.sub(r'\bFALSE\b', 'False', expr)
    expr = re.sub(r'\bTRUE\b', 'True', expr)
    for i, literal in enumerate(literals):
        expr = expr.replace(f'__L{i}__', literal)
    def cell_value(sheet, address):
        sheet = sheet or current_sheet or wb.active.title
        key = (sheet, address)
        if key in cache:
            return cache[key]
        raw = wb[sheet][address].value
        if isinstance(raw, str) and raw.startswith('='):
            if key in stack:
                raise ValueError('circular formula ' + repr(key))
            value = eval_excel_formula(raw, wb, cache, stack + (key,), sheet)
            cache[key] = value
            return value
        if isinstance(raw, (date, datetime)):
            return float(to_excel(raw))
        return raw
    def cell(sheet, address, end=None):
        sheet = sheet or current_sheet or wb.active.title
        if end:
            return XRange([[cell_value(sheet, c.coordinate) for c in row] for row in wb[sheet][f'{address}:{end}']])
        return cell_value(sheet, address)
    def stdev_s(*args):
        values = [float(v) for v in flatten(args)]
        mean = sum(values) / len(values)
        return (sum((v - mean) ** 2 for v in values) / (len(values) - 1)) ** 0.5
    env = {
        'CELL': cell,
        'IF': lambda condition, yes, no: yes if condition else no,
        'IFERROR': lambda value, fallback: value,
        'AND': lambda *args: all(flatten(args)),
        'OR': lambda *args: any(flatten(args)),
        'ROUND': xl_round,
        'SQRT': math.sqrt,
        'CEILING': xceiling,
        'SUM': lambda *args: sum((float(v) for v in flatten(args)), 0.0),
        'COUNTIF': xcountif,
        'COUNTIFS': xcountifs,
        'SUMIF': xsumif,
        'SUMIFS': xsumifs,
        'COUNTA': lambda *args: sum(1 for v in flatten(args) if v not in (None, '')),
        'AVERAGE': lambda *args: sum(float(v) for v in flatten(args)) / len(flatten(args)),
        'MIN': lambda *args: min(flatten(args)),
        'MAX': lambda *args: max(flatten(args)),
        'STDEV_S': stdev_s,
        'ABS': abs,
        'VLOOKUP': xvlookup,
        'LEN': lambda value: len(excel_text(value)),
        'NORM_S_INV': lambda x: ND.inv_cdf(float(x)),
        'NORM_S_DIST': lambda x, cumulative=True: ND.cdf(float(x)) if cumulative else math.exp(-0.5 * float(x) ** 2) / math.sqrt(2 * math.pi),
    }
    return eval(expr, {'__builtins__': {}}, env)

def validate_formula_semantics(wb):
    formulas = [(ws.title, c.coordinate, c.value) for ws in wb for row in ws for c in row if c.data_type == 'f']
    expected_keys = {(s, coord) for (s, coord) in EXPECT}
    actual_keys = {(s, coord) for s, coord, _f in formulas}
    assert actual_keys == expected_keys, (sorted(actual_keys - expected_keys)[:5], sorted(expected_keys - actual_keys)[:5])
    cache = {}
    errors = []
    max_error = 0.0
    for sheet, coord, formula in formulas:
        got = eval_excel_formula(formula, wb, cache, current_sheet=sheet)
        expected = EXPECT[(sheet, coord)]
        if isinstance(got, str) or isinstance(expected, str):
            if got != expected:
                errors.append((sheet, coord, expected, got, formula))
            continue
        diff = abs(float(got) - float(expected))
        max_error = max(max_error, diff)
        if diff > 1e-7:
            errors.append((sheet, coord, expected, got, formula))
    assert not errors, errors[:10]
    return max_error

# ---------- attachments：只放输入事实与规则，不放派生答案 ----------
wb = openpyxl.Workbook()
wb.remove(wb.active)
sheet_table(wb, "实验任务书", f"{BRAND} · 会员积分体系改革实验任务书", ["项目", "内容"], [
    ["实验主体", f"{COMPANY}（平台品牌：{BRAND}）"],
    ["实验编号", EXP_ID],
    ["决策问题", "会员积分获取与消耗规则改革包是否因果提升28日重复购买率"],
    ["随机化单元", "会员ID；首次合格触达前完成随机分配并在实验期保持原组"],
    ["目标人群", "近180天有至少1笔支付成功订单，且在纳排窗口内首次合格触达的会员"],
    ["对照组", "维持现行积分规则包"],
    ["实验组", "启用积分获取增强与消耗门槛降低的改革规则包"],
    ["可用纳排窗口", "2026-02-09至2026-03-08；最终周期由统计与成熟期约束决定"],
    ["输出", "会员积分体系改革实验假设设计报告.xlsx"],
    ["边界", "本题只做单个实验的深度假设设计；不做多实验backlog、ICE评分或季度排期"],
    ["平台能力选项数量/顺序以领取时为准", "领题后按form_extra.json索引核对"],
], [24, 112])
sheet_table(wb, "因果口径", f"{BRAND} · 因果估计量与归因边界", ["规则", "口径", "设计后果"], [
    ["主要估计量", "ITT ATE：E[Y(1)-Y(0)]，Y为随机化后28天内至少一次重复购买", "不按实际查看、积分获取或核销行为重新分组"],
    ["对照原则", "同一纳排窗口同期对照", "禁止用实验前历史均值替代同期对照"],
    ["随机化前排除", "员工、测试号、机器人、互斥实验命中者在随机化前排除", "随机化后不得因结果缺失或低参与度剔除"],
    ["干预包解释", "获取规则与消耗规则作为一个政策包估计总效应", "不得把效应拆分归因给单一规则组件"],
    ["干扰控制", "同一会员ID跨端保持同组；家庭共用账户做敏感性标记", "不假设跨会员社交网络溢出为零以外的强结构"],
    ["成熟期", "每名会员固定28天结局窗口", "未成熟会员不得进入主分析"],
], [22, 82, 66])
sheet_table(wb, "边界判例", f"{BRAND} · 纳入、排除与ITT判例", ["类型", "判例"], [list(r) for r in ELIGIBILITY_ROWS], [16, 116])
wb.save(os.path.join(ATT, "附件01_实验任务书与因果口径.xlsx"))

wb = openpyxl.Workbook()
wb.remove(wb.active)
sheet_table(wb, "周度复购基线", f"{BRAND} · 会员28日复购周度基线", ["周次", "开始日期", "结束日期", "合格会员数", "28日复购会员数"], [
    [w, s, e, q, x] for w, s, e, q, x in WEEKLY_ROWS
], [10, 14, 14, 16, 18], {2: DATEFMT, 3: DATEFMT, 4: INT, 5: INT}, [
    "本表只给原始分子分母，不给汇总结论；复购=首次合格触达后28天内至少1笔支付成功订单。",
])
sheet_table(wb, "会员等级分层", f"{BRAND} · 会员等级分层基线", ["会员等级", "合格会员数", "28日复购会员数", "说明"], [
    list(r) for r in TIER_ROWS
], [16, 16, 18, 58], {2: INT, 3: INT})
sheet_table(wb, "渠道分层", f"{BRAND} · 触达渠道分层基线", ["渠道", "合格会员数", "28日复购会员数", "说明"], [
    list(r) for r in CHANNEL_ROWS
], [16, 16, 18, 58], {2: INT, 3: INT})
sheet_table(wb, "流量预测", f"{BRAND} · 有效随机化会员日流量预测", ["星期", "预计有效随机化会员数"], [
    list(r) for r in WEEKDAY_TRAFFIC
], [14, 24], {2: INT}, [
    "有效随机化会员数已扣除员工、测试号、机器人和互斥实验命中；实际纳排天数以交付物复算为准。",
])
wb.save(os.path.join(ATT, "附件02_会员复购基线台账.xlsx"))

wb = openpyxl.Workbook()
wb.remove(wb.active)
sheet_table(wb, "规则对照", f"{BRAND} · 会员积分规则改革包对照", ["模块", "对照组现行规则", "实验组改革规则", "设计说明"], [
    list(r) for r in RULE_ROWS
], [22, 48, 58, 46])
sheet_table(wb, "触达与资格", f"{BRAND} · 实验触达与资格规则", ["类型", "判例"], [list(r) for r in ELIGIBILITY_ROWS], [16, 116])
sheet_table(wb, "商业输入", f"{BRAND} · 商业与积分负债输入", ["参数", "数值", "单位", "说明"], [
    list(r) for r in ECON_INPUT_ROWS
], [34, 18, 18, 58], {2: NUM2}, [
    "本表为财务输入参数，不是实验效果估计；金额单位均为人民币元。",
])
wb.save(os.path.join(ATT, "附件03_积分规则变更方案.xlsx"))

wb = openpyxl.Workbook()
wb.remove(wb.active)
sheet_table(wb, "指标字典", f"{BRAND} · 核心、护栏与探索指标字典", ["指标ID", "层级", "指标", "定义", "用途", "成熟窗口", "阈值/解读"], [
    list(r) for r in METRIC_ROWS
], [10, 12, 26, 72, 20, 16, 42])
sheet_table(wb, "护栏阈值", f"{BRAND} · 护栏阈值与处置", ["护栏ID", "指标", "阈值", "监控频率", "越线处置"], [
    ["G1", "贡献毛利/会员", "实验组相对下降不得超过1.000000%", "每日", "暂停新增纳排，财务复核"],
    ["G2", "退款退货率", "绝对上升不得超过0.300000pp", "每日", "暂停新增纳排，复核核销规则"],
    ["G3", "会员投诉率", "绝对上升不得超过0.100000pp", "每日", "暂停新增纳排，客服专项排查"],
    ["G4", "人均增量积分负债成本", "不得超过0.50元/会员", "每日", "暂停新增纳排，财务重估"],
    ["G5", "SRM样本比率检验", "p<0.001即判定分流异常", "每日", "冻结读数，排查分流与埋点"],
], [10, 28, 48, 14, 54])
sheet_table(wb, "分析边界", f"{BRAND} · 指标使用边界", ["边界", "说明"], [
    ["层级化检验", "主指标显著后才按预设顺序解释次级核心指标"],
    ["探索指标", "只用于机制解释和下一轮假设生成，不输出确认性因果结论"],
    ["护栏指标", "护栏恶化本身可否决上线，不因主指标正向而豁免"],
    ["成熟度", "所有会员完成28天窗口前只监控安全和分流，不读主效应"],
], [24, 104])
wb.save(os.path.join(ATT, "附件04_指标字典与护栏阈值.xlsx"))

wb = openpyxl.Workbook()
wb.remove(wb.active)
sheet_table(wb, "统计参数", f"{BRAND} · 实验统计设计输入参数", ["参数", "数值", "单位", "说明"], [
    ["显著性水平α", ALPHA, "双侧", "主效应两比例检验"],
    ["统计功效", POWER, "比例", "1-β"],
    ["分流比例", SPLIT, "每组占比", "对照/实验各50%"],
    ["目标相对MDE", TARGET_REL_MDE, "相对基线", "业务与统计共同确认"],
    ["最短完整周循环", MIN_WEEK_CYCLES, "个", "覆盖周末积分加速与周中差异"],
    ["结局成熟窗口", OUTCOME_MATURITY_DAYS, "天", "每名会员固定随访"],
    ["数据延迟", DATA_LATENCY_DAYS, "天", "订单与积分流水T+2冻结"],
    ["最长可用纳排天数", MAX_ENROLLMENT_DAYS, "天", "可用窗口上限，不等于最终设计"],
    ["SRM警戒α", SRM_ALPHA, "比例", "卡方检验警戒线"],
], [28, 16, 18, 66], {2: "0.000000"})
sheet_table(wb, "合规核对", f"{BRAND} · 实验合规核对清单", ["编号", "事项", "核对口径", "责任方", "状态"], [
    list(r) for r in COMPLIANCE_ROWS
], [10, 22, 76, 20, 14])
sheet_table(wb, "判定边界", f"{BRAND} · 实验判定边界输入", ["分支", "定义", "动作"], [
    ["上线建议", "主效应双侧显著且方向为正、全部护栏通过、SRM合格、成熟期完整、按观察δ重算的经济桥为正", "进入灰度上线评审"],
    ["迭代假设", "主效应不显著但护栏通过，或机制指标显示获取/核销链路断裂", "不放量，回到规则或触达迭代"],
    ["不上线", "主效应负向显著或经济桥为负", "维持现行规则"],
    ["熔断回滚", "任一护栏越线或SRM异常", "暂停新增纳排并回滚配置"],
], [18, 82, 42])
wb.save(os.path.join(ATT, "附件05_统计参数与合规核对.xlsx"))

# ---------- deliverable ----------
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "实验假设总览"
ws.cell(1, 1, f"{BRAND} · 会员积分体系改革实验假设设计报告").font = TF
ws.merge_cells("A1:F1")
intro = [
    ("实验编号", EXP_ID),
    ("研究问题", "在近180天有购买且实验窗口内首次合格触达的会员中，积分获取与消耗规则改革包相对现行规则，对随机化后28日重复购买率的因果效应是多少？"),
    ("干预", "实验组：每实付1元累计1.2积分；核心母婴品类周末1.5倍积分；核销门槛400积分；最高抵扣15%"),
    ("对照", "对照组：每实付1元累计1积分；核销门槛500积分；最高抵扣10%"),
    ("主要估计量", "ITT ATE = E[Y(1)-Y(0)]；Y=随机化后28天内至少1笔支付成功重复购买"),
    ("分析边界", "单实验深度假设设计；不做多实验backlog、ICE评分或季度排期"),
]
for r, (label, value) in enumerate(intro, 3):
    put(ws, r, 1, label, bold=True)
    put(ws, r, 2, value)
    ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=6)
for j, h in enumerate(["关键设计量", "数值", "格式", "来源", "说明"], 1):
    put(ws, 12, j, h, bold=True, fill=HDR)
overview_rows = [
    ("基线28日复购率", ("='基线与估计量'!$B$15", P0), PCT6FMT, "基线与估计量", "140,120名会员基线池化"),
    ("目标绝对MDE", ("='MDE样本量复算'!$B$9", TARGET_ABS_MDE), PCT6FMT, "MDE样本量复算", "相对基线提升6%"),
    ("所需样本量/组", ("='MDE样本量复算'!$B$16", float(N_PER_ARM)), INT, "MDE样本量复算", "两比例双侧检验"),
    ("统计达标天数", ("='MDE样本量复算'!$B$21", float(STAT_DAYS)), INT, "MDE样本量复算", "按日流量与50/50分流"),
    ("选定纳排天数", ("='MDE样本量复算'!$B$24", float(SELECTED_DAYS)), INT, "MDE样本量复算", "取统计天数与3个完整周循环较大者"),
    ("纳排结束日", ("='周期成熟期设计'!$B$11", float(to_excel(ENROLL_END))), DATEFMT, "周期成熟期设计", "含首日"),
    ("末员成熟期截止", ("='周期成熟期设计'!$B$13", float(to_excel(LAST_MATURITY_DATE))), DATEFMT, "周期成熟期设计", "每员固定28天"),
    ("预计样本量/组", ("='MDE样本量复算'!$B$25", EXPECTED_N_PER_ARM), INT, "MDE样本量复算", "按21天流量"),
    ("反解绝对MDE", ("='MDE样本量复算'!$B$27", INVERSE_ABS_MDE), PCT6FMT, "MDE样本量复算", "固定21天样本量反解"),
    ("目标MDE下实际功效", ("='MDE样本量复算'!$B$30", ACTUAL_POWER), PCT6FMT, "MDE样本量复算", "同一正态近似口径"),
    ("商业盈亏平衡MDE", ("='MDE样本量复算'!$B$35", BREAK_EVEN_ABS_MDE), PCT6FMT, "MDE样本量复算", "积分成本÷边际贡献"),
    ("目标MDE净增量贡献", ("='MDE样本量复算'!$B$40", float(TARGET_NET_INCREMENTAL_CONTRIBUTION)), NUM2, "MDE样本量复算", "扣除实验组增量积分负债"),
]
for r, row in enumerate(overview_rows, 13):
    for j, v in enumerate(row, 1):
        put(ws, r, j, v, fmt=row[2] if j == 2 else None)
autowidth(ws, [24, 34, 14, 22, 56, 18])
wrap_all(ws, 1)

# Sheet 2: baseline and estimand
ws = wb.create_sheet("基线与估计量")
ws.cell(1, 1, f"{BRAND} · 会员28日复购基线与因果估计量").font = TF
ws.merge_cells("A1:G1")
headers = ["周次", "开始日期", "结束日期", "合格会员数", "28日复购会员数", "周度复购率", "会员数占比"]
for j, h in enumerate(headers, 1):
    put(ws, 3, j, h, bold=True, fill=HDR)
for idx, row in enumerate(WEEKLY_ROWS, 4):
    src = idx
    expected_rate = row[4] / row[3]
    vals = [
        (f"='源数据快照'!A{src}", row[0]),
        (f"='源数据快照'!B{src}", float(to_excel(row[1]))),
        (f"='源数据快照'!C{src}", float(to_excel(row[2]))),
        (f"='源数据快照'!D{src}", row[3]),
        (f"='源数据快照'!E{src}", row[4]),
        (f"=E{idx}/D{idx}", expected_rate),
        (f"=D{idx}/$D$12", row[3] / BASE_TOTAL),
    ]
    for j, v in enumerate(vals, 1):
        fmt = DATEFMT if j in (2, 3) else INT if j in (4, 5) else PCT6FMT if j in (6, 7) else None
        put(ws, idx, j, v, fmt=fmt)
put(ws, 12, 1, "合计", bold=True)
put(ws, 12, 4, ("=SUM(D4:D11)", BASE_TOTAL), fmt=INT, bold=True)
put(ws, 12, 5, ("=SUM(E4:E11)", BASE_REPEAT), fmt=INT, bold=True)
put(ws, 12, 6, ("=E12/D12", P0), fmt=PCT6FMT, bold=True)
put(ws, 12, 7, ("=SUM(G4:G11)", 1.0), fmt=PCT6FMT, bold=True)
for r, (label, formula, expected, fmt) in enumerate([
    ("池化基线复购率", "=E12/D12", P0, PCT6FMT),
    ("周度均值复购率", "=AVERAGE(F4:F11)", sum(WEEKLY_RATES) / 8, PCT6FMT),
    ("周度最低复购率", "=MIN(F4:F11)", min(WEEKLY_RATES), PCT6FMT),
    ("周度最高复购率", "=MAX(F4:F11)", max(WEEKLY_RATES), PCT6FMT),
    ("周度波动范围pp", "=(B18-B17)*100", (max(WEEKLY_RATES) - min(WEEKLY_RATES)) * 100, NUM2),
], 15):
    put(ws, r, 1, label, bold=True)
    put(ws, r, 2, (formula, expected), fmt=fmt)
put(ws, 22, 1, "因果估计量定义", bold=True)
ws.merge_cells("A22:G22")
for j, h in enumerate(["要素", "定义", "识别含义"], 1):
    put(ws, 23, j, h, bold=True, fill=HDR)
estimand_rows = [
    ["分析总体", "随机化时满足资格的会员全集；不因后续查看、积分获取或核销行为改变分母", "避免条件化于处理后变量"],
    ["处理状态", "Z=1为分配至改革规则包，Z=0为分配至现行规则包", "干预包总效应，不拆分组件"],
    ["潜在结局", "Y(z)=会员在随机化后28天内至少1笔支付成功重复购买", "二进制结局，逾期窗口统一成熟"],
    ["主要估计量", "τITT=E[Y(1)-Y(0)]，用同期对照组与实验组28日复购率差估计", "回答政策包上线后的平均因果效应"],
    ["效应方向", "δ=pT-pC；H0:δ=0，H1:δ≠0；上线决策额外要求δ方向为正", "统计检验与商业判定分离"],
]
for r, row in enumerate(estimand_rows, 24):
    for j, v in enumerate(row, 1):
        put(ws, r, j, v)
put(ws, 31, 1, "基线闭合校验", bold=True)
ws.merge_cells("A31:G31")
for j, h in enumerate(["校验项", "左侧值", "右侧值", "差异", "结果", "口径"], 1):
    put(ws, 32, j, h, bold=True, fill=HDR)
closure_rows = [
    ("周度会员数", "=SUM(D4:D11)", BASE_TOTAL, f"=SUM('源数据快照'!D4:D11)", BASE_TOTAL, "周度明细=基线总盘"),
    ("周度复购会员", "=SUM(E4:E11)", BASE_REPEAT, f"=SUM('源数据快照'!E4:E11)", BASE_REPEAT, "分子闭合"),
    ("等级会员数", "=SUM('源数据快照'!B15:B18)", BASE_TOTAL, "=D12", BASE_TOTAL, "等级分层会员数=总盘"),
    ("等级复购会员", "=SUM('源数据快照'!C15:C18)", BASE_REPEAT, "=E12", BASE_REPEAT, "等级分层分子=总分子"),
    ("渠道会员数", "=SUM('源数据快照'!B22:B24)", BASE_TOTAL, "=D12", BASE_TOTAL, "渠道分层会员数=总盘"),
    ("渠道复购会员", "=SUM('源数据快照'!C22:C24)", BASE_REPEAT, "=E12", BASE_REPEAT, "渠道分层分子=总分子"),
]
for r, (name, lf, lv, rf, rv, note) in enumerate(closure_rows, 33):
    put(ws, r, 1, name)
    put(ws, r, 2, (lf, lv), fmt=INT)
    put(ws, r, 3, (rf, rv), fmt=INT)
    put(ws, r, 4, (f"=ROUND(B{r}-C{r},10)", 0), fmt=INT)
    put(ws, r, 5, (f'=IF(ABS(D{r})<0.000001,"通过","失败")', "通过"))
    put(ws, r, 6, note)
autowidth(ws, [12, 14, 14, 16, 18, 18, 18])
wrap_all(ws, 1)
ws.freeze_panes = "A4"

# Sheet 3: hypotheses and metrics
ws = wb.create_sheet("假设与指标体系")
ws.cell(1, 1, f"{BRAND} · H1/H0可证伪假设与指标分层").font = TF
ws.merge_cells("A1:G1")
put(ws, 3, 1, "假设要素", bold=True, fill=HDR)
put(ws, 3, 2, "形式化表述", bold=True, fill=HDR)
put(ws, 3, 3, "可证伪条件", bold=True, fill=HDR)
hyp_rows = [
    ["H0", "δ=pT-pC=0；改革规则包对28日重复购买率无因果效应", "若双侧检验拒绝H0且方向非零，则H0被证伪"],
    ["H1", "δ=pT-pC≠0；改革规则包对28日重复购买率存在正向或负向因果效应", "若p≥0.05或成熟度/分流不合格，则不得宣称H1成立"],
    ["上线补充条件", "即使拒绝H0，也必须δ估计方向为正、护栏全部通过、SRM合格、按观察δ重算的经济桥为正", "统计显著不等于直接上线"],
    ["估计对象", "干预包总效应，不分解为获取规则或消耗规则的单组件效应", "任何单组件归因均超出本实验设计"],
]
for r, row in enumerate(hyp_rows, 4):
    for j, v in enumerate(row, 1):
        put(ws, r, j, v)
put(ws, 10, 1, "指标体系分层", bold=True)
ws.merge_cells("A10:G10")
for j, h in enumerate(["指标ID", "层级", "指标", "定义", "用途", "成熟窗口", "阈值/解读"], 1):
    put(ws, 11, j, h, bold=True, fill=HDR)
for r, row in enumerate(METRIC_ROWS, 12):
    for j, v in enumerate(row, 1):
        put(ws, r, j, v)
put(ws, 28, 1, "指标分层闭合", bold=True)
ws.merge_cells("A28:G28")
for j, h in enumerate(["层级", "数量", "占比", "校验", "说明"], 1):
    put(ws, 29, j, h, bold=True, fill=HDR)
layer_counts = Counter(r[1] for r in METRIC_ROWS)
for r, layer in enumerate(["核心", "护栏", "探索"], 30):
    put(ws, r, 1, layer)
    put(ws, r, 2, (f'=COUNTIF($B$12:$B$25,A{r})', layer_counts[layer]), fmt=INT)
    put(ws, r, 3, (f"=B{r}/$B$33", layer_counts[layer] / len(METRIC_ROWS)), fmt=PCT6FMT)
    put(ws, r, 4, (f'=IF(B{r}>0,"通过","失败")', "通过"))
    put(ws, r, 5, "层级互斥且覆盖全部指标")
put(ws, 33, 1, "合计", bold=True)
put(ws, 33, 2, ("=SUM(B30:B32)", len(METRIC_ROWS)), fmt=INT, bold=True)
put(ws, 33, 3, ("=SUM(C30:C32)", 1.0), fmt=PCT6FMT, bold=True)
put(ws, 33, 4, (f'=IF(B33=COUNTA($A$12:$A$25),"通过","失败")', "通过"), bold=True)
put(ws, 35, 1, "指标判定顺序", bold=True)
put(ws, 35, 2, "先核SRM与成熟度，再读主指标；主指标显著后按C2→C3做层级化次级解释；护栏任何一项失败均可否决上线；探索指标只用于机制解释与下一轮假设生成。")
ws.merge_cells("B35:G35")
autowidth(ws, [12, 12, 28, 76, 22, 16, 46])
wrap_all(ws, 1)
ws.freeze_panes = "A12"

# Sheet 4: MDE and sample size
ws = wb.create_sheet("MDE样本量复算")
ws.cell(1, 1, f"{BRAND} · MDE与样本量双向复算").font = TF
ws.merge_cells("A1:E1")
for j, h in enumerate(["参数/结果", "数值", "单位/格式", "公式语义", "来源"], 1):
    put(ws, 3, j, h, bold=True, fill=HDR)
calc_rows = [
    (4, "显著性水平α", ("='源数据快照'!B38", ALPHA), PCT6FMT, "双侧检验", "附件05"),
    (5, "统计功效", ("='源数据快照'!B39", POWER), PCT6FMT, "1-β", "附件05"),
    (6, "分流比例/组", ("='源数据快照'!B40", SPLIT), PCT6FMT, "对照/实验各50%", "附件05"),
    (7, "基线复购率p0", ("='基线与估计量'!$B$15", P0), PCT6FMT, "25,781÷140,120", "附件02"),
    (8, "目标相对MDE", ("='源数据快照'!B41", TARGET_REL_MDE), PCT6FMT, "业务最小可行动相对提升", "附件05"),
    (9, "目标绝对MDE d", ("=B7*B8", TARGET_ABS_MDE), PCT6FMT, "d=p0×相对MDE", "实算"),
    (10, "设计实验组率p1", ("=B7+B9", P1_DESIGN), PCT6FMT, "p1=p0+d", "实算"),
    (11, "Z(1-α/2)", ("=NORM.S.INV(1-B4/2)", Z_ALPHA), "0.000000", "标准正态反函数", "实算"),
    (12, "Z(功效)", ("=NORM.S.INV(B5)", Z_POWER), "0.000000", "标准正态反函数", "实算"),
    (13, "(Zα+Zβ)²", ("=(B11+B12)*(B11+B12)", Z_SUM_SQ), "0.000000", "平方项", "实算"),
    (14, "方差和", ("=B7*(1-B7)+B10*(1-B10)", VAR_SUM), "0.000000", "p0(1-p0)+p1(1-p1)", "实算"),
    (15, "样本量精确值/组", ("=B13*B14/(B9*B9)", N_EXACT), "0.000000", "n=A×方差和÷d²", "实算"),
    (16, "所需样本量/组", ("=CEILING(B15,1)", float(N_PER_ARM)), INT, "向上取整", "实算"),
    (17, "所需总样本量", ("=B16*2", float(TOTAL_REQUIRED_N)), INT, "两组相等", "实算"),
    (18, "日有效随机化会员", ("='源数据快照'!B47", DAILY_VALID_TOTAL), INT, "7日流量预测均值", "附件02"),
    (19, "日样本量/组", ("=B18*B6", PER_ARM_DAILY), INT, "日流量×分流比例", "实算"),
    (20, "统计达标天数精确值", ("=B16/B19", STAT_DAYS_EXACT), "0.000000", "所需n/组÷日n/组", "实算"),
    (21, "统计达标天数", ("=CEILING(B20,1)", float(STAT_DAYS)), INT, "向上取整", "实算"),
    (22, "最短完整周循环", ("='源数据快照'!B42", float(MIN_WEEK_CYCLES)), INT, "业务周期约束", "附件05"),
    (23, "最短纳排天数", ("=B22*7", float(MIN_DURATION_DAYS)), INT, "完整周循环×7", "实算"),
    (24, "选定纳排天数", ("=MAX(B21,B23)", float(SELECTED_DAYS)), INT, "统计天数与周期约束取大", "实算"),
    (25, "预计样本量/组", ("=B19*B24", EXPECTED_N_PER_ARM), INT, "日n/组×选定天数", "实算"),
    (26, "预计总样本量", ("=B25*2", EXPECTED_TOTAL_N), INT, "两组合计", "实算"),
    (27, "反解绝对MDE", ("=((B13*(1-2*B7))+SQRT((B13*(1-2*B7))*(B13*(1-2*B7))+8*B13*B7*(1-B7)*(B25+B13)))/(2*(B25+B13))", INVERSE_ABS_MDE), PCT6FMT, "固定n二次方程正根", "实算"),
    (28, "反解相对MDE", ("=B27/B7", INVERSE_REL_MDE), PCT6FMT, "反解d÷p0", "实算"),
    (29, "反解绝对MDE(pp)", ("=B27*100", INVERSE_ABS_MDE * 100), "0.000000", "百分点", "实算"),
    (30, "目标MDE下实际功效", ("=NORM.S.DIST(B9*SQRT(B25)/SQRT(B14)-B11,TRUE)", ACTUAL_POWER), PCT6FMT, "同一正态近似口径反推", "实算"),
    (31, "复购订单平均实付", ("='源数据快照'!B52", float(AOV_REPEAT)), NUM2, "元/单", "附件03"),
    (32, "贡献毛利率", ("='源数据快照'!B53", CONTRIBUTION_MARGIN_RATE), PCT6FMT, "财务输入", "附件03"),
    (33, "边际贡献/复购订单", ("=B31*B32", float(MARGIN_PER_REPEAT_ORDER)), NUM2, "AOV×贡献毛利率", "实算"),
    (34, "增量积分负债/实验组会员", ("='源数据快照'!B54", float(INCREMENTAL_POINTS_COST_PER_TREATED)), NUM2, "财务计提输入", "附件03"),
    (35, "商业盈亏平衡绝对MDE", ("=B34/B33", BREAK_EVEN_ABS_MDE), PCT6FMT, "成本÷边际贡献", "实算"),
    (36, "商业盈亏平衡相对MDE", ("=B35/B7", BREAK_EVEN_REL_MDE), PCT6FMT, "盈亏平衡d÷p0", "实算"),
    (37, "目标MDE预期增量复购会员（实验组）", ("=B9*B25", TARGET_INCREMENTAL_BUYERS), "0.000000", "d×实验组预计样本量", "实算"),
    (38, "目标MDE增量毛利", ("=ROUND(B37*B33,2)", float(TARGET_INCREMENTAL_GROSS_MARGIN)), NUM2, "增量会员×边际贡献", "实算"),
    (39, "目标MDE增量积分成本", ("=ROUND(B25*B34,2)", float(TARGET_INCREMENTAL_POINTS_COST)), NUM2, "实验组样本×人均成本", "实算"),
    (40, "目标MDE净增量贡献", ("=ROUND(B38-B39,2)", float(TARGET_NET_INCREMENTAL_CONTRIBUTION)), NUM2, "毛利-积分成本", "实算"),
    (41, "反解MDE回代样本量", ("=B13*(B7*(1-B7)+(B7+B27)*(1-(B7+B27)))/(B27*B27)", INVERSE_CHECK_N), "0.000000", "把反解d代回正向公式", "双向复算"),
    (42, "反解勾稽差", ("=ROUND(B41-B25,10)", 0.0), "0.0000000000", "回代n-预计n", "必须为0"),
    (43, "流量样本勾稽差", ("=ROUND(B18*B24*B6*2-B26,10)", 0.0), "0.0000000000", "流量推导总n-预计总n", "必须为0"),
]
for r, label, val, fmt, formula_note, source in calc_rows:
    put(ws, r, 1, label, bold=True if r in (16, 24, 27, 40) else False)
    put(ws, r, 2, val, fmt=fmt)
    put(ws, r, 3, fmt)
    put(ws, r, 4, formula_note)
    put(ws, r, 5, source)
put(ws, 46, 1, "公式声明", bold=True)
put(ws, 46, 2, "正向：n/组=(Zα+Zβ)²×[p0(1-p0)+p1(1-p1)]÷(p1-p0)²；反向：固定n后解(n+A)d²-A(1-2p0)d-2Ap0(1-p0)=0的正根。")
ws.merge_cells("B46:E46")
autowidth(ws, [34, 22, 18, 58, 18])
wrap_all(ws, 1)
ws.freeze_panes = "A4"

# Sheet 5: calendar and maturity
ws = wb.create_sheet("周期成熟期设计")
ws.cell(1, 1, f"{BRAND} · 实验周期、成熟期与流量闭合").font = TF
ws.merge_cells("A1:G1")
for j, h in enumerate(["里程碑/参数", "数值", "说明"], 1):
    put(ws, 3, j, h, bold=True, fill=HDR)
calendar_rows = [
    (4, "基线开始", ("='源数据快照'!B67", float(to_excel(BASELINE_START))), DATEFMT, "8周基线起点"),
    (5, "基线结束", ("='源数据快照'!B68", float(to_excel(BASELINE_END))), DATEFMT, "8周基线终点"),
    (6, "纳排开始", ("='源数据快照'!B69", float(to_excel(ENROLL_START))), DATEFMT, "周一，覆盖完整周"),
    (7, "可用最晚结束", ("='源数据快照'!B70", float(to_excel(AVAILABLE_END))), DATEFMT, "业务可用窗口上限"),
    (8, "统计达标天数", ("='MDE样本量复算'!B21", float(STAT_DAYS)), INT, "来自样本量复算"),
    (9, "最短完整周期天数", ("='MDE样本量复算'!B23", float(MIN_DURATION_DAYS)), INT, "3个完整周循环"),
    (10, "选定纳排天数", ("='MDE样本量复算'!B24", float(SELECTED_DAYS)), INT, "max(统计天数,完整周期)"),
    (11, "纳排结束", ("=B6+B10-1", float(to_excel(ENROLL_END))), DATEFMT, "含首日"),
    (12, "首员成熟期截止", ("=B6+'源数据快照'!B43", float(to_excel(FIRST_MATURITY_DATE))), DATEFMT, "首日入组+28天"),
    (13, "末员成熟期截止", ("=B11+'源数据快照'!B43", float(to_excel(LAST_MATURITY_DATE))), DATEFMT, "末日入组+28天"),
    (14, "数据冻结日", ("=B13+'源数据快照'!B44", float(to_excel(DATA_FREEZE_DATE))), DATEFMT, "T+2数据延迟"),
    (15, "主读数日", ("=B14+1", float(to_excel(PRIMARY_READOUT_DATE))), DATEFMT, "冻结后首个工作日读数"),
    (16, "完整周循环数", ("=B10/7", SELECTED_DAYS / 7), "0.000000", "必须为整数"),
    (17, "完整周校验", ("=IF(B16=ROUND(B16,0),1,0)", 1), INT, "1=通过"),
]
for r, label, val, fmt, note in calendar_rows:
    put(ws, r, 1, label, bold=True)
    put(ws, r, 2, val, fmt=fmt)
    put(ws, r, 3, note)
put(ws, 20, 1, "纳排期日流量闭合", bold=True)
ws.merge_cells("A20:G20")
for j, h in enumerate(["序号", "日期", "星期", "预计有效随机化会员", "对照组", "实验组", "累计会员"], 1):
    put(ws, 21, j, h, bold=True, fill=HDR)
for idx, (seq, day, weekday, valid) in enumerate(TRAFFIC_21, 22):
    vals = [
        seq,
        (f"=$B$6+A{idx}-1", float(to_excel(day))),
        weekday,
        (f"=VLOOKUP(C{idx},'源数据快照'!$A$28:$B$34,2,FALSE)", valid),
        (f"=D{idx}*'MDE样本量复算'!$B$6", valid * SPLIT),
        (f"=D{idx}*'MDE样本量复算'!$B$6", valid * SPLIT),
        (f"=SUM($D$22:$D${idx})", sum(r[3] for r in TRAFFIC_21[:seq])),
    ]
    for j, v in enumerate(vals, 1):
        put(ws, idx, j, v, fmt=DATEFMT if j == 2 else INT if j in (1, 4, 5, 6, 7) else None)
total_row = 22 + len(TRAFFIC_21)
put(ws, total_row, 1, "合计", bold=True)
for col, expected in [(4, TRAFFIC_21_TOTAL), (5, TRAFFIC_21_TOTAL / 2), (6, TRAFFIC_21_TOTAL / 2)]:
    letter = get_column_letter(col)
    put(ws, total_row, col, (f"=SUM({letter}22:{letter}{total_row - 1})", expected), fmt=INT, bold=True)
put(ws, total_row, 7, (f"=G{total_row - 1}", TRAFFIC_21_TOTAL), fmt=INT, bold=True)
check_row = total_row + 2
put(ws, check_row, 1, "流量勾稽差", bold=True)
put(ws, check_row, 2, (f"=ROUND(D{total_row}-'MDE样本量复算'!B26,10)", 0.0), fmt="0.0000000000")
put(ws, check_row, 3, (f'=IF(B{check_row}=0,"通过","失败")', "通过"))
mat_start = check_row + 3
put(ws, mat_start, 1, "分周成熟期", bold=True)
ws.merge_cells(start_row=mat_start, start_column=1, end_row=mat_start, end_column=7)
for j, h in enumerate(["纳排周", "开始", "结束", "成熟截止", "预计会员", "读数约束", "用途"], 1):
    put(ws, mat_start + 1, j, h, bold=True, fill=HDR)
week_chunks = [(1, 22, 28), (2, 29, 35), (3, 36, 42)]
for i, (wk, r1, r2) in enumerate(week_chunks, mat_start + 2):
    start_day = ENROLL_START + timedelta(days=(wk - 1) * 7)
    end_day = start_day + timedelta(days=6)
    mat_day = end_day + timedelta(days=OUTCOME_MATURITY_DAYS)
    members = sum(row[3] for row in TRAFFIC_21[(wk - 1) * 7:wk * 7])
    vals = [
        f"W{wk}",
        (f"=B{r1}", float(to_excel(start_day))),
        (f"=B{r2}", float(to_excel(end_day))),
        (f"=C{i}+'源数据快照'!B43", float(to_excel(mat_day))),
        (f"=SUM(D{r1}:D{r2})", members),
        "该周全员成熟前不得读主效应",
        "新奇效应与成熟期诊断",
    ]
    for j, v in enumerate(vals, 1):
        put(ws, i, j, v, fmt=DATEFMT if j in (2, 3, 4) else INT if j == 5 else None)
rule_row = mat_start + 7
put(ws, rule_row, 1, "读数纪律", bold=True)
put(ws, rule_row, 2, "第1~21天只监控SRM、护栏、埋点与流量；不得进行疗效停表。每名会员满28天后才纳入主分析；末员成熟并完成T+2冻结后，主读数一次性执行。")
ws.merge_cells(start_row=rule_row, start_column=2, end_row=rule_row, end_column=7)
autowidth(ws, [16, 16, 12, 20, 16, 32, 28])
wrap_all(ws, 1)

# Sheet 6: decision rules and compliance
ws = wb.create_sheet("判定规则合规")
ws.cell(1, 1, f"{BRAND} · 实验判定规则与合规核对").font = TF
ws.merge_cells("A1:F1")
for j, h in enumerate(["门禁", "通过条件", "失败处置", "依据", "责任方", "状态口径"], 1):
    put(ws, 3, j, h, bold=True, fill=HDR)
decision_rows = [
    ["SRM分流质量", "对照/实验50/50卡方检验p≥0.001", "冻结读数并排查分流", "附件04/05", "数据分析师", "硬门禁"],
    ["成熟度", "全部随机化会员完成28天结局窗口并完成T+2冻结", "不得读主效应", "周期成熟期设计", "数据分析师", "硬门禁"],
    ["统计显著性", "H0:δ=0双侧检验p<0.05且δ方向为正", "不得上线；进入迭代或不上线分支", "MDE样本量复算", "实验策略专员", "硬门禁"],
    ["护栏", "G1~G5全部通过", "任一失败即暂停新增纳排并回滚配置", "附件04", "实验负责人", "硬门禁"],
    ["经济桥", "以观察δ×实验组分析样本重算净增量贡献>0，且积分负债成本≤0.50元/会员", "财务复核；未通过则不放量", "附件03", "财务经理", "硬门禁"],
    ["合规", "8项合规核对全部已批准", "未批准不得启动或放量", "附件05", "合规负责人", "硬门禁"],
]
for r, row in enumerate(decision_rows, 4):
    for j, v in enumerate(row, 1):
        put(ws, r, j, v)
put(ws, 12, 1, "最终分支", bold=True)
ws.merge_cells("A12:F12")
for j, h in enumerate(["分支", "定义", "动作", "不得做的事", "输出"], 1):
    put(ws, 13, j, h, bold=True, fill=HDR)
branch_rows = [
    ["上线建议", "统计显著正向+护栏通过+SRM合格+成熟完整+按观察δ重算的经济桥为正+合规批准", "进入灰度上线评审", "不得跳过灰度直接全量", "上线评审包"],
    ["迭代假设", "主效应不显著但护栏通过，或机制指标显示链路断裂", "回到规则、触达或核销链路迭代", "不得把探索指标当确认性证据", "下一轮假设"],
    ["不上线", "主效应负向显著或经济桥为负", "维持现行积分规则", "不得用短期积分核销替代复购结论", "不上线记录"],
    ["熔断回滚", "任一护栏越线或SRM异常", "暂停新增纳排，保留已入组会员观察", "不得只剔除实验组异常样本", "事故与复盘记录"],
]
for r, row in enumerate(branch_rows, 14):
    for j, v in enumerate(row, 1):
        put(ws, r, j, v)
put(ws, 20, 1, "合规核对闭合", bold=True)
ws.merge_cells("A20:F20")
for j, h in enumerate(["编号", "事项", "责任方", "状态", "核对结果"], 1):
    put(ws, 21, j, h, bold=True, fill=HDR)
for i, row in enumerate(COMPLIANCE_ROWS, 22):
    snap_row = 57 + (i - 22)
    vals = [
        (f"='源数据快照'!A{snap_row}", row[0]),
        (f"='源数据快照'!B{snap_row}", row[1]),
        (f"='源数据快照'!D{snap_row}", row[3]),
        (f"='源数据快照'!E{snap_row}", row[4]),
        (f'=IF(D{i}="已批准","通过","失败")', "通过"),
    ]
    for j, v in enumerate(vals, 1):
        put(ws, i, j, v)
sum_row = 22 + len(COMPLIANCE_ROWS)
put(ws, sum_row, 1, "合计", bold=True)
put(ws, sum_row, 2, (f'=COUNTA(A22:A{sum_row - 1})', len(COMPLIANCE_ROWS)), fmt=INT)
put(ws, sum_row, 3, (f'=COUNTIF(D22:D{sum_row - 1},"已批准")', len(COMPLIANCE_ROWS)), fmt=INT)
put(ws, sum_row, 4, (f"=ROUND(B{sum_row}-C{sum_row},10)", 0), fmt=INT)
put(ws, sum_row, 5, (f'=IF(D{sum_row}=0,"通过","失败")', "通过"))
autowidth(ws, [18, 48, 42, 34, 24, 18])
wrap_all(ws, 1)

# Sheet 7: monitoring execution plan
ws = wb.create_sheet("监测执行计划")
ws.cell(1, 1, f"{BRAND} · 实验监测与执行计划").font = TF
ws.merge_cells("A1:G1")
for j, h in enumerate(["阶段", "时间/频率", "动作", "责任方", "输出", "停止规则", "备注"], 1):
    put(ws, 3, j, h, bold=True, fill=HDR)
monitor_rows = [
    ["启动前", "T-3至T-1", "复核规则配置、互斥层、埋点、哈希分流和客服话术", "实验平台运营", "上线检查单", "任一未通过不得启动", "冻结配置版本"],
    ["纳排期", "每日10:00", "监控SRM、样本量、曝光、积分获取、核销与G1~G5", "数据分析师", "日监控摘要", "护栏越线即暂停新增纳排", "不读主效应"],
    ["纳排期", "每周一", "核对周流量、分层平衡、互斥污染和重复暴露率", "实验策略专员", "周质量记录", "污染无法隔离则熔断", "保留原始快照"],
    ["成熟期", "每日", "继续监控护栏与数据完整性，不更新疗效结论", "数据分析师", "成熟度清单", "数据缺口>0.5%触发排查", "禁止提前peeking"],
    ["主读数", "2026-04-01", "一次性执行主分析、层级化次级分析、护栏终审与经济桥", "数据分析师", "实验判定包", "任一硬门禁失败不得上线", "日期由交付物公式计算"],
    ["复盘", "读数后5个工作日", "复盘机制指标、异质性、成熟曲线与下一轮假设", "会员运营经理", "复盘纪要", "探索结论不得当确认性结论", "沉淀实验知识库"],
]
for r, row in enumerate(monitor_rows, 4):
    for j, v in enumerate(row, 1):
        put(ws, r, j, v)
put(ws, 12, 1, "周度质量检查日程", bold=True)
ws.merge_cells("A12:G12")
for j, h in enumerate(["检查", "计划日期", "覆盖纳排周", "重点", "输出"], 1):
    put(ws, 13, j, h, bold=True, fill=HDR)
quality_rows = []
for i, wk in enumerate([1, 2, 3], 14):
    qdate = ENROLL_START + timedelta(days=(wk - 1) * 7 + 7)
    quality_rows.append((wk, qdate))
    vals = [
        f"W{wk}质量检查",
        (f"='周期成熟期设计'!$B$6+{(wk - 1) * 7 + 7}", float(to_excel(qdate))),
        f"W{wk}",
        "SRM、护栏、流量、污染、埋点完整性",
        "周度质量记录",
    ]
    for j, v in enumerate(vals, 1):
        put(ws, i, j, v, fmt=DATEFMT if j == 2 else None)
put(ws, 19, 1, "执行闭合", bold=True)
put(ws, 19, 2, ("=COUNTA(A4:A9)", len(monitor_rows)), fmt=INT)
put(ws, 19, 3, ("=COUNTA(A14:A16)", len(quality_rows)), fmt=INT)
put(ws, 19, 4, ("=ROUND(B19-6,10)+ROUND(C19-3,10)", 0), fmt=INT)
put(ws, 19, 5, (f'=IF(D19=0,"通过","失败")', "通过"))
autowidth(ws, [16, 18, 66, 20, 24, 36, 30])
wrap_all(ws, 1)

# Sheet 8: source snapshot
ws = wb.create_sheet("源数据快照")
ws.cell(1, 1, f"{BRAND} · 输入数据与参数只读快照").font = TF
ws.merge_cells("A1:G1")
for j, h in enumerate(["周次", "开始日期", "结束日期", "合格会员数", "28日复购会员数"], 1):
    put(ws, 3, j, h, bold=True, fill=HDR)
for r, row in enumerate(WEEKLY_ROWS, 4):
    vals = [row[0], row[1], row[2], row[3], row[4]]
    for j, v in enumerate(vals, 1):
        put(ws, r, j, v, fmt=DATEFMT if j in (2, 3) else INT if j in (4, 5) else None)
put(ws, 13, 1, "会员等级分层", bold=True)
for j, h in enumerate(["会员等级", "合格会员数", "28日复购会员数", "说明"], 1):
    put(ws, 14, j, h, bold=True, fill=HDR)
for r, row in enumerate(TIER_ROWS, 15):
    for j, v in enumerate(row, 1):
        put(ws, r, j, v, fmt=INT if j in (2, 3) else None)
put(ws, 20, 1, "渠道分层", bold=True)
for j, h in enumerate(["渠道", "合格会员数", "28日复购会员数", "说明"], 1):
    put(ws, 21, j, h, bold=True, fill=HDR)
for r, row in enumerate(CHANNEL_ROWS, 22):
    for j, v in enumerate(row, 1):
        put(ws, r, j, v, fmt=INT if j in (2, 3) else None)
put(ws, 26, 1, "星期流量预测", bold=True)
for j, h in enumerate(["星期", "预计有效随机化会员数"], 1):
    put(ws, 27, j, h, bold=True, fill=HDR)
for r, row in enumerate(WEEKDAY_TRAFFIC, 28):
    put(ws, r, 1, row[0])
    put(ws, r, 2, row[1], fmt=INT)
put(ws, 36, 1, "统计参数", bold=True)
for j, h in enumerate(["参数", "数值", "说明"], 1):
    put(ws, 37, j, h, bold=True, fill=HDR)
stat_snapshot = [
    (38, "显著性水平α", ALPHA, "双侧"),
    (39, "统计功效", POWER, "1-β"),
    (40, "分流比例/组", SPLIT, "50/50"),
    (41, "目标相对MDE", TARGET_REL_MDE, "相对基线"),
    (42, "最短完整周循环", MIN_WEEK_CYCLES, "个"),
    (43, "结局成熟窗口", OUTCOME_MATURITY_DAYS, "天"),
    (44, "数据延迟", DATA_LATENCY_DAYS, "天"),
    (45, "最长可用纳排天数", MAX_ENROLLMENT_DAYS, "天"),
    (46, "SRM警戒α", SRM_ALPHA, "比例"),
]
for r, label, value, note in stat_snapshot:
    put(ws, r, 1, label)
    put(ws, r, 2, value, fmt="0.000000")
    put(ws, r, 3, note)
put(ws, 47, 1, "日有效随机化会员")
put(ws, 47, 2, ("=AVERAGE(B28:B34)", DAILY_VALID_TOTAL), fmt=INT)
put(ws, 47, 3, "由星期流量预测均值计算")
put(ws, 50, 1, "商业输入", bold=True)
for j, h in enumerate(["参数", "数值", "说明"], 1):
    put(ws, 51, j, h, bold=True, fill=HDR)
econ_snapshot = [
    (52, "复购订单平均实付", float(AOV_REPEAT), "元/单"),
    (53, "贡献毛利率", CONTRIBUTION_MARGIN_RATE, "比例"),
    (54, "增量积分负债/实验组会员", float(INCREMENTAL_POINTS_COST_PER_TREATED), "元/会员"),
    (55, "积分负债成本上限", float(POINTS_LIABILITY_CAP_PER_TREATED), "元/会员"),
]
for r, label, value, note in econ_snapshot:
    put(ws, r, 1, label)
    put(ws, r, 2, value, fmt=NUM2 if r != 53 else "0.000000")
    put(ws, r, 3, note)
put(ws, 56, 1, "合规快照", bold=True)
for r, row in enumerate(COMPLIANCE_ROWS, 57):
    vals = [row[0], row[1], row[2], row[3], row[4]]
    for j, v in enumerate(vals, 1):
        put(ws, r, j, v)
put(ws, 66, 1, "日历输入", bold=True)
calendar_snapshot = [
    (67, "基线开始", BASELINE_START),
    (68, "基线结束", BASELINE_END),
    (69, "纳排开始", ENROLL_START),
    (70, "可用最晚结束", AVAILABLE_END),
]
for r, label, value in calendar_snapshot:
    put(ws, r, 1, label)
    put(ws, r, 2, value, fmt=DATEFMT)
autowidth(ws, [28, 24, 24, 22, 24, 32, 32])
wrap_all(ws, 1)

# Save deliverable with cached formula results and validate independently.
deliverable_name = "会员积分体系改革实验假设设计报告.xlsx"
deliverable_path = os.path.join(DEL, deliverable_name)
formula_count = len(EXPECT)
formula_semantics_max_error = validate_formula_semantics(wb)
save_cached(wb, deliverable_path)
wv = openpyxl.load_workbook(deliverable_path, data_only=True)
wf = openpyxl.load_workbook(deliverable_path, data_only=False)
actual_formulas = sum(1 for s in wf for row in s for c in row if c.data_type == 'f')
assert actual_formulas == formula_count, (actual_formulas, formula_count)
errors = []
for (s, coord), exp in EXPECT.items():
    got = wv[s][coord].value
    if isinstance(got, datetime):
        got = float(to_excel(got.date()))
    elif isinstance(got, date):
        got = float(to_excel(got))
    ok = (got == exp) if isinstance(exp, str) else (got is not None and abs(float(got) - float(exp)) < 1e-8)
    if not ok:
        errors.append((s, coord, exp, got))
assert not errors, errors[:10]
# XML cache presence.
ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
cached = 0
with zipfile.ZipFile(deliverable_path) as z:
    for fn in z.namelist():
        if fn.startswith("xl/worksheets/sheet") and fn.endswith(".xml"):
            root = ET.fromstring(z.read(fn))
            for c in root.iter(f"{{{ns}}}c"):
                if c.find(f"{{{ns}}}f") is not None:
                    assert c.find(f"{{{ns}}}v") is not None, (fn, c.attrib)
                    cached += 1
assert cached == formula_count, (cached, formula_count)
# Key readback assertions.
assert abs(wv["MDE样本量复算"]["B16"].value - N_PER_ARM) < 1e-8
assert abs(wv["MDE样本量复算"]["B27"].value - INVERSE_ABS_MDE) < 1e-10
assert abs(wv["MDE样本量复算"]["B42"].value) < 1e-10
assert wv["周期成熟期设计"]["B11"].value.date() == ENROLL_END
assert wv["周期成熟期设计"]["B13"].value.date() == LAST_MATURITY_DATE

# ---------- stats, spec, TASK, docs, forbidden-brand scan ----------
TODAY = date.today().isoformat()
stats_core = {
    "baseline_member_total": BASE_TOTAL,
    "baseline_repeat_member_total": BASE_REPEAT,
    "baseline_repeat_rate": P0,
    "baseline_repeat_rate_pct6": pct6(P0),
    "baseline_week_count": len(WEEKLY_ROWS),
    "baseline_weekly_min_rate": min(WEEKLY_RATES),
    "baseline_weekly_max_rate": max(WEEKLY_RATES),
    "baseline_weekly_range_pp": (max(WEEKLY_RATES) - min(WEEKLY_RATES)) * 100,
    "alpha": ALPHA,
    "power": POWER,
    "split": SPLIT,
    "target_rel_mde": TARGET_REL_MDE,
    "target_abs_mde": TARGET_ABS_MDE,
    "target_abs_mde_pp": TARGET_ABS_MDE * 100,
    "target_abs_mde_pp6": pp6(TARGET_ABS_MDE),
    "p1_design": P1_DESIGN,
    "z_alpha": Z_ALPHA,
    "z_power": Z_POWER,
    "z_sum_sq": Z_SUM_SQ,
    "n_exact_per_arm": N_EXACT,
    "n_per_arm": N_PER_ARM,
    "total_required_n": TOTAL_REQUIRED_N,
    "daily_valid_randomized_members": DAILY_VALID_TOTAL,
    "per_arm_daily": PER_ARM_DAILY,
    "stat_days_exact": STAT_DAYS_EXACT,
    "stat_days": STAT_DAYS,
    "min_week_cycles": MIN_WEEK_CYCLES,
    "min_duration_days": MIN_DURATION_DAYS,
    "selected_enrollment_days": SELECTED_DAYS,
    "expected_n_per_arm": EXPECTED_N_PER_ARM,
    "expected_total_n": EXPECTED_TOTAL_N,
    "inverse_abs_mde": INVERSE_ABS_MDE,
    "inverse_abs_mde_pp": INVERSE_ABS_MDE * 100,
    "inverse_abs_mde_pp6": pp6(INVERSE_ABS_MDE),
    "inverse_rel_mde": INVERSE_REL_MDE,
    "inverse_rel_mde_pct6": pct6(INVERSE_REL_MDE),
    "inverse_check_n": INVERSE_CHECK_N,
    "inverse_diff_round10": INVERSE_DIFF_ROUND10,
    "actual_power_at_target_mde": ACTUAL_POWER,
    "actual_power_pct6": pct6(ACTUAL_POWER),
    "margin_per_repeat_order": float(MARGIN_PER_REPEAT_ORDER),
    "break_even_abs_mde": BREAK_EVEN_ABS_MDE,
    "break_even_abs_mde_pp": BREAK_EVEN_ABS_MDE * 100,
    "break_even_rel_mde": BREAK_EVEN_REL_MDE,
    "target_incremental_buyers": TARGET_INCREMENTAL_BUYERS,
    "target_incremental_gross_margin": float(TARGET_INCREMENTAL_GROSS_MARGIN),
    "target_incremental_points_cost": float(TARGET_INCREMENTAL_POINTS_COST),
    "target_net_incremental_contribution": float(TARGET_NET_INCREMENTAL_CONTRIBUTION),
    "metric_layer_counts": dict(layer_counts),
    "metric_total": len(METRIC_ROWS),
    "compliance_total": len(COMPLIANCE_ROWS),
    "traffic_21d_total": TRAFFIC_21_TOTAL,
}

skill_desc = "业务实验与因果评估工作流是「数据与增长」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖业务假设定义、实验分流配置、指标显著性检验、因果结论判定与实验复盘的全周期因果推断工作，交付可复算、可审计的实验工程与统计结论。"
roles = "实验策略专员、数据分析师、增长产品经理、会员运营经理、独立站运营、CRO专员"
ability_options = "研究问题与因果估计量定义 ||| H1/H0可证伪假设 ||| 指标体系分层 ||| MDE与样本量估算 ||| 实验周期与成熟期设计 ||| 判定规则与合规核对 [6/6]"

prompt = f"""你是{BRAND}会员增长数据科学家。会员团队计划在2026年2月启动会员积分体系改革实验：实验组启用积分获取增强与消耗门槛降低的改革规则包，对照组维持现行规则。请基于附件输入，为单个实验输出《会员积分体系改革实验假设设计报告.xlsx》，供实验立项评审、分流配置、统计复算和上线判定使用。

现提供：附件01实验任务书与因果口径；附件02会员复购基线台账（8周原始分子分母、会员等级/渠道分层、星期流量预测）；附件03积分规则变更方案（规则对照、触达资格、商业输入）；附件04指标字典与护栏阈值；附件05统计参数与合规核对。

请完成：①定义研究问题、分析总体、随机化单元、干预包、对照、潜在结局与ITT因果估计量，明确本实验估计干预包总效应，不拆分单一规则组件；②写出可证伪的H0/H1，说明统计显著、方向为正、护栏通过、SRM合格与上线决策之间的关系；③按核心/护栏/探索三层建立指标体系，写清28日重复购买率主指标、成熟窗口、护栏阈值和探索指标边界；④由基线原始计数复算池化复购率，按双侧两比例检验公式正向估算MDE与样本量，并在固定21天设计流量下反向求解可检测MDE；⑤设计实验周期与成熟期，覆盖完整周循环，明确纳排结束、首员/末员成熟、数据冻结和主读数日期；⑥给出上线建议、迭代假设、不上线、熔断回滚四类判定分支，并完成隐私、规则公示、财务负债、实验互斥、随机化审计、客服预案、监控熔断和数据保留合规核对。

注意：本题是单实验深度假设设计，不是多实验backlog的ICE评分与季度排期。所有派生数字须可由附件01~05独立复算；样本量公式与MDE反解必须双向闭合，百分比保留6位小数，金额用Decimal与ROUND_HALF_UP保留2位，计数与流量勾稽差必须为0。"""

golden = f"""《会员积分体系改革实验假设设计报告》目标结论
（{BRAND} · {EXP_ID} · 单实验深度假设设计）

一、研究问题与因果估计量
研究问题为：在近180天有至少1笔支付成功订单、且在纳排窗口内首次合格触达的会员中，积分获取与消耗规则改革包相对现行规则，对随机化后28日重复购买率的因果效应是多少。主要估计量为ITT ATE：τ=E[Y(1)-Y(0)]，Y=随机化后28天内至少1笔支付成功重复购买。随机化单元为会员ID；估计对象是改革规则包总效应，不拆分获取规则和消耗规则的单组件效应。

二、H0/H1与指标体系
H0：δ=pT-pC=0，即改革规则包对28日重复购买率无因果效应；H1：δ≠0，即存在正向或负向因果效应。拒绝H0只说明统计显著；上线还必须满足δ方向为正、G1~G5护栏全部通过、SRM合格、成熟期完整、按观察δ重算的经济桥为正和8项合规全部批准。指标体系共14项：核心3项、护栏5项、探索6项。主指标是28日重复购买率；探索指标仅用于机制解释和下一轮假设，不作确认性因果结论。

三、基线与MDE/样本量
8周基线共有140,120名合格会员，其中25,781人在28天内重复购买，池化基线复购率为{pct6(P0)}。目标相对MDE为6.000000%，对应绝对MDE为{pp6(TARGET_ABS_MDE)}，设计实验组率为{pct6(P1_DESIGN)}。双侧α=5.000000%、功效80.000000%、50/50分流下，Zα={Z_ALPHA:.6f}、Zβ={Z_POWER:.6f}，样本量精确值为每组{N_EXACT:.6f}，向上取整为{N_PER_ARM:,}人/组，总样本量{TOTAL_REQUIRED_N:,}人。

四、反向复算与实际功效
流量预测为每日2,600名有效随机化会员，每组每日1,300人。统计达标天数为{STAT_DAYS}天，但实验需覆盖{MIN_WEEK_CYCLES}个完整周循环，因此选定纳排期为{SELECTED_DAYS}天，预计每组{int(EXPECTED_N_PER_ARM):,}人、总计{int(EXPECTED_TOTAL_N):,}人。把该样本量固定后，二次方程反解绝对MDE为{pp6(INVERSE_ABS_MDE)}，相对MDE为{pct6(INVERSE_REL_MDE)}；将反解MDE代回正向样本量公式，回代样本量与预计每组样本量差异保留10位小数为0。目标MDE下实际功效为{pct6(ACTUAL_POWER)}。

五、实验周期与成熟期
纳排期为2026-02-09至2026-03-01，共21天、3个完整周循环。首员成熟截止为2026-03-09，末员成熟截止为2026-03-29；订单与积分流水T+2后于2026-03-31冻结，2026-04-01执行主读数。第1~21天只监控SRM、护栏、埋点、流量与污染，不进行疗效停表；所有会员满28天后才进入主分析。

六、经济桥、判定规则与合规
复购订单平均实付236.00元、贡献毛利率32.000000%，边际贡献为75.52元/单；实验组人均增量积分负债成本输入为0.42元/会员，对应商业盈亏平衡绝对MDE为{pp6(BREAK_EVEN_ABS_MDE)}。按实验组27,300人计算，目标MDE下预期增量复购会员{TARGET_INCREMENTAL_BUYERS:.6f}人，增量毛利{float(TARGET_INCREMENTAL_GROSS_MARGIN):,.2f}元，增量积分成本{float(TARGET_INCREMENTAL_POINTS_COST):,.2f}元，净增量贡献{float(TARGET_NET_INCREMENTAL_CONTRIBUTION):,.2f}元。目标MDE高于盈亏平衡MDE，且21天反解精度优于目标MDE；上线判定不得直接套用目标MDE经济桥，必须把观察δ代入同一公式重算。最终分支为上线建议、迭代假设、不上线、熔断回滚；8项合规核对全部批准是启动与放量硬门禁。"""

steps = [
    "锁定研究问题与因果估计量：定义目标人群、会员ID随机化、改革规则包、现行规则对照、28日重复购买潜在结局和ITT ATE，明确干预包总效应边界。",
    "形式化H0/H1：写出δ=pT-pC的零假设与非零备择假设，拆分统计显著、方向为正、护栏通过、SRM合格、经济桥和上线决策的关系。",
    "建立指标分层：按核心/护栏/探索定义14项指标，锁定28日重复购买率主指标、成熟窗口、护栏阈值、层级化检验顺序和探索指标边界。",
    "复算MDE与样本量：由140,120/25,781基线计数计算池化复购率，用双侧两比例公式正向求n/组，再按21天可得样本量反解MDE并回代验证差异为0。",
    "设计周期与成熟期：按日流量、50/50分流、统计达标天数和3个完整周循环确定21天纳排，推导结束日、28天成熟期、T+2冻结日和主读数日。",
    "编制判定与合规：输出上线建议、迭代假设、不上线、熔断回滚四分支，核对SRM、护栏、按观察δ重算的经济桥、隐私、规则公示、财务、互斥、审计、客服与数据保留。",
]

rubrics = [
    ["研究问题与因果估计量定义准确", "必须明确目标人群、会员ID随机化、干预包、对照、28日重复购买潜在结局和ITT ATE；不得把规则组件拆开归因或用历史前后对比替代同期对照", "因果估计量决定实验能回答什么政策问题；本题干预是获取+消耗规则包，估的是包级总效应", "附件01因果口径、交付物实验假设总览/基线与估计量", "估计量为τ=E[Y(1)-Y(0)]；成熟窗口28天；随机化单元会员ID，容差±0", "允许补充CUPED或分层调整，但主估计量仍必须是ITT ATE", "只写‘提升复购’、按实际核销积分重分组、或用实验前均值当对照——因果定义失败"],
    ["H0/H1可证伪且与上线决策分离", "H0必须为δ=0，H1必须为δ≠0；同时说明拒绝H0后仍需方向为正、护栏、SRM、成熟期和合规门禁", "可证伪假设防止把业务愿望当统计结论；统计显著也不等于可直接上线", "交付物假设与指标体系/判定规则合规", "α=5.000000%双侧；p<0.05且方向为正才进入上线评估，容差±0", "允许采用等效的单侧2.5%表述，但必须写清检验方向和决策门禁", "写‘H1为复购率提升’却不给δ、检验口径或证伪条件——假设不合格"],
    ["指标体系三层完整", "核心3项、护栏5项、探索6项，合计14项；主指标为28日重复购买率；护栏可否决上线；探索不得作确认性结论", "指标分层防止挑指标和多重比较失控，也保证商业、用户和财务风险被覆盖", "附件04指标字典、交付物假设与指标体系", "核心/护栏/探索=3/5/6，合计14，计数差0；SRM警戒p<0.001", "允许增删具体探索指标，但主指标、护栏否决权和探索边界不得弱化", "把积分核销率当主指标、漏护栏或把探索异质性当确认性结论——指标体系失败"],
    ["基线复购率由原始计数复算", "8周基线合格会员140,120、28日复购会员25,781，池化复购率18.399229%；等级与渠道分层分子分母均须闭合", "基线率决定MDE和样本量，必须由原始分子分母计算而非口头给定", "附件02周度复购基线、交付物基线与估计量", "p0=25,781÷140,120=18.399229%，容差±0.000001pp；分层勾稽差=0", "允许用周度均值作稳定性参考，但样本量必须使用池化p0", "直接使用约18%、四舍五入后再算样本量，或分层合计不等于总盘——基线复算失败"],
    ["MDE与正向样本量公式正确", "目标相对MDE6.000000%；绝对MDE1.103954pp；p1=19.503183%；Zα=1.959964、Zβ=0.841621；n精确19,780.313218/组，取整19,781/组，总39,562", "样本量必须使用双侧两比例公式和未舍入基线率，否则会造成功效不足或浪费流量", "附件05统计参数、交付物MDE样本量复算", "n/组=19,781，总样本量=39,562，容差±0人；百分比6位小数", "允许使用等价的pooled方差公式作敏感性，但主设计必须保留题设公式和可复算过程", "漏掉向上取整、把相对MDE当绝对pp、或用1.96+0.84粗略值导致n不一致——样本量失败"],
    ["MDE反解与实际功效双向闭合", "21天预计每组27,300人、总计54,600人；反解绝对MDE0.938141pp、相对5.098804%；回代正向公式与27,300差异保留10位小数为0；目标MDE下实际功效90.846215%", "双向复算能证明设计不是单向套公式；实际功效说明超样本量带来的精度余量", "交付物MDE样本量复算、stats.json", "反解绝对MDE容差±0.000001pp；实际功效容差±0.000001%；勾稽差=0", "允许用数值求根替代二次方程闭式解，但必须展示回代验证", "只给样本量不反解MDE、或反解后不回代验证——双向复算失败"],
    ["实验周期与成熟期设计正确", "纳排2026-02-09至2026-03-01共21天/3个完整周循环；末员成熟2026-03-29；T+2后2026-03-31冻结；2026-04-01主读数；不得提前疗效停表", "积分改革影响复购有滞后，未成熟读数会系统性低估效应并受入组时间偏差影响", "交付物周期成熟期设计", "统计达标16天、选定21天；日期全部正确，容差±0天；完整周循环=3", "允许将读数会因组织安排延后，但不得早于末员成熟+数据冻结", "只跑7天、按自然周截止但未等28天成熟、或提前显著即停——周期设计失败"],
    ["判定规则与合规核对完整", "必须输出上线建议/迭代假设/不上线/熔断回滚四分支；SRM、成熟度、统计显著、护栏、按观察δ重算的经济桥、8项合规均为硬门禁", "判定规则把统计结论转化为可审计决策，合规门禁防止隐私、财务和规则公示风险", "附件04/05、交付物判定规则合规", "合规8/8已批准；G1~G5五项护栏齐全；计数闭合差=0", "允许调整责任岗位名称，但门禁顺序和一票否决性质不得弱化", "只写‘显著就上线’、用目标MDE代替观察δ做经济判定、漏SRM或把合规当上线后事项——判定失败"],
    ["统计精度、计数闭合与经济桥正确", "百分比6位小数、金额Decimal+ROUND_HALF_UP两位；流量21天合计54,600与样本量闭合；边际贡献75.52元/单；实验组口径目标MDE净增量贡献11,294.17元；所有勾稽差=0", "实验设计要进入立项评审，统计与经济桥必须可复算，否则无法判断放量价值；收益与积分成本必须同口径按实验组计算", "附件03商业输入、交付物MDE样本量复算/周期成熟期设计", "盈亏平衡MDE0.556144pp；实验组目标增量毛利22,760.17元、积分成本11,466.00元、净贡献11,294.17元；容差金额±0.01", "允许补充更复杂财务模型或另列全量推广口径，但实验口径收益与成本必须同乘实验组样本量", "百分比只保留2位、金额用浮点随手舍入、流量与样本量不闭合、或收益按总样本成本按实验组样本——统计工程失败"],
    ["单实验因果风险洞察与迭代价值（加分项）", "提出至少1条有数据依据的因果风险或迭代建议，例如干预包不能拆因、28天成熟偏差、家庭共用账号干扰、W1/W2/W3新奇效应诊断、会员等级异质性只作探索", "加分项考察是否理解积分改革实验的因果识别风险，而非机械套公式", "交付物实验假设总览/假设与指标体系/监测执行计划", "建议必须引用本题设计要素或实算数字，不得为空泛表述", "允许提出互斥实验、规则公示、客服投诉或积分负债方面的等价风险", "把本题写成多实验ICE排期、建议提前peeking、或用探索分层做确认性结论——不构成加分且违背题意"],
]

spec = {
    "tid": TID,
    "s2": "业务实验与因果评估工作流",
    "s3": "定义业务实验假设",
    "industry": "零售电商",
    "meta_hit": True,
    "skill_desc": skill_desc,
    "roles": roles,
    "ability_options": ability_options,
    "ability_pick": [0, 1, 2, 3, 4, 5],
    "qualification": "8年会员增长、实验设计与因果推断经验，主导过会员权益、积分规则、复购提升和营销补贴类随机实验；熟悉ITT估计量、H0/H1形式化、核心/护栏/探索指标分层、两比例样本量与MDE反解、成熟窗口设计、SRM与合规门禁；能够把积分规则改革转化为可复算、可审计、可执行的单实验假设设计。",
    "prompt": prompt,
    "attach_list": "附件01_实验任务书与因果口径.xlsx；附件02_会员复购基线台账.xlsx；附件03_积分规则变更方案.xlsx；附件04_指标字典与护栏阈值.xlsx；附件05_统计参数与合规核对.xlsx（5份）",
    "long_attach1": "本题需要5份附件，因为实验假设设计同时依赖因果边界、基线证据、干预规则、指标治理和统计合规输入。附件01固定研究对象、ITT和单实验边界；附件02提供8周原始分子分母、分层与流量预测；附件03给出改革规则包和商业参数；附件04定义核心/护栏/探索指标及阈值；附件05固定统计参数和合规核对。缺任一附件，基线率、样本量、MDE反解、成熟期或上线门禁都不能唯一复算。",
    "steps": steps,
    "golden": golden,
    "deliverable": "会员积分体系改革实验假设设计报告.xlsx（deliverables/，8个工作表：实验假设总览/基线与估计量/假设与指标体系/MDE样本量复算/周期成熟期设计/判定规则合规/监测执行计划/源数据快照，真实公式含OOXML缓存）",
    "long_attach2": "交付物含8张工作表：总览汇总研究问题和关键设计量；基线表保留8周分子分母与分层闭合；假设表固定H0/H1和14项指标分层；MDE表展示正向样本量、固定21天反解MDE、实际功效和经济桥；周期表推导纳排、成熟、冻结和读数日期；判定表给出四分支与合规硬门禁；监测表约束不提前peeking；快照表保存输入镜像。压缩为文本会丢失公式链、日期链和双向复算证据。",
    "rubrics": rubrics,
    "online": False,
    "difficulty": "high",
    "position": "数据科学家",
}
json.dump(spec, open(os.path.join(HERE, "spec.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)

ability_text = ability_options.replace("|||", "\\|\\|\\|")
task_md = f'''---
title: 定义业务实验假设 题目卡片
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 定义业务实验假设 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 业务实验与因果评估工作流 |
| 三级Skill | 定义业务实验假设 |
| 对应岗位 | {roles} |
| 状态 | 待领取 |
| 能力选择 | {ability_text} |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

棉朵BloomBaby 会员积分体系改革实验。实验组启用积分获取增强与消耗门槛降低的改革规则包，对照组维持现行规则。任务链路为研究问题与ITT因果估计量→H0/H1可证伪假设→核心/护栏/探索指标分层→MDE与样本量双向复算→实验周期与28天成熟期→判定规则与合规核对。

## 与同波 T2 区隔

- 本题是**单实验深度假设设计**，估计一个会员积分规则改革包的因果效应。
- T2是多实验 backlog 的 ICE 评分、优先级排序与季度排期；本题不做ICE评分、不做backlog排序、不做跨实验资源排期。
- 本题的统计重心是p0、d、n/组、固定流量反解MDE、成熟窗口与硬门禁闭合。

## meta 说明

`skill_desc`、`roles`、`ability_options` 逐字采用权威 brief 的 P1 组一A契约；`ability_pick=[0,1,2,3,4,5]`。能力串保持原文 `[6/6]` 后缀。**平台能力选项数量/顺序以领取时为准**，领题后按 `tmp/form_extra.json` 的索引核对。

## 关键数字（tmp/stats.json 实算）

- 基线：{BASE_TOTAL:,}名合格会员、{BASE_REPEAT:,}名28日复购，p0={pct6(P0)}。
- MDE：目标相对{pct6(TARGET_REL_MDE)}，绝对{pp6(TARGET_ABS_MDE)}；p1={pct6(P1_DESIGN)}。
- 样本量：{N_PER_ARM:,}/组，总计{TOTAL_REQUIRED_N:,}；统计达标{STAT_DAYS}天。
- 设计：纳排{SELECTED_DAYS}天，预计{int(EXPECTED_N_PER_ARM):,}/组；反解MDE {pp6(INVERSE_ABS_MDE)}，实际功效{pct6(ACTUAL_POWER)}。
- 日历：2026-02-09至2026-03-01纳排；末员成熟2026-03-29；2026-04-01主读数。
- 经济桥：边际贡献{float(MARGIN_PER_REPEAT_ORDER):.2f}元/单；盈亏平衡MDE {pp6(BREAK_EVEN_ABS_MDE)}；目标净增量贡献{float(TARGET_NET_INCREMENTAL_CONTRIBUTION):,.2f}元。
- 交付物：{len(wb.sheetnames)}个工作表，公式{formula_count}个，OOXML缓存{cached}个，回读零误差；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- `attachments/`（5）：附件01_实验任务书与因果口径.xlsx、附件02_会员复购基线台账.xlsx、附件03_积分规则变更方案.xlsx、附件04_指标字典与护栏阈值.xlsx、附件05_统计参数与合规核对.xlsx
- `deliverables/`（1）：会员积分体系改革实验假设设计报告.xlsx（{len(wb.sheetnames)}表，真实Excel公式+OOXML缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- `attempt_input/`：不创建
'''
open(os.path.join(PKG, "TASK.md"), "w", encoding="utf-8").write(task_md)

doc_md = f'''---
title: 定义业务实验假设 题目档案
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 定义业务实验假设

## 基本信息

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 二级Skill | 业务实验与因果评估工作流 |
| 三级Skill | 定义业务实验假设 |
| 场景 | 会员积分体系改革：单个实验的因果估计量、H0/H1、指标分层、MDE样本量、成熟期、判定合规 |
| 状态 | 待领取（答案包已生成） |

## 作答配置

- ability_pick=[0,1,2,3,4,5]；difficulty=high；online=false；meta_hit=true。
- Rubric：10组×7，第10组加分项。
- **平台能力选项数量/顺序以领取时为准**。

## 场景要点

- 干预包：积分获取增强（1元=1.2积分、核心品类周末加速）+消耗门槛降低（400积分、最高抵扣15%）。
- 对照：现行积分规则包（1元=1积分、500积分门槛、最高抵扣10%）。
- 主要估计量：ITT ATE，Y=随机化后28天内至少1笔支付成功重复购买。
- H0：δ=0；H1：δ≠0。上线还需方向为正、SRM/护栏/成熟期/经济桥/合规全部通过。
- 指标：核心3项、护栏5项、探索6项，合计14项。

## 与同波 T2 的实质区隔

T2是多实验backlog ICE评分、优先级排序和季度排期；本题是单个会员积分改革实验的深度假设设计。本题不计算ICE、不比较多个候选实验、不输出季度资源排期。本题核心交付是因果估计量、双向样本量/MDE复算、28天成熟期与上线判定门禁。

## 关键数字（stats.json实算）

- 基线：{BASE_TOTAL:,}/{BASE_REPEAT:,}，p0={pct6(P0)}；周度波动范围{(max(WEEKLY_RATES) - min(WEEKLY_RATES)) * 100:.6f}pp。
- 正向：目标绝对MDE {pp6(TARGET_ABS_MDE)}；n精确{N_EXACT:.6f}/组，取整{N_PER_ARM:,}/组，总{TOTAL_REQUIRED_N:,}。
- 反向：21天预计{int(EXPECTED_N_PER_ARM):,}/组；反解绝对MDE {pp6(INVERSE_ABS_MDE)}、相对{pct6(INVERSE_REL_MDE)}；回代勾稽差{INVERSE_DIFF_ROUND10}。
- 功效：目标MDE下实际功效{pct6(ACTUAL_POWER)}。
- 日历：统计达标{STAT_DAYS}天；最短完整周期{MIN_DURATION_DAYS}天；选定{SELECTED_DAYS}天；2026-02-09至2026-03-01纳排，2026-03-29末员成熟，2026-04-01主读数。
- 经济桥：边际贡献{float(MARGIN_PER_REPEAT_ORDER):.2f}元/单；盈亏平衡MDE {pp6(BREAK_EVEN_ABS_MDE)}；目标净增量贡献{float(TARGET_NET_INCREMENTAL_CONTRIBUTION):,.2f}元。
- 闭合：计数、分层、流量、日历、经济桥和MDE反解勾稽差均为0。
- 公式：{formula_count}个；OOXML缓存{cached}个；缓存回读误差0；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- attachments/：附件01_实验任务书与因果口径.xlsx、附件02_会员复购基线台账.xlsx、附件03_积分规则变更方案.xlsx、附件04_指标字典与护栏阈值.xlsx、附件05_统计参数与合规核对.xlsx
- deliverables/：会员积分体系改革实验假设设计报告.xlsx（{len(wb.sheetnames)}表）
- tmp/：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- attempt_input/：不创建

## 生成与验证记录

- `python3 -B answers/{TID}/tmp/gen_data.py`
- `python3 -B tmp/package_template/build_form_assets.py answers/{TID}/tmp/spec.json`
- `python3 -B tmp/qa_package.py answers/{TID}`
- 豆包实验：未实测，待领取后按SUBMISSION_SOP执行。
'''
doc_dir = os.path.join(ROOT, "docs", "tasks")
os.makedirs(doc_dir, exist_ok=True)
doc_path = os.path.join(doc_dir, f"{TID}.md")
open(doc_path, "w", encoding="utf-8").write(doc_md)

BANNED = ['朵' + '芽', 'Do' + 'oya', 'do' + 'oya', '乐' + '购' + '优' + '品']
def scan_forbidden():
    hits = []
    paths = []
    for base, dirs, files in os.walk(PKG):
        dirs[:] = [d for d in dirs if d != '__pycache__']
        for fn in files:
            paths.append(os.path.join(base, fn))
    if os.path.exists(doc_path):
        paths.append(doc_path)
    for p in dict.fromkeys(paths):
        if p.endswith('.xlsx'):
            with zipfile.ZipFile(p) as z:
                text = '\n'.join(z.read(n).decode('utf-8', 'ignore') for n in z.namelist() if n.endswith('.xml'))
        else:
            text = open(p, encoding='utf-8', errors='ignore').read()
        for word in BANNED:
            if word in text:
                hits.append((os.path.relpath(p, PKG), word))
    return hits
brand_hits = scan_forbidden()
assert not brand_hits, brand_hits

stats = dict(stats_core)
stats.update({
    "tid": TID,
    "generated_date": TODAY,
    "experiment_id": EXP_ID,
    "baseline_start": BASELINE_START.isoformat(),
    "baseline_end": BASELINE_END.isoformat(),
    "enrollment_start": ENROLL_START.isoformat(),
    "enrollment_end": ENROLL_END.isoformat(),
    "available_end": AVAILABLE_END.isoformat(),
    "first_maturity_date": FIRST_MATURITY_DATE.isoformat(),
    "last_maturity_date": LAST_MATURITY_DATE.isoformat(),
    "data_freeze_date": DATA_FREEZE_DATE.isoformat(),
    "primary_readout_date": PRIMARY_READOUT_DATE.isoformat(),
    "weekly_rows": [{"week": r[0], "start": r[1].isoformat(), "end": r[2].isoformat(), "eligible": r[3], "repeat": r[4], "rate": r[4] / r[3]} for r in WEEKLY_ROWS],
    "tier_rows": [{"tier": r[0], "eligible": r[1], "repeat": r[2], "rate": r[2] / r[1]} for r in TIER_ROWS],
    "channel_rows": [{"channel": r[0], "eligible": r[1], "repeat": r[2], "rate": r[2] / r[1]} for r in CHANNEL_ROWS],
    "weekday_traffic": dict(WEEKDAY_TRAFFIC),
    "closure_differences": {k: float(v) for k, v in CLOSURE_DIFFS.items()},
    "formula_count": formula_count,
    "formula_cached_count": cached,
    "formula_readback_errors": 0,
    "formula_semantics_max_error": formula_semantics_max_error,
    "formula_semantics_errors": 0,
    "deliverable_sheet_count": len(wb.sheetnames),
    "deliverable_sheets": wb.sheetnames,
    "percentage_precision": 6,
    "money_rounding": "Decimal+ROUND_HALF_UP, 2dp",
    "brand_scan_hits": brand_hits,
})
json.dump(stats, open(os.path.join(HERE, "stats.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=2)
print(json.dumps({
    "formulas": formula_count,
    "cached": cached,
    "readback_errors": 0,
    "formula_semantics_errors": 0,
    "baseline_repeat_rate": P0,
    "n_per_arm": N_PER_ARM,
    "selected_days": SELECTED_DAYS,
    "inverse_abs_mde": INVERSE_ABS_MDE,
    "actual_power": ACTUAL_POWER,
    "net_contribution": float(TARGET_NET_INCREMENTAL_CONTRIBUTION),
}, ensure_ascii=False))
