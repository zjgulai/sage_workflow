#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037446718132004 支付对账与差错工作流 > 跟踪支付差异关闭（P2，meta_hit=false）
场景：棉朵BloomBaby 双11（2026-11-01~11-15）支付对账形成的差异案件按案件编号跟踪到处置闭环，
      覆盖差异类型/渠道/金额/发生日/发现日/责任方/账龄/调整凭证号/平台补账单号/银行流水号/
      证据链状态/关闭条件/复核人/重开标记全字段，按渠道×差异类型×责任方计算关闭率、
      平均关闭时长、逾期案件、重开率和未闭合金额，识别证据不足/凭证未过账/平台未补账/
      重复退款未追回四类问题，输出支付差异关闭看板、逾期升级清单和审计留痕。
产出：attachments/ 5 份 xlsx + deliverables/ 1 份含真实 Excel 公式与 OOXML 缓存值的 xlsx
      + tmp/spec.json + tmp/stats.json
"""
import json
import os
import random
import sys
import zipfile
import xml.etree.ElementTree as ET
from collections import Counter, defaultdict
from datetime import date, datetime, timedelta
from decimal import Decimal, ROUND_HALF_UP

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))
from xlsx_common import autowidth, wrap_all  # noqa: E402

TID = "7709037446718132004"
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
TMP = HERE
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ENTITY = "棉朵BloomBaby"
LEGAL_ENTITY = "棉朵（上海）母婴科技有限公司"

# ---- 时间轴（双11对账差异关闭跟踪）----
OCC_START = date(2026, 11, 1)     # 差异发生窗口起（双11大促开始）
OCC_END = date(2026, 11, 15)      # 差异发生窗口止（大促结束）
DISC_START = date(2026, 11, 16)   # 对账发现窗口起
DISC_END = date(2026, 11, 24)     # 对账发现窗口止
BASE_DATE = date(2026, 12, 5)     # 跟踪基准日（月结后冻结口径）
SLA_DAYS = 12                     # 发现日起12个自然日内应闭环；账龄>12且未闭合=逾期
OVERDUE_AGE = SLA_DAYS + 1        # 逾期判定：账龄>=13（即>12）

# ---- 状态配额（合计132件，确定性抽样）----
N_CLOSED = 102                    # 已关闭
N_REOPENED = 5                    # 重开标记=是（均为处理中）
N_OPEN_OVERDUE = 9                # 处理中且逾期（不含重开）
N_OPEN_OK = 16                    # 处理中且未逾期（不含重开）
N_CASES = N_CLOSED + N_REOPENED + N_OPEN_OVERDUE + N_OPEN_OK  # 132
assert N_CASES == 132
# 重开案件中逾期/未逾期拆分（2逾期+3未逾期）
N_REOPEN_OVERDUE = 2
N_REOPEN_OK = N_REOPENED - N_REOPEN_OVERDUE
# 逾期合计 = 9 + 2 = 11；未逾期处理中 = 16 + 3 = 19
N_OVERDUE_TOTAL = N_OPEN_OVERDUE + N_REOPEN_OVERDUE   # 11
N_OPEN_TOTAL = N_CASES - N_CLOSED                     # 30
assert N_OPEN_TOTAL == 30 and N_OVERDUE_TOTAL == 11

# ---- 渠道（5个支付通道）----
CHANNELS = [
    ("ALIPAY", "支付宝"),
    ("WECHAT", "微信支付"),
    ("JD", "京东支付"),
    ("DOUYIN", "抖音支付"),
    ("UNION", "银联云闪付"),
]
CHANNEL_BY_CODE = {c[0]: c for c in CHANNELS}
CHANNEL_CODES = [c[0] for c in CHANNELS]
CHANNEL_NAMES = [c[1] for c in CHANNELS]
CHANNEL_COUNT = {"ALIPAY": 30, "WECHAT": 29, "JD": 26, "DOUYIN": 24, "UNION": 23}
assert sum(CHANNEL_COUNT.values()) == N_CASES

# ---- 差异类型（7类）----
# code, 名称, 定义, 金额区间(元), 类型→责任方权重, 类型→差异方向权重
TYPES = [
    ("AMT", "金额不一致",
     "渠道账单金额与内部订单/支付流水金额不一致，含部分金额差、四舍五入尾差",
     (Decimal("200"), Decimal("8000")),
     {"CH": 0.30, "FIN": 0.25, "OPS": 0.15, "TEC": 0.15, "BNK": 0.15},
     {"REC": 0.45, "PAY": 0.30, "INT": 0.25}),
    ("FEE", "手续费差异",
     "渠道手续费率或手续费金额与合同费率/账单约定不符",
     (Decimal("80"), Decimal("1500")),
     {"CH": 0.45, "FIN": 0.30, "OPS": 0.05, "TEC": 0.15, "BNK": 0.05},
     {"REC": 0.50, "PAY": 0.35, "INT": 0.15}),
    ("DUP", "重复入账",
     "同一支付或退款流水被重复登记入账，形成虚增收付",
     (Decimal("150"), Decimal("4000")),
     {"CH": 0.05, "FIN": 0.30, "OPS": 0.20, "TEC": 0.40, "BNK": 0.05},
     {"REC": 0.20, "PAY": 0.25, "INT": 0.55}),
    ("DUPR", "重复退款",
     "同一订单被重复退款或退款金额超过订单实付，形成资金多付",
     (Decimal("300"), Decimal("6000")),
     {"CH": 0.05, "FIN": 0.20, "OPS": 0.40, "TEC": 0.30, "BNK": 0.05},
     {"REC": 0.55, "PAY": 0.15, "INT": 0.30}),
    ("REF", "退款未同步",
     "渠道侧退款已成功但内部订单/账务未同步冲减或未同步入账",
     (Decimal("200"), Decimal("3500")),
     {"CH": 0.05, "FIN": 0.30, "OPS": 0.40, "TEC": 0.20, "BNK": 0.05},
     {"REC": 0.30, "PAY": 0.20, "INT": 0.50}),
    ("CRP", "跨期差异",
     "交易业务发生期与账务确认/结算期不一致，导致跨期挂账",
     (Decimal("500"), Decimal("12000")),
     {"CH": 0.10, "FIN": 0.50, "OPS": 0.20, "TEC": 0.15, "BNK": 0.05},
     {"REC": 0.20, "PAY": 0.20, "INT": 0.60}),
    ("MISS", "账单缺失",
     "渠道对账单/补账单缺失或批次不连续，差异暂无法核对闭环",
     (Decimal("2000"), Decimal("45000")),
     {"CH": 0.55, "FIN": 0.25, "OPS": 0.05, "TEC": 0.10, "BNK": 0.05},
     {"REC": 0.70, "PAY": 0.10, "INT": 0.20}),
]
TYPE_BY_CODE = {t[0]: t for t in TYPES}
TYPE_CODES = [t[0] for t in TYPES]
# 类型全局权重（用于渠道内分配，保证每渠道×类型≥2）
TYPE_WEIGHTS = {"AMT": 0.22, "FEE": 0.14, "DUP": 0.12, "DUPR": 0.08,
                "REF": 0.16, "CRP": 0.14, "MISS": 0.14}
assert abs(sum(TYPE_WEIGHTS.values()) - 1) < 1e-9

# ---- 责任方（5方）----
PARTIES = [
    ("CH", "渠道平台方", "差异责任在支付渠道/电商平台侧，如账单缺失、平台补账、费率执行"),
    ("FIN", "财务共享中心", "内部账务处理差错，如重复入账、跨期确认、凭证过账"),
    ("OPS", "订单运营部", "订单与退款运营环节差错，如退款未同步、重复退款发起"),
    ("TEC", "技术系统组", "支付/订单系统缺陷导致的重复扣款、重复入账、状态机异常"),
    ("BNK", "清算银行方", "银行清算/跨行结算环节差异，如清算延迟、流水金额不符"),
]
PARTY_BY_CODE = {p[0]: p for p in PARTIES}
PARTY_CODES = [p[0] for p in PARTIES]
PARTY_NAMES = [p[1] for p in PARTIES]

# ---- 差异方向（3向）----
DIRECTIONS = {
    "REC": "平台补付我方",
    "PAY": "我方补付平台",
    "INT": "内部核销",
}
DIR_CODES = ["REC", "PAY", "INT"]

REVIEWERS = ["财务复核-林岚", "财务经理-陈立", "共享中心-周敏", "财务BP-吴桐", "结算会计-郑爽"]

# ============================================================
# 一、样式、公式缓存与通用写表工具（沿用项目标准件）
# ============================================================
HDR_FILL = PatternFill("solid", fgColor="1F4E78")
HDR_FONT = Font(color="FFFFFF", bold=True, size=10)
TITLE_FONT = Font(bold=True, size=12, color="1F4E78")
NOTE_FONT = Font(italic=True, size=9, color="595959")
THIN = Border(left=Side(style="thin", color="D9D9D9"), right=Side(style="thin", color="D9D9D9"),
              top=Side(style="thin", color="D9D9D9"), bottom=Side(style="thin", color="D9D9D9"))
FORMULA_CACHE = {}

DATE_FMT = "yyyy-mm-dd"
INT_FMT = "#,##0"
NUM2_FMT = "#,##0.00"
RATIO4_FMT = "0.0000"
PCT6_FMT = "0.000000%"
DAY1_FMT = "0.0"


def D(x):
    return Decimal(str(x))


def q1(x):
    return Decimal(x).quantize(Decimal("0.1"), rounding=ROUND_HALF_UP)


def q2(x):
    return Decimal(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def q6(x):
    return Decimal(x).quantize(Decimal("0.000001"), rounding=ROUND_HALF_UP)


def fnum(x):
    return float(x) if isinstance(x, Decimal) else x


def pct6_ratio(a, b):
    return float(q6(D(a) / D(b))) if b else 0.0


def pct6_percent(a, b):
    return f"{q6(D(a) * D(100) / D(b)):.6f}%"


def excel_serial(d):
    return (d - date(1899, 12, 30)).days


def put(ws, row, col, val, fmt=None, bold=False, fill=None):
    """写单元格；val=(公式, 缓存值) 时记录 OOXML 缓存。"""
    cell = ws.cell(row=row, column=col)
    if isinstance(val, tuple) and len(val) == 2 and isinstance(val[0], str) and val[0].startswith("="):
        cell.value = val[0]
        FORMULA_CACHE[(ws.title, f"{get_column_letter(col)}{row}")] = fnum(val[1])
    else:
        cell.value = fnum(val)
    cell.border = THIN
    if fmt:
        cell.number_format = fmt
    if bold:
        cell.font = HDR_FONT if fill else Font(bold=True)
    if fill:
        cell.fill = fill
    cell.alignment = Alignment(wrap_text=True, vertical="center",
                               horizontal="right" if fmt else "left")
    return cell


def write_table(ws, start_row, headers, rows, fmts=None, widths=None, title=None, notes=None,
                bold_last=False):
    """按固定版式写表。返回 (header_row, first_data_row, last_data_row)。"""
    r = start_row
    if title:
        ws.cell(row=r, column=1, value=title).font = TITLE_FONT
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=len(headers))
        r += 2
    header_row = r
    for c, h in enumerate(headers, 1):
        put(ws, header_row, c, h, bold=True, fill=HDR_FILL)
    ws.row_dimensions[header_row].height = 30
    first_data_row = header_row + 1
    for ri, row in enumerate(rows):
        rr = first_data_row + ri
        for c, v in enumerate(row, 1):
            fmt = fmts.get(c) if fmts else None
            put(ws, rr, c, v, fmt=fmt, bold=(bold_last and ri == len(rows) - 1))
    last_data_row = first_data_row + len(rows) - 1 if rows else header_row
    if widths:
        autowidth(ws, widths)
    if notes:
        nr = last_data_row + 2
        for n in notes:
            ws.cell(row=nr, column=1, value=n).font = NOTE_FONT
            ws.merge_cells(start_row=nr, start_column=1, end_row=nr, end_column=len(headers))
            nr += 1
    return header_row, first_data_row, last_data_row


def save_with_cache(wb, path):
    """保存 xlsx，并把公式计算结果写入 OOXML cached value。"""
    wb.save(path)
    expected = dict(FORMULA_CACHE)
    if not expected:
        return expected
    ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    rel_ns = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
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
    for sheet_el in wb_root.iter(f"{{{ns}}}sheet"):
        sheet_to_xml[sheet_el.attrib["name"]] = rid_to_target[sheet_el.attrib[f"{{{rel_ns}}}id"]]
    by_xml = defaultdict(dict)
    for (sheet_name, coord), cached_val in expected.items():
        by_xml[sheet_to_xml[sheet_name]][coord] = cached_val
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
                v_el.text = str(val)
        files[xml_path] = ET.tostring(root, encoding="utf-8", xml_declaration=True)
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zout:
        for name, content in files.items():
            zout.writestr(name, content)
    FORMULA_CACHE.clear()
    return expected


def verify_formula_cache(path, expected):
    """回读公式与缓存值，要求零误差。"""
    wbf = openpyxl.load_workbook(path, data_only=False)
    wbv = openpyxl.load_workbook(path, data_only=True)
    fmap = {}
    for wsx in wbf.worksheets:
        for row in wsx.iter_rows():
            for cell in row:
                v = cell.value
                if isinstance(v, str) and v.startswith("="):
                    fmap[(wsx.title, cell.coordinate)] = v
    cmap = {}
    wanted = set(expected)
    for wsx in wbv.worksheets:
        for row in wsx.iter_rows():
            for cell in row:
                key = (wsx.title, cell.coordinate)
                if key in wanted:
                    cmap[key] = cell.value
    errors = []
    for key, exp in expected.items():
        fval = fmap.get(key)
        cval = cmap.get(key)
        if not isinstance(fval, str) or not fval.startswith("="):
            errors.append(f"{key[0]}!{key[1]} 未保留公式: {fval!r}")
            continue
        sheet, coord = key
        if exp == "" and cval in (None, ""):
            continue
        if isinstance(exp, (int, float)) and isinstance(cval, (int, float)):
            if abs(float(cval) - float(exp)) > 1e-7:
                errors.append(f"{sheet}!{coord} 缓存 {cval!r} != {exp!r}")
        elif isinstance(exp, (int, float)) and isinstance(cval, (datetime, date)):
            cdate = cval.date() if isinstance(cval, datetime) else cval
            if excel_serial(cdate) != exp:
                errors.append(f"{sheet}!{coord} 缓存 {cval!r} != Excel serial {exp!r}")
        elif cval != exp:
            errors.append(f"{sheet}!{coord} 缓存 {cval!r} != {exp!r}")
    return errors

# ============================================================
# 二、案件生成：渠道×类型分配、日期、方向、责任方、金额
# ============================================================
DISC_OVERDUE_MAX = date(2026, 11, 22)   # 发现日<=该日 → 账龄>=13 → 开放即逾期
DISC_BOUNDARY = date(2026, 11, 23)      # 发现日=该日 → 账龄恰=12 → 恰压线不逾期
# 发现日=11-24 → 账龄=11，安全池


def pick_weighted(rng, weights):
    keys = list(weights.keys())
    return rng.choices(keys, weights=[weights[k] for k in keys])[0]


def gen_channel_types(ccode, n):
    """单渠道 n 个案件的类型序列：先每类保底2个，再按权重补足，最后洗牌。"""
    rng = random.Random(77090340000 + CHANNEL_CODES.index(ccode) * 7919)
    base = [t for t in TYPE_CODES for _ in range(2)]
    assert len(base) <= n, f"channel {ccode} n={n} < 类型保底14"
    rest = [pick_weighted(rng, TYPE_WEIGHTS) for _ in range(n - len(base))]
    types = base + rest
    rng.shuffle(types)
    return types


def rand_amount(rng, tcode):
    lo, hi = TYPE_BY_CODE[tcode][3]
    cents = rng.randint(int(lo * 100), int(hi * 100))
    return Decimal(cents) / Decimal(100)


def gen_cases():
    """生成全部132条案件基础记录（状态/凭证字段后续回填）。"""
    cases = []
    seq = 0
    for ccode in CHANNEL_CODES:
        n = CHANNEL_COUNT[ccode]
        types = gen_channel_types(ccode, n)
        for tcode in types:
            seq += 1
            rng = random.Random(77090341000 + seq * 131)
            t = TYPE_BY_CODE[tcode]
            occ = OCC_START + timedelta(days=rng.randrange((OCC_END - OCC_START).days + 1))
            disc = DISC_START + timedelta(days=rng.randrange((DISC_END - DISC_START).days + 1))
            cases.append(dict(
                seq=seq, ccode=ccode, tcode=tcode,
                amount=rand_amount(rng, tcode),
                occ=occ, disc=disc,
                party=pick_weighted(rng, t[4]),
                direc=pick_weighted(rng, t[5]),
                state=None, reopen=False, first_close=None,
            ))
    return cases


ALL_CASES = gen_cases()
assert len(ALL_CASES) == N_CASES

# ---- 状态分配：按发现日分池，逾期池/安全池分层抽样 ----
rng_state = random.Random(77090342000)
overdue_pool = [c for c in ALL_CASES if c["disc"] <= DISC_OVERDUE_MAX]
safe_pool = [c for c in ALL_CASES if c["disc"] >= DISC_BOUNDARY]
assert len(overdue_pool) >= N_REOPEN_OVERDUE + N_OPEN_OVERDUE
assert len(safe_pool) >= N_REOPEN_OK + N_OPEN_OK
rng_state.shuffle(overdue_pool)
rng_state.shuffle(safe_pool)
reopened_overdue = overdue_pool[:N_REOPEN_OVERDUE]
reopened_ok = safe_pool[:N_REOPEN_OK]
open_overdue = overdue_pool[N_REOPEN_OVERDUE:N_REOPEN_OVERDUE + N_OPEN_OVERDUE]
open_ok = safe_pool[N_REOPEN_OK:N_REOPEN_OK + N_OPEN_OK]
# 恰压线判例：open_ok 中发现日=11-23（账龄恰=12）至少2件，不足则从 safe_pool 剩余边界件替换
boundary_left = [c for c in safe_pool[N_REOPEN_OK + N_OPEN_OK:]
                 if c["disc"] == DISC_BOUNDARY]
b_open = [c for c in open_ok if c["disc"] == DISC_BOUNDARY]
for c in list(open_ok):
    if len(b_open) >= 2:
        break
    if c["disc"] != DISC_BOUNDARY and boundary_left:
        open_ok.remove(c)
        b_open.append(boundary_left.pop())
        open_ok.append(b_open[-1])
# 被挤出的非边界 open_ok 案件回收到 closed 池（closed 由差集自动获得）
open_set = set(id(c) for c in reopened_overdue + reopened_ok + open_overdue + open_ok)
closed_cases = [c for c in ALL_CASES if id(c) not in open_set]
assert len(closed_cases) == N_CLOSED, len(closed_cases)
assert sum(1 for c in open_ok if c["disc"] == DISC_BOUNDARY) >= 2

STATE_MAP = {}
for c in closed_cases:
    STATE_MAP[id(c)] = "closed"
for c in open_overdue:
    STATE_MAP[id(c)] = "open_overdue"
for c in open_ok:
    STATE_MAP[id(c)] = "open_ok"
for c in reopened_overdue + reopened_ok:
    STATE_MAP[id(c)] = "reopened"

# ---- 处理中案件差异方向向"平台补付我方"倾斜，保证平台未补账识别有样本 ----
rng_dir = random.Random(77090343000)
REC_BOOST = {"REC": 0.62, "PAY": 0.20, "INT": 0.18}
for c in ALL_CASES:
    if STATE_MAP[id(c)] != "closed":
        c["direc"] = pick_weighted(rng_dir, REC_BOOST)

# ============================================================
# 三、凭证/补账单/流水登记与案件字段回填
# ============================================================
CLOSE_COND = {
    "REC": "平台补账单已开具、银行到账流水确认、调整凭证已过账且复核人复核通过",
    "PAY": "我方付款银行流水确认、调整凭证已过账且复核人复核通过",
    "INT": "内部调整凭证已过账且复核人复核通过",
}
OPEN_COND = {
    "REC": {"no_bill": "待平台补账单开具并到账", "has_bill": "补账单已开具、待银行到账确认"},
    "PAY": {"no_flow": "待付款银行流水确认", "has_flow": "付款流水已出、待到账确认"},
    "INT": {"no_vch": "待调整凭证过账复核", "has_vch": "凭证已开具、待过账复核"},
}
REOPEN_COND = "首次关闭后发现证据链缺口/凭证瑕疵，重开待重新取证闭环"


def assign_first_close(rng, c, lo, hi):
    lag = rng.randint(lo, hi)
    d = c["disc"] + timedelta(days=lag)
    if d > BASE_DATE - timedelta(days=1):
        d = BASE_DATE - timedelta(days=1)
    return d


def fill_case_fields():
    """按状态回填凭证号/补账单号/流水号/证据链/复核人/关闭条件；生成登记册。"""
    rng = random.Random(77090344000)
    voucher_seq = defaultdict(int)   # per-channel 补账单计数
    bank_seq = 0
    jz_seq = 0
    # 先给所有已关闭案件预分配凭证号（工程例外后置处理）
    for c in ALL_CASES:
        st = STATE_MAP[id(c)]
        c.update(dict(
            vch="", vch_post="不适用", psbill="", bank="",
            evidence="", cond="", reviewer="", reopen=False, first_close=None,
        ))
        if st == "closed":
            jz_seq += 1
            c["vch"] = f"JZP-202611-{jz_seq:04d}"
            c["vch_post"] = "已过账"
            c["evidence"] = "完整"
            c["reviewer"] = REVIEWERS[rng.randrange(len(REVIEWERS))]
            c["cond"] = CLOSE_COND[c["direc"]]
            c["first_close"] = assign_first_close(rng, c, 1, 10)
            if c["direc"] == "REC":
                voucher_seq[c["ccode"]] += 1
                c["psbill"] = f"PS-{c['ccode']}-{voucher_seq[c['ccode']]:04d}"
                bank_seq += 1
                c["bank"] = f"BNK-{bank_seq:05d}"
            elif c["direc"] == "PAY":
                bank_seq += 1
                c["bank"] = f"BNK-{bank_seq:05d}"
        elif st in ("open_overdue", "open_ok"):
            # 证据链：约70%完整、20%待补充、10%缺失
            r = rng.random()
            c["evidence"] = "完整" if r < 0.70 else ("待补充" if r < 0.90 else "缺失")
            c["cond"] = ""
            c["reviewer"] = ""
            # 部分在途凭证/单据
            if c["direc"] == "REC" and rng.random() < 0.40:
                voucher_seq[c["ccode"]] += 1
                c["psbill"] = f"PS-{c['ccode']}-{voucher_seq[c['ccode']]:04d}"
                c["cond"] = OPEN_COND["REC"]["has_bill"]
            elif c["direc"] == "PAY" and rng.random() < 0.30:
                bank_seq += 1
                c["bank"] = f"BNK-{bank_seq:05d}"
                c["cond"] = OPEN_COND["PAY"]["has_flow"]
            elif c["direc"] == "INT" and rng.random() < 0.25:
                jz_seq += 1
                c["vch"] = f"JZP-202611-{jz_seq:04d}"
                c["vch_post"] = "未过账"
                c["cond"] = OPEN_COND["INT"]["has_vch"]
            else:
                c["cond"] = OPEN_COND[c["direc"]][
                    "no_bill" if c["direc"] == "REC" else
                    ("no_flow" if c["direc"] == "PAY" else "no_vch")]
        elif st == "reopened":
            c["reopen"] = True
            c["first_close"] = assign_first_close(rng, c, 2, 8)
            r = rng.random()
            c["evidence"] = "完整" if r < 0.55 else ("待补充" if r < 0.85 else "缺失")
            c["cond"] = REOPEN_COND
            c["reviewer"] = "待复核"
            # 重开案件凭证字段清空（重新取证中），不进登记册
    return bank_seq, jz_seq


BANK_SEQ_TOTAL, JZ_SEQ_TOTAL = fill_case_fields()

# ---- 工程例外：凭证未过账判例 ----
# 例1：2件已关闭案件调整凭证号置空（关闭未留凭证）
closed_list = [c for c in ALL_CASES if STATE_MAP[id(c)] == "closed"]
rng_exc = random.Random(77090345000)
_vch_missing = rng_exc.sample(closed_list, 2)
for c in _vch_missing:
    c["vch"] = ""
    c["vch_post"] = "不适用"
# 例2：2件已关闭案件凭证登记为未过账
_vch_unposted = [c for c in closed_list if c["vch"] and c not in _vch_missing]
_vch_unposted = rng_exc.sample(_vch_unposted, 2)
for c in _vch_unposted:
    c["vch_post"] = "未过账"
# 凭证未过账清单 = 已关闭 & (凭证号空 或 过账状态=未过账)，共4件

# ---- 工程判例：重复退款未追回须为0追回流水 ----
for c in ALL_CASES:
    if c["tcode"] == "DUPR" and STATE_MAP[id(c)] != "closed":
        c["bank"] = ""   # 未追回即无追回入账流水
        if c["direc"] == "PAY":
            pass        # 方向保持生成值；bank 已清空
# 注：DUPR 处理中案件银行流水号一律置空（未追回完成）

# ---- 排序：按发现日→渠道→类型→序号 ----
ALL_CASES.sort(key=lambda c: (c["disc"], c["ccode"], c["tcode"], c["seq"]))
for i, c in enumerate(ALL_CASES, 1):
    c["rid"] = f"PD202611-{i:04d}"
    c["order"] = i
N_CASES = len(ALL_CASES)
assert N_CASES == 132

# ============================================================
# 四、案件派生指标与多维聚合
# ============================================================
def case_age(c):
    return (BASE_DATE - c["disc"]).days


def is_overdue(c):
    return STATE_MAP[id(c)] != "closed" and case_age(c) > SLA_DAYS


def close_days(c):
    return (c["first_close"] - c["disc"]).days if c["first_close"] else None


def agg_cases(recs):
    n = len(recs)
    closed = [c for c in recs if STATE_MAP[id(c)] == "closed"]
    open_ = [c for c in recs if STATE_MAP[id(c)] != "closed"]
    ever = [c for c in recs if c["first_close"] is not None]
    ov = [c for c in recs if is_overdue(c)]
    ro = [c for c in recs if c["reopen"]]
    cd = [close_days(c) for c in ever]
    return dict(
        count=n,
        closed=len(closed),
        open=len(open_),
        ever_closed=len(ever),
        overdue=len(ov),
        reopen=len(ro),
        amount=q2(sum(c["amount"] for c in recs)),
        closed_amount=q2(sum(c["amount"] for c in closed)),
        open_amount=q2(sum(c["amount"] for c in open_)),
        close_rate=pct6_ratio(len(closed), n),
        reopen_rate=pct6_ratio(len(ro), len(ever)),
        avg_close=q1(sum(cd) / len(cd)) if cd else Decimal("0"),
        overdue_amount=q2(sum(c["amount"] for c in ov)),
    )


TOTAL_AGG = agg_cases(ALL_CASES)
CH_AGG = {cc: agg_cases([c for c in ALL_CASES if c["ccode"] == cc]) for cc in CHANNEL_CODES}
TY_AGG = {tc: agg_cases([c for c in ALL_CASES if c["tcode"] == tc]) for tc in TYPE_CODES}
PA_AGG = {pc: agg_cases([c for c in ALL_CASES if c["party"] == pc]) for pc in PARTY_CODES}
# 三维交叉：渠道×类型×责任方（5×7×5=175格，含空格）
XC_AGG = {}
for cc in CHANNEL_CODES:
    for tc in TYPE_CODES:
        for pc in PARTY_CODES:
            XC_AGG[(cc, tc, pc)] = agg_cases(
                [c for c in ALL_CASES if c["ccode"] == cc and c["tcode"] == tc and c["party"] == pc])

# 问题识别（四类）
def flag_cases(kind):
    out = []
    for c in ALL_CASES:
        st = STATE_MAP[id(c)]
        if kind == "证据不足" and st != "closed" and c["evidence"] != "完整":
            out.append(c)
        elif kind == "凭证未过账" and st == "closed" and (not c["vch"] or c["vch_post"] == "未过账"):
            out.append(c)
        elif kind == "平台未补账" and st != "closed" and c["direc"] == "REC" and not c["psbill"]:
            out.append(c)
        elif kind == "重复退款未追回" and c["tcode"] == "DUPR" and st != "closed":
            out.append(c)
    return out


FLAGS = {k: flag_cases(k) for k in ["证据不足", "凭证未过账", "平台未补账", "重复退款未追回"]}

# 闭合断言：各层合计必须等于全量
assert q2(sum(a["amount"] for a in CH_AGG.values())) == TOTAL_AGG["amount"]
assert q2(sum(a["amount"] for a in TY_AGG.values())) == TOTAL_AGG["amount"]
assert q2(sum(a["amount"] for a in PA_AGG.values())) == TOTAL_AGG["amount"]
assert q2(sum(a["amount"] for a in XC_AGG.values())) == TOTAL_AGG["amount"]
assert sum(a["count"] for a in CH_AGG.values()) == N_CASES
assert sum(a["count"] for a in TY_AGG.values()) == N_CASES
assert sum(a["count"] for a in PA_AGG.values()) == N_CASES
assert sum(a["count"] for a in XC_AGG.values()) == N_CASES
assert sum(a["closed"] for a in CH_AGG.values()) == TOTAL_AGG["closed"]
assert sum(a["overdue"] for a in XC_AGG.values()) == TOTAL_AGG["overdue"]
# 金额勾稽差=0：合计 = 已闭合 + 未闭合
assert TOTAL_AGG["amount"] == q2(TOTAL_AGG["closed_amount"] + TOTAL_AGG["open_amount"])
# 状态配额断言
assert TOTAL_AGG["closed"] == N_CLOSED and TOTAL_AGG["open"] == N_OPEN_TOTAL
assert TOTAL_AGG["overdue"] == N_OVERDUE_TOTAL and TOTAL_AGG["reopen"] == N_REOPENED
# 恰压线判例：存在账龄恰=12的未闭合案件
boundary_open = [c for c in ALL_CASES if STATE_MAP[id(c)] != "closed" and case_age(c) == SLA_DAYS]
assert len(boundary_open) >= 2, len(boundary_open)
# 四类问题均有样本
assert all(len(v) > 0 for v in FLAGS.values()), {k: len(v) for k, v in FLAGS.items()}

print("cases:", N_CASES, "| closed:", TOTAL_AGG["closed"], "| open:", TOTAL_AGG["open"],
      "| overdue:", TOTAL_AGG["overdue"], "| reopened:", TOTAL_AGG["reopen"])
print("total amount:", TOTAL_AGG["amount"], "| closed:", TOTAL_AGG["closed_amount"],
      "| open:", TOTAL_AGG["open_amount"], "| close_rate:", TOTAL_AGG["close_rate"])
print("avg_close_days:", TOTAL_AGG["avg_close"], "| reopen_rate:", TOTAL_AGG["reopen_rate"])
print("flags:", {k: len(v) for k, v in FLAGS.items()})
print("boundary_age12_open:", len(boundary_open))

# ============================================================
# 五、附件01 支付差异关闭跟踪任务总账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "渠道清单"
ch_rows = []
for c in CHANNELS:
    covered = len({c2["tcode"] for c2 in ALL_CASES if c2["ccode"] == c[0]})
    ch_rows.append([c[0], c[1], f"{CHANNEL_COUNT[c[0]]}件", f"覆盖{covered}类差异", "纳入本期跟踪"])
write_table(ws, 1, ["渠道编码", "支付渠道", "案件数", "差异类型覆盖", "跟踪状态"], ch_rows,
            fmts={3: INT_FMT}, widths=[10, 12, 10, 14, 12],
            title=f"{ENTITY} · 附件01 支付差异关闭跟踪渠道清单（{len(CHANNELS)}个支付通道）",
            notes=["口径：案件数为附件03案件明细台账按渠道登记的案件数；差异类型覆盖为该渠道实际出现的差异类型数。"])
ws2 = wb.create_sheet("跟踪任务")
task_rows = [
    ["差异发生窗口", f"{OCC_START.isoformat()} 至 {OCC_END.isoformat()}（双11大促15天）",
     "差异发现窗口", f"{DISC_START.isoformat()} 至 {DISC_END.isoformat()}（对账期9天）"],
    ["跟踪基准日", BASE_DATE.isoformat(), "闭环SLA", f"发现日起{SLA_DAYS}个自然日内应闭环"],
    ["案件规模", f"{N_CASES}件差异案件", "维度", "渠道×差异类型×责任方三维跟踪"],
    ["差异类型", f"{len(TYPES)}类：金额不一致/手续费差异/重复入账/重复退款/退款未同步/跨期差异/账单缺失",
     "责任方", f"{len(PARTIES)}方：渠道平台方/财务共享中心/订单运营部/技术系统组/清算银行方"],
    ["金额口径", "差异金额为台账登记绝对值（元，2位小数），方向见差异方向字段",
     "账龄口径", f"跟踪基准日{BASE_DATE.isoformat()}-发现日，单位：天"],
    ["逾期判定", f"案件状态=处理中 且 账龄>{SLA_DAYS}天 即逾期；账龄恰={SLA_DAYS}天不逾期",
     "复核节点", "责任方自查→财务共享复核→财务经理终审→月结冻结"],
    ["责任部门", "财务共享中心结算组牵头，支付运营部协同渠道对接",
     "归集要求", "案件明细→渠道/类型/责任方→三维交叉→看板五级闭合，差异必须为0"],
]
write_table(ws2, 1, ["项目", "内容", "项目", "内容"], task_rows,
            fmts={2: DATE_FMT, 4: DATE_FMT}, widths=[14, 70, 14, 60],
            title=f"{ENTITY} · 附件01 支付差异关闭跟踪任务总账",
            notes=["口径：本附件只提供跟踪范围与任务安排；差异类型定义见附件02，案件明细见附件03，渠道账单与流水核对见附件04，关闭口径与判定规范见附件05。"])
wb.save(os.path.join(ATT, "附件01_支付差异关闭跟踪任务总账.xlsx"))
print("att01 done")

# ============================================================
# 六、附件02 支付差异类型与责任方规范
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "差异类型定义"
type_rows = []
for t in TYPES:
    type_rows.append([t[0], t[1], t[2],
                      f"{t[3][0]}~{t[3][1]}元",
                      PARTY_BY_CODE[max(t[4], key=t[4].get)][1],
                      "/".join(DIRECTIONS[k] for k, w in sorted(t[5].items(), key=lambda x: -x[1]) if w >= 0.2)])
write_table(ws, 1, ["类型编码", "差异类型", "类型定义", "金额量级区间", "典型责任方", "方向倾向"], type_rows,
            widths=[10, 12, 56, 16, 14, 26],
            title=f"{ENTITY} · 附件02 七类支付差异定义与责任归口",
            notes=["口径：金额量级为台账登记区间（元）；方向倾向为该类型常见差异方向，不排除个案偏离；责任归口以案件登记责任方为准。"])
ws2 = wb.create_sheet("责任方与方向口径")
party_rows = [[p[0], p[1], p[2]] for p in PARTIES]
write_table(ws2, 1, ["责任方编码", "责任方", "职责口径"], party_rows, widths=[10, 14, 80],
            title=f"{ENTITY} · 附件02 责任方职责口径", notes=None)
ws3 = wb.create_sheet("差异方向口径")
dir_rows = [
    ["REC", "平台补付我方", "差异资金方向为对方（渠道/银行/运营方）应向我方补付或退回",
     "需平台补账单号+银行到账流水+调整凭证过账", "平台未补账=处理中且补账单号为空"],
    ["PAY", "我方补付平台", "差异资金方向为我方应向对方补付差额",
     "需银行付款流水+调整凭证过账", "—"],
    ["INT", "内部核销", "差异属内部账务差错，无实际资金收付，凭调整凭证核销",
     "需调整凭证过账即可", "—"],
]
write_table(ws3, 1, ["方向编码", "差异方向", "方向定义", "关闭所需凭证要素", "专项识别口径"], dir_rows,
            widths=[10, 14, 50, 44, 30],
            title=f"{ENTITY} · 附件02 差异方向口径与凭证要素",
            notes=["口径：所有已关闭案件均须具备调整凭证号；REC/PAY方向另须银行流水号；REC方向另须平台补账单号。"])
ws4 = wb.create_sheet("关闭条件规范")
cond_rows = [
    ["已关闭", "平台补付我方", "平台补账单已开具＋银行到账流水确认＋调整凭证已过账＋复核人复核通过"],
    ["已关闭", "我方补付平台", "我方付款银行流水确认＋调整凭证已过账＋复核人复核通过"],
    ["已关闭", "内部核销", "调整凭证已过账＋复核人复核通过"],
    ["处理中", "平台补付我方", "补账单开具→银行到账→凭证过账→复核，任一环节未完成均为处理中"],
    ["处理中", "我方补付平台", "付款发起→银行流水确认→凭证过账→复核，任一环节未完成均为处理中"],
    ["处理中", "内部核销", "调整凭证开具→过账→复核，任一环节未完成均为处理中"],
    ["重开", "全部方向", "首次关闭后发现证据链缺口/凭证瑕疵/资金未达，重开标记=是，重新走取证-处置-复核闭环"],
]
write_table(ws4, 1, ["案件状态", "差异方向", "关闭条件"], cond_rows, widths=[10, 14, 90],
            title=f"{ENTITY} · 附件02 关闭条件规范",
            notes=["口径：关闭条件为必要条件组合，缺一不可；重开案件首次关闭记录保留于首次关闭日字段。"])
wb.save(os.path.join(ATT, "附件02_支付差异类型与责任方规范.xlsx"))
print("att02 done")

# ============================================================
# 七、附件03 支付差异案件明细台账（132行输入事实）
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "案件明细台账"
rows = []
for c in ALL_CASES:
    rows.append([
        c["rid"], TYPE_BY_CODE[c["tcode"]][1], CHANNEL_BY_CODE[c["ccode"]][1],
        c["amount"], DIRECTIONS[c["direc"]], c["occ"], c["disc"],
        PARTY_BY_CODE[c["party"]][1], case_age(c),
        "已关闭" if STATE_MAP[id(c)] == "closed" else "处理中",
        c["first_close"] or "", c["vch"], c["vch_post"], c["psbill"], c["bank"],
        c["evidence"], c["cond"], c["reviewer"], "是" if c["reopen"] else "否",
    ])
write_table(ws, 1,
            ["案件编号", "差异类型", "支付渠道", "差异金额元", "差异方向", "发生日", "发现日",
             "责任方", "账龄天", "案件状态", "首次关闭日", "调整凭证号", "凭证过账状态",
             "平台补账单号", "银行流水号", "证据链状态", "关闭条件", "复核人", "重开标记"],
            rows,
            fmts={4: NUM2_FMT, 6: DATE_FMT, 7: DATE_FMT, 9: INT_FMT, 11: DATE_FMT},
            widths=[13, 10, 10, 12, 12, 11, 11, 12, 8, 9, 11, 15, 10, 15, 13, 9, 52, 14, 9],
            title=f"{ENTITY} · 附件03 支付差异案件明细台账（{N_CASES}件，双11对账）",
            notes=["口径：账龄=跟踪基准日2026-12-05-发现日；首次关闭日为空表示尚未闭环；重开标记=是表示曾关闭后重开；凭证过账状态以附件04凭证登记为准。"])
ws2 = wb.create_sheet("字段口径")
fd_rows = [
    ["案件编号", "差异案件全局唯一编号，按发现日+渠道+类型排序编排"],
    ["差异类型", "金额不一致/手续费差异/重复入账/重复退款/退款未同步/跨期差异/账单缺失七类之一"],
    ["支付渠道", "支付宝/微信支付/京东支付/抖音支付/银联云闪付五类支付通道"],
    ["差异金额", "差异绝对值（元，2位小数），收付方向见差异方向字段"],
    ["差异方向", "平台补付我方/我方补付平台/内部核销三类资金方向"],
    ["发生日", "差异实际发生日期，全部落在双11窗口2026-11-01~11-15内"],
    ["发现日", "对账复核发现差异日期，全部落在2026-11-16~11-24对账期内"],
    ["责任方", "渠道平台方/财务共享中心/订单运营部/技术系统组/清算银行方五方之一"],
    ["账龄", "跟踪基准日2026-12-05减发现日的自然日天数"],
    ["案件状态", "已关闭=处置闭环完成；处理中=尚未闭环（含重开案件）"],
    ["首次关闭日", "案件首次达到关闭条件的日期；重开案件保留该日期备查"],
    ["调整凭证号", "内部账务调整凭证号，无实际资金收付的内部核销亦须凭证"],
    ["凭证过账状态", "已过账/未过账/不适用，以附件04调整凭证登记为准"],
    ["平台补账单号", "渠道平台方开具的补账单号，仅平台补付我方方向需要"],
    ["银行流水号", "银行收付流水号，REC为到账、PAY为付款、INT无需"],
    ["证据链状态", "完整/待补充/缺失，反映对账证据链完备程度"],
    ["关闭条件", "该案件适用的关闭条件组合，见附件02关闭条件规范"],
    ["复核人", "复核通过的责任人，处理中案件为空或待复核"],
    ["重开标记", "是=曾关闭后因证据/凭证/资金问题重开；否=未重开"],
]
write_table(ws2, 1, ["字段", "口径说明"], fd_rows, widths=[14, 110],
            title=f"{ENTITY} · 附件03 案件明细台账字段口径")
wb.save(os.path.join(ATT, "附件03_支付差异案件明细台账.xlsx"))
print("att03 done")

# ============================================================
# 八、附件04 支付渠道账单与银行流水核对
# ============================================================
# 渠道账单汇总：账单发生额/已结算额为渠道侧输入事实；差异挂账金额=附件03该渠道案件金额合计
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "渠道账单汇总"
BILL_BASE = {"ALIPAY": Decimal("8600000"), "WECHAT": Decimal("11200000"),
             "JD": Decimal("5400000"), "DOUYIN": Decimal("7800000"), "UNION": Decimal("3900000")}
bill_rows = []
for cc in CHANNEL_CODES:
    info = CHANNEL_BY_CODE[cc]
    ch_cases = [c for c in ALL_CASES if c["ccode"] == cc]
    diff_amt = q2(sum(c["amount"] for c in ch_cases))
    bill_rows.append([cc, info[1], f"BN202611-{cc}-01", BILL_BASE[cc],
                      q2(BILL_BASE[cc] * Decimal("0.985")), diff_amt, len(ch_cases)])
write_table(ws, 1, ["渠道编码", "支付渠道", "双11账单批次号", "账单发生额元", "已结算发生额元",
                    "差异挂账金额元", "差异案件数"], bill_rows,
            fmts={4: NUM2_FMT, 5: NUM2_FMT, 6: NUM2_FMT, 7: INT_FMT},
            widths=[10, 12, 18, 15, 15, 15, 10], bold_last=True,
            title=f"{ENTITY} · 附件04 渠道双11账单汇总（5通道）",
            notes=["口径：账单发生额/已结算发生额为渠道侧账单口径；差异挂账金额与差异案件数须与附件03案件明细台账渠道维度合计一致（勾稽校验点）。"])
ws2 = wb.create_sheet("平台补账单登记")
ps_rows = []
for c in ALL_CASES:
    if c["psbill"]:
        open_ = STATE_MAP[id(c)] != "closed"
        ps_rows.append([c["psbill"], CHANNEL_BY_CODE[c["ccode"]][1], c["rid"],
                        c["amount"], c["disc"] + timedelta(days=2),
                        "未到账" if open_ else "已到账"])
write_table(ws2, 1, ["平台补账单号", "支付渠道", "关联案件编号", "补账金额元", "开单日期", "到账状态"],
            ps_rows, fmts={4: NUM2_FMT, 5: DATE_FMT},
            widths=[15, 10, 13, 12, 11, 10],
            title=f"{ENTITY} · 附件04 平台补账单登记（{len(ps_rows)}张）",
            notes=["口径：补账单号与附件03案件台账一一对应；已关闭案件对应补账单必须已到账，处理中案件对应补账单为已开未到账。"])
ws3 = wb.create_sheet("银行流水登记")
bk_rows = []
for c in ALL_CASES:
    if c["bank"]:
        open_ = STATE_MAP[id(c)] != "closed"
        dr = "收款" if c["direc"] == "REC" else "付款"
        bk_rows.append([c["bank"], CHANNEL_BY_CODE[c["ccode"]][1], c["rid"],
                        c["amount"], c["disc"] + timedelta(days=3), dr,
                        "待确认" if open_ else "已入账"])
write_table(ws3, 1, ["银行流水号", "支付渠道", "关联案件编号", "流水金额元", "交易日期", "收付方向", "流水状态"],
            bk_rows, fmts={4: NUM2_FMT, 5: DATE_FMT},
            widths=[13, 10, 13, 12, 11, 9, 9],
            title=f"{ENTITY} · 附件04 银行流水登记（{len(bk_rows)}笔）",
            notes=["口径：REC方向为平台补付我方到账收款，PAY方向为我方补付平台付款；内部核销案件无银行流水；已关闭案件流水必须已入账。"])
ws4 = wb.create_sheet("调整凭证登记")
jz_rows = []
for c in ALL_CASES:
    if c["vch"]:
        jz_rows.append([c["vch"], c["first_close"] or c["disc"] + timedelta(days=5),
                        f"{TYPE_BY_CODE[c['tcode']][1]}差异调整-{c['rid']}",
                        c["amount"], c["vch_post"]])
write_table(ws4, 1, ["调整凭证号", "凭证日期", "凭证摘要", "调整金额元", "过账状态"],
            jz_rows, fmts={4: NUM2_FMT, 2: DATE_FMT},
            widths=[15, 11, 40, 12, 10],
            title=f"{ENTITY} · 附件04 调整凭证登记（{len(jz_rows)}张）",
            notes=["口径：调整凭证号与附件03案件台账一一对应；已关闭案件对应凭证原则上已过账，未过账凭证即凭证未过账判例；处理中案件凭证为已开未过账在途件。"])
wb.save(os.path.join(ATT, "附件04_支付渠道账单与银行流水核对.xlsx"))
print("att04 done")

# ============================================================
# 九、附件05 差异关闭口径与判定规范
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "指标口径"
metric_rows = [
    ["案件总数", "附件03案件明细台账案件编号计数（COUNTA）"],
    ["已关闭数", "案件状态=已关闭的案件计数；关闭率分子"],
    ["处理中数", "案件状态=处理中（含重开案件）的案件计数"],
    ["关闭率", "已关闭数÷案件总数，保留6位小数；分母为0时记0"],
    ["曾关闭数", "已关闭数+重开标记=是案件数；即至少完成过一次关闭的案件数"],
    ["平均关闭时长", "曾关闭案件的（首次关闭日-发现日）算术平均，保留1位小数ROUND_HALF_UP；单位：天"],
    ["逾期案件", "案件状态=处理中 且 账龄>12天；账龄恰=12天不逾期（恰压线低档）"],
    ["超期天数", "账龄-12，逾期案件为正数；升级分级按超期天数"],
    ["重开率", "重开标记=是案件数÷曾关闭数，保留6位小数"],
    ["未闭合金额", "案件状态=处理中案件的差异金额合计（元，2位小数）"],
    ["差异金额合计", "全部案件差异金额合计=已闭合金额+未闭合金额，勾稽差必须=0.00"],
    ["已闭合金额", "案件状态=已关闭案件的差异金额合计（元，2位小数）"],
]
write_table(ws, 1, ["指标", "计算口径"], metric_rows, widths=[14, 110],
            title=f"{ENTITY} · 附件05 支付差异关闭跟踪指标口径",
            notes=["口径：关闭率与重开率为计数口径；金额指标为差异金额绝对值合计口径；全部比率保留6位小数。"])
ws2 = wb.create_sheet("判定阈值")
th_rows = [
    ["闭环SLA", "发现日起12个自然日内应闭环；账龄>12且未闭合判逾期，恰=12不逾期"],
    ["逾期升级分级", "超期1~3天=一级关注（责任方自查限期3天）；4~5天=二级升级（部门负责人督办）；≥6天=三级升级（财务总监/总经理专项）"],
    ["关闭率评估", "关闭率<70%判关闭率偏低需专项压降；70%~85%判一般；≥85%判良好"],
    ["证据链要求", "已关闭案件证据链状态必须=完整；处理中案件=待补充/缺失即列入证据不足清单"],
    ["凭证要求", "已关闭案件必须有调整凭证号且过账状态=已过账；缺任一项即凭证未过账异常"],
    ["恰压线规则", "阈值边界按低档/不越线判定：账龄恰=12天不逾期、关闭率恰=70%不判偏低"],
    ["闭合校验", "案件数/已关闭数/处理中数/曾关闭数/逾期数/重开数/金额合计在明细、渠道、类型、责任方、三维交叉五层逐级加总，最大绝对差=0"],
    ["容差", "金额容差0.005元（2位小数ROUND_HALF_UP后必须=0.00）；计数与天数为整数须精确相等"],
]
write_table(ws2, 1, ["判定主题", "阈值与口径"], th_rows, widths=[16, 110],
            title=f"{ENTITY} · 附件05 判定阈值与闭合校验口径")
ws3 = wb.create_sheet("问题识别规则")
prob_rows = [
    ["证据不足", "案件状态=处理中 且 证据链状态∈{待补充,缺失}",
     "补齐对账单、流水、凭证截图等证据链后方可进入关闭流程"],
    ["凭证未过账", "案件状态=已关闭 且（调整凭证号为空 或 凭证过账状态=未过账）",
     "关闭动作先于凭证过账属审计异常，须补开补过凭证并追责登记"],
    ["平台未补账", "差异方向=平台补付我方 且 案件状态=处理中 且 平台补账单号为空",
     "催办渠道平台方开具补账单，逾期未补升级渠道对接经理"],
    ["重复退款未追回", "差异类型=重复退款 且 案件状态=处理中（未闭合即追回未完成）",
     "跟踪退款追回银行流水，追回到账后方可闭环"],
]
write_table(ws3, 1, ["问题类型", "判定规则", "处置要求"], prob_rows, widths=[14, 70, 70],
            title=f"{ENTITY} · 附件05 四类问题识别规则",
            notes=["口径：四类问题可交叉命中同一案件；问题清单计数与金额以本规则在案件明细上判定为准。"])
ws4 = wb.create_sheet("审计留痕要求")
log_rows = [
    ["案件登记", "差异案件批量登记入台账，记录发现日/渠道/类型/金额/责任方"],
    ["状态变更", "案件状态在处理中/已关闭/重开间变更须记录变更日期、变更原因、操作人"],
    ["凭证单据", "调整凭证号、平台补账单号、银行流水号三单齐全性核对留痕"],
    ["复核留痕", "复核人、复核日期、复核结论（通过/退回）逐案件留痕"],
    ["重开留痕", "重开案件须记录重开原因（证据缺口/凭证瑕疵/资金未达）、重开日期、重新处置责任人"],
    ["逾期升级", "逾期案件按超期天数分级升级，每级升级记录升级对象、时限与回复"],
    ["问题识别", "证据不足/凭证未过账/平台未补账/重复退款未追回四类问题专项核查与销号"],
    ["月结冻结", "跟踪基准日冻结台账快照，生成关闭看板与逾期升级清单归档"],
]
write_table(ws4, 1, ["留痕事项", "留痕要求"], log_rows, widths=[14, 110],
            title=f"{ENTITY} · 附件05 审计留痕要求")
wb.save(os.path.join(ATT, "附件05_差异关闭口径与判定规范.xlsx"))
print("att05 done")

# ============================================================
# 十、交付物：支付差异关闭跟踪看板与审计底稿（真实公式+缓存）
# ============================================================
FORMULA_CACHE.clear()
wb = openpyxl.Workbook()
ws_sum = wb.active
ws_sum.title = "关闭看板总览"
ws_det = wb.create_sheet("案件明细归集")
ws_ch = wb.create_sheet("渠道关闭分析")
ws_ty = wb.create_sheet("差异类型关闭分析")
ws_pa = wb.create_sheet("责任方关闭分析")
ws_xc = wb.create_sheet("三维交叉分析")
ws_od = wb.create_sheet("逾期升级清单")
ws_pf = wb.create_sheet("问题识别清单")
ws_cl = wb.create_sheet("审计留痕与闭合校验")

DET = "'案件明细归集'"
D_FIRST, D_LAST = 4, 4 + N_CASES - 1                    # 4..135
R = lambda col: f"{DET}!${col}${D_FIRST}:${col}${D_LAST}"
SLA_LIT = str(SLA_DAYS)

# ---- Sheet2 案件明细归集（24列，公式列：账龄/关闭时长/曾关闭/逾期/升级/未闭合）----
det_head = ["案件编号", "差异类型", "支付渠道", "差异金额元", "差异方向", "发生日", "发现日",
            "责任方", "账龄天", "案件状态", "首次关闭日", "关闭时长天", "曾关闭标记",
            "逾期判定", "升级等级", "未闭合金额元", "调整凭证号", "平台补账单号", "银行流水号",
            "凭证过账状态", "证据链状态", "关闭条件", "复核人", "重开标记"]
for ccol, h in enumerate(det_head, 1):
    put(ws_det, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_det.cell(row=1, column=1,
            value=f"{ENTITY} · 支付差异案件明细归集（{N_CASES}件，双11对账）").font = TITLE_FONT
ws_det.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(det_head))
for i, c in enumerate(ALL_CASES, D_FIRST):
    st = STATE_MAP[id(c)]
    age = case_age(c)
    cd = close_days(c)
    vals = [
        c["rid"], TYPE_BY_CODE[c["tcode"]][1], CHANNEL_BY_CODE[c["ccode"]][1],
        c["amount"], DIRECTIONS[c["direc"]], c["occ"], c["disc"],
        PARTY_BY_CODE[c["party"]][1],
        (f"=DATE({BASE_DATE.year},{BASE_DATE.month},{BASE_DATE.day})-G{i}", age),
        "已关闭" if st == "closed" else "处理中",
        c["first_close"] or "",
        (f"=IF(ISNUMBER(K{i}),K{i}-G{i},\"\")", cd if cd is not None else ""),
        (f"=IF(K{i}=\"\",\"否\",\"是\")", "是" if c["first_close"] else "否"),
        (f"=IF(J{i}<>\"处理中\",\"—\",IF(I{i}>{SLA_LIT},\"逾期\",\"正常\"))",
         "—" if st == "closed" else ("逾期" if is_overdue(c) else "正常")),
        (f"=IF(N{i}<>\"逾期\",\"—\",IF(I{i}-{SLA_LIT}<=3,\"一级关注\","
         f"IF(I{i}-{SLA_LIT}<=5,\"二级升级\",\"三级升级\")))",
         ("—" if st == "closed" or not is_overdue(c)
          else ("一级关注" if age - SLA_DAYS <= 3
                else ("二级升级" if age - SLA_DAYS <= 5 else "三级升级")))),
        (f"=IF(J{i}=\"处理中\",D{i},0)", c["amount"] if st != "closed" else 0),
        c["vch"], c["psbill"], c["bank"], c["vch_post"], c["evidence"],
        c["cond"], c["reviewer"], "是" if c["reopen"] else "否",
    ]
    fmts = {4: NUM2_FMT, 6: DATE_FMT, 7: DATE_FMT, 9: INT_FMT, 11: DATE_FMT,
            12: INT_FMT, 16: NUM2_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_det, i, col, val, fmt=fmts.get(col))
autowidth(ws_det, [13, 10, 10, 12, 12, 11, 11, 12, 8, 9, 11, 10, 9, 9, 9,
                   12, 15, 15, 13, 10, 9, 46, 13, 8])
wrap_all(ws_det)
print("detail sheet done")

# ---- 维度表通用指标列序 ----
# B案件数 C已关闭 D处理中 E曾关闭 F逾期 G重开 H金额合计 I已闭合 J未闭合
# K关闭率 L平均关闭时长 M重开率 N判定
METRIC_HEAD = ["案件数", "已关闭数", "处理中数", "曾关闭数", "逾期案件数", "重开案件数",
               "差异金额合计", "已闭合金额", "未闭合金额", "关闭率", "平均关闭时长",
               "重开率", "判定"]

# ---- Sheet3 渠道关闭分析 ----
ch_head = ["支付渠道"] + METRIC_HEAD
for ccol, h in enumerate(ch_head, 1):
    put(ws_ch, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_ch.cell(row=1, column=1,
           value=f"{ENTITY} · 渠道维度支付差异关闭分析（{len(CHANNELS)}通道）").font = TITLE_FONT
ws_ch.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(ch_head))
CH_FIRST, CH_LAST = 4, 4 + len(CHANNELS) - 1          # 4..8
for ri, cname in enumerate(CHANNEL_NAMES, CH_FIRST):
    a = CH_AGG[CHANNEL_CODES[ri - CH_FIRST]]
    crit1 = f"{R('C')},$A{ri}"
    vals = [
        cname,
        (f"=COUNTIFS({crit1})", a["count"]),
        (f"=COUNTIFS({crit1},{R('J')},\"已关闭\")", a["closed"]),
        (f"=COUNTIFS({crit1},{R('J')},\"处理中\")", a["open"]),
        (f"=COUNTIFS({crit1},{R('M')},\"是\")", a["ever_closed"]),
        (f"=COUNTIFS({crit1},{R('J')},\"处理中\",{R('I')},\">{SLA_LIT}\")", a["overdue"]),
        (f"=COUNTIFS({crit1},{R('X')},\"是\")", a["reopen"]),
        (f"=SUMIFS({R('D')},{crit1})", a["amount"]),
        (f"=SUMIFS({R('D')},{crit1},{R('J')},\"已关闭\")", a["closed_amount"]),
        (f"=SUMIFS({R('P')},{crit1})", a["open_amount"]),
        (f"=IF(B{ri}=0,0,ROUND(C{ri}/B{ri},6))", a["close_rate"]),
        (f"=IFERROR(ROUND(AVERAGEIFS({R('L')},{R('M')},\"是\",{crit1}),1),\"—\")",
         float(a["avg_close"]) if a["ever_closed"] else "—"),
        (f"=IF(E{ri}=0,0,ROUND(G{ri}/E{ri},6))", a["reopen_rate"]),
        (f"=IF(B{ri}=0,\"无案件\",IF(F{ri}>0,\"存在逾期案件\",IF(K{ri}<0.7,\"关闭率偏低\",\"正常\")))",
         ("无案件" if a["count"] == 0 else
          ("存在逾期案件" if a["overdue"] > 0 else
           ("关闭率偏低" if D(a["close_rate"]) < Decimal("0.7") else "正常")))),
    ]
    fmts = {2: INT_FMT, 3: INT_FMT, 4: INT_FMT, 5: INT_FMT, 6: INT_FMT, 7: INT_FMT,
            8: NUM2_FMT, 9: NUM2_FMT, 10: NUM2_FMT, 11: PCT6_FMT, 12: DAY1_FMT, 13: PCT6_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_ch, ri, col, val, fmt=fmts.get(col))
ch_tr = CH_LAST + 1
ta = TOTAL_AGG
for col, (f, cache, fmt) in enumerate([
        (None, None, None),
        (f"=SUM(B{CH_FIRST}:B{CH_LAST})", N_CASES, INT_FMT),
        (f"=SUM(C{CH_FIRST}:C{CH_LAST})", ta["closed"], INT_FMT),
        (f"=SUM(D{CH_FIRST}:D{CH_LAST})", ta["open"], INT_FMT),
        (f"=SUM(E{CH_FIRST}:E{CH_LAST})", ta["ever_closed"], INT_FMT),
        (f"=SUM(F{CH_FIRST}:F{CH_LAST})", ta["overdue"], INT_FMT),
        (f"=SUM(G{CH_FIRST}:G{CH_LAST})", ta["reopen"], INT_FMT),
        (f"=SUM(H{CH_FIRST}:H{CH_LAST})", ta["amount"], NUM2_FMT),
        (f"=SUM(I{CH_FIRST}:I{CH_LAST})", ta["closed_amount"], NUM2_FMT),
        (f"=SUM(J{CH_FIRST}:J{CH_LAST})", ta["open_amount"], NUM2_FMT),
        (f"=IF(B{ch_tr}=0,0,ROUND(C{ch_tr}/B{ch_tr},6))", ta["close_rate"], PCT6_FMT),
        (f"=IFERROR(ROUND(AVERAGEIFS({R('L')},{R('M')},\"是\"),1),\"—\")",
         float(ta["avg_close"]), DAY1_FMT),
        (f"=IF(E{ch_tr}=0,0,ROUND(G{ch_tr}/E{ch_tr},6))", ta["reopen_rate"], PCT6_FMT),
        (None, "—", None),
], 1):
    if f:
        put(ws_ch, ch_tr, col, (f, cache), fmt=fmt, bold=True)
    else:
        put(ws_ch, ch_tr, col, cache if cache is not None else "", bold=True)
put(ws_ch, ch_tr, 1, "合计", bold=True)
autowidth(ws_ch, [12] + [11] * 12 + [13])
wrap_all(ws_ch)
print("channel sheet done")

# ---- Sheet4 差异类型关闭分析 ----
ty_head = ["差异类型"] + METRIC_HEAD
for ccol, h in enumerate(ty_head, 1):
    put(ws_ty, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_ty.cell(row=1, column=1,
           value=f"{ENTITY} · 差异类型维度支付差异关闭分析（{len(TYPES)}类）").font = TITLE_FONT
ws_ty.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(ty_head))
TY_FIRST, TY_LAST = 4, 4 + len(TYPES) - 1              # 4..10
for ri, tcode in enumerate(TYPE_CODES, TY_FIRST):
    tname = TYPE_BY_CODE[tcode][1]
    a = TY_AGG[tcode]
    crit1 = f"{R('B')},$A{ri}"
    vals = [
        tname,
        (f"=COUNTIFS({crit1})", a["count"]),
        (f"=COUNTIFS({crit1},{R('J')},\"已关闭\")", a["closed"]),
        (f"=COUNTIFS({crit1},{R('J')},\"处理中\")", a["open"]),
        (f"=COUNTIFS({crit1},{R('M')},\"是\")", a["ever_closed"]),
        (f"=COUNTIFS({crit1},{R('J')},\"处理中\",{R('I')},\">{SLA_LIT}\")", a["overdue"]),
        (f"=COUNTIFS({crit1},{R('X')},\"是\")", a["reopen"]),
        (f"=SUMIFS({R('D')},{crit1})", a["amount"]),
        (f"=SUMIFS({R('D')},{crit1},{R('J')},\"已关闭\")", a["closed_amount"]),
        (f"=SUMIFS({R('P')},{crit1})", a["open_amount"]),
        (f"=IF(B{ri}=0,0,ROUND(C{ri}/B{ri},6))", a["close_rate"]),
        (f"=IFERROR(ROUND(AVERAGEIFS({R('L')},{R('M')},\"是\",{crit1}),1),\"—\")",
         float(a["avg_close"]) if a["ever_closed"] else "—"),
        (f"=IF(E{ri}=0,0,ROUND(G{ri}/E{ri},6))", a["reopen_rate"]),
        (f"=IF(B{ri}=0,\"无案件\",IF(F{ri}>0,\"存在逾期案件\",IF(K{ri}<0.7,\"关闭率偏低\",\"正常\")))",
         ("无案件" if a["count"] == 0 else
          ("存在逾期案件" if a["overdue"] > 0 else
           ("关闭率偏低" if D(a["close_rate"]) < Decimal("0.7") else "正常")))),
    ]
    fmts = {2: INT_FMT, 3: INT_FMT, 4: INT_FMT, 5: INT_FMT, 6: INT_FMT, 7: INT_FMT,
            8: NUM2_FMT, 9: NUM2_FMT, 10: NUM2_FMT, 11: PCT6_FMT, 12: DAY1_FMT, 13: PCT6_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_ty, ri, col, val, fmt=fmts.get(col))
ty_tr = TY_LAST + 1
for col, (f, cache, fmt) in enumerate([
        (None, None, None),
        (f"=SUM(B{TY_FIRST}:B{TY_LAST})", N_CASES, INT_FMT),
        (f"=SUM(C{TY_FIRST}:C{TY_LAST})", ta["closed"], INT_FMT),
        (f"=SUM(D{TY_FIRST}:D{TY_LAST})", ta["open"], INT_FMT),
        (f"=SUM(E{TY_FIRST}:E{TY_LAST})", ta["ever_closed"], INT_FMT),
        (f"=SUM(F{TY_FIRST}:F{TY_LAST})", ta["overdue"], INT_FMT),
        (f"=SUM(G{TY_FIRST}:G{TY_LAST})", ta["reopen"], INT_FMT),
        (f"=SUM(H{TY_FIRST}:H{TY_LAST})", ta["amount"], NUM2_FMT),
        (f"=SUM(I{TY_FIRST}:I{TY_LAST})", ta["closed_amount"], NUM2_FMT),
        (f"=SUM(J{TY_FIRST}:J{TY_LAST})", ta["open_amount"], NUM2_FMT),
        (f"=IF(B{ty_tr}=0,0,ROUND(C{ty_tr}/B{ty_tr},6))", ta["close_rate"], PCT6_FMT),
        (f"=IFERROR(ROUND(AVERAGEIFS({R('L')},{R('M')},\"是\"),1),\"—\")",
         float(ta["avg_close"]), DAY1_FMT),
        (f"=IF(E{ty_tr}=0,0,ROUND(G{ty_tr}/E{ty_tr},6))", ta["reopen_rate"], PCT6_FMT),
        (None, "—", None),
], 1):
    if f:
        put(ws_ty, ty_tr, col, (f, cache), fmt=fmt, bold=True)
    else:
        put(ws_ty, ty_tr, col, cache if cache is not None else "", bold=True)
put(ws_ty, ty_tr, 1, "合计", bold=True)
autowidth(ws_ty, [12] + [11] * 12 + [13])
wrap_all(ws_ty)
print("type sheet done")

# ---- Sheet5 责任方关闭分析 ----
pa_head = ["责任方"] + METRIC_HEAD
for ccol, h in enumerate(pa_head, 1):
    put(ws_pa, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_pa.cell(row=1, column=1,
           value=f"{ENTITY} · 责任方维度支付差异关闭分析（{len(PARTIES)}方）").font = TITLE_FONT
ws_pa.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(pa_head))
PA_FIRST, PA_LAST = 4, 4 + len(PARTIES) - 1            # 4..8
for ri, pcode in enumerate(PARTY_CODES, PA_FIRST):
    pname = PARTY_BY_CODE[pcode][1]
    a = PA_AGG[pcode]
    crit1 = f"{R('H')},$A{ri}"
    vals = [
        pname,
        (f"=COUNTIFS({crit1})", a["count"]),
        (f"=COUNTIFS({crit1},{R('J')},\"已关闭\")", a["closed"]),
        (f"=COUNTIFS({crit1},{R('J')},\"处理中\")", a["open"]),
        (f"=COUNTIFS({crit1},{R('M')},\"是\")", a["ever_closed"]),
        (f"=COUNTIFS({crit1},{R('J')},\"处理中\",{R('I')},\">{SLA_LIT}\")", a["overdue"]),
        (f"=COUNTIFS({crit1},{R('X')},\"是\")", a["reopen"]),
        (f"=SUMIFS({R('D')},{crit1})", a["amount"]),
        (f"=SUMIFS({R('D')},{crit1},{R('J')},\"已关闭\")", a["closed_amount"]),
        (f"=SUMIFS({R('P')},{crit1})", a["open_amount"]),
        (f"=IF(B{ri}=0,0,ROUND(C{ri}/B{ri},6))", a["close_rate"]),
        (f"=IFERROR(ROUND(AVERAGEIFS({R('L')},{R('M')},\"是\",{crit1}),1),\"—\")",
         float(a["avg_close"]) if a["ever_closed"] else "—"),
        (f"=IF(E{ri}=0,0,ROUND(G{ri}/E{ri},6))", a["reopen_rate"]),
        (f"=IF(B{ri}=0,\"无案件\",IF(F{ri}>0,\"存在逾期案件\",IF(K{ri}<0.7,\"关闭率偏低\",\"正常\")))",
         ("无案件" if a["count"] == 0 else
          ("存在逾期案件" if a["overdue"] > 0 else
           ("关闭率偏低" if D(a["close_rate"]) < Decimal("0.7") else "正常")))),
    ]
    fmts = {2: INT_FMT, 3: INT_FMT, 4: INT_FMT, 5: INT_FMT, 6: INT_FMT, 7: INT_FMT,
            8: NUM2_FMT, 9: NUM2_FMT, 10: NUM2_FMT, 11: PCT6_FMT, 12: DAY1_FMT, 13: PCT6_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_pa, ri, col, val, fmt=fmts.get(col))
pa_tr = PA_LAST + 1
for col, (f, cache, fmt) in enumerate([
        (None, None, None),
        (f"=SUM(B{PA_FIRST}:B{PA_LAST})", N_CASES, INT_FMT),
        (f"=SUM(C{PA_FIRST}:C{PA_LAST})", ta["closed"], INT_FMT),
        (f"=SUM(D{PA_FIRST}:D{PA_LAST})", ta["open"], INT_FMT),
        (f"=SUM(E{PA_FIRST}:E{PA_LAST})", ta["ever_closed"], INT_FMT),
        (f"=SUM(F{PA_FIRST}:F{PA_LAST})", ta["overdue"], INT_FMT),
        (f"=SUM(G{PA_FIRST}:G{PA_LAST})", ta["reopen"], INT_FMT),
        (f"=SUM(H{PA_FIRST}:H{PA_LAST})", ta["amount"], NUM2_FMT),
        (f"=SUM(I{PA_FIRST}:I{PA_LAST})", ta["closed_amount"], NUM2_FMT),
        (f"=SUM(J{PA_FIRST}:J{PA_LAST})", ta["open_amount"], NUM2_FMT),
        (f"=IF(B{pa_tr}=0,0,ROUND(C{pa_tr}/B{pa_tr},6))", ta["close_rate"], PCT6_FMT),
        (f"=IFERROR(ROUND(AVERAGEIFS({R('L')},{R('M')},\"是\"),1),\"—\")",
         float(ta["avg_close"]), DAY1_FMT),
        (f"=IF(E{pa_tr}=0,0,ROUND(G{pa_tr}/E{pa_tr},6))", ta["reopen_rate"], PCT6_FMT),
        (None, "—", None),
], 1):
    if f:
        put(ws_pa, pa_tr, col, (f, cache), fmt=fmt, bold=True)
    else:
        put(ws_pa, pa_tr, col, cache if cache is not None else "", bold=True)
put(ws_pa, pa_tr, 1, "合计", bold=True)
autowidth(ws_pa, [12] + [11] * 12 + [13])
wrap_all(ws_pa)
print("party sheet done")

# ---- Sheet6 渠道×差异类型×责任方三维交叉（5×7×5=175格）----
XC_FIRST, XC_LAST = 4, 4 + len(CHANNELS) * len(TYPES) * len(PARTIES) - 1  # 4..178
xc_head = ["支付渠道", "差异类型", "责任方"] + METRIC_HEAD
for ccol, h in enumerate(xc_head, 1):
    put(ws_xc, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_xc.cell(row=1, column=1,
           value=f"{ENTITY} · 渠道×差异类型×责任方三维交叉关闭分析"
                 f"（{len(CHANNELS)}×{len(TYPES)}×{len(PARTIES)}={len(CHANNELS)*len(TYPES)*len(PARTIES)}格）").font = TITLE_FONT
ws_xc.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(xc_head))


def xc_row_vals(ri, cname, tname, pname, a):
    c3 = f"{R('C')},$A{ri},{R('B')},$B{ri},{R('H')},$C{ri}"
    verdict = ("无案件" if a["count"] == 0 else
               ("存在逾期案件" if a["overdue"] > 0 else
                ("关闭率偏低" if D(a["close_rate"]) < Decimal("0.7") else "正常")))
    return [
        cname, tname, pname,
        (f"=COUNTIFS({c3})", a["count"]),
        (f"=COUNTIFS({c3},{R('J')},\"已关闭\")", a["closed"]),
        (f"=COUNTIFS({c3},{R('J')},\"处理中\")", a["open"]),
        (f"=COUNTIFS({c3},{R('M')},\"是\")", a["ever_closed"]),
        (f"=COUNTIFS({c3},{R('J')},\"处理中\",{R('I')},\">{SLA_LIT}\")", a["overdue"]),
        (f"=COUNTIFS({c3},{R('X')},\"是\")", a["reopen"]),
        (f"=SUMIFS({R('D')},{c3})", a["amount"]),
        (f"=SUMIFS({R('D')},{c3},{R('J')},\"已关闭\")", a["closed_amount"]),
        (f"=SUMIFS({R('P')},{c3})", a["open_amount"]),
        (f"=IF(D{ri}=0,0,ROUND(E{ri}/D{ri},6))", a["close_rate"]),
        (f"=IFERROR(ROUND(AVERAGEIFS({R('L')},{R('M')},\"是\",{c3}),1),\"—\")",
         float(a["avg_close"]) if a["ever_closed"] else "—"),
        (f"=IF(G{ri}=0,0,ROUND(I{ri}/G{ri},6))", a["reopen_rate"]),
        (f"=IF(D{ri}=0,\"无案件\",IF(H{ri}>0,\"存在逾期案件\",IF(M{ri}<0.7,\"关闭率偏低\",\"正常\")))",
         verdict),
    ]


ri = XC_FIRST
for cc in CHANNEL_CODES:
    for tc in TYPE_CODES:
        for pc in PARTY_CODES:
            a = XC_AGG[(cc, tc, pc)]
            vals = xc_row_vals(ri, CHANNEL_BY_CODE[cc][1], TYPE_BY_CODE[tc][1],
                               PARTY_BY_CODE[pc][1], a)
            fmts = {4: INT_FMT, 5: INT_FMT, 6: INT_FMT, 7: INT_FMT, 8: INT_FMT, 9: INT_FMT,
                    10: NUM2_FMT, 11: NUM2_FMT, 12: NUM2_FMT, 13: PCT6_FMT,
                    14: DAY1_FMT, 15: PCT6_FMT}
            for col, val in enumerate(vals, 1):
                put(ws_xc, ri, col, val, fmt=fmts.get(col))
            ri += 1
assert ri - 1 == XC_LAST
xc_tr = XC_LAST + 1
for col, (f, cache, fmt) in enumerate([
        (None, None, None), (None, None, None), (None, None, None),
        (f"=SUM(D{XC_FIRST}:D{XC_LAST})", N_CASES, INT_FMT),
        (f"=SUM(E{XC_FIRST}:E{XC_LAST})", ta["closed"], INT_FMT),
        (f"=SUM(F{XC_FIRST}:F{XC_LAST})", ta["open"], INT_FMT),
        (f"=SUM(G{XC_FIRST}:G{XC_LAST})", ta["ever_closed"], INT_FMT),
        (f"=SUM(H{XC_FIRST}:H{XC_LAST})", ta["overdue"], INT_FMT),
        (f"=SUM(I{XC_FIRST}:I{XC_LAST})", ta["reopen"], INT_FMT),
        (f"=SUM(J{XC_FIRST}:J{XC_LAST})", ta["amount"], NUM2_FMT),
        (f"=SUM(K{XC_FIRST}:K{XC_LAST})", ta["closed_amount"], NUM2_FMT),
        (f"=SUM(L{XC_FIRST}:L{XC_LAST})", ta["open_amount"], NUM2_FMT),
        (f"=IF(D{xc_tr}=0,0,ROUND(E{xc_tr}/D{xc_tr},6))", ta["close_rate"], PCT6_FMT),
        (f"=IFERROR(ROUND(AVERAGEIFS({R('L')},{R('M')},\"是\"),1),\"—\")",
         float(ta["avg_close"]), DAY1_FMT),
        (f"=IF(G{xc_tr}=0,0,ROUND(I{xc_tr}/G{xc_tr},6))", ta["reopen_rate"], PCT6_FMT),
        (None, "—", None),
], 1):
    if f:
        put(ws_xc, xc_tr, col, (f, cache), fmt=fmt, bold=True)
    else:
        put(ws_xc, xc_tr, col, cache if cache is not None else "", bold=True)
put(ws_xc, xc_tr, 1, "合计", bold=True)
autowidth(ws_xc, [10, 10, 10] + [10] * 9 + [11, 10, 10, 12])
wrap_all(ws_xc)
print("cross sheet done")

# ---- Sheet7 逾期升级清单 ----
ws = ws_od
ws.cell(row=1, column=1,
        value=f"{ENTITY} · 逾期案件升级清单（基准日{BASE_DATE.isoformat()}，SLA={SLA_DAYS}天）").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=8)
od_cases = sorted([c for c in ALL_CASES if is_overdue(c)],
                  key=lambda c: (-(case_age(c)), c["rid"]))
put(ws, 3, 1, "项目", bold=True, fill=HDR_FILL)
put(ws, 3, 2, "数值", bold=True, fill=HDR_FILL)
put(ws, 3, 3, "口径", bold=True, fill=HDR_FILL)
ws.merge_cells(start_row=3, start_column=3, end_row=3, end_column=8)
od_sum = [
    ("逾期案件数", (f"=COUNTIFS({R('J')},\"处理中\",{R('I')},\">{SLA_LIT}\")", TOTAL_AGG["overdue"]),
     INT_FMT, "状态=处理中且账龄>12天"),
    ("逾期未闭合金额元", (f"=SUMIFS({R('D')},{R('J')},\"处理中\",{R('I')},\">{SLA_LIT}\")",
                        TOTAL_AGG["overdue_amount"]), NUM2_FMT, "逾期案件差异金额合计"),
    ("一级关注案件数", (f"=COUNTIFS({R('J')},\"处理中\",{R('I')},\">{SLA_LIT}\",{R('I')},\"<={SLA_DAYS + 3}\")",
                       sum(1 for c in od_cases if case_age(c) - SLA_DAYS <= 3)), INT_FMT,
     "超期1~3天"),
    ("二级升级案件数", (f"=COUNTIFS({R('J')},\"处理中\",{R('I')},\">{SLA_DAYS + 3}\",{R('I')},\"<={SLA_DAYS + 5}\")",
                       sum(1 for c in od_cases if 4 <= case_age(c) - SLA_DAYS <= 5)), INT_FMT,
     "超期4~5天"),
    ("三级升级案件数", (f"=COUNTIFS({R('J')},\"处理中\",{R('I')},\">{SLA_DAYS + 5}\")",
                       sum(1 for c in od_cases if case_age(c) - SLA_DAYS >= 6)), INT_FMT,
     "超期≥6天"),
]
for ri, (name, (f, cache), fmt, kou) in enumerate(od_sum, 4):
    put(ws, ri, 1, name)
    put(ws, ri, 2, (f, cache), fmt=fmt)
    ws.cell(row=ri, column=3, value=kou).font = NOTE_FONT
    ws.merge_cells(start_row=ri, start_column=3, end_row=ri, end_column=8)
UPGRADE_OWNER = {"CH": "渠道平台方对接经理", "FIN": "财务共享中心主任", "OPS": "订单运营中心总监",
                 "TEC": "技术系统负责人", "BNK": "资金管理岗主管"}
UPGRADE_ACTION = {"一级关注": "责任方3个自然日内反馈处置计划并限期闭环",
                  "二级升级": "部门负责人督办，48小时内提交闭环方案",
                  "三级升级": "财务总监专项督办，纳入月结风险披露"}
hr = 4 + len(od_sum) + 1
put(ws, hr, 1, "逾期案件明细（按超期天数降序）", bold=True)
ws.merge_cells(start_row=hr, start_column=1, end_row=hr, end_column=13)
od_head = ["案件编号", "支付渠道", "差异类型", "差异金额元", "责任方", "发现日", "账龄天",
           "超期天数", "升级等级", "升级对象", "处置要求", "证据链状态", "复核人"]
for ccol, h in enumerate(od_head, 1):
    put(ws, hr + 1, ccol, h, bold=True, fill=HDR_FILL)
for k, c in enumerate(od_cases):
    ri = hr + 2 + k
    age = case_age(c)
    over = age - SLA_DAYS
    lvl = "一级关注" if over <= 3 else ("二级升级" if over <= 5 else "三级升级")
    vals = [
        c["rid"], CHANNEL_BY_CODE[c["ccode"]][1], TYPE_BY_CODE[c["tcode"]][1],
        c["amount"], PARTY_BY_CODE[c["party"]][1], c["disc"], age,
        (f"=G{ri}-{SLA_LIT}", over),
        (f"=IF(H{ri}<=3,\"一级关注\",IF(H{ri}<=5,\"二级升级\",\"三级升级\"))", lvl),
        UPGRADE_OWNER[c["party"]], UPGRADE_ACTION[lvl], c["evidence"], c["reviewer"],
    ]
    fmts = {4: NUM2_FMT, 6: DATE_FMT, 7: INT_FMT, 8: INT_FMT}
    for col, val in enumerate(vals, 1):
        put(ws, ri, col, val, fmt=fmts.get(col))
autowidth(ws, [13, 10, 10, 12, 12, 11, 8, 8, 9, 18, 46, 9, 10])
wrap_all(ws)
print("overdue sheet done")

# ---- Sheet8 问题识别清单 ----
ws = ws_pf
ws.cell(row=1, column=1,
        value=f"{ENTITY} · 四类问题识别清单（基准日{BASE_DATE.isoformat()}）").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=8)
pf_head = ["问题类型", "判定规则", "涉及案件数", "涉及金额合计元", "涉及案件编号", "处置要求"]
for ccol, h in enumerate(pf_head, 1):
    put(ws, 3, ccol, h, bold=True, fill=HDR_FILL)
ws.merge_cells(start_row=3, start_column=6, end_row=3, end_column=8)


def id_list(cases, n=8):
    ids = [c["rid"] for c in sorted(cases, key=lambda x: x["order"])]
    s = "、".join(ids[:n])
    if len(ids) > n:
        s += f" 等{len(ids)}件"
    return s


PF_ROWS = [
    ("证据不足",
     "案件状态=处理中 且 证据链状态∈{待补充,缺失}",
     (f"=COUNTIFS({R('J')},\"处理中\",{R('U')},\"<>完整\")", len(FLAGS["证据不足"])),
     (f"=SUMIFS({R('D')},{R('J')},\"处理中\",{R('U')},\"<>完整\")",
      q2(sum(c["amount"] for c in FLAGS["证据不足"]))),
     FLAGS["证据不足"],
     "补齐对账单、流水、凭证截图等证据链后方可进入关闭流程，逾期未补升级责任方负责人"),
    ("凭证未过账",
     "案件状态=已关闭 且（调整凭证号为空 或 凭证过账状态=未过账）",
     (f"=COUNTIFS({R('J')},\"已关闭\",{R('Q')},\"\")+COUNTIFS({R('J')},\"已关闭\",{R('T')},\"未过账\")",
      len(FLAGS["凭证未过账"])),
     (f"=SUMIFS({R('D')},{R('J')},\"已关闭\",{R('Q')},\"\")+SUMIFS({R('D')},{R('J')},\"已关闭\",{R('T')},\"未过账\")",
      q2(sum(c["amount"] for c in FLAGS["凭证未过账"]))),
     FLAGS["凭证未过账"],
     "关闭动作先于凭证过账属审计异常，须补开补过凭证并追责登记，纳入月结审计抽查"),
    ("平台未补账",
     "差异方向=平台补付我方 且 案件状态=处理中 且 平台补账单号为空",
     (f"=COUNTIFS({R('J')},\"处理中\",{R('E')},\"平台补付我方\",{R('R')},\"\")",
      len(FLAGS["平台未补账"])),
     (f"=SUMIFS({R('D')},{R('J')},\"处理中\",{R('E')},\"平台补付我方\",{R('R')},\"\")",
      q2(sum(c["amount"] for c in FLAGS["平台未补账"]))),
     FLAGS["平台未补账"],
     "催办渠道平台方开具补账单，逾期未补升级渠道对接经理并在月结风险披露中列示"),
    ("重复退款未追回",
     "差异类型=重复退款 且 案件状态=处理中（未闭合即追回未完成）",
     (f"=COUNTIFS({R('B')},\"重复退款\",{R('J')},\"处理中\")",
      len(FLAGS["重复退款未追回"])),
     (f"=SUMIFS({R('D')},{R('B')},\"重复退款\",{R('J')},\"处理中\")",
      q2(sum(c["amount"] for c in FLAGS["重复退款未追回"]))),
     FLAGS["重复退款未追回"],
     "跟踪退款追回银行流水，追回到账并凭证过账复核后方可闭环，未追回金额持续挂账"),
]
for ri, (name, rule, (fc, cc), (fa, ca), cases, action) in enumerate(PF_ROWS, 4):
    put(ws, ri, 1, name, bold=True)
    put(ws, ri, 2, rule)
    put(ws, ri, 3, (fc, cc), fmt=INT_FMT)
    put(ws, ri, 4, (fa, ca), fmt=NUM2_FMT)
    put(ws, ri, 5, id_list(cases))
    ws.merge_cells(start_row=ri, start_column=5, end_row=ri, end_column=6)
    put(ws, ri, 7, action)
    ws.merge_cells(start_row=ri, start_column=7, end_row=ri, end_column=8)
autowidth(ws, [12, 52, 10, 14, 50, 60])
wrap_all(ws)
print("problem sheet done")

# ---- Sheet9 审计留痕与闭合校验 ----
ws = ws_cl
ws.cell(row=1, column=1,
        value=f"{ENTITY} · 差异关闭归集闭合校验与审计留痕（基准日{BASE_DATE.isoformat()}）").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=8)
# ---- 闭合校验表 ----
put(ws, 3, 1, "校验项目", bold=True, fill=HDR_FILL)
for ccol, h in enumerate(["明细层", "渠道层", "类型层", "责任方层", "三维层", "最大绝对差", "判定"], 2):
    put(ws, 3, ccol, h, bold=True, fill=HDR_FILL)
CHO, TYO, PAO, XCO = "'渠道关闭分析'", "'差异类型关闭分析'", "'责任方关闭分析'", "'三维交叉分析'"
# (项目, 明细公式, 缓存, 渠道列, 类型列, 责任方列, 三维列, 行范围, 是否金额)
CL_ROWS = [
    ("案件总数", f"=COUNTA({R('A')})", N_CASES, "B", "B", "B", "D", False),
    ("已关闭案件数", f"=COUNTIFS({R('J')},\"已关闭\")", ta["closed"], "C", "C", "C", "E", False),
    ("处理中案件数", f"=COUNTIFS({R('J')},\"处理中\")", ta["open"], "D", "D", "D", "F", False),
    ("曾关闭案件数", f"=COUNTIFS({R('M')},\"是\")", ta["ever_closed"], "E", "E", "E", "G", False),
    ("逾期案件数", f"=COUNTIFS({R('J')},\"处理中\",{R('I')},\">{SLA_LIT}\")",
     ta["overdue"], "F", "F", "F", "H", False),
    ("重开案件数", f"=COUNTIFS({R('X')},\"是\")", ta["reopen"], "G", "G", "G", "I", False),
    ("差异金额合计", f"=SUM({R('D')})", ta["amount"], "H", "H", "H", "J", True),
    ("已闭合金额", f"=SUMIFS({R('D')},{R('J')},\"已关闭\")", ta["closed_amount"],
     "I", "I", "I", "K", True),
    ("未闭合金额", f"=SUM({R('P')})", ta["open_amount"], "J", "J", "J", "L", True),
]
CL_LAST = 3 + len(CL_ROWS)
for idx, (name, fdet, cdet, ccol, tcol, pcol, xcol, is_money) in enumerate(CL_ROWS):
    ri = 4 + idx
    put(ws, ri, 1, name)
    put(ws, ri, 2, (fdet, cdet), fmt=NUM2_FMT if is_money else INT_FMT)
    put(ws, ri, 3, (f"=SUM({CHO}!${ccol}$4:${ccol}$8)", cdet),
        fmt=NUM2_FMT if is_money else INT_FMT)
    put(ws, ri, 4, (f"=SUM({TYO}!${tcol}$4:${tcol}${TY_LAST})", cdet),
        fmt=NUM2_FMT if is_money else INT_FMT)
    put(ws, ri, 5, (f"=SUM({PAO}!${pcol}$4:${pcol}$8)", cdet),
        fmt=NUM2_FMT if is_money else INT_FMT)
    put(ws, ri, 6, (f"=SUM({XCO}!${xcol}$4:${xcol}${XC_LAST})", cdet),
        fmt=NUM2_FMT if is_money else INT_FMT)
    dif = (f"=ROUND(MAX(ABS(B{ri}-C{ri}),ABS(B{ri}-D{ri}),ABS(B{ri}-E{ri}),ABS(B{ri}-F{ri})),2)"
           if is_money else
           f"=MAX(ABS(B{ri}-C{ri}),ABS(B{ri}-D{ri}),ABS(B{ri}-E{ri}),ABS(B{ri}-F{ri}))")
    put(ws, ri, 7, (dif, Decimal("0")), fmt=NUM2_FMT if is_money else INT_FMT)
    put(ws, ri, 8, (f'=IF(G{ri}=0,"闭合","不闭合")', "闭合"))
autowidth(ws, [16, 13, 13, 13, 13, 14, 12, 9])

# ---- 审计留痕事件表 ----
ar = CL_LAST + 2
ws.cell(row=ar, column=1, value="审计留痕事件流水").font = TITLE_FONT
ws.merge_cells(start_row=ar, start_column=1, end_row=ar, end_column=6)
ar += 1
for ccol, h in enumerate(["日期", "事件类型", "事件内容", "关联范围", "经办人", "备注"], 1):
    put(ws, ar, ccol, h, bold=True, fill=HDR_FILL)
ar += 1
audit_rows = []


def ev(d, typ, content, scope, owner, note=""):
    audit_rows.append([d, typ, content, scope, owner, note])


n_ps = sum(1 for c in ALL_CASES if c["psbill"])
n_bk = sum(1 for c in ALL_CASES if c["bank"])
n_jz = sum(1 for c in ALL_CASES if c["vch"])
n_jz_unposted = sum(1 for c in ALL_CASES if c["vch_post"] == "未过账")
ev(date(2026, 11, 16), "批量登记",
   f"双11五通道对账完成，{N_CASES}件差异案件批量登记入案件明细台账",
   f"{N_CASES}件", "财务共享中心-林岚", "附件03")
for p in PARTY_CODES:
    cnt = sum(1 for c in ALL_CASES if c["party"] == p)
    ev(date(2026, 11, 17) + timedelta(days=PARTY_CODES.index(p)), "责任方移交",
       f"差异案件按责任方分批移交{PARTY_BY_CODE[p][1]}处置", f"{cnt}件",
       "财务共享中心-周敏", PARTY_BY_CODE[p][2][:20])
ev(date(2026, 11, 18), "单据开具",
   f"平台补账单首批开具{n_ps}张并登记入补账单台账", f"{n_ps}张", "结算会计-郑爽", "附件04")
ev(date(2026, 11, 19), "流水确认",
   f"银行收付流水批量回填{n_bk}笔并登记入流水台账", f"{n_bk}笔", "结算会计-郑爽", "附件04")
ev(date(2026, 11, 20), "凭证过账",
   f"调整凭证批量过账{n_jz - n_jz_unposted}张，未过账{n_jz_unposted}张挂账跟踪",
   f"{n_jz}张", "财务经理-陈立", "附件04")
# 按首次关闭周聚合关闭批次
week_close = defaultdict(int)
for c in ALL_CASES:
    if c["first_close"]:
        iso = c["first_close"].isocalendar()
        week_close[(iso[0], iso[1])] += 1
for (wy, ww), cnt in sorted(week_close.items()):
    ev(date(2026, 11, 23) + timedelta(weeks=ww - 47), "关闭复核",
       f"第{ww}周关闭复核通过{cnt}件，复核人签字留痕", f"{cnt}件", "财务经理-陈立", "")
for c in [x for x in ALL_CASES if x["reopen"]]:
    ev(c["first_close"] + timedelta(days=2), "案件重开",
       f"案件{c['rid']}首次关闭后重开：{c['cond'][:24]}", c["rid"],
       "财务共享中心-林岚", "重新取证闭环")
for lvl in ["一级关注", "二级升级", "三级升级"]:
    lc = [c for c in od_cases
          if ("一级关注" if case_age(c) - SLA_DAYS <= 3 else
              ("二级升级" if case_age(c) - SLA_DAYS <= 5 else "三级升级")) == lvl]
    if lc:
        ev(BASE_DATE - timedelta(days=1), "逾期升级",
           f"{lvl}案件{len(lc)}件触发升级，清单见逾期升级清单", f"{len(lc)}件",
           UPGRADE_OWNER[lc[0]["party"]], "、".join(c["rid"] for c in lc[:4]))
for k, cases in FLAGS.items():
    ev(date(2026, 12, 3), "问题识别",
       f"{k}专项核查：涉及{len(cases)}件，金额合计{q2(sum(c['amount'] for c in cases))}元",
       f"{len(cases)}件", "财务共享中心-周敏", "问题识别清单")
ev(BASE_DATE, "月结冻结",
   f"跟踪基准日冻结台账快照：关闭率{pct6_percent(ta['closed'], N_CASES)}，"
   f"逾期{TOTAL_AGG['overdue']}件，未闭合金额{ta['open_amount']}元",
   f"{N_CASES}件", "财务经理-陈立", "看板+升级清单+审计留痕归档")
for row in audit_rows:
    for col, val in enumerate(row, 1):
        put(ws, ar, col, val, fmt=DATE_FMT if col == 1 else None)
    ar += 1
autowidth(ws, [11, 10, 56, 10, 16, 18])
wrap_all(ws)
print("audit sheet done")

# ---- 处置报告与建议（审计表底部）----
rr = ar + 1
ws.cell(row=rr, column=1, value="支付差异关闭跟踪处置报告").font = TITLE_FONT
ws.merge_cells(start_row=rr, start_column=1, end_row=rr, end_column=8)
rr += 1
_ch_sorted = sorted(CHANNEL_CODES, key=lambda c: CH_AGG[c]["close_rate"])
_ty_sorted = sorted(TYPE_CODES, key=lambda t: TY_AGG[t]["close_rate"])
_pa_sorted = sorted(PARTY_CODES, key=lambda p: PA_AGG[p]["overdue"], reverse=True)
worst_ch, best_ch = _ch_sorted[0], _ch_sorted[-1]
low_ty, hi_ty = _ty_sorted[0], _ty_sorted[-1]
top_od_party = _pa_sorted[0]
ev_rows = [
    ("一、跟踪范围与口径",
     f"本次跟踪覆盖棉朵BloomBaby双11期间{OCC_START.isoformat()}至{OCC_END.isoformat()}发生的支付差异案件，"
     f"对账发现窗口{DISC_START.isoformat()}至{DISC_END.isoformat()}，跟踪基准日{BASE_DATE.isoformat()}。"
     f"共{len(CHANNELS)}个支付通道、{len(TYPES)}类差异、{len(PARTIES)}个责任方、{N_CASES}件案件，"
     f"闭环SLA为发现后{SLA_DAYS}个自然日，账龄>12天且未闭合判逾期，恰=12天不逾期。"),
    ("二、总体结论",
     f"截至基准日，已关闭案件{ta['closed']}件、处理中{ta['open']}件，关闭率"
     f"{pct6_percent(ta['closed'], N_CASES)}；曾关闭案件{ta['ever_closed']}件，重开{ta['reopen']}件，"
     f"重开率{pct6_percent(ta['reopen'], ta['ever_closed'])}；平均首次关闭时长{ta['avg_close']}天。"
     f"差异金额合计{ta['amount']}元，已闭合{ta['closed_amount']}元，未闭合{ta['open_amount']}元，"
     f"金额勾稽差0.00元。"),
    ("三、逾期与升级",
     f"逾期案件{TOTAL_AGG['overdue']}件、逾期未闭合金额{TOTAL_AGG['overdue_amount']}元，"
     f"其中一级关注{sum(1 for c in od_cases if case_age(c) - SLA_DAYS <= 3)}件、"
     f"二级升级{sum(1 for c in od_cases if 4 <= case_age(c) - SLA_DAYS <= 5)}件、"
     f"三级升级{sum(1 for c in od_cases if case_age(c) - SLA_DAYS >= 6)}件；"
     f"逾期案件责任方以{PARTY_BY_CODE[top_od_party][1]}最多"
     f"（{PA_AGG[top_od_party]['overdue']}件），应按升级清单逐级督办。"),
    ("四、渠道维度发现",
     f"关闭率最低为{CHANNEL_BY_CODE[worst_ch][1]}（{pct6_percent(CH_AGG[worst_ch]['closed'], CH_AGG[worst_ch]['count'])}），"
     f"最高为{CHANNEL_BY_CODE[best_ch][1]}（{pct6_percent(CH_AGG[best_ch]['closed'], CH_AGG[best_ch]['count'])}）；"
     f"{CHANNEL_BY_CODE[worst_ch][1]}未闭合金额{CH_AGG[worst_ch]['open_amount']}元，"
     "建议作为渠道对账改进重点。"),
    ("五、类型与责任方维度发现",
     f"关闭率最低差异类型为{TYPE_BY_CODE[low_ty][1]}"
     f"（{pct6_percent(TY_AGG[low_ty]['closed'], TY_AGG[low_ty]['count'])}），"
     f"最高为{TYPE_BY_CODE[hi_ty][1]}"
     f"（{pct6_percent(TY_AGG[hi_ty]['closed'], TY_AGG[hi_ty]['count'])}）；"
     "重复退款类案件未闭合即追回未完成，须逐单跟踪追回流水。"),
    ("六、四类问题识别",
     f"证据不足{len(FLAGS['证据不足'])}件、凭证未过账{len(FLAGS['凭证未过账'])}件、"
     f"平台未补账{len(FLAGS['平台未补账'])}件、重复退款未追回{len(FLAGS['重复退款未追回'])}件，"
     "四类问题清单与处置要求见问题识别清单，凭证未过账属审计异常须专项整改。"),
    ("七、闭合校验与审计留痕",
     "案件总数、已关闭数、处理中数、曾关闭数、逾期数、重开数、差异金额合计、已闭合金额、"
     "未闭合金额九项指标在明细层、渠道层、类型层、责任方层、三维交叉层五个层级逐级加总，"
     "最大绝对差0.00，归集闭合校验全部通过；审计留痕覆盖登记、移交、单据、过账、关闭、"
     "重开、升级、问题识别与月结冻结全链路事件。"),
    ("八、处置建议",
     "1. 三级升级案件由财务总监专项督办，48小时内明确闭环路径并书面回复。\n"
     "2. 平台未补账案件逐单催办渠道补账单，连续两月未补账的渠道纳入结算整改谈判。\n"
     "3. 凭证未过账审计异常建立责任追溯，月结前100%清零，杜绝先关账后补凭证。\n"
     "4. 重复退款未追回案件由订单运营部牵头资金追回，追回流水回填后方可闭环。\n"
     "5. 证据链缺口案件补齐证据后方可复核关闭，证据链完整性纳入复核人考核。"),
]
for title, body in ev_rows:
    ws.cell(row=rr, column=1, value=title).font = Font(bold=True, size=11)
    ws.merge_cells(start_row=rr, start_column=1, end_row=rr, end_column=8)
    rr += 1
    for para in body.split("\n"):
        c = ws.cell(row=rr, column=1, value=para)
        c.alignment = Alignment(wrap_text=True, vertical="top")
        ws.merge_cells(start_row=rr, start_column=1, end_row=rr, end_column=8)
        ws.row_dimensions[rr].height = max(30, 16 * (len(para) // 60 + para.count("\n") + 1))
        rr += 1
    rr += 1

# ---- Sheet1 关闭看板总览 ----
ws = ws_sum
ws.cell(row=1, column=1,
        value=f"{ENTITY} · 支付差异关闭跟踪看板（基准日{BASE_DATE.isoformat()}）").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=4)
for ccol, h in enumerate(["指标", "数值", "单位", "口径"], 1):
    put(ws, 3, ccol, h, bold=True, fill=HDR_FILL)
# KPI行序固定，公式按行号引用（数据自第4行起）
KPI = [
    ("跟踪基准日", BASE_DATE.isoformat(), "日期", "月结冻结口径", None),
    ("闭环SLA天数", SLA_DAYS, "天", "发现日起算", INT_FMT),
    ("支付渠道数", (f"=COUNTA('{ws_ch.title}'!$A$4:$A$8)", len(CHANNELS)), "个", "附件01渠道清单", INT_FMT),
    ("差异类型数", (f"=COUNTA('{ws_ty.title}'!$A$4:$A${TY_LAST})", len(TYPES)), "个", "附件02七类口径", INT_FMT),
    ("责任方数", (f"=COUNTA('{ws_pa.title}'!$A$4:$A$8)", len(PARTIES)), "个", "附件02五方口径", INT_FMT),
    ("案件总数", (f"=COUNTA({R('A')})", N_CASES), "件", "附件03案件编号计数", INT_FMT),
    ("已关闭案件数", (f"=COUNTIFS({R('J')},\"已关闭\")", ta["closed"]), "件", "状态=已关闭", INT_FMT),
    ("处理中案件数", (f"=COUNTIFS({R('J')},\"处理中\")", ta["open"]), "件", "含重开案件", INT_FMT),
    ("曾关闭案件数", (f"=COUNTIFS({R('M')},\"是\")", ta["ever_closed"]), "件", "至少完成过一次关闭", INT_FMT),
    ("关闭率", (f"=IF(B9=0,0,ROUND(B10/B9,6))", ta["close_rate"]), "比例", "已关闭÷案件总数", PCT6_FMT),
    ("平均关闭时长", (f"=IFERROR(ROUND(AVERAGEIFS({R('L')},{R('M')},\"是\"),1),\"—\")",
                     float(ta["avg_close"])), "天", "首次关闭日-发现日均值", DAY1_FMT),
    ("重开案件数", (f"=COUNTIFS({R('X')},\"是\")", ta["reopen"]), "件", "重开标记=是", INT_FMT),
    ("重开率", (f"=IF(B12=0,0,ROUND(B15/B12,6))", ta["reopen_rate"]), "比例", "重开÷曾关闭", PCT6_FMT),
    ("逾期案件数", (f"=COUNTIFS({R('J')},\"处理中\",{R('I')},\">{SLA_LIT}\")", ta["overdue"]),
     "件", "账龄>12天未闭合", INT_FMT),
    ("逾期未闭合金额", (f"=SUMIFS({R('D')},{R('J')},\"处理中\",{R('I')},\">{SLA_LIT}\")",
                       ta["overdue_amount"]), "元", "逾期案件金额合计", NUM2_FMT),
    ("差异金额合计", (f"=SUM({R('D')})", ta["amount"]), "元", "全部案件金额合计", NUM2_FMT),
    ("已闭合金额", (f"=SUMIFS({R('D')},{R('J')},\"已关闭\")", ta["closed_amount"]), "元", "已关闭金额", NUM2_FMT),
    ("未闭合金额", (f"=SUMIFS({R('D')},{R('J')},\"处理中\")", ta["open_amount"]), "元", "处理中金额", NUM2_FMT),
    ("金额勾稽差", (f"=ROUND(B19-B20-B21,2)", Decimal("0")), "元", "合计-已闭合-未闭合", NUM2_FMT),
    ("证据不足案件数", (f"=COUNTIFS({R('J')},\"处理中\",{R('U')},\"<>完整\")",
                      len(FLAGS["证据不足"])), "件", "证据链≠完整", INT_FMT),
    ("凭证未过账案件数", (f"=COUNTIFS({R('J')},\"已关闭\",{R('Q')},\"\")"
                        f"+COUNTIFS({R('J')},\"已关闭\",{R('T')},\"未过账\")",
                      len(FLAGS["凭证未过账"])), "件", "已关闭缺凭证/未过账", INT_FMT),
    ("平台未补账案件数", (f"=COUNTIFS({R('J')},\"处理中\",{R('E')},\"平台补付我方\",{R('R')},\"\")",
                        len(FLAGS["平台未补账"])), "件", "REC方向无补账单", INT_FMT),
    ("重复退款未追回案件数", (f"=COUNTIFS({R('B')},\"重复退款\",{R('J')},\"处理中\")",
                           len(FLAGS["重复退款未追回"])), "件", "DUPR未闭合", INT_FMT),
    ("闭合校验最大差", ("=MAX('审计留痕与闭合校验'!$G$4:$G$12)", Decimal("0")),
     "元", "九指标五层级最大差", NUM2_FMT),
    ("全部闭合判定", ("=IF(B27=0,\"是\",\"否\")", "是"), "判定", "最大差=0即闭合", None),
]
for ri, (name, val, unit, kou, fmt) in enumerate(KPI, 4):
    put(ws, ri, 1, name)
    if isinstance(val, tuple):
        put(ws, ri, 2, val, fmt=fmt)
    else:
        put(ws, ri, 2, val, fmt=fmt)
    put(ws, ri, 3, unit, fmt=None)
    ws.cell(row=ri, column=4, value=kou)
# KPI行号自检：idx5案件总数在B9、idx6已关闭B10、idx15金额合计B19、idx16已闭合B20、idx17未闭合B21、idx23最大差B27
assert KPI[9][1][0] == "=IF(B9=0,0,ROUND(B10/B9,6))"
assert KPI[18][1][0] == "=ROUND(B19-B20-B21,2)"
autowidth(ws, [22, 18, 8, 40])
wrap_all(ws)
print("summary sheet done")

# ============================================================
# 十一、保存交付物并做语义复核
# ============================================================
DELIV = os.path.join(ROOT, "answers", TID, "deliverables")
os.makedirs(DELIV, exist_ok=True)
deliv_path = os.path.join(DELIV, "棉朵BloomBaby_支付差异关闭跟踪看板与审计底稿.xlsx")
expected_cache = save_with_cache(wb, deliv_path)
cache_errors = verify_formula_cache(deliv_path, expected_cache)
assert not cache_errors, "公式缓存回读误差: " + "; ".join(cache_errors[:10])
print("deliverable saved; formula cache verified")

# 语义复核：重读交付物，对所有公式单元格用 Python 复算关键值
wb2 = openpyxl.load_workbook(deliv_path, data_only=False)
wbv = openpyxl.load_workbook(deliv_path, data_only=True)
ws_d2 = wb2["案件明细归集"]
ws_c2 = wb2["渠道关闭分析"]
ws_t2 = wb2["差异类型关闭分析"]
ws_p2 = wb2["责任方关闭分析"]
ws_x2 = wb2["三维交叉分析"]
ws_k2 = wb2["审计留痕与闭合校验"]
ws_u2 = wbv["关闭看板总览"]
ws_dv = wbv["案件明细归集"]
ws_cv = wbv["渠道关闭分析"]
ws_tv = wbv["差异类型关闭分析"]
ws_pv = wbv["责任方关闭分析"]
ws_xv = wbv["三维交叉分析"]
ws_kv = wbv["审计留痕与闭合校验"]

errors = []
# 1) 明细行数与合计
n_rows = sum(1 for i in range(D_FIRST, D_LAST + 1) if ws_dv.cell(row=i, column=1).value)
if n_rows != N_CASES:
    errors.append(f"明细行数 {n_rows} != {N_CASES}")
sum_d = sum(D(ws_dv.cell(row=i, column=4).value or 0) for i in range(D_FIRST, D_LAST + 1))
if abs(sum_d - ta["amount"]) > Decimal("0.005"):
    errors.append(f"明细金额合计 {sum_d} != {ta['amount']}")
sum_p = sum(D(ws_dv.cell(row=i, column=16).value or 0) for i in range(D_FIRST, D_LAST + 1))
if abs(sum_p - ta["open_amount"]) > Decimal("0.005"):
    errors.append(f"明细未闭合合计 {sum_p} != {ta['open_amount']}")
# 2) 各维度层合计=明细合计
if abs(D(ws_cv.cell(row=ch_tr, column=8).value) - ta["amount"]) > Decimal("0.005"):
    errors.append("渠道层金额合计与明细不符")
if abs(D(ws_tv.cell(row=ty_tr, column=8).value) - ta["amount"]) > Decimal("0.005"):
    errors.append("类型层金额合计与明细不符")
if abs(D(ws_pv.cell(row=pa_tr, column=8).value) - ta["amount"]) > Decimal("0.005"):
    errors.append("责任方层金额合计与明细不符")
if abs(D(ws_xv.cell(row=xc_tr, column=10).value) - ta["amount"]) > Decimal("0.005"):
    errors.append("三维层金额合计与明细不符")
# 3) 闭合校验全 0
for i in range(4, CL_LAST + 1):
    v = ws_kv.cell(row=i, column=7).value
    if v is None or abs(D(v)) > Decimal("0.005"):
        errors.append(f"闭合校验行{i}差异非零: {v}")
        break
# 4) 总览关键值（B9=案件总数 B10=已关闭 B13=关闭率 B19=金额合计 B22=勾稽差 B27=最大差）
checks = [
    (9, 2, N_CASES), (10, 2, ta["closed"]), (13, 2, ta["close_rate"]),
    (19, 2, ta["amount"]), (22, 2, Decimal("0")), (27, 2, Decimal("0")),
]
for rr, cc, exp in checks:
    v = ws_u2.cell(row=rr, column=cc).value
    if v is None or abs(D(v) - D(exp)) > Decimal("0.000001"):
        errors.append(f"总览B{rr}={v} 期望{exp}")
assert not errors, "语义复核失败: " + "; ".join(errors)
print("semantic recheck OK")

# ============================================================
# 十二、统计、spec.json 与断言
# ============================================================
def fmt_money(x):
    return f"{D(x):,.2f}"


def fmt_pct6(ratio):
    return f"{q6(D(ratio) * D(100)):.6f}%"


def flag_amount(cases):
    return q2(sum(c["amount"] for c in cases))


stats = {
    "tid": TID,
    "entity": ENTITY,
    "legal_entity": LEGAL_ENTITY,
    "generated": BASE_DATE.isoformat(),
    "n_cases": N_CASES,
    "n_channels": len(CHANNELS),
    "n_types": len(TYPES),
    "n_parties": len(PARTIES),
    "n_directions": len(DIR_CODES),
    "period": {"occ_start": OCC_START.isoformat(), "occ_end": OCC_END.isoformat(),
               "disc_start": DISC_START.isoformat(), "disc_end": DISC_END.isoformat(),
               "base_date": BASE_DATE.isoformat(), "sla_days": SLA_DAYS},
    "closed": ta["closed"],
    "open": ta["open"],
    "ever_closed": ta["ever_closed"],
    "reopened": ta["reopen"],
    "overdue": ta["overdue"],
    "close_rate": float(ta["close_rate"]),
    "reopen_rate": float(ta["reopen_rate"]),
    "avg_close_days": float(ta["avg_close"]),
    "total_amount": float(ta["amount"]),
    "closed_amount": float(ta["closed_amount"]),
    "open_amount": float(ta["open_amount"]),
    "overdue_amount": float(ta["overdue_amount"]),
    "reconciliation_diff": float(q2(ta["amount"] - ta["closed_amount"] - ta["open_amount"])),
    "flags": {k: {"count": len(v), "amount": float(flag_amount(v)),
                  "ids": [c["rid"] for c in v]}
              for k, v in FLAGS.items()},
    "boundary_age12_open": len(boundary_open),
    "channel_summary": {CHANNEL_BY_CODE[c][1]: {
        "count": CH_AGG[c]["count"], "closed": CH_AGG[c]["closed"],
        "close_rate": float(CH_AGG[c]["close_rate"]),
        "open_amount": float(CH_AGG[c]["open_amount"]),
        "overdue": CH_AGG[c]["overdue"]} for c in CHANNEL_CODES},
    "type_summary": {TYPE_BY_CODE[t][1]: {
        "count": TY_AGG[t]["count"], "closed": TY_AGG[t]["closed"],
        "close_rate": float(TY_AGG[t]["close_rate"]),
        "open_amount": float(TY_AGG[t]["open_amount"]),
        "overdue": TY_AGG[t]["overdue"]} for t in TYPE_CODES},
    "party_summary": {PARTY_BY_CODE[p][1]: {
        "count": PA_AGG[p]["count"], "closed": PA_AGG[p]["closed"],
        "close_rate": float(PA_AGG[p]["close_rate"]),
        "open_amount": float(PA_AGG[p]["open_amount"]),
        "overdue": PA_AGG[p]["overdue"]} for p in PARTY_CODES},
    "registers": {"platform_bills": n_ps, "bank_flows": n_bk,
                  "adjust_vouchers": n_jz, "vouchers_unposted": n_jz_unposted},
    "attachments": [
        "附件01_支付差异关闭跟踪任务总账.xlsx",
        "附件02_支付差异类型与责任方规范.xlsx",
        "附件03_支付差异案件明细台账.xlsx",
        "附件04_支付渠道账单与银行流水核对.xlsx",
        "附件05_差异关闭口径与判定规范.xlsx",
    ],
    "deliverable": "棉朵BloomBaby_支付差异关闭跟踪看板与审计底稿.xlsx",
}

# ============================================================
# spec.json（golden 数字由实算注入）
# ============================================================
worst_ch_name = CHANNEL_BY_CODE[_ch_sorted[0]][1]
best_ch_name = CHANNEL_BY_CODE[_ch_sorted[-1]][1]
low_ty_name = TYPE_BY_CODE[_ty_sorted[0]][1]
hi_ty_name = TYPE_BY_CODE[_ty_sorted[-1]][1]
top_od_party_name = PARTY_BY_CODE[top_od_party][1]
od_l1 = sum(1 for c in od_cases if case_age(c) - SLA_DAYS <= 3)
od_l2 = sum(1 for c in od_cases if 4 <= case_age(c) - SLA_DAYS <= 5)
od_l3 = sum(1 for c in od_cases if case_age(c) - SLA_DAYS >= 6)
main_open_ty = max(TYPE_CODES, key=lambda t: TY_AGG[t]["open_amount"])

golden_text = f"""《棉朵BloomBaby_支付差异关闭跟踪看板与审计底稿》目标结论

一、跟踪范围与口径
本次跟踪覆盖棉朵BloomBaby（棉朵（上海）母婴科技有限公司）双11期间2026-11-01至2026-11-15发生的支付差异案件，对账发现窗口2026-11-16至2026-11-24，跟踪基准日2026-12-05，闭环SLA为发现后12个自然日，账龄>12天且未闭合判逾期（恰=12天不逾期）。共5个支付通道（支付宝/微信支付/京东支付/抖音支付/银联云闪付）、7类差异（金额不一致/手续费差异/重复入账/重复退款/退款未同步/跨期差异/账单缺失）、5个责任方（渠道平台方/财务共享中心/订单运营部/技术系统组/清算银行方）、3类差异方向，案件共{N_CASES}件。

二、总体结论
截至基准日，已关闭案件{ta['closed']}件、处理中{ta['open']}件（含重开{ta['reopen']}件），关闭率{pct6_percent(ta['closed'], N_CASES)}，曾关闭案件{ta['ever_closed']}件，重开率{pct6_percent(ta['reopen'], ta['ever_closed'])}，平均首次关闭时长{ta['avg_close']}天。差异金额合计{fmt_money(ta['amount'])}元，已闭合{fmt_money(ta['closed_amount'])}元，未闭合{fmt_money(ta['open_amount'])}元，金额勾稽差0.00元。

三、逾期与升级结论
逾期案件{TOTAL_AGG['overdue']}件、逾期未闭合金额{fmt_money(TOTAL_AGG['overdue_amount'])}元：一级关注{od_l1}件、二级升级{od_l2}件、三级升级{od_l3}件。逾期案件责任方以{top_od_party_name}最多（{PA_AGG[top_od_party]['overdue']}件），应按逾期升级清单逐级督办。

四、渠道维度结论
关闭率最低为{worst_ch_name}（{pct6_percent(CH_AGG[_ch_sorted[0]]['closed'], CH_AGG[_ch_sorted[0]]['count'])}，未闭合金额{fmt_money(CH_AGG[_ch_sorted[0]]['open_amount'])}元），最高为{best_ch_name}（{pct6_percent(CH_AGG[_ch_sorted[-1]]['closed'], CH_AGG[_ch_sorted[-1]]['count'])}）；渠道维度判定与逐格指标见渠道关闭分析表。

五、类型与责任方维度结论
关闭率最低差异类型为{low_ty_name}（{pct6_percent(TY_AGG[_ty_sorted[0]]['closed'], TY_AGG[_ty_sorted[0]]['count'])}），最高为{hi_ty_name}（{pct6_percent(TY_AGG[_ty_sorted[-1]]['closed'], TY_AGG[_ty_sorted[-1]]['count'])}）；未闭合金额最大的差异类型为{TYPE_BY_CODE[main_open_ty][1]}（{fmt_money(TY_AGG[main_open_ty]['open_amount'])}元）。责任方维度逾期分布见责任方关闭分析表。

六、四类问题识别结论
证据不足{len(FLAGS['证据不足'])}件（金额{fmt_money(flag_amount(FLAGS['证据不足']))}元）、凭证未过账{len(FLAGS['凭证未过账'])}件（{fmt_money(flag_amount(FLAGS['凭证未过账']))}元，属审计异常）、平台未补账{len(FLAGS['平台未补账'])}件（{fmt_money(flag_amount(FLAGS['平台未补账']))}元）、重复退款未追回{len(FLAGS['重复退款未追回'])}件（{fmt_money(flag_amount(FLAGS['重复退款未追回']))}元）；四类问题可交叉命中，处置要求见问题识别清单。

七、归集闭合校验
案件总数{N_CASES}、已关闭数{ta['closed']}、处理中数{ta['open']}、曾关闭数{ta['ever_closed']}、逾期数{ta['overdue']}、重开数{ta['reopen']}、差异金额合计{fmt_money(ta['amount'])}元、已闭合金额{fmt_money(ta['closed_amount'])}元、未闭合金额{fmt_money(ta['open_amount'])}元九项指标，在明细层、渠道层、类型层、责任方层、三维交叉层五个层级逐级加总，最大绝对差0.00，全部闭合；审计留痕覆盖登记、移交、单据、过账、关闭、重开、升级、问题识别与月结冻结全链路。

八、处置建议
三级升级案件由财务总监专项督办；平台未补账逐单催办渠道补账单；凭证未过账审计异常月结前清零并追责；重复退款未追回由订单运营部牵头资金追回；证据链缺口补齐后方可复核关闭，证据完整性纳入复核人考核。"""

spec = {
    "tid": TID,
    "s2": "支付对账与差错工作流",
    "s3": "跟踪支付差异关闭",
    "industry": "零售电商",
    "meta_hit": False,
    "skill_desc": "",
    "roles": "",
    "ability_options": "",
    "ability": "待领题后按平台技能能力选项勾选（spec-pending）",
    "ability_pick": [],
    "qualification": "9年以上支付对账、渠道结算与财务共享经验，主导过双11等大促期间多支付通道账单对账、差异案件全生命周期跟踪、逾期升级与审计留痕体系建设；熟悉平台补账单、银行流水、调整凭证三单核对口径、恰压线SLA判定、证据链完备性要求和Excel实算看板，能够把支付差异案件管理转化为可审计的闭环底稿。",
    "prompt": (
        "你是棉朵BloomBaby（棉朵（上海）母婴科技有限公司）财务共享中心结算组的资深支付对账专家。"
        "公司双11期间5个支付通道（支付宝/微信支付/京东支付/抖音支付/银联云闪付）对账形成的差异案件台账已归集完毕，"
        "需要按案件编号跟踪到处置闭环并出具结构化Excel看板底稿。请仅依据附件01-05独立完成跟踪分析，不要使用外部资料。\n\n"
        "必须完成的工作：\n"
        "1. 建立132件差异案件的跟踪口径：差异发生窗口2026-11-01~11-15、发现窗口2026-11-16~11-24、"
        "跟踪基准日2026-12-05、闭环SLA=发现后12个自然日，账龄=基准日-发现日，账龄>12天且未闭合判逾期（恰=12天不逾期）。\n"
        "2. 逐条核验案件编号、差异类型、渠道、金额、方向、发生日、发现日、责任方、账龄、状态、首次关闭日、"
        "调整凭证号、凭证过账状态、平台补账单号、银行流水号、证据链状态、关闭条件、复核人、重开标记，"
        "并与附件04补账单/银行流水/调整凭证三本登记核对一一对应关系。\n"
        "3. 按渠道、差异类型、责任方三个维度分别计算案件数、已关闭数、关闭率（已关闭÷总数，6位小数）、"
        "平均关闭时长（曾关闭案件首次关闭日-发现日均值，1位小数）、逾期案件数、重开数、重开率（重开÷曾关闭，6位小数）、"
        "差异金额合计、已闭合金额、未闭合金额。\n"
        "4. 输出渠道×差异类型×责任方三维交叉表（5×7×5=175格），逐格计算同口径指标，空组合判无案件。\n"
        "5. 判定逾期案件并按超期天数分级升级：超期1~3天一级关注、4~5天二级升级、≥6天三级升级，输出逾期升级清单。\n"
        "6. 按附件05规则识别四类问题：证据不足（处理中且证据链≠完整）、凭证未过账（已关闭且缺凭证号或未过账）、"
        "平台未补账（平台补付我方方向处理中且补账单号为空）、重复退款未追回（重复退款类型处理中）。\n"
        "7. 做归集闭合校验：案件总数、已关闭数、处理中数、曾关闭数、逾期数、重开数、差异金额合计、已闭合金额、"
        "未闭合金额九项指标在明细、渠道、类型、责任方、三维五层逐级加总，金额勾稽差必须=0.00元。\n"
        "8. 覆盖边界判例：账龄恰=12天的未闭合案件不逾期；关闭率恰=阈值按低档判定；重开案件保留首次关闭日计入曾关闭与平均关闭时长。\n"
        "交付物须为单一xlsx，包含关闭看板总览、案件明细归集、渠道/类型/责任方三维分析、三维交叉、逾期升级清单、"
        "问题识别清单、审计留痕与闭合校验共9张工作表，关键汇总与逐层判定使用真实Excel公式并保留可回读缓存值。"
    ),
    "attach_list": "附件01_支付差异关闭跟踪任务总账.xlsx；附件02_支付差异类型与责任方规范.xlsx；附件03_支付差异案件明细台账.xlsx；附件04_支付渠道账单与银行流水核对.xlsx；附件05_差异关闭口径与判定规范.xlsx",
    "long_attach1": (
        "5份附件分别承载跟踪任务总账与SLA口径、七类差异与五方责任归口规范、132件案件全字段明细台账、"
        "渠道账单汇总与补账单/银行流水/调整凭证三本登记、关闭指标与问题识别判定规范。差异关闭跟踪必须跨附件"
        "关联案件明细、三单登记核对关系、分类口径和判定阈值，缺少任一附件都无法唯一复算关闭率、逾期判定、"
        "问题识别或闭合校验，因此必须作为长附件提供。"
    ),
    "steps": [
        "读取附件01任务总账与附件05口径规范，锁定132件案件、5通道、7类差异、5责任方、SLA=12天、基准日2026-12-05的跟踪口径。",
        "读取附件03案件明细台账132件记录与附件04三本登记，逐条复核案件编号、类型、渠道、金额、方向、日期、责任方、凭证三单号、证据链与状态，建立记录级索引与一一对应核对。",
        "按案件状态与发现日计算账龄、逾期判定（账龄>12且处理中）、超期天数与升级等级；账龄恰=12件不逾期。",
        "按渠道、差异类型、责任方三维分别汇总案件数/已关闭/关闭率/平均关闭时长/逾期/重开率/未闭合金额，输出三维交叉175格。",
        "按附件05四类规则识别证据不足、凭证未过账、平台未补账、重复退款未追回问题清单，输出逾期升级清单。",
        "做九项指标五层闭合校验与金额勾稽（合计=已闭合+未闭合，差=0.00），核对恰压线与重开边界判例。",
        "完成逐层复核与公式缓存校验，形成9表结构化Excel看板底稿：总览、明细归集、三维分析、三维交叉、逾期清单、问题清单、审计留痕与闭合校验。",
    ],
    "golden": golden_text,
    "deliverable": "棉朵BloomBaby_支付差异关闭跟踪看板与审计底稿.xlsx",
    "long_attach2": (
        "理想回复附件是完整Excel差异关闭跟踪底稿，内含132件案件的记录级勾稽、渠道/类型/责任方三维指标、"
        "175格三维交叉、逾期分级升级清单、四类问题识别、九项指标五层闭合校验与全链路审计留痕，"
        "并使用真实公式与缓存值支撑复算；仅文本回复无法承载逐案证据链、COUNTIFS/SUMIFS复核、"
        "恰压线判定和金额勾稽，因此必须提供。"
    ),
    "rubrics": [
        [
            "跟踪范围与案件台账完整性",
            "正确识别双11对账差异案件132件、5个支付通道、7类差异、5个责任方、3类差异方向，逐条使用案件编号、类型、渠道、金额、方向、发生日、发现日、责任方、账龄、状态、首次关闭日、凭证三单号、证据链、关闭条件、复核人、重开标记建立索引，无遗漏、无重复、无串项；案件编号与附件04三本登记一一对应。",
            "案件台账是全部下游测算的事实底座；明细池错误会导致三维指标、逾期判定、问题识别与闭合校验全部失真。",
            "附件01「跟踪任务」；附件03「案件明细台账」；附件04三本登记；交付物「案件明细归集」A-X列。",
            "案件总数132件；渠道案件数合计132；类型案件数合计132；责任方案件数合计132；三维格案件数合计132；索引误差为0。",
            "案件可在5通道×7类型×5责任方间任意分布，但每件案件只能出现一次；凭证三单号可为空（在途/异常件）但不得重复占用。",
            "漏掉案件、把渠道名当案件编号、把发现日当发生日、只汇总数不列逐条明细、把132件误作100件或150件。",
        ],
        [
            "时间口径、状态机与恰压线判定",
            "正确执行时间口径：发生日∈2026-11-01~11-15、发现日∈2026-11-16~11-24、基准日2026-12-05、账龄=基准日-发现日；状态=已关闭/处理中，重开标记=是的案件为处理中且保留首次关闭日；逾期=处理中且账龄>12天，恰=12天不逾期。",
            "SLA与状态机是逾期判定与关闭率分子的唯一依据；边界误判会把临期案件误列逾期或把重开案件误计已关闭。",
            "附件01「跟踪任务」；附件05「指标口径/判定阈值」；交付物「案件明细归集」I/J/K/M/N列。",
            "逾期案件11件；账龄恰=12天未闭合案件≥2件且均判不逾期；曾关闭案件107件=已关闭102+重开5；平均关闭时长按首次关闭日口径。",
            "账龄可按自然日或工作日口径但须与附件05一致；恰压线按不逾期处理；重开案件计入曾关闭与平均关闭时长但不计已关闭。",
            "把账龄恰=12天判逾期、把重开案件计入已关闭数、用发生日而非发现日算账龄、逾期分母用案件总数而非处理中数。",
        ],
        [
            "渠道维度关闭指标测算",
            "按5个支付通道分别汇总案件数、已关闭数、关闭率（6位小数）、平均关闭时长（1位小数）、逾期数、重开数、重开率、差异金额合计、已闭合金额、未闭合金额，并给出正常/存在逾期/关闭率偏低判定。",
            "渠道维度回答「哪个通道差异闭环慢」，是渠道结算整改与商务谈判的直接依据。",
            "附件03渠道字段；交付物「渠道关闭分析」表。",
            "渠道案件数合计132；渠道层金额合计与明细层一致；关闭率区间约63%~85%；判定与阈值口径一致。",
            "关闭率可用百分数或小数比率表述但须一致；恰=70%不判偏低；金额合计须与案件台账渠道维度勾稽。",
            "把关闭率分母错用为已关闭数、渠道间金额串用、漏算未闭合金额、判定阈值与附件05不一致。",
        ],
        [
            "差异类型与责任方维度关闭指标测算",
            "按7类差异与5个责任方分别汇总同口径指标：案件数/已关闭/关闭率/平均关闭时长/逾期/重开率/金额合计/已闭合/未闭合金额，并给出判定；识别关闭率最低类型与逾期最多责任方。",
            "类型与责任方维度回答「什么差错难闭环、谁的案件积压」，是专项治理与责任追溯的定位依据。",
            "附件03类型/责任方字段；交付物「差异类型关闭分析」「责任方关闭分析」表。",
            "类型案件数合计132、责任方案件数合计132；两层金额合计与明细层一致；关闭率最低类型与逾期最多责任方判定正确。",
            "责任归口以案件登记责任方为准；类型间金额量级差异大时须分别列示不得合并；判定阈值同渠道维度。",
            "把责任方按差异类型反推而非按登记字段、类型维度漏掉重复退款未追回结论、责任方案件数合计不等于132。",
        ],
        [
            "渠道×差异类型×责任方三维交叉测算",
            "输出5×7×5=175格三维交叉表，逐格计算案件数、已关闭数、关闭率、平均关闭时长、逾期数、重开数、重开率、金额合计、已闭合金额、未闭合金额与判定；无案件组合判无案件且指标为0。",
            "三维交叉是最小颗粒度的闭环定位，也是闭合校验最严层级；空组合必须显式列示而非省略。",
            "附件03三字段联合键；交付物「三维交叉分析」表。",
            "格数175=5×7×5；三维层九项指标合计与明细层一致；非空组合数与案件分布一致；空组合判定为无案件。",
            "格内案件数可为0；关闭率/重开率分母为0时记0不报错；判定优先级：无案件>存在逾期>关闭率偏低>正常。",
            "只做二维不做三维、175格缺漏或重复、空组合留空不判、三维层合计与明细层不闭合。",
        ],
        [
            "逾期判定与升级清单",
            "对逾期案件按超期天数分级：超期1~3天一级关注、4~5天二级升级、≥6天三级升级；输出逾期案件明细（编号/渠道/类型/金额/责任方/发现日/账龄/超期天数/升级等级/升级对象/处置要求），升级对象与处置要求按责任方与等级匹配。",
            "逾期升级是跟踪工作的行动出口；分级错误会导致该督办的案件停留在自查层级。",
            "附件01「跟踪任务」；附件05「判定阈值」；交付物「逾期升级清单」表。",
            "逾期案件11件；逾期未闭合金额与明细层勾稽一致；三级升级案件数=账龄≥18天未闭合数；升级对象与责任方映射正确。",
            "升级时限与回复要求可合理设定但须分级；恰=12天案件不得进入升级清单；清单排序按超期天数降序。",
            "把非逾期案件列入清单、三级升级漏判、升级对象与责任方错配、超期天数用账龄未减SLA。",
        ],
        [
            "四类问题识别与专项处置",
            "按附件05规则识别四类问题：证据不足=处理中且证据链≠完整；凭证未过账=已关闭且（凭证号空或未过账）；平台未补账=平台补付我方方向处理中且补账单号空；重复退款未追回=重复退款类型处理中。输出涉及案件数、金额合计、案件编号清单与处置要求。",
            "四类问题是差异关闭的主要卡点；规则口径错用会把正常在途件误列问题或漏掉审计异常。",
            "附件05「问题识别规则」；附件03证据链/凭证/补账单/类型字段；交付物「问题识别清单」表。",
            "四类问题计数与金额合计以COUNTIFS/SUMIFS在案件明细上判定为准；凭证未过账计数=缺凭证号已关闭数+未过账已关闭数；问题可交叉命中同一案件。",
            "问题清单计数允许与逾期清单交叉；编号清单可截断展示但计数必须精确；处置要求须与问题类型对应。",
            "把处理中未过账凭证误列凭证未过账（应限定已关闭）、把有补账单号的REC案件列平台未补账、证据链=完整的案件列证据不足。",
        ],
        [
            "归集闭合校验、审计留痕与处置报告",
            "对案件总数、已关闭数、处理中数、曾关闭数、逾期数、重开数、差异金额合计、已闭合金额、未闭合金额九项指标，在明细层、渠道层、类型层、责任方层、三维层五个层级逐级加总，最大绝对差必须=0、金额勾稽差=0.00元；审计留痕覆盖登记、移交、单据、过账、关闭、重开、升级、问题识别、月结冻结全链路事件（≥15条），处置报告结论数字与看板一致并给出分层建议。",
            "闭合校验是看板可信度的最终闸门，审计留痕是差错追责与月结审计的证据链，报告是看板结论的决策转化，三者缺一即不完整。",
            "附件05「判定阈值/审计留痕要求」；交付物「审计留痕与闭合校验」表与报告段。",
            "九项指标×五层级=45个勾稽点全部闭合、最大绝对差0.00元；留痕事件≥15条且覆盖全部事件类型、每件重开案件有独立重开记录；报告结论数字与看板一致不虚构。",
            "金额差异容差0.00元（ROUND_HALF_UP后逐分核对）；计数与天数为整数须精确相等；留痕可按批次聚合或逐案记录但须可回查；报告建议可侧重任一突出维度但须有数据支撑。",
            "只校验案件数不校验金额、用近似相等放过0.01元差异、发现差异仍判闭合、留痕缺重开/升级/问题识别事件、报告数字与看板不一致、建议与结论脱节、编造附件外数据。",
        ],
        [
            "交付物结构、真实公式与可复算性",
            "交付物为单一xlsx，包含关闭看板总览、案件明细归集、渠道关闭分析、差异类型关闭分析、责任方关闭分析、三维交叉分析、逾期升级清单、问题识别清单、审计留痕与闭合校验9张工作表；关键汇总、逐层指标、闭合差异使用真实Excel公式（COUNTIFS/SUMIFS/AVERAGEIFS/IF/ROUND等）并保留可回读缓存值，重算结果与缓存一致。",
            "交付物是跟踪结果的唯一载体；公式化使每个结论可由附件独立复算，是底稿可审计性的硬要求。",
            "交付物「棉朵BloomBaby_支付差异关闭跟踪看板与审计底稿.xlsx」全部9表；tmp/stats.json「formula_verification」。",
            "9表齐全；公式单元格数百个且缓存回读零误差；语义复核零误差；金额2位小数、比率6位小数、时长1位小数。",
            "汇总指标允许用公式引用明细区；判定文字允许用IF公式或常量但须与阈值口径一致；缓存值必须等于公式真实计算结果。",
            "只放静态数值无公式、公式引用错列错行、缓存值与公式结果不符、缺少审计留痕或报告、比率小数位不足6位。",
        ],
        [
            "差错治理建议与跟踪纪律（加分项）",
            "在跟踪结论基础上给出分层处置建议：三级升级财务总监专项督办、平台未补账逐单催办与渠道整改、凭证未过账审计异常清零追责、重复退款资金追回闭环、证据链完整性纳入复核考核；并说明跟踪纪律（SLA恰压线低档、重开保留首次关闭日、闭合优先、Decimal+ROUND_HALF_UP）。",
            "跟踪的价值在于驱动闭环动作；只有指标结论没有处置路径的看板不完整。加分项考察从算得对到用得上的完整度。",
            "交付物「审计留痕与闭合校验」报告段；附件05「审计留痕要求」。",
            "建议覆盖逾期/问题/渠道/类型/责任方维度且与判定结果一一对应；不虚构附件外数据；不改变已判定的分级结论。",
            "建议可侧重任一突出维度但须有数据支撑；督办时限与复查机制表述可合理设定。",
            "建议与结论脱节（对正常渠道提整改）、编造附件中不存在的差异原因、用建议反向修改判定阈值。",
        ],
    ],
    "online": False,
    "difficulty": "high",
    "position": "支付对账与差错处理专家",
}

with open(os.path.join(TMP, "spec.json"), "w", encoding="utf-8") as f:
    json.dump(spec, f, ensure_ascii=False, indent=1)
print("spec.json written")

# ============================================================
# 十三、统计断言与禁用品牌词扫描
# ============================================================
stats["assertions"] = {
    "n_cases_eq_132": N_CASES == 132,
    "channels_eq_5": len(CHANNELS) == 5,
    "types_eq_7": len(TYPES) == 7,
    "parties_eq_5": len(PARTIES) == 5,
    "cross_cells_eq_175": len(XC_AGG) == 175,
    "closed_eq_102": ta["closed"] == N_CLOSED,
    "open_eq_30": ta["open"] == N_OPEN_TOTAL,
    "overdue_eq_11": ta["overdue"] == N_OVERDUE_TOTAL,
    "reopened_eq_5": ta["reopen"] == N_REOPENED,
    "reconciliation_diff_zero": stats["reconciliation_diff"] == 0.0,
    "boundary_age12_ge_2": len(boundary_open) >= 2,
    "flags_all_nonempty": all(len(v) > 0 for v in FLAGS.values()),
    "close_rate_in_range": Decimal("0.5") <= D(ta["close_rate"]) <= Decimal("0.95"),
    "open_amount_positive": ta["open_amount"] > 0,
    "avg_close_positive": ta["avg_close"] > 0,
    "period_sla_eq_12": SLA_DAYS == 12,
}
# 公式缓存核对（节点计数 + 回读缓存值比对）
formula_nodes = 0
cached_formula_nodes = 0
empty_cache_keys = {k for k, v in expected_cache.items() if v == ""}
for wsx in wb2.worksheets:
    wsv = wbv[wsx.title]
    for row in wsx.iter_rows():
        for cell in row:
            if isinstance(cell.value, str) and cell.value.startswith("="):
                formula_nodes += 1
                key = (wsx.title, cell.coordinate)
                if (wsv.cell(row=cell.row, column=cell.column).value is not None
                        or key in empty_cache_keys):
                    cached_formula_nodes += 1
stats["formula_verification"] = {
    "formula_nodes": formula_nodes,
    "cached_formula_nodes": cached_formula_nodes,
    "cache_mismatch_errors": cache_errors,
    "semantic_errors": errors,
}
assert formula_nodes == cached_formula_nodes, f"公式缓存缺失 {formula_nodes - cached_formula_nodes}"
assert not errors
# 禁用品牌词扫描（xlsx 内部 XML 全量）
BANNED = ["朵芽", "Dooya", "dooya", "乐购优品"]
brand_hits = []
att_files = [os.path.join(ATT, f) for f in sorted(os.listdir(ATT)) if f.endswith(".xlsx")]
for _p in att_files + [deliv_path]:
    with zipfile.ZipFile(_p) as _z:
        for _n in _z.namelist():
            if _n.endswith(".xml"):
                _d = _z.read(_n).decode("utf-8", errors="ignore")
                for _b in BANNED:
                    if _b in _d:
                        brand_hits.append((_p, _n, _b))
stats["assertions"]["banned_token_scan_clean"] = not brand_hits
assert not brand_hits, brand_hits[:5]
assert all(stats["assertions"].values())
with open(os.path.join(TMP, "stats.json"), "w", encoding="utf-8") as f:
    json.dump(stats, f, ensure_ascii=False, indent=2, default=str)
print("stats.json written; assertions all pass")
print("ALL DONE")
