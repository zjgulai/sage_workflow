#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037500567834411 年度预算与滚动预测工作流 > 提交经营预算审批（P2，meta_hit=false）
场景：棉朵BloomBaby 2027 年度经营预算审批提交——财务、渠道运营、商品、供应链、营销、客服
      6 个部门确认的预算包提交管理层审批；核对预算勾稽、版本一致性、附件完整性、权限与审批路由，
      生成提交清单、缺失项、审批摘要和留痕时间戳，输出可流转的经营预算审批包。
产出：attachments/ 5 份 xlsx + deliverables/ 1 份含真实 Excel 公式与 OOXML 缓存值的 xlsx + tmp/spec.json + tmp/stats.json
"""
import json
import os
import random
import sys
import zipfile
import xml.etree.ElementTree as ET
from collections import defaultdict
from datetime import date, datetime
from decimal import Decimal, ROUND_HALF_UP

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))
from xlsx_common import autowidth, wrap_all  # noqa: E402

TID = "7709037500567834411"
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
TMP = HERE
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ENTITY = "棉朵BloomBaby"
LEGAL_ENTITY = "棉朵（上海）母婴科技有限公司"
BUDGET_YEAR = 2027
PRIOR_YEAR = 2026
VERSION_SUBMIT = "FY2027-BUD-V2.0"     # 本次提交版本
VERSION_PREV = "FY2027-BUD-V1.1"       # 供应链部误用的上一版本
VERSION_DRAFT = "FY2027-BUD-V1.0"      # 初稿
GMV_TARGET = Decimal("288000000.00")   # 2027 预算收入目标（元）
GMV_2026 = Decimal("251600000.00")     # 2026 年实际 GMV（元）

# ============================================================
# 一、样式、公式缓存与通用写表工具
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
RATIO6_FMT = "0.000000"
PCT2_FMT = "0.00%"
PCT6_FMT = "0.000000%"


def D(x):
    return Decimal(str(x))


def q2(x):
    return Decimal(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def q4(x):
    return Decimal(x).quantize(Decimal("0.0001"), rounding=ROUND_HALF_UP)


def q6(x):
    return Decimal(x).quantize(Decimal("0.000001"), rounding=ROUND_HALF_UP)


def fnum(x):
    return float(x) if isinstance(x, Decimal) else x


def pct6_ratio(a, b):
    return float(q6(D(a) / D(b))) if b else 0.0


def pct6_percent(a, b):
    return f"{q6(D(a) * D(100) / D(b)):.6f}%"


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
            delta = (cdate - date(1899, 12, 30)).days
            if delta != exp:
                errors.append(f"{sheet}!{coord} 缓存 {cval!r} != Excel serial {exp!r}")
        elif cval != exp:
            errors.append(f"{sheet}!{coord} 缓存 {cval!r} != {exp!r}")
    return errors

# ============================================================
# 二、渠道、品类、部门主数据
# ============================================================
# 渠道：code, 名称, GMV预算占比, 平台佣金及支付手续费率
CHANNELS = [
    ("CH-TM", "天猫旗舰店", D("0.30"), D("0.055")),
    ("CH-JD", "京东自营旗舰店", D("0.22"), D("0.060")),
    ("CH-DY", "抖音直播与货架", D("0.26"), D("0.085")),
    ("CH-MP", "微信小程序", D("0.14"), D("0.030")),
    ("CH-RED", "小红书种草店", D("0.08"), D("0.065")),
]
CH_BY_CODE = {c[0]: c for c in CHANNELS}
CH_CODES = [c[0] for c in CHANNELS]
assert abs(sum(c[2] for c in CHANNELS) - Decimal("1")) < Decimal("0.000001")
CH_GMV = {c[0]: q2(GMV_TARGET * c[2]) for c in CHANNELS}
assert q2(sum(CH_GMV.values())) == GMV_TARGET

# 品类：code, 名称, 基准占比, 基准商品毛利率
CATEGORIES = [
    ("CAT-FDA", "奶粉", D("0.26"), D("0.34")),
    ("CAT-DIA", "纸尿裤", D("0.22"), D("0.36")),
    ("CAT-WET", "湿巾", D("0.14"), D("0.44")),
    ("CAT-CAR", "洗护", D("0.16"), D("0.47")),
    ("CAT-FOD", "辅食", D("0.12"), D("0.39")),
    ("CAT-FED", "喂养器具", D("0.10"), D("0.46")),
]
CAT_BY_CODE = {c[0]: c for c in CATEGORIES}
CAT_CODES = [c[0] for c in CATEGORIES]
assert abs(sum(c[2] for c in CATEGORIES) - Decimal("1")) < Decimal("0.000001")

# 运营费用率（占收入GMV比重）：code, 名称, 2027费率, 2026实际费率, 责任部门
OPEX = [
    ("EXP-MKT", "营销推广费", D("0.110"), D("0.1212"), "营销中心"),
    ("EXP-SCM", "供应链履约与仓储费", D("0.080"), D("0.0787"), "供应链部"),
    ("EXP-CSV", "客服售后服务费", D("0.020"), D("0.0203"), "客服部"),
    ("EXP-PRD", "商品企划与质检费", D("0.015"), D("0.0151"), "商品中心"),
    ("EXP-ADM", "管理及行政费用", D("0.030"), D("0.0314"), "财务部"),
]
OPEX_RATE27 = sum(o[2] for o in OPEX)
OPEX_RATE26 = sum(o[3] for o in OPEX)

# 部门：code, 名称, 预算包责任域, 提交人职务
DEPTS = [
    ("FIN", "财务部", "P&L汇总、现金流、差异桥、合规自查", "财务经理"),
    ("CHN", "渠道运营部", "分渠道收入预算、平台费率", "渠道运营总监"),
    ("PRD", "商品中心", "分品类预算、商品毛利率、采购成本", "商品企划总监"),
    ("SCM", "供应链部", "供应链履约仓储费、库存周转", "供应链经理"),
    ("MKT", "营销中心", "营销推广费、投放效率", "营销经理"),
    ("CSV", "客服部", "客服售后费、退款率风险", "客服运营经理"),
]
DEPT_BY_CODE = {d[0]: d for d in DEPTS}
DEPT_CODES = [d[0] for d in DEPTS]

# ============================================================
# 三、分渠道×分品类预算矩阵（30格，行合计=渠道目标，列合计=品类预算）
# ============================================================
def gen_matrix():
    """每渠道内品类权重=基准占比×渠道扰动，最大余数法保证行合计=渠道GMV目标。"""
    cells = {}
    for ci, ch in enumerate(CHANNELS):
        rng = random.Random(770903 + ci * 977)
        weights = []
        for cat in CATEGORIES:
            jitter = Decimal(str(round(rng.uniform(0.90, 1.10), 4)))
            weights.append(cat[2] * jitter)
        wsum = sum(weights)
        target_cents = int(CH_GMV[ch[0]] * 100)
        raw = [CH_GMV[ch[0]] * w / wsum for w in weights]
        floors = [int(x * 100) for x in raw]
        rem = target_cents - sum(floors)
        order = sorted(range(len(CATEGORIES)),
                       key=lambda i: raw[i] * 100 - floors[i], reverse=True)
        for i in order[:rem]:
            floors[i] += 1
        for ki in range(len(CATEGORIES)):
            gmv = Decimal(floors[ki]) / Decimal(100)
            m_jitter = Decimal(str(round(rng.uniform(-0.008, 0.008), 4)))
            margin = q4(CATEGORIES[ki][3] + m_jitter)
            assert Decimal("0.20") <= margin <= Decimal("0.60")
            cells[(ch[0], CATEGORIES[ki][0])] = {"gmv": gmv, "margin": margin}
    return cells


MATRIX = gen_matrix()
for ch in CHANNELS:
    row_sum = q2(sum(MATRIX[(ch[0], c[0])]["gmv"] for c in CATEGORIES))
    assert row_sum == CH_GMV[ch[0]], (ch[0], row_sum)
CELL_GP = {(k): q2(v["gmv"] * v["margin"]) for k, v in MATRIX.items()}
CH_GP = {ch[0]: q2(sum(CELL_GP[(ch[0], c[0])] for c in CATEGORIES)) for ch in CHANNELS}
CAT_GMV = {c[0]: q2(sum(MATRIX[(ch[0], c[0])]["gmv"] for ch in CHANNELS)) for c in CATEGORIES}
CAT_GP = {c[0]: q2(sum(CELL_GP[(ch[0], c[0])] for ch in CHANNELS)) for c in CATEGORIES}
TOTAL_GMV = q2(sum(CH_GMV.values()))
TOTAL_GP = q2(sum(CELL_GP.values()))
assert TOTAL_GMV == GMV_TARGET
assert q2(sum(CH_GP.values())) == TOTAL_GP
assert q2(sum(CAT_GMV.values())) == TOTAL_GMV
assert q2(sum(CAT_GP.values())) == TOTAL_GP

# ============================================================
# 四、P&L 与现金流（全部实算）
# ============================================================
PLATFORM_FEE_CH = {ch[0]: q2(CH_GMV[ch[0]] * ch[3]) for ch in CHANNELS}
PLATFORM_FEE = q2(sum(PLATFORM_FEE_CH.values()))
OPEX_AMT = {o[0]: q2(GMV_TARGET * o[2]) for o in OPEX}
OPEX_TOTAL = q2(sum(OPEX_AMT.values()))
GROSS_MARGIN = q2(TOTAL_GP - PLATFORM_FEE)          # 营业毛利=商品毛利-平台费
OPERATING_PROFIT = q2(GROSS_MARGIN - OPEX_TOTAL)   # 经营利润
PROFIT_RATE = q6(OPERATING_PROFIT / TOTAL_GMV)
COGS = q2(TOTAL_GMV - TOTAL_GP)                     # 商品采购成本=收入-商品毛利

DA = Decimal("7200000.00")        # 折旧摊销
NWC_INC = Decimal("12000000.00")  # 营运资金净增加
CAPEX = Decimal("9500000.00")     # 资本开支
CASH_OPEN = Decimal("42000000.00")
CASH_FLOOR = Decimal("20000000.00")
OCF = q2(OPERATING_PROFIT + DA - NWC_INC)
FCF = q2(OCF - CAPEX)
CASH_CLOSE = q2(CASH_OPEN + FCF)
CASH_OK = CASH_CLOSE >= CASH_FLOOR

# 2026 实际数（费率口径实算）
GP_26 = q2(GMV_2026 * D("0.372"))
PF_26 = q2(GMV_2026 * D("0.0632"))
OPEX_26 = {o[0]: q2(GMV_2026 * o[3]) for o in OPEX}
OPEX_26_TOTAL = q2(sum(OPEX_26.values()))
PROFIT_26 = q2(GP_26 - PF_26 - OPEX_26_TOTAL)
PROFIT_26_RATE = q6(PROFIT_26 / GMV_2026)

# ============================================================
# 五、预算差异桥（收入桥驱动=申报估计；利润桥=损益行变动分解，精确闭合）
# ============================================================
REV_BRIDGE_STEPS = [
    ("新品与上新节奏贡献", D("12600000.00")),
    ("渠道结构变化（抖音/小程序放量）", D("9800000.00")),
    ("产品结构与价格带上移", D("8200000.00")),
    ("复购与会员私域增长", D("7400000.00")),
    ("平台流量成本与竞争加剧", D("-1600000.00")),
]
REV_DELTA = q2(GMV_TARGET - GMV_2026)
REV_BRIDGE_SUM = q2(sum(s[1] for s in REV_BRIDGE_STEPS))
assert REV_BRIDGE_SUM == REV_DELTA, (REV_BRIDGE_SUM, REV_DELTA)
REV_BRIDGE_RESID = q2(REV_DELTA - REV_BRIDGE_SUM)   # 0.00

# 利润桥：各损益行 2027-2026 变动，符号化贡献后合计=利润差（构造上精确）
PL_2027 = {
    "GP": TOTAL_GP, "PF": PLATFORM_FEE, "OPEX": OPEX_TOTAL,
}
PL_2026 = {
    "GP": GP_26, "PF": PF_26, "OPEX": OPEX_26_TOTAL,
}
PROFIT_BRIDGE = [
    ("商品毛利额变动", q2(PL_2027["GP"] - PL_2026["GP"])),
    ("平台佣金及支付手续费变动", q2(-(PL_2027["PF"] - PL_2026["PF"]))),
    ("营销推广费变动", q2(-(OPEX_AMT["EXP-MKT"] - OPEX_26["EXP-MKT"]))),
    ("供应链履约与仓储费变动", q2(-(OPEX_AMT["EXP-SCM"] - OPEX_26["EXP-SCM"]))),
    ("客服售后服务费变动", q2(-(OPEX_AMT["EXP-CSV"] - OPEX_26["EXP-CSV"]))),
    ("商品企划与质检费变动", q2(-(OPEX_AMT["EXP-PRD"] - OPEX_26["EXP-PRD"]))),
    ("管理及行政费用变动", q2(-(OPEX_AMT["EXP-ADM"] - OPEX_26["EXP-ADM"]))),
]
PROFIT_BRIDGE_SUM = q2(sum(s[1] for s in PROFIT_BRIDGE))
PROFIT_DELTA = q2(OPERATING_PROFIT - PROFIT_26)
assert PROFIT_BRIDGE_SUM == PROFIT_DELTA, (PROFIT_BRIDGE_SUM, PROFIT_DELTA)

# ============================================================
# 六、敏感性分析（8 情景，利润变动实算）
def scen_profit_delta(kind, param):
    """情景利润变动额。kind: gmv_up/gmv_dn/margin_up/margin_dn/opex_up/platform_up/tariff/combo"""
    if kind == "gmv_up":
        return q2(OPERATING_PROFIT * D("0.05"))
    if kind == "gmv_dn":
        return q2(OPERATING_PROFIT * D("-0.05"))
    if kind == "margin_up":
        return q2(GMV_TARGET * D("0.01"))
    if kind == "margin_dn":
        return q2(GMV_TARGET * D("-0.01"))
    if kind == "opex_up":
        return q2(GMV_TARGET * D("-0.01"))
    if kind == "platform_up":
        return q2(GMV_TARGET * D("-0.005"))
    if kind == "tariff":
        return q2(GMV_TARGET * D("-0.02"))
    if kind == "combo":
        new_p = q2(OPERATING_PROFIT * D("0.95")) + q2(GMV_TARGET * D("-0.01"))
        return q2(new_p - OPERATING_PROFIT)
    raise ValueError(kind)


SENS = [
    ("S01", "收入整体上浮5%", "GMV±5%（各渠道同向）", "gmv_up", D("0.05")),
    ("S02", "收入整体下浮5%", "GMV±5%（各渠道同向）", "gmv_dn", D("-0.05")),
    ("S03", "商品毛利率+1.0个百分点", "全品类毛利率同步+1pp", "margin_up", D("0.01")),
    ("S04", "商品毛利率-1.0个百分点", "原料成本上行情景", "margin_dn", D("-0.01")),
    ("S05", "费用率合计+1.0个百分点", "营销/供应链费用率同步上行", "opex_up", D("0.01")),
    ("S06", "平台费率+0.5个百分点", "平台佣金率上调情景", "platform_up", D("0.005")),
    ("S07", "关税上调致商品毛利率-2.0pp", "进口奶粉关税情景", "tariff", D("-0.02")),
    ("S08", "组合情景：收入-5%且毛利率-1pp", "需求走弱+成本上行", "combo", D("-0.05")),
]
SENS_DELTA = {s[0]: scen_profit_delta(s[3], s[4]) for s in SENS}
SENS_PROFIT = {s[0]: q2(OPERATING_PROFIT + SENS_DELTA[s[0]]) for s in SENS}

# ============================================================
# 七、部门预算包提交清单（6部门×12必交项=72行；含缺失与版本异常）
# ============================================================
REQ_ITEMS = [
    ("R01", "预算包封面与版本声明"),
    ("R02", "收入预算明细表"),
    ("R03", "毛利预算明细表"),
    ("R04", "费用预算明细表"),
    ("R05", "利润目标说明"),
    ("R06", "现金流目标说明"),
    ("R07", "分渠道预算明细"),
    ("R08", "分品类预算明细"),
    ("R09", "关键假设说明"),
    ("R10", "敏感性分析"),
    ("R11", "风险预案"),
    ("R12", "会签意见页"),
]
# 设计缺口：客服部缺 R11 风险预案；营销中心缺 R10 敏感性分析；供应链部全项误用 V1.1
MISSING_ITEMS = {("CSV", "R11"), ("MKT", "R10")}
VERSION_ANOMALY_DEPT = "SCM"     # 供应链部 12 项均为 V1.1
DEPT_SUBMIT_TIME = {
    "FIN": "2027-01-06 09:12", "CHN": "2027-01-06 14:40",
    "PRD": "2027-01-07 10:05", "SCM": "2027-01-07 16:22",
    "MKT": "2027-01-08 09:48", "CSV": "2027-01-08 17:30",
}
SUBMISSIONS = []   # dict rows
for d in DEPTS:
    code = d[0]
    for item in REQ_ITEMS:
        iid, iname = item
        if (code, iid) in MISSING_ITEMS:
            SUBMISSIONS.append(dict(dept=code, dept_name=d[1], iid=iid, iname=iname,
                                     status="缺失", version="—", submitter="—",
                                     title="—", time="—", note="未提交，列入缺失项"))
        elif code == VERSION_ANOMALY_DEPT:
            SUBMISSIONS.append(dict(dept=code, dept_name=d[1], iid=iid, iname=iname,
                                     status="版本不符", version=VERSION_PREV,
                                     submitter=f"{d[1]}预算负责人", title=d[3],
                                     time=DEPT_SUBMIT_TIME[code],
                                     note="误用V1.1版本提交，需按V2.0重报"))
        else:
            SUBMISSIONS.append(dict(dept=code, dept_name=d[1], iid=iid, iname=iname,
                                     status="已提交", version=VERSION_SUBMIT,
                                     submitter=f"{d[1]}预算负责人", title=d[3],
                                     time=DEPT_SUBMIT_TIME[code], note=""))
N_SUBMIT = len(SUBMISSIONS)
assert N_SUBMIT == len(DEPTS) * len(REQ_ITEMS) == 72
N_MISSING = sum(1 for s in SUBMISSIONS if s["status"] == "缺失")
N_VERSION_BAD = sum(1 for s in SUBMISSIONS if s["status"] == "版本不符")
N_OK = sum(1 for s in SUBMISSIONS if s["status"] == "已提交")
assert (N_MISSING, N_VERSION_BAD, N_OK) == (2, 12, 58)

# 部门会签意见（6行）
SIGNOFFS = [
    ("FIN", "财务部", "财务经理", "2027-01-08", "同意",
     "P&L与现金流口径已复核，收入-毛利-费用-利润勾稽一致，差异桥闭合。"),
    ("CHN", "渠道运营部", "渠道运营总监", "2027-01-08", "同意",
     "五渠道收入预算与平台费率测算无误，抖音/小程序放量假设已在差异桥体现。"),
    ("PRD", "商品中心", "商品企划总监", "2027-01-07", "同意",
     "六品类毛利率与采购成本预算确认，奶粉毛利率承压已在关键假设中说明。"),
    ("SCM", "供应链部", "供应链经理", "2027-01-07", "同意",
     "履约仓储费率与库存周转目标确认；注：本次提交版本为V1.1，待按V2.0口径重报对齐。"),
    ("MKT", "营销中心", "营销经理", "2027-01-08", "有条件同意",
     "条件：补交敏感性分析附件并完成复核后转为同意；营销费率11%与投放计划匹配。"),
    ("CSV", "客服部", "客服运营经理", "2027-01-08", "同意",
     "客服费率与售后成本口径确认；风险预案附件由客服运营组跟进补交。"),
]
N_SIGNOFF_AGREE = sum(1 for s in SIGNOFFS if s[4] == "同意")
N_SIGNOFF_COND = sum(1 for s in SIGNOFFS if s[4] == "有条件同意")
assert (N_SIGNOFF_AGREE, N_SIGNOFF_COND) == (5, 1)

# ============================================================
# 八、合规检查（10项）与审批路由
# ============================================================
# 路由规则：L1部门会签(前置已完成)→L2财务总监复核(收入≥1亿)→L3总经理审批(收入≥2亿或利润≥3000万)
#          →L4董事会备案(收入≥8亿或利润≥8000万或口径重大变更)
ROUTE_RULES = [
    ("L1", "部门会签", "6部门预算包负责人会签确认（前置节点，提交窗口内完成）"),
    ("L2", "财务总监复核", "预算收入总额≥1亿元 或 经营利润目标≥1000万元"),
    ("L3", "总经理审批", "预算收入总额≥2亿元 或 经营利润目标≥3000万元"),
    ("L4", "董事会备案", "预算收入总额≥8亿元 或 经营利润目标≥8000万元 或 预算口径重大变更"),
]
ROUTE_L2 = TOTAL_GMV >= Decimal("100000000") or OPERATING_PROFIT >= Decimal("10000000")
ROUTE_L3 = TOTAL_GMV >= Decimal("200000000") or OPERATING_PROFIT >= Decimal("30000000")
ROUTE_L4 = TOTAL_GMV >= Decimal("800000000") or OPERATING_PROFIT >= Decimal("80000000")
ROUTE_LEVEL = 4 if ROUTE_L4 else (3 if ROUTE_L3 else (2 if ROUTE_L2 else 1))
ROUTE_NAME = {1: "L1 部门会签", 2: "L2 财务总监复核", 3: "L3 总经理审批", 4: "L4 董事会备案"}[ROUTE_LEVEL]
assert ROUTE_LEVEL == 3 and ROUTE_NAME == "L3 总经理审批"

# 合规检查项定义（判定在交付物中以公式实现）
COMPLIANCE = [
    ("C01", "预算版本一致性", "全部已提交项版本=V2.0；版本不符项=0", "版本不符=12项（供应链部V1.1）"),
    ("C02", "附件完整性", "72项应交全部有效提交；缺失项=0", "缺失=2项（客服R11、营销R10）"),
    ("C03", "收入勾稽", "分渠道合计=分品类合计=收入目标，差=0.00", "三层口径一致"),
    ("C04", "P&L勾稽", "经营利润=营业毛利-费用合计，差=0.00", "逐级勾稽一致"),
    ("C05", "现金流安全线", "期末现金≥安全线2000万", f"期末现金{CASH_CLOSE:,.2f}元"),
    ("C06", "差异桥闭合", "收入桥/利润桥合计与目标差=0.00", "两桥均闭合"),
    ("C07", "会签完整性", "6部门全部会签且无条件会签", "营销中心为有条件同意"),
    ("C08", "审批路由匹配", "路由级别与预算金额档匹配", f"本次路由={ROUTE_NAME}"),
    ("C09", "留痕时间戳", "版本、提交、核对、审批节点时间戳齐全", "13条留痕记录"),
    ("C10", "提交权限", "提交人均为部门负责人及以上职务", "6部门提交人职务合规"),
]
# 判定结果（实算）：C01/C02 FAIL，C07 WARN，其余 PASS
CHECK_VERDICTS = {}
CHECK_VERDICTS["C01"] = "FAIL"
CHECK_VERDICTS["C02"] = "FAIL"
CHECK_VERDICTS["C07"] = "WARN"
for cid, _, _, _ in COMPLIANCE:
    CHECK_VERDICTS.setdefault(cid, "PASS")
N_PASS = sum(1 for v in CHECK_VERDICTS.values() if v == "PASS")
N_WARN = sum(1 for v in CHECK_VERDICTS.values() if v == "WARN")
N_FAIL = sum(1 for v in CHECK_VERDICTS.values() if v == "FAIL")
assert (N_PASS, N_WARN, N_FAIL) == (7, 1, 2)
SUBMIT_VERDICT = "暂缓提交，待补正后流转"

print("computed: GMV", TOTAL_GMV, "| GP", TOTAL_GP, "| PF", PLATFORM_FEE,
      "| GM", GROSS_MARGIN, "| OP", OPERATING_PROFIT, "| rate", PROFIT_RATE)
print("cash close:", CASH_CLOSE, "| OCF", OCF, "| FCF", FCF)
print("bridge rev:", REV_BRIDGE_SUM, "profit:", PROFIT_BRIDGE_SUM, "delta:", PROFIT_DELTA)
print("submit:", N_OK, N_VERSION_BAD, N_MISSING, "| route:", ROUTE_LEVEL, ROUTE_NAME)

# ============================================================
# 九、附件01 预算编制任务与版本总账
# ============================================================
ATT1 = "附件01_预算编制任务与版本总账.xlsx"
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "版本注册表"
ver_rows = [
    [VERSION_DRAFT, "2026-11-15 10:00", "初稿发布", "财务共享中心组织6部门首轮预算填报"],
    [VERSION_PREV, "2026-12-10 14:30", "修订版发布", "按管理层评审意见修订收入与费用口径"],
    [VERSION_SUBMIT, "2027-01-04 18:00", "终审冻结", "本次审批提交版本，全量口径锁定"],
]
write_table(ws, 1, ["预算版本", "发布时间", "版本状态", "版本说明"], ver_rows,
            fmts={2: "yyyy-mm-dd hh:mm"}, widths=[18, 20, 12, 60],
            title=f"{ENTITY} · 附件01 2027年度经营预算版本注册表",
            notes=["口径：本次审批提交版本为FY2027-BUD-V2.0；部门预算包必须逐项声明一致版本，"
                   "误用历史版本按「版本不符」计入提交核对异常。"])
ws2 = wb.create_sheet("任务总账")
task_rows = [
    ["预算年度", f"{BUDGET_YEAR}-01-01 至 {BUDGET_YEAR}-12-31", "预算范围", "全公司经营预算（GMV收入口径）"],
    ["提交版本", VERSION_SUBMIT, "预算收入目标", f"{GMV_TARGET:,.2f} 元"],
    ["提交窗口", "2027-01-05 09:00 至 2027-01-08 18:00", "部门范围", "财务/渠道运营/商品/供应链/营销/客服6部门"],
    ["审批节点", "2027-01-12 管理层审批会", "明细粒度", "5渠道×6品类=30格预算矩阵"],
    ["必交项口径", "每部门12项必交项，合计72项", "审批路由", "按附件05规则判定L1-L4层级"],
    ["核对维度", "预算勾稽/版本一致性/附件完整性/权限与审批路由", "留痕要求", "版本、提交、核对、审批全节点时间戳"],
]
write_table(ws2, 1, ["项目", "内容", "项目", "内容"], task_rows,
            widths=[14, 52, 14, 46],
            title=f"{ENTITY} · 附件01 2027年度经营预算编制任务总账",
            notes=["口径：本附件只提供任务边界与版本口径；部门提交明细见附件02，预算数据见附件03，"
                   "假设与敏感性参数见附件04，差异桥/风险预案/审批规范见附件05。"])
ws3 = wb.create_sheet("必交项定义")
req_rows = [[i, n, "部门预算包必交项", "缺失即计入附件完整性异常"] for i, n in REQ_ITEMS]
write_table(ws3, 1, ["必交项编号", "必交项名称", "归属", "缺失口径"], req_rows,
            widths=[12, 26, 18, 30],
            title=f"{ENTITY} · 附件01 部门预算包12项必交清单定义",
            notes=["口径：R10敏感性分析与R11风险预案为独立必交项；会签意见页（R12）由部门负责人签署。"])
wb.save(os.path.join(ATT, ATT1))
print("att01 done")

# ============================================================
# 十、附件02 部门预算包提交清单（72行提交明细+6行会签）
# ============================================================
ATT2 = "附件02_部门预算包提交清单.xlsx"
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "提交明细"
sub_rows = [[i + 1, s["dept"], s["dept_name"], s["iid"], s["iname"], s["status"],
             s["version"], s["submitter"], s["title"], s["time"], s["note"]]
            for i, s in enumerate(SUBMISSIONS)]
write_table(ws, 1, ["序号", "部门编码", "部门名称", "必交项编号", "必交项名称", "提交状态",
                    "声明版本", "提交人", "提交人职务", "提交时间", "备注"], sub_rows,
            fmts={10: "yyyy-mm-dd hh:mm"}, widths=[6, 10, 12, 10, 20, 10, 16, 18, 12, 18, 30],
            title=f"{ENTITY} · 附件02 6部门×12必交项预算包提交明细（{N_SUBMIT}行）",
            notes=["口径：提交状态∈{已提交,缺失,版本不符}；缺失项无提交人/时间；"
                   "版本不符指声明版本≠FY2027-BUD-V2.0。提交时间为部门系统回执时间。"])
ws2 = wb.create_sheet("部门会签")
so_rows = [[i + 1, s[1], s[2], s[3], s[4], f"{s[1]}预算负责人", s[5]]
           for i, s in enumerate(SIGNOFFS)]
write_table(ws2, 1, ["序号", "部门名称", "会签人职务", "会签日期", "会签结论", "会签人", "会签意见"],
            so_rows,
            fmts={4: DATE_FMT}, widths=[6, 12, 14, 12, 12, 18, 70],
            title=f"{ENTITY} · 附件02 部门会签意见（6部门）",
            notes=["口径：会签结论∈{同意,有条件同意,不同意}；有条件同意须在意见中写明生效条件。"])
ws3 = wb.create_sheet("提交规则")
rule_rows = [
    ["已提交", "必交项按V2.0版本提交且回执时间在窗口内"],
    ["缺失", "窗口截止时该必交项无有效提交记录"],
    ["版本不符", "已提交但声明版本≠V2.0（含V1.0/V1.1历史版本）"],
    ["提交窗口", "2027-01-05 09:00至2027-01-08 18:00，逾期提交按缺失计"],
    ["权限要求", "提交人须为部门负责人及以上职务（经理/总监级）"],
    ["会签口径", "会签在预算包提交后由部门负责人确认，意见含生效条件"],
]
write_table(ws3, 1, ["规则项", "口径说明"], rule_rows, widths=[14, 100],
            title=f"{ENTITY} · 附件02 提交状态与会签口径规则")
wb.save(os.path.join(ATT, ATT2))
print("att02 done")

# ============================================================
# 十一、附件03 分渠道分品类预算与损益参数
# ============================================================
ATT3 = "附件03_分渠道分品类预算与损益参数.xlsx"
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "分渠道预算"
ch_rows = [[c[0], c[1], f"{c[2] * 100:.2f}%", CH_GMV[c[0]], c[3],
            f"{c[3] * 100:.2f}%"] for c in CHANNELS]
ch_rows.append(["合计", "—", "100.00%", GMV_TARGET, "加权", ""])
write_table(ws, 1, ["渠道编码", "渠道名称", "预算占比", "GMV预算目标元", "平台费率", "平台费率说明"],
            ch_rows, fmts={4: NUM2_FMT}, widths=[10, 18, 10, 18, 10, 16], bold_last=True,
            title=f"{ENTITY} · 附件03 分渠道2027年度GMV预算（{len(CHANNELS)}渠道）",
            notes=["口径：渠道GMV目标为部门申报口径；渠道×品类明细见「预算矩阵」表，"
                   "行合计必须等于本表渠道目标。平台费率为合同费率，费用金额由审批测算。"])
ws2 = wb.create_sheet("分品类预算")
cat_rows = [[c[0], c[1], f"{c[2] * 100:.2f}%", f"{c[3] * 100:.2f}%"] for c in CATEGORIES]
write_table(ws2, 1, ["品类编码", "品类名称", "基准占比", "基准商品毛利率"], cat_rows,
            widths=[10, 12, 10, 14],
            title=f"{ENTITY} · 附件03 分品类基准参数（{len(CATEGORIES)}品类）",
            notes=["口径：基准占比为全公司口径参考权重；各渠道内品类结构以「预算矩阵」为准；"
                   "基准商品毛利率=(GMV-采购成本)/GMV，不含平台佣金与期间费用。"])
ws3 = wb.create_sheet("预算矩阵")
mx_rows = []
for ch in CHANNELS:
    for cat in CATEGORIES:
        cell = MATRIX[(ch[0], cat[0])]
        mx_rows.append([ch[0], ch[1], cat[0], cat[1], cell["gmv"], cell["margin"],
                        f"{cell['margin'] * 100:.4f}%"])
write_table(ws3, 1, ["渠道编码", "渠道名称", "品类编码", "品类名称", "GMV预算元",
                     "商品毛利率", "毛利率说明"], mx_rows,
            fmts={5: NUM2_FMT}, widths=[10, 16, 10, 10, 16, 12, 14],
            title=f"{ENTITY} · 附件03 分渠道×分品类预算矩阵（{len(mx_rows)}格）",
            notes=["口径：矩阵GMV行为渠道目标分摊、列合计为分品类预算；"
                   "商品毛利率为(GMV-采购成本)/GMV口径；毛利额与汇总由审批测算得出。"])
ws4 = wb.create_sheet("损益参数")
pl_rows = [
    ["平台佣金及支付手续费", "按渠道合同费率×渠道GMV，分渠道计提后汇总"],
    ["商品采购成本", "=渠道品类GMV-商品毛利额（矩阵毛利率口径）"],
    ["营业毛利", "商品毛利额-平台佣金及支付手续费"],
    ["经营利润", "营业毛利-五项运营费用合计"],
    ["折旧摊销", "7200000.00 元（固定参数，见附件04）"],
    ["营运资金净增加", "12000000.00 元（应收+存货-应付变动，见附件04）"],
    ["资本开支", "9500000.00 元（仓储与系统投入，见附件04）"],
    ["期初现金余额", "42000000.00 元；最低现金安全线 20000000.00 元"],
]
write_table(ws4, 1, ["损益项目", "口径说明"], pl_rows, widths=[22, 90],
            title=f"{ENTITY} · 附件03 损益与现金流参数口径",
            notes=["口径：本表只给出口径与参数位置；具体金额由审批包按矩阵与费率实算。"])
ws5 = wb.create_sheet("2026实际基数")
act_rows = [
    ["2026年实际GMV", GMV_2026, "元", "全年实际收入口径"],
    ["2026年商品毛利额", GP_26, "元", "实际毛利=(实际GMV-实际采购成本)"],
    ["2026年平台佣金及支付手续费", PF_26, "元", "实际发生额"],
    ["2026年营销推广费", OPEX_26["EXP-MKT"], "元", "实际发生额"],
    ["2026年供应链履约与仓储费", OPEX_26["EXP-SCM"], "元", "实际发生额"],
    ["2026年客服售后服务费", OPEX_26["EXP-CSV"], "元", "实际发生额"],
    ["2026年商品企划与质检费", OPEX_26["EXP-PRD"], "元", "实际发生额"],
    ["2026年管理及行政费用", OPEX_26["EXP-ADM"], "元", "实际发生额"],
    ["2026年经营利润", PROFIT_26, "元", "实际经营利润"],
]
write_table(ws5, 1, ["项目", "2026年实际值", "单位", "口径说明"], act_rows,
            fmts={2: NUM2_FMT}, widths=[30, 18, 8, 40], bold_last=True,
            title=f"{ENTITY} · 附件03 2026年度实际损益基数（差异桥起点）",
            notes=["口径：2026年实际值为已经审定的历史基数，用于2027预算差异桥对照；"
                   "2027年对应预算值由审批包实算。"])
wb.save(os.path.join(ATT, ATT3))
print("att03 done")

# ============================================================
# 十二、附件04 关键假设与敏感性参数
# ============================================================
ATT4 = "附件04_关键假设与敏感性参数.xlsx"
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "关键假设"
asm_rows = [
    ["A01", "收入增长", "2027年GMV预算288,000,000元，较2026实际251,600,000元增长14.46%", "财务部", "高"],
    ["A02", "渠道结构", "抖音与小程序渠道占比继续提升，天猫占比小幅回落", "渠道运营部", "高"],
    ["A03", "品类结构", "奶粉/纸尿裤基本盘稳定，辅食与喂养器具增速高于均值", "商品中心", "中"],
    ["A04", "毛利率", "全品类商品毛利率较2026年提升约2.5个百分点，奶粉因原料成本承压", "商品中心", "高"],
    ["A05", "平台费率", "五渠道平台佣金及支付手续费率按现行合同执行，不含新平台谈判结果", "渠道运营部", "高"],
    ["A06", "营销费率", "营销推广费按收入11.0%预算，投放效率按2026年Q4水平外推", "营销中心", "高"],
    ["A07", "供应链费率", "供应链履约与仓储费按收入8.0%预算，含逆向物流", "供应链部", "中"],
    ["A08", "客服费率", "客服售后服务费按收入2.0%预算，退款率按2026年均值", "客服部", "中"],
    ["A09", "商品企划费率", "商品企划与质检费按收入1.5%预算", "商品中心", "中"],
    ["A10", "管理费率", "管理及行政费用按收入3.0%预算", "财务部", "中"],
    ["A11", "折旧摊销", "2027年折旧摊销7,200,000元，仓储设备与系统投入对应", "财务部", "高"],
    ["A12", "营运资金", "应收+存货-应付净增加12,000,000元，周转天数与2026年持平", "财务部", "中"],
    ["A13", "资本开支", "2027年资本开支9,500,000元，主要投向华东仓扩容与会员系统", "供应链部", "中"],
    ["A14", "现金安全线", "期末现金余额不低于20,000,000元，期初现金42,000,000元", "财务部", "高"],
]
write_table(ws, 1, ["假设编号", "假设类别", "假设内容", "责任部门", "置信等级"], asm_rows,
            widths=[10, 12, 70, 12, 10],
            title=f"{ENTITY} · 附件04 2027年度预算关键假设（{len(asm_rows)}项）",
            notes=["口径：置信等级∈{高,中,低}；低置信假设须在敏感性分析中覆盖。"
                   "本表为部门申报假设，审批包按附件03参数复算验证。"])
ws2 = wb.create_sheet("敏感性情景")
sen_rows = [[s[0], s[1], s[2], s[3]] for s in SENS]
write_table(ws2, 1, ["情景编号", "情景名称", "参数变动口径", "情景说明"], sen_rows,
            widths=[10, 30, 30, 40],
            title=f"{ENTITY} · 附件04 敏感性分析情景定义（{len(SENS)}情景）",
            notes=["口径：情景利润变动由审批包按损益模型实算；"
                   "S08为组合情景（收入-5%且商品毛利率-1pp），其余为单因素情景。"])
ws3 = wb.create_sheet("现金流参数")
cf_rows = [
    ["折旧摊销D&A", DA, "元", "固定参数，计入经营现金流加回"],
    ["营运资金净增加", NWC_INC, "元", "应收+存货-应付的预算净变动"],
    ["资本开支CapEx", CAPEX, "元", "自由现金流扣减项"],
    ["期初现金余额", CASH_OPEN, "元", "2026年末审定现金"],
    ["最低现金安全线", CASH_FLOOR, "元", "期末现金不得低于该值"],
]
write_table(ws3, 1, ["参数", "数值", "单位", "口径说明"], cf_rows,
            fmts={2: NUM2_FMT}, widths=[20, 18, 8, 50],
            title=f"{ENTITY} · 附件04 现金流测算参数",
            notes=["口径：经营现金流=经营利润+折旧摊销-营运资金净增加；"
                   "自由现金流=经营现金流-资本开支；期末现金=期初现金+自由现金流。"])
wb.save(os.path.join(ATT, ATT4))
print("att04 done")

# ============================================================
# 十三、附件05 差异桥测算、风险预案与审批规范
# ============================================================
ATT5 = "附件05_差异桥测算与审批规范.xlsx"
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "收入差异桥"
rb_rows = [["起点", "2026年实际GMV", GMV_2026, "元", "差异桥基期"]]
for name, amt in REV_BRIDGE_STEPS:
    rb_rows.append(["驱动", name, amt, "元", "财务测算驱动因素"])
rb_rows.append(["终点", "2027年预算GMV", GMV_TARGET, "元", "差异桥目标"])
rb_rows.append(["差异", "2027-2026收入变动", REV_DELTA, "元", "终点-起点"])
write_table(ws, 1, ["桥段", "项目", "金额元", "单位", "说明"], rb_rows,
            fmts={3: NUM2_FMT}, widths=[8, 30, 18, 8, 24], bold_last=True,
            title=f"{ENTITY} · 附件05 2026→2027收入差异桥驱动测算",
            notes=["口径：五项驱动因素金额为财务部申报估计，合计应等于收入变动36,400,000元；"
                   "审批包复核闭合性，利润差异桥按损益行变动分解法核对。"])
ws2 = wb.create_sheet("利润差异桥口径")
pb_rows = [
    ["分解方法", "利润差异桥=2027年各损益行与2026年实际对应行的变动额按符号加总",
     "商品毛利额、平台费、五项运营费用逐行对照"],
    ["起点", "2026年经营利润（实际审定值，见附件03）", "历史基数"],
    ["终点", "2027年经营利润（预算目标值，由审批包实算）", "待测算"],
    ["闭合要求", "各行变动合计=经营利润变动额，差异=0.00元", "不闭合须回查口径"],
]
write_table(ws2, 1, ["项目", "内容", "数值/说明"], pb_rows, widths=[14, 70, 30],
            title=f"{ENTITY} · 附件05 利润差异桥分解口径",
            notes=["口径：利润=营业毛利-运营费用合计；营业毛利=商品毛利-平台费；"
                   "各行变动=2027预算值-2026实际值，符号按对利润贡献方向列示；"
                   "本附件不列示2027年测算结果，结果由审批包给出。"])
ws3 = wb.create_sheet("风险预案登记")
# 风险预案：5部门×2项（客服部风险预案未提交，不在册）
RISKS = [
    ("RSK-FIN-01", "财务部", "进口奶粉汇率波动推高采购成本", "人民币兑美元贬值超3%", "商品毛利率承压0.5-1.0pp", "启动远期结汇锁定60%采购敞口", "财务经理", "2027-01-03"),
    ("RSK-FIN-02", "财务部", "大促回款延迟引发现金缺口", "单月回款延迟超15天", "期末现金逼近安全线", "启用2000万银行授信额度并压降账期", "财务经理", "2027-01-03"),
    ("RSK-CHN-01", "渠道运营部", "平台佣金率上调", "任一平台费率上调超0.5pp", "对应渠道利润下滑", "费率联动条款谈判+流量结构向小程序倾斜", "渠道运营总监", "2027-01-04"),
    ("RSK-CHN-02", "渠道运营部", "大促流量成本超预期", "双11/618获客成本环比+20%", "营销ROI跌破1.8", "大促前锁定CPM合约价，设置止损线", "渠道运营总监", "2027-01-04"),
    ("RSK-PRD-01", "商品中心", "原料价格上涨挤压毛利", "乳粉原料周度价涨超5%", "奶粉毛利率降至32%以下", "Q2前完成奶源长协签订与配方降本", "商品企划总监", "2027-01-05"),
    ("RSK-PRD-02", "商品中心", "新品动销不及预期", "新品上市90天动销率<60%", "新品投入沉没、库存积压", "新品小批量测款+滞销90天折扣清仓", "商品企划总监", "2027-01-05"),
    ("RSK-SCM-01", "供应链部", "物流运费上涨", "干线+末端运费率升超8%", "履约成本超预算", "多仓分流+头程集采议价", "供应链经理", "2027-01-06"),
    ("RSK-SCM-02", "供应链部", "缺货/超卖损失GMV", "核心SKU缺货率>3%", "GMV损失与处罚", "安全库存周转目标45天，爆品双仓备货", "供应链经理", "2027-01-06"),
    ("RSK-MKT-01", "营销中心", "广告投放ROI下降", "付费渠道ROI环比-15%", "营销费效率下降", "预算向内容种草与私域倾斜，ROI<2暂停投放", "营销经理", "2027-01-07"),
    ("RSK-MKT-02", "营销中心", "私域增长不及预期", "小程序会员月增<8万", "私域GMV占比提升受阻", "企微社群+直播转化组合拳，月度复盘", "营销经理", "2027-01-07"),
]
risk_rows = [list(r) for r in RISKS]
write_table(ws3, 1, ["风险编号", "责任部门", "风险事项", "触发条件", "影响评估", "预案措施", "责任人", "登记日期"],
            risk_rows, fmts={8: DATE_FMT}, widths=[12, 10, 26, 24, 26, 40, 12, 12],
            title=f"{ENTITY} · 附件05 部门风险预案登记（{len(RISKS)}项）",
            notes=["口径：风险预案按部门预算包附件登记；客服部风险预案未提交，"
                   "本表不含客服部条目，缺失项以附件02提交清单为准。"])
ws4 = wb.create_sheet("审批路由规则")
route_rows = [[r[0], r[1], r[2]] for r in ROUTE_RULES]
write_table(ws4, 1, ["层级", "节点", "触发条件"], route_rows,
            widths=[8, 18, 70],
            title=f"{ENTITY} · 附件05 经营预算审批路由规则",
            notes=["口径：实际路由级别=满足条件的最高层级；L1部门会签为前置节点；"
                   "管理层审批会时间为2027-01-12，L4董事会备案触发条件含收入≥8亿/利润≥8000万/口径重大变更。"])
ws5 = wb.create_sheet("合规检查规范")
chk_rows = [[c[0], c[1], c[2], c[3]] for c in COMPLIANCE]
write_table(ws5, 1, ["检查编号", "检查项", "合格标准", "本次核对关注点"], chk_rows,
            widths=[10, 16, 50, 40],
            title=f"{ENTITY} · 附件05 预算审批合规检查规范（{len(COMPLIANCE)}项）",
            notes=["口径：判定结果∈{PASS,WARN,FAIL}；FAIL项须补正后重新提交；"
                   "WARN项须在审批摘要中说明并跟踪闭环。"])
wb.save(os.path.join(ATT, ATT5))
print("att05 done")

# ============================================================
# 十四、交付物：2027年度经营预算审批包（真实公式+缓存）
# ============================================================
FORMULA_CACHE.clear()
wb = openpyxl.Workbook()
ws_sum = wb.active
ws_sum.title = "审批包总览"
ws_mx = wb.create_sheet("渠道品类预算矩阵")
ws_pl = wb.create_sheet("损益预算表")
ws_br = wb.create_sheet("预算差异桥")
ws_sn = wb.create_sheet("敏感性分析")
ws_dp = wb.create_sheet("部门提交与会签核对")
ws_cp = wb.create_sheet("合规检查与审批路由")
ws_lg = wb.create_sheet("审批摘要与留痕")

MX = "'渠道品类预算矩阵'"
PL = "'损益预算表'"
BR = "'预算差异桥'"
SN = "'敏感性分析'"
DP = "'部门提交与会签核对'"
CP = "'合规检查与审批路由'"
SM = "'审批包总览'"
LG = "'审批摘要与留痕'"

# ---- Sheet 渠道品类预算矩阵 ----
ws = ws_mx
ws.cell(row=1, column=1,
        value=f"{ENTITY} · 2027年度分渠道×分品类预算矩阵（{len(CHANNELS)}渠道×{len(CATEGORIES)}品类）").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=7)
mx_head = ["渠道编码", "渠道名称", "品类编码", "品类名称", "GMV预算元", "商品毛利率", "毛利额元"]
for c, h in enumerate(mx_head, 1):
    put(ws, 3, c, h, bold=True, fill=HDR_FILL)
MX_FIRST, MX_LAST = 4, 4 + len(CHANNELS) * len(CATEGORIES) - 1   # 4..33
ri = MX_FIRST
for ch in CHANNELS:
    for cat in CATEGORIES:
        cell = MATRIX[(ch[0], cat[0])]
        vals = [ch[0], ch[1], cat[0], cat[1], cell["gmv"], cell["margin"],
                (f"=ROUND(E{ri}*F{ri},2)", CELL_GP[(ch[0], cat[0])])]
        fmts = {5: NUM2_FMT, 6: PCT6_FMT, 7: NUM2_FMT}
        for col, v in enumerate(vals, 1):
            put(ws, ri, col, v, fmt=fmts.get(col))
        ri += 1
# 分渠道汇总 R36头 R37-41数据 R42合计
ws.cell(row=35, column=1, value="分渠道汇总").font = Font(bold=True, size=11)
ch_sum_head = ["渠道编码", "渠道名称", "GMV预算合计元", "毛利额合计元", "综合毛利率",
               "平台费率", "平台佣金及支付手续费元"]
for c, h in enumerate(ch_sum_head, 1):
    put(ws, 36, c, h, bold=True, fill=HDR_FILL)
CH_SUM_FIRST, CH_SUM_LAST = 37, 41
for i, ch in enumerate(CHANNELS):
    r = CH_SUM_FIRST + i
    a = {"count": 0}
    ch_gmv = CH_GMV[ch[0]]
    ch_gp = CH_GP[ch[0]]
    ch_margin = pct6_ratio(ch_gp, ch_gmv)
    ch_fee = PLATFORM_FEE_CH[ch[0]]
    vals = [
        ch[0], ch[1],
        (f"=SUMIFS($E${MX_FIRST}:$E${MX_LAST},$A${MX_FIRST}:$A${MX_LAST},A{r})", ch_gmv),
        (f"=SUMIFS($G${MX_FIRST}:$G${MX_LAST},$A${MX_FIRST}:$A${MX_LAST},A{r})", ch_gp),
        (f"=IF(C{r}>0,ROUND(D{r}/C{r},6),0)", ch_margin),
        ch[3],
        (f"=ROUND(C{r}*F{r},2)", ch_fee),
    ]
    fmts = {3: NUM2_FMT, 4: NUM2_FMT, 5: PCT6_FMT, 6: PCT6_FMT, 7: NUM2_FMT}
    for col, v in enumerate(vals, 1):
        put(ws, r, col, v, fmt=fmts.get(col))
CH_TOT_ROW = 42
ch_tot_vals = [
    "合计", "—",
    (f"=SUM(C{CH_SUM_FIRST}:C{CH_SUM_LAST})", TOTAL_GMV),
    (f"=SUM(D{CH_SUM_FIRST}:D{CH_SUM_LAST})", TOTAL_GP),
    (f"=IF(C{CH_TOT_ROW}>0,ROUND(D{CH_TOT_ROW}/C{CH_TOT_ROW},6),0)", pct6_ratio(TOTAL_GP, TOTAL_GMV)),
    "—",
    (f"=SUM(G{CH_SUM_FIRST}:G{CH_SUM_LAST})", PLATFORM_FEE),
]
for col, v in enumerate(ch_tot_vals, 1):
    put(ws, CH_TOT_ROW, col, v, fmt={3: NUM2_FMT, 4: NUM2_FMT, 5: PCT6_FMT, 7: NUM2_FMT}.get(col), bold=True)
# 分品类汇总 R45头 R46-51数据 R52合计
ws.cell(row=44, column=1, value="分品类汇总").font = Font(bold=True, size=11)
cat_sum_head = ["品类编码", "品类名称", "GMV预算合计元", "毛利额合计元", "综合毛利率"]
for c, h in enumerate(cat_sum_head, 1):
    put(ws, 45, c, h, bold=True, fill=HDR_FILL)
CAT_SUM_FIRST, CAT_SUM_LAST = 46, 51
for i, cat in enumerate(CATEGORIES):
    r = CAT_SUM_FIRST + i
    cat_gmv = CAT_GMV[cat[0]]
    cat_gp = CAT_GP[cat[0]]
    cat_margin = pct6_ratio(cat_gp, cat_gmv)
    vals = [
        cat[0], cat[1],
        (f"=SUMIFS($E${MX_FIRST}:$E${MX_LAST},$C${MX_FIRST}:$C${MX_LAST},A{r})", cat_gmv),
        (f"=SUMIFS($G${MX_FIRST}:$G${MX_LAST},$C${MX_FIRST}:$C${MX_LAST},A{r})", cat_gp),
        (f"=IF(C{r}>0,ROUND(D{r}/C{r},6),0)", cat_margin),
    ]
    fmts = {3: NUM2_FMT, 4: NUM2_FMT, 5: PCT6_FMT}
    for col, v in enumerate(vals, 1):
        put(ws, r, col, v, fmt=fmts.get(col))
CAT_TOT_ROW = 52
cat_tot_vals = [
    "合计", "—",
    (f"=SUM(C{CAT_SUM_FIRST}:C{CAT_SUM_LAST})", TOTAL_GMV),
    (f"=SUM(D{CAT_SUM_FIRST}:D{CAT_SUM_LAST})", TOTAL_GP),
    (f"=IF(C{CAT_TOT_ROW}>0,ROUND(D{CAT_TOT_ROW}/C{CAT_TOT_ROW},6),0)", pct6_ratio(TOTAL_GP, TOTAL_GMV)),
]
for col, v in enumerate(cat_tot_vals, 1):
    put(ws, CAT_TOT_ROW, col, v, fmt={3: NUM2_FMT, 4: NUM2_FMT, 5: PCT6_FMT}.get(col), bold=True)
# 勾稽校验 R55头 R56-57
ws.cell(row=54, column=1, value="勾稽校验").font = Font(bold=True, size=11)
for c, h in enumerate(["校验项", "渠道口径", "品类口径", "差异", "判定"], 1):
    put(ws, 55, c, h, bold=True, fill=HDR_FILL)
put(ws, 56, 1, "GMV预算合计")
put(ws, 56, 2, (f"=C{CH_TOT_ROW}", TOTAL_GMV), fmt=NUM2_FMT)
put(ws, 56, 3, (f"=C{CAT_TOT_ROW}", TOTAL_GMV), fmt=NUM2_FMT)
put(ws, 56, 4, (f"=ROUND(B56-C56,2)", Decimal("0")), fmt=NUM2_FMT)
put(ws, 56, 5, (f'=IF(ABS(D56)<=0.005,"闭合","不闭合")', "闭合"))
put(ws, 57, 1, "毛利额合计")
put(ws, 57, 2, (f"=D{CH_TOT_ROW}", TOTAL_GP), fmt=NUM2_FMT)
put(ws, 57, 3, (f"=D{CAT_TOT_ROW}", TOTAL_GP), fmt=NUM2_FMT)
put(ws, 57, 4, (f"=ROUND(B57-C57,2)", Decimal("0")), fmt=NUM2_FMT)
put(ws, 57, 5, (f'=IF(ABS(D57)<=0.005,"闭合","不闭合")', "闭合"))
autowidth(ws, [10, 16, 10, 10, 16, 12, 16])
wrap_all(ws)
print("matrix sheet done")

# ---- Sheet 损益预算表 ----
ws = ws_pl
ws.cell(row=1, column=1,
        value=f"{ENTITY} · 2027年度经营预算损益与现金流测算").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=4)
for c, h in enumerate(["项目", "金额元", "占收入比", "口径说明"], 1):
    put(ws, 3, c, h, bold=True, fill=HDR_FILL)
pl_rows = [
    ("收入（GMV预算）", (f"={MX}!$C${CH_TOT_ROW}", TOTAL_GMV), "预算收入总额=分渠道合计=分品类合计", None),
    ("商品毛利额", (f"={MX}!$D${CH_TOT_ROW}", TOTAL_GP), "Σ渠道品类格GMV×商品毛利率", None),
    ("减：平台佣金及支付手续费", (f"={MX}!$G${CH_TOT_ROW}", PLATFORM_FEE), "Σ渠道GMV×渠道平台费率", None),
    ("营业毛利", ("=B5-B6", GROSS_MARGIN), "商品毛利额-平台佣金及支付手续费", None),
    ("减：营销推广费", ("=ROUND(B4*$B$34,2)", OPEX_AMT["EXP-MKT"]), "收入×营销费率11.0%", None),
    ("减：供应链履约与仓储费", ("=ROUND(B4*$B$35,2)", OPEX_AMT["EXP-SCM"]), "收入×供应链费率8.0%", None),
    ("减：客服售后服务费", ("=ROUND(B4*$B$36,2)", OPEX_AMT["EXP-CSV"]), "收入×客服费率2.0%", None),
    ("减：商品企划与质检费", ("=ROUND(B4*$B$37,2)", OPEX_AMT["EXP-PRD"]), "收入×商品企划费率1.5%", None),
    ("减：管理及行政费用", ("=ROUND(B4*$B$38,2)", OPEX_AMT["EXP-ADM"]), "收入×管理费率3.0%", None),
    ("运营费用合计", ("=SUM(B8:B12)", OPEX_TOTAL), "五项运营费用之和", None),
    ("经营利润", ("=B7-B13", OPERATING_PROFIT), "营业毛利-运营费用合计", None),
    ("利润率", ("=IF(B4>0,ROUND(B14/B4,6),0)", PROFIT_RATE), "经营利润÷收入", "self"),
]
for i, (name, val, note, self_ratio) in enumerate(pl_rows):
    r = 4 + i
    put(ws, r, 1, name, bold=(i in (10, 11)))
    fmt = PCT6_FMT if i == 11 else NUM2_FMT
    put(ws, r, 2, val, fmt=fmt, bold=(i in (10, 11)))
    if self_ratio == "self":
        put(ws, r, 3, "—")
    else:
        cached_amt = val[1]
        put(ws, r, 3, (f"=IF(B4>0,ROUND(B{r}/B4,6),0)",
                       pct6_ratio(cached_amt, TOTAL_GMV)), fmt=PCT6_FMT)
    put(ws, r, 4, note)
ws.cell(row=17, column=1, value="现金流预测").font = Font(bold=True, size=11)
cf_rows = [
    ("经营现金流", ("=B14+$B$39-$B$40", OCF), "经营利润+折旧摊销-营运资金净增加"),
    ("减：资本开支", ("=$B$41", CAPEX), "仓储与系统投入"),
    ("自由现金流", ("=B18-B19", FCF), "经营现金流-资本开支"),
    ("期初现金余额", ("=$B$42", CASH_OPEN), "2026年末审定现金"),
    ("期末现金余额", ("=B21+B20", CASH_CLOSE), "期初现金+自由现金流"),
    ("最低现金安全线", ("=$B$43", CASH_FLOOR), "不得低于该值"),
    ("安全线校验", (f'=IF(B22>=B23,"达标","不达标")', "达标" if CASH_OK else "不达标"), "期末现金≥安全线"),
]
for i, (name, val, note) in enumerate(cf_rows):
    r = 18 + i
    put(ws, r, 1, name, bold=(i in (4, 6)))
    put(ws, r, 2, val, fmt=NUM2_FMT, bold=(i in (4, 6)))
    put(ws, r, 4, note)
ws.cell(row=26, column=1, value="同比对照（vs 2026实际）").font = Font(bold=True, size=11)
py_rows = [
    ("2026年经营利润（实际）", PROFIT_26, "历史审定值（附件03）"),
    ("2027较2026利润变动", ("=B14-B27", PROFIT_DELTA), "预算利润-实际利润"),
    ("2026年利润率", PROFIT_26_RATE, "2026实际利润率"),
    ("利润率变动", ("=B15-B29", q6(PROFIT_RATE - PROFIT_26_RATE)), "2027利润率-2026利润率"),
]
for i, (name, val, note) in enumerate(py_rows):
    r = 27 + i
    put(ws, r, 1, name, bold=(i == 1))
    if isinstance(val, tuple):
        put(ws, r, 2, val, fmt=PCT6_FMT if i == 3 else NUM2_FMT, bold=(i == 1))
    else:
        put(ws, r, 2, val, fmt=PCT6_FMT if i == 2 else NUM2_FMT, bold=(i == 0))
    put(ws, r, 4, note)
# 测算参数 R32-43
ws.cell(row=32, column=1, value="测算参数").font = Font(bold=True, size=11)
for c, h in enumerate(["参数", "数值", "口径说明"], 1):
    put(ws, 33, c, h, bold=True, fill=HDR_FILL)
params = [
    ("营销推广费率", OPEX[0][2], "占收入比，附件04假设A06"),
    ("供应链履约与仓储费率", OPEX[1][2], "占收入比，附件04假设A07"),
    ("客服售后服务费率", OPEX[2][2], "占收入比，附件04假设A08"),
    ("商品企划与质检费率", OPEX[3][2], "占收入比，附件04假设A09"),
    ("管理及行政费率", OPEX[4][2], "占收入比，附件04假设A10"),
    ("折旧摊销", DA, "元，附件04现金流参数"),
    ("营运资金净增加", NWC_INC, "元，附件04现金流参数"),
    ("资本开支", CAPEX, "元，附件04现金流参数"),
    ("期初现金余额", CASH_OPEN, "元，附件04现金流参数"),
    ("最低现金安全线", CASH_FLOOR, "元，附件04现金流参数"),
]
for i, (name, val, note) in enumerate(params):
    r = 34 + i
    put(ws, r, 1, name)
    put(ws, r, 2, val, fmt=PCT6_FMT if i < 5 else NUM2_FMT)
    put(ws, r, 3, note)
autowidth(ws, [26, 18, 12, 60])
wrap_all(ws)
print("pl sheet done")

# ---- Sheet 预算差异桥 ----
ws = ws_br
ws.cell(row=1, column=1,
        value=f"{ENTITY} · 2026实际→2027预算差异桥").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=4)
ws.cell(row=3, column=1, value="收入差异桥（2026实际→2027预算）").font = Font(bold=True, size=11)
for c, h in enumerate(["桥段", "项目", "金额元", "说明"], 1):
    put(ws, 4, c, h, bold=True, fill=HDR_FILL)
put(ws, 5, 1, "起点")
put(ws, 5, 2, "2026年实际GMV")
put(ws, 5, 3, GMV_2026, fmt=NUM2_FMT)
put(ws, 5, 4, "差异桥基期（附件03）")
for i, (name, amt) in enumerate(REV_BRIDGE_STEPS):
    r = 6 + i
    put(ws, r, 1, "驱动")
    put(ws, r, 2, name)
    put(ws, r, 3, amt, fmt=NUM2_FMT)
    put(ws, r, 4, "财务测算驱动因素（附件05）")
put(ws, 11, 1, "终点")
put(ws, 11, 2, "2027年预算GMV")
put(ws, 11, 3, (f"={PL}!$B$4", TOTAL_GMV), fmt=NUM2_FMT)
put(ws, 11, 4, "审批包实测收入")
put(ws, 12, 1, "校验")
put(ws, 12, 2, "收入变动（终点-起点）")
put(ws, 12, 3, ("=C11-C5", REV_DELTA), fmt=NUM2_FMT)
put(ws, 12, 4, "应=36,400,000元")
put(ws, 13, 1, "校验")
put(ws, 13, 2, "驱动因素合计")
put(ws, 13, 3, ("=SUM(C6:C10)", REV_BRIDGE_SUM), fmt=NUM2_FMT)
put(ws, 13, 4, "五项驱动加总")
put(ws, 14, 1, "校验")
put(ws, 14, 2, "尾差调整额")
put(ws, 14, 3, ("=C12-C13", REV_BRIDGE_RESID), fmt=NUM2_FMT)
put(ws, 14, 4, "变动-驱动合计")
put(ws, 15, 1, "校验")
put(ws, 15, 2, "闭合校验")
put(ws, 15, 3, (f'=IF(ABS(C14)<=0.005,"闭合","不闭合")', "闭合"))
put(ws, 15, 4, "尾差=0即闭合")
# 利润差异桥
ws.cell(row=17, column=1, value="利润差异桥（损益行变动分解）").font = Font(bold=True, size=11)
for c, h in enumerate(["桥段", "项目", "变动额元", "说明"], 1):
    put(ws, 18, c, h, bold=True, fill=HDR_FILL)
put(ws, 19, 1, "起点")
put(ws, 19, 2, "2026年经营利润（实际）")
put(ws, 19, 3, ("=C42", PROFIT_26), fmt=NUM2_FMT)
put(ws, 19, 4, "见下方2026基数块")
put(ws, 20, 1, "终点")
put(ws, 20, 2, "2027年经营利润（预算）")
put(ws, 20, 3, (f"={PL}!$B$14", OPERATING_PROFIT), fmt=NUM2_FMT)
put(ws, 20, 4, "审批包实测利润")
put(ws, 21, 1, "校验")
put(ws, 21, 2, "利润变动（终点-起点）")
put(ws, 21, 3, ("=C20-C19", PROFIT_DELTA), fmt=NUM2_FMT)
put(ws, 21, 4, "应=12,951,753.68元")
# 七项损益行变动（2026基数块 C35-C41）
pb_defs = [
    ("商品毛利额变动", f"={MX}!$D${CH_TOT_ROW}-C35", PROFIT_BRIDGE[0][1], "毛利增量为正贡献"),
    ("平台佣金及支付手续费变动", f"=C36-{MX}!$G${CH_TOT_ROW}", PROFIT_BRIDGE[1][1], "平台费上升为负贡献"),
    ("营销推广费变动", f"=C37-{PL}!$B$8", PROFIT_BRIDGE[2][1], "费用上升为负贡献"),
    ("供应链履约与仓储费变动", f"=C38-{PL}!$B$9", PROFIT_BRIDGE[3][1], "费用上升为负贡献"),
    ("客服售后服务费变动", f"=C39-{PL}!$B$10", PROFIT_BRIDGE[4][1], "费用上升为负贡献"),
    ("商品企划与质检费变动", f"=C40-{PL}!$B$11", PROFIT_BRIDGE[5][1], "费用上升为负贡献"),
    ("管理及行政费用变动", f"=C41-{PL}!$B$12", PROFIT_BRIDGE[6][1], "费用上升为负贡献"),
]
for i, (name, f, cache, note) in enumerate(pb_defs):
    r = 22 + i
    put(ws, r, 1, "驱动")
    put(ws, r, 2, name)
    put(ws, r, 3, (f, cache), fmt=NUM2_FMT)
    put(ws, r, 4, note)
put(ws, 29, 1, "校验")
put(ws, 29, 2, "变动合计")
put(ws, 29, 3, ("=SUM(C22:C28)", PROFIT_BRIDGE_SUM), fmt=NUM2_FMT)
put(ws, 29, 4, "七项变动加总")
put(ws, 30, 1, "校验")
put(ws, 30, 2, "闭合校验")
put(ws, 30, 3, (f'=IF(ABS(C29-C21)<=0.005,"闭合","不闭合")', "闭合"))
put(ws, 30, 4, "合计=利润变动即闭合")
# 2026实际基数块 R33-42
ws.cell(row=33, column=1, value="2026年实际基数（对照）").font = Font(bold=True, size=11)
for c, h in enumerate(["项目", "金额元", "说明"], 1):
    put(ws, 34, c, h, bold=True, fill=HDR_FILL)
base26 = [
    ("商品毛利额", GP_26, "2026实际毛利"),
    ("平台佣金及支付手续费", PF_26, "2026实际平台费"),
    ("营销推广费", OPEX_26["EXP-MKT"], "2026实际营销费"),
    ("供应链履约与仓储费", OPEX_26["EXP-SCM"], "2026实际供应链费"),
    ("客服售后服务费", OPEX_26["EXP-CSV"], "2026实际客服费"),
    ("商品企划与质检费", OPEX_26["EXP-PRD"], "2026实际商品企划费"),
    ("管理及行政费用", OPEX_26["EXP-ADM"], "2026实际管理费"),
    ("2026年经营利润", PROFIT_26, "毛利-平台费-费用合计"),
]
for i, (name, val, note) in enumerate(base26):
    r = 35 + i
    put(ws, r, 1, name, bold=(i == 7))
    put(ws, r, 2, val, fmt=NUM2_FMT, bold=(i == 7))
    put(ws, r, 3, note)
autowidth(ws, [10, 34, 18, 34])
wrap_all(ws)
print("bridge sheet done")

# ---- Sheet 敏感性分析 ----
ws = ws_sn
ws.cell(row=1, column=1,
        value=f"{ENTITY} · 2027年度预算敏感性分析（{len(SENS)}情景）").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=7)
ws.cell(row=3, column=1, value="基准参数").font = Font(bold=True, size=11)
for c, h in enumerate(["参数", "数值"], 1):
    put(ws, 4, c, h, bold=True, fill=HDR_FILL)
put(ws, 5, 1, "基准经营利润")
put(ws, 5, 2, (f"={PL}!$B$14", OPERATING_PROFIT), fmt=NUM2_FMT)
put(ws, 6, 1, "基准利润率")
put(ws, 6, 2, (f"={PL}!$B$15", PROFIT_RATE), fmt=PCT6_FMT)
put(ws, 7, 1, "收入基准")
put(ws, 7, 2, (f"={PL}!$B$4", TOTAL_GMV), fmt=NUM2_FMT)
ws.cell(row=9, column=1, value="敏感性情景（利润变动=情景利润-基准利润）").font = Font(bold=True, size=11)
for c, h in enumerate(["情景编号", "情景名称", "参数变动口径", "利润变动额元",
                       "情景后利润元", "情景后利润率", "备注"], 1):
    put(ws, 10, c, h, bold=True, fill=HDR_FILL)
SENS_FORMULA = {
    "gmv_up": f"=ROUND({PL}!$B$14*0.05,2)",
    "gmv_dn": f"=ROUND({PL}!$B$14*-0.05,2)",
    "margin_up": f"=ROUND({PL}!$B$4*0.01,2)",
    "margin_dn": f"=ROUND({PL}!$B$4*-0.01,2)",
    "opex_up": f"=ROUND({PL}!$B$4*-0.01,2)",
    "platform_up": f"=ROUND({PL}!$B$4*-0.005,2)",
    "tariff": f"=ROUND({PL}!$B$4*-0.02,2)",
    "combo": f"=ROUND(ROUND({PL}!$B$14*0.95,2)+ROUND({PL}!$B$4*-0.01,2)-{PL}!$B$14,2)",
}
SENS_NOTE = {
    "S01": "收入+5%各损益项同向变动，利润线性+5%", "S02": "收入-5%各损益项同向变动，利润线性-5%",
    "S03": "全品类商品毛利率同步+1pp", "S04": "原料成本上行致毛利率-1pp",
    "S05": "五项费用率合计+1pp", "S06": "平台佣金率整体+0.5pp",
    "S07": "关税上调致商品毛利率-2pp", "S08": "需求走弱+成本上行组合不利情景",
}
for i, s in enumerate(SENS):
    sid, sname, sdesc, kind, sparam = s
    r = 11 + i
    delta = SENS_DELTA[sid]
    new_profit = SENS_PROFIT[sid]
    new_rate = pct6_ratio(new_profit, TOTAL_GMV)
    vals = [
        sid, sname, sdesc,
        (SENS_FORMULA[kind], delta),
        (f"=$B$5+D{r}", new_profit),
        (f"=IF($B$7>0,ROUND(E{r}/$B$7,6),0)", new_rate),
        SENS_NOTE[sid],
    ]
    fmts = {4: NUM2_FMT, 5: NUM2_FMT, 6: PCT6_FMT}
    for col, v in enumerate(vals, 1):
        put(ws, r, col, v, fmt=fmts.get(col))
autowidth(ws, [10, 30, 32, 16, 16, 14, 40])
wrap_all(ws)
ws.cell(row=20, column=1,
        value="口径说明：敏感性测算采用汇总口径——单因素情景按收入×参数变动额计量利润影响，"
              "组合情景按收入-5%线性缩放后叠加毛利率-1pp影响；供管理层快速比较情景量级，"
              "精确值以分渠道品类矩阵逐格复算为准。").font = NOTE_FONT
ws.merge_cells(start_row=20, start_column=1, end_row=20, end_column=7)
print("sens sheet done")

# ---- Sheet 部门提交与会签核对 ----
ws = ws_dp
ws.cell(row=1, column=1,
        value=f"{ENTITY} · 6部门×12必交项预算包提交核对（{N_SUBMIT}行）").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=11)
ws.cell(row=3, column=1, value="部门预算包提交明细").font = Font(bold=True, size=11)
dp_head = ["序号", "部门编码", "部门名称", "必交项编号", "必交项名称", "提交状态",
           "声明版本", "提交人", "提交人职务", "提交时间", "备注"]
for c, h in enumerate(dp_head, 1):
    put(ws, 4, c, h, bold=True, fill=HDR_FILL)
DP_FIRST, DP_LAST = 5, 5 + N_SUBMIT - 1    # 5..76
for i, s in enumerate(SUBMISSIONS):
    r = DP_FIRST + i
    vals = [i + 1, s["dept"], s["dept_name"], s["iid"], s["iname"], s["status"],
            s["version"], s["submitter"], s["title"], s["time"], s["note"]]
    fmts = {10: "yyyy-mm-dd hh:mm"}
    for col, v in enumerate(vals, 1):
        put(ws, r, col, v, fmt=fmts.get(col))
# 部门汇总 R79头 R80-85 R87合计
ws.cell(row=78, column=1, value="部门提交汇总").font = Font(bold=True, size=11)
for c, h in enumerate(["部门编码", "部门名称", "应交项数", "有效提交", "版本不符", "缺失",
                       "会签结论", "备注"], 1):
    put(ws, 79, c, h, bold=True, fill=HDR_FILL)
DEPT_SUM_FIRST, DEPT_SUM_LAST = 80, 85
DEPT_NOTE = {"FIN": "—", "CHN": "—", "PRD": "—",
             "SCM": "12项版本不符（V1.1），待按V2.0重报",
             "MKT": "敏感性分析缺失，会签为有条件同意",
             "CSV": "风险预案缺失1项"}
for i, d in enumerate(DEPTS):
    r = DEPT_SUM_FIRST + i
    code = d[0]
    n_ok = sum(1 for s in SUBMISSIONS if s["dept"] == code and s["status"] == "已提交")
    n_bad = sum(1 for s in SUBMISSIONS if s["dept"] == code and s["status"] == "版本不符")
    n_mis = sum(1 for s in SUBMISSIONS if s["dept"] == code and s["status"] == "缺失")
    vals = [
        code, d[1],
        (f"=COUNTIFS($B${DP_FIRST}:$B${DP_LAST},$A{r})", len(REQ_ITEMS)),
        (f'=COUNTIFS($B${DP_FIRST}:$B${DP_LAST},$A{r},$F${DP_FIRST}:$F${DP_LAST},"已提交")', n_ok),
        (f'=COUNTIFS($B${DP_FIRST}:$B${DP_LAST},$A{r},$F${DP_FIRST}:$F${DP_LAST},"版本不符")', n_bad),
        (f'=COUNTIFS($B${DP_FIRST}:$B${DP_LAST},$A{r},$F${DP_FIRST}:$F${DP_LAST},"缺失")', n_mis),
        (f"=INDEX($E$91:$E$96,MATCH($A{r},$A$91:$A$96,0))",
         next(s[4] for s in SIGNOFFS if s[0] == code)),
        DEPT_NOTE[code],
    ]
    fmts = {3: INT_FMT, 4: INT_FMT, 5: INT_FMT, 6: INT_FMT}
    for col, v in enumerate(vals, 1):
        put(ws, r, col, v, fmt=fmts.get(col))
put(ws, 87, 1, "合计", bold=True)
put(ws, 87, 2, "", bold=True)
for col, letter, cache in [(3, "C", N_SUBMIT), (4, "D", N_OK),
                           (5, "E", N_VERSION_BAD), (6, "F", N_MISSING)]:
    put(ws, 87, col, (f"=SUM({letter}{DEPT_SUM_FIRST}:{letter}{DEPT_SUM_LAST})", cache),
        fmt=INT_FMT, bold=True)
put(ws, 87, 7, "—", bold=True)
put(ws, 87, 8, "", bold=True)
# 会签意见 R89-96
ws.cell(row=89, column=1, value="部门会签意见").font = Font(bold=True, size=11)
for c, h in enumerate(["部门编码", "部门名称", "会签人职务", "会签日期", "会签结论", "会签意见"], 1):
    put(ws, 90, c, h, bold=True, fill=HDR_FILL)
SO_FIRST = 91
for i, s in enumerate(SIGNOFFS):
    r = SO_FIRST + i
    dcode, dname, dtitle, ddate, dconcl, dopinion = s
    vals = [dcode, dname, dtitle,
            datetime.strptime(ddate, "%Y-%m-%d").date(), dconcl, dopinion]
    for col, v in enumerate(vals, 1):
        put(ws, r, col, v, fmt=DATE_FMT if col == 4 else None)
autowidth(ws, [8, 10, 12, 10, 18, 10, 14, 16, 12, 18, 40])
wrap_all(ws)
print("dept sheet done")

# ---- Sheet 合规检查与审批路由 ----
ws = ws_cp
ws.cell(row=1, column=1,
        value=f"{ENTITY} · 预算审批合规检查与审批路由核对").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=5)
ws.cell(row=3, column=1, value="合规检查结果（10项）").font = Font(bold=True, size=11)
for c, h in enumerate(["检查编号", "检查项", "判定", "依据与说明"], 1):
    put(ws, 4, c, h, bold=True, fill=HDR_FILL)
CHK_FORMULAS = {
    "C01": (f'=IF(COUNTIFS({DP}!$F${DP_FIRST}:$F${DP_LAST},"版本不符")=0,"PASS","FAIL")', "FAIL",
            "版本不符项=12（供应链部12项误用V1.1），须按V2.0重报"),
    "C02": (f'=IF(COUNTIFS({DP}!$F${DP_FIRST}:$F${DP_LAST},"缺失")=0,"PASS","FAIL")', "FAIL",
            "缺失项=2（客服部R11风险预案、营销中心R10敏感性分析）"),
    "C03": (f'=IF(AND(ABS({MX}!$C${CH_TOT_ROW}-{PL}!$B$4)<0.005,'
            f'ABS({MX}!$C${CAT_TOT_ROW}-{MX}!$C${CH_TOT_ROW})<0.005),"PASS","FAIL")', "PASS",
            "分渠道合计=分品类合计=损益表收入，三层勾稽差=0.00元"),
    "C04": (f'=IF(ABS({PL}!$B$14-({PL}!$B$7-{PL}!$B$13))<=0.005,"PASS","FAIL")', "PASS",
            "经营利润=营业毛利-运营费用合计，逐级勾稽差=0.00元"),
    "C05": (f'=IF({PL}!$B$22>={PL}!$B$23,"PASS","FAIL")', "PASS",
            f"期末现金{CASH_CLOSE:,.2f}元≥安全线{CASH_FLOOR:,.2f}元"),
    "C06": (f'=IF(AND({BR}!$C$15="闭合",{BR}!$C$30="闭合"),"PASS","FAIL")', "PASS",
            "收入差异桥与利润差异桥尾差均=0.00元"),
    "C07": (f'=IF(COUNTIFS({DP}!$E$91:$E$96,"<>同意")=0,"PASS","WARN")', "WARN",
            "营销中心会签为有条件同意（条件：补交敏感性分析后复核）"),
    "C08": ('=IF($B$28="一致","PASS","FAIL")', "PASS",
            "规则推导应达层级=L3，与管理层计划路由一致"),
    "C09": (f'=IF(COUNTA({LG}!$D$16:$D$28)=13,"PASS","FAIL")', "PASS",
            "版本/提交/核对/审批13个节点时间戳齐全"),
    "C10": (f'=IF(COUNTIFS({DP}!$I${DP_FIRST}:$I${DP_LAST},"*专员*")=0,"PASS","FAIL")', "PASS",
            "全部提交人职务为经理/总监级，无专员越权提交"),
}
for i, (cid, cname, _, _) in enumerate(COMPLIANCE):
    r = 5 + i
    formula, cache, note = CHK_FORMULAS[cid]
    put(ws, r, 1, cid)
    put(ws, r, 2, cname)
    put(ws, r, 3, (formula, cache))
    put(ws, r, 4, note)
# 判定汇总
put(ws, 16, 1, "汇总")
put(ws, 16, 2, "PASS数")
put(ws, 16, 3, ("=COUNTIF($C$5:$C$14,\"PASS\")", N_PASS), fmt=INT_FMT)
put(ws, 17, 2, "WARN数")
put(ws, 17, 3, ("=COUNTIF($C$5:$C$14,\"WARN\")", N_WARN), fmt=INT_FMT)
put(ws, 18, 2, "FAIL数")
put(ws, 18, 3, ("=COUNTIF($C$5:$C$14,\"FAIL\")", N_FAIL), fmt=INT_FMT)
# 审批路由判定
ws.cell(row=20, column=1, value="审批路由判定（按附件05规则实算）").font = Font(bold=True, size=11)
for c, h in enumerate(["项目", "数值/结果", "说明"], 1):
    put(ws, 21, c, h, bold=True, fill=HDR_FILL)
route_cells = [
    ("L2触发条件满足", (f'=IF(OR({PL}!$B$4>=100000000,{PL}!$B$14>=10000000),1,0)', 1),
     "收入≥1亿或利润≥1000万"),
    ("L3触发条件满足", (f'=IF(OR({PL}!$B$4>=200000000,{PL}!$B$14>=30000000),1,0)', 1),
     "收入≥2亿或利润≥3000万"),
    ("L4触发条件满足", (f'=IF(OR({PL}!$B$4>=800000000,{PL}!$B$14>=80000000),1,0)', 0),
     "收入≥8亿或利润≥8000万或口径重大变更"),
    ("应达审批层级", ("=1+B22+B23+B24", ROUTE_LEVEL), "1+各级触发数"),
    ("路由级别名称", (f'=IF(B25>=4,"L4 董事会备案",IF(B25=3,"L3 总经理审批",'
                    f'IF(B25=2,"L2 财务总监复核","L1 部门会签")))', ROUTE_NAME),
     "按应达层级映射"),
    ("计划路由层级", (None, ROUTE_LEVEL), "管理层计划路由"),
    ("路由一致性", ('=IF(B25=B27,"一致","不一致")', "一致"), "应达=计划即一致"),
]
for i, (name, val, note) in enumerate(route_cells):
    r = 22 + i
    put(ws, r, 1, name, bold=(i in (3, 4, 6)))
    if val[0] is None:
        put(ws, r, 2, val[1], bold=(i in (3, 4, 6)))
    else:
        put(ws, r, 2, val, bold=(i in (3, 4, 6)))
    put(ws, r, 3, note)
# 审批节点计划
ws.cell(row=30, column=1, value="审批节点计划").font = Font(bold=True, size=11)
for c, h in enumerate(["节点", "层级", "状态", "计划时间", "备注"], 1):
    put(ws, 31, c, h, bold=True, fill=HDR_FILL)
node_rows = [
    ["部门会签", "L1", "已完成", "2027-01-06~2027-01-08", "6部门预算包负责人会签"],
    ["财务总监复核", "L2", "待复核", "2027-01-12 09:00", "管理层审批会上午场"],
    ["总经理审批", "L3", "待审批", "2027-01-12 14:00", "管理层审批会下午场"],
    ["董事会备案", "L4", "未触发", "—", "金额档未达备案条件"],
]
for i, row in enumerate(node_rows):
    for col, v in enumerate(row, 1):
        put(ws, 32 + i, col, v)
put(ws, 37, 1, "权限校验：全部提交人职务为经理/总监级（见部门提交与会签核对表I列），"
              "无专员越权提交；C10合规检查覆盖该项。")
ws.cell(row=37, column=1).font = NOTE_FONT
ws.merge_cells(start_row=37, start_column=1, end_row=37, end_column=5)
autowidth(ws, [10, 30, 14, 56])
wrap_all(ws)
print("compliance sheet done")

# ---- Sheet 审批包总览 ----
ws = ws_sum
ws.cell(row=1, column=1,
        value=f"{ENTITY} · 2027年度经营预算审批包总览").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=4)
ws.cell(row=3, column=1, value="关键指标").font = Font(bold=True, size=11)
for c, h in enumerate(["指标", "数值", "单位", "口径"], 1):
    put(ws, 4, c, h, bold=True, fill=HDR_FILL)
key_metrics = [
    ("收入（GMV预算）", (f"={PL}!$B$4", TOTAL_GMV), "元", "分渠道=分品类=损益表三层勾稽"),
    ("商品毛利额", (f"={PL}!$B$5", TOTAL_GP), "元", "Σ格GMV×商品毛利率"),
    ("营业毛利", (f"={PL}!$B$7", GROSS_MARGIN), "元", "商品毛利-平台佣金"),
    ("运营费用合计", (f"={PL}!$B$13", OPEX_TOTAL), "元", "五项费用率×收入"),
    ("经营利润", (f"={PL}!$B$14", OPERATING_PROFIT), "元", "营业毛利-费用合计"),
    ("期末现金余额", (f"={PL}!$B$22", CASH_CLOSE), "元", "期初+自由现金流"),
]
for i, (name, val, unit, note) in enumerate(key_metrics):
    r = 5 + i
    put(ws, r, 1, name, bold=(i == 4))
    put(ws, r, 2, val, fmt=NUM2_FMT, bold=(i == 4))
    put(ws, r, 3, unit)
    put(ws, r, 4, note)
ws.cell(row=12, column=1, value="提交清单核对").font = Font(bold=True, size=11)
for c, h in enumerate(["核对项", "口径", "数值", "判定"], 1):
    put(ws, 13, c, h, bold=True, fill=HDR_FILL)
sm_checks = [
    ("应交项总数", "6部门×12必交项", (f"=COUNTA({DP}!$A${DP_FIRST}:$A${DP_LAST})", N_SUBMIT),
     (f'=IF(C14={N_SUBMIT},"通过","不通过")', "通过")),
    ("有效提交", "状态=已提交", (f'=COUNTIFS({DP}!$F${DP_FIRST}:$F${DP_LAST},"已提交")', N_OK),
     (f'=IF(C15={N_OK},"已提交","异常")', "已提交")),
    ("缺失项", "状态=缺失", (f'=COUNTIFS({DP}!$F${DP_FIRST}:$F${DP_LAST},"缺失")', N_MISSING),
     (f'=IF(C16=0,"无缺失","有缺失")', "有缺失")),
    ("版本不符项", "状态=版本不符", (f'=COUNTIFS({DP}!$F${DP_FIRST}:$F${DP_LAST},"版本不符")', N_VERSION_BAD),
     (f'=IF(C17=0,"无","有")', "有")),
    ("会签完成数", "6部门会签意见", (f"=COUNTA({DP}!$E$91:$E$96)", 6),
     ('=IF(C18=6,"齐全","不齐全")', "齐全")),
    ("有条件会签", "会签结论=有条件同意", (f'=COUNTIFS({DP}!$E$91:$E$96,"有条件同意")', N_SIGNOFF_COND),
     (f'=IF(C19={N_SIGNOFF_COND},"1项","0项")', "1项")),
]
for i, (name, std, val, verdict) in enumerate(sm_checks):
    r = 14 + i
    put(ws, r, 1, name, bold=(i in (2, 3)))
    put(ws, r, 2, std)
    put(ws, r, 3, val, fmt=INT_FMT)
    put(ws, r, 4, verdict)
ws.cell(row=21, column=1, value="异常与缺失项").font = Font(bold=True, size=11)
anomaly_rows = [
    "缺失项1：客服部「风险预案」（R11）未提交——客服部12项中仅此1项缺失。",
    "缺失项2：营销中心「敏感性分析」（R10）未提交——与其会签「有条件同意」条件一致。",
    "版本异常：供应链部12项预算包全部声明V1.1版本（应为V2.0），按版本不符计。",
    "会签提示：营销中心为有条件同意，条件=补交敏感性分析并复核后转为同意。",
]
for i, t in enumerate(anomaly_rows):
    ws.cell(row=22 + i, column=1, value=t)
    ws.merge_cells(start_row=22 + i, start_column=1, end_row=22 + i, end_column=4)
ws.cell(row=27, column=1, value="审批结论").font = Font(bold=True, size=11)
concl_rows = [
    f"结论：{SUBMIT_VERDICT}。合规检查10项中PASS {N_PASS}项、WARN {N_WARN}项、FAIL {N_FAIL}项。",
    "补正要求：①客服部补交风险预案、营销中心补交敏感性分析（共2项缺失）；"
    "②供应链部按V2.0版本重报全部12项预算包；③营销中心条件会签待敏感性分析补交后复核转为同意。",
    f"补正完成后按路由 {ROUTE_NAME} 流转（应达层级L3，总经理审批；L4董事会备案未触发）。",
]
for i, t in enumerate(concl_rows):
    ws.cell(row=28 + i, column=1, value=t)
    ws.merge_cells(start_row=28 + i, start_column=1, end_row=28 + i, end_column=4)
ws.cell(row=32, column=1, value="留痕摘要（详见「审批摘要与留痕」表）").font = Font(bold=True, size=11)
trace_rows = [
    "V2.0冻结 2027-01-04 18:00 → 提交窗口 2027-01-05~01-08 → 6部门提交（最晚客服部01-08 17:30）",
    "→ 提交清单生成与核对 2027-01-09 09:30 → L2财务总监复核 2027-01-12 09:00 → L3总经理审批 2027-01-12 14:00",
]
for i, t in enumerate(trace_rows):
    ws.cell(row=33 + i, column=1, value=t)
    ws.merge_cells(start_row=33 + i, start_column=1, end_row=33 + i, end_column=4)
autowidth(ws, [18, 30, 18, 60])
wrap_all(ws)
print("summary sheet done")

# ---- Sheet 审批摘要与留痕 ----
ws = ws_lg
ws.cell(row=1, column=1,
        value=f"{ENTITY} · 2027年度经营预算审批摘要与留痕记录").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=6)
ws.cell(row=3, column=1, value="审批摘要").font = Font(bold=True, size=11)
summary_text = [
    f"本审批包汇总{ENTITY}（{LEGAL_ENTITY}）2027年度经营预算，提交版本{VERSION_SUBMIT}，"
    f"预算收入目标{TOTAL_GMV:,.2f}元。6个部门（财务、渠道运营、商品、供应链、营销、客服）"
    f"共{N_SUBMIT}项必交预算包资料已归集核对。",
    f"一、提交核对：有效提交{N_OK}项、缺失{N_MISSING}项、版本不符{N_VERSION_BAD}项。"
    f"缺失项为客服部风险预案（R11）与营销中心敏感性分析（R10）；"
    f"供应链部12项预算包误用{VERSION_PREV}版本，须按{VERSION_SUBMIT}重报。",
    f"二、预算勾稽：收入{TOTAL_GMV:,.2f}元经分渠道（5渠道）与分品类（6品类）"
    f"30格矩阵双向勾稽一致；商品毛利额{TOTAL_GP:,.2f}元、平台佣金{PLATFORM_FEE:,.2f}元、"
    f"营业毛利{GROSS_MARGIN:,.2f}元、运营费用{OPEX_TOTAL:,.2f}元、"
    f"经营利润{OPERATING_PROFIT:,.2f}元（利润率{pct6_percent(OPERATING_PROFIT, TOTAL_GMV)}）。",
    f"三、现金流：经营现金流{OCF:,.2f}元、自由现金流{FCF:,.2f}元、"
    f"期末现金{CASH_CLOSE:,.2f}元，高于安全线{CASH_FLOOR:,.2f}元，安全线校验达标。",
    f"四、差异桥：收入桥2026年实际{GMV_2026:,.2f}元→2027预算{TOTAL_GMV:,.2f}元，"
    f"变动{REV_DELTA:,.2f}元由五项驱动闭合；利润桥变动{PROFIT_DELTA:,.2f}元"
    f"由七项损益行变动精确分解，尾差均为0.00元。",
    f"五、敏感性：8项情景中最不利为组合情景（收入-5%且毛利率-1pp），"
    f"利润变动{SENS_DELTA['S08']:,.2f}元；单因素最大冲击为关税情景"
    f"（毛利率-2pp，{SENS_DELTA['S07']:,.2f}元）。",
    f"六、会签与合规：6部门会签完成（同意5项、有条件同意1项）；"
    f"合规检查10项PASS {N_PASS}/WARN {N_WARN}/FAIL {N_FAIL}。",
    f"七、审批路由：应达层级L3总经理审批（收入{TOTAL_GMV/100000000:.2f}亿≥2亿档），"
    f"L4董事会备案未触发；结论为{SUBMIT_VERDICT}，补正2项缺失+1项版本异常后流转。",
]
r = 4
for para in summary_text:
    c = ws.cell(row=r, column=1, value=para)
    c.alignment = Alignment(wrap_text=True, vertical="top")
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    ws.row_dimensions[r].height = max(30, 15 * (len(para) // 55 + 1))
    r += 1
# 留痕时间戳 R14-28
ws.cell(row=14, column=1, value="留痕时间戳").font = Font(bold=True, size=11)
for c, h in enumerate(["序号", "节点", "事件", "时间", "操作人/系统", "备注"], 1):
    put(ws, 15, c, h, bold=True, fill=HDR_FILL)
TRACE = [
    ("版本管理", "V1.0初稿发布", "2026-11-15 10:00", "财务共享中心", "首轮预算填报启动"),
    ("版本管理", "V1.1修订版发布", "2026-12-10 14:30", "财务共享中心", "管理层评审意见修订"),
    ("版本管理", "V2.0终审版冻结", "2027-01-04 18:00", "财务总监", "本次提交版本锁定"),
    ("提交窗口", "部门提交窗口开启", "2027-01-05 09:00", "预算管理系统", "12项必交口径生效"),
    ("部门提交", "财务部预算包提交", "2027-01-06 09:12", "财务部预算负责人", "12项全部V2.0"),
    ("部门提交", "渠道运营部预算包提交", "2027-01-06 14:40", "渠道运营部预算负责人", "12项全部V2.0"),
    ("部门提交", "商品中心预算包提交", "2027-01-07 10:05", "商品中心预算负责人", "12项全部V2.0"),
    ("部门提交", "供应链部预算包提交", "2027-01-07 16:22", "供应链部预算负责人", "12项误用V1.1版本"),
    ("部门提交", "营销中心预算包提交", "2027-01-08 09:48", "营销中心预算负责人", "敏感性分析缺失"),
    ("部门提交", "客服部预算包提交", "2027-01-08 17:30", "客服部预算负责人", "风险预案缺失，截止前提交"),
    ("提交窗口", "提交窗口关闭", "2027-01-08 18:00", "预算管理系统", "逾期按缺失计"),
    ("提交核对", "提交清单生成与完整性核对", "2027-01-09 09:30", "财务共享中心", "识别缺失2项+版本不符12项"),
    ("审批路由", "L2财务总监复核（计划）", "2027-01-12 09:00", "财务总监", "管理层审批会上午场"),
    ("审批路由", "L3总经理审批（计划）", "2027-01-12 14:00", "总经理", "管理层审批会下午场"),
]
for i, (node, event, ts, op, note) in enumerate(TRACE):
    r = 16 + i
    vals = [i + 1, node, event, ts, op, note]
    for col, v in enumerate(vals, 1):
        put(ws, r, col, v)
# 风险预案汇总 R30-41
ws.cell(row=30, column=1, value="风险预案汇总（10项，客服部未提交不在册）").font = Font(bold=True, size=11)
for c, h in enumerate(["风险编号", "责任部门", "风险事项", "触发条件", "预案措施", "责任人"], 1):
    put(ws, 31, c, h, bold=True, fill=HDR_FILL)
for i, rk in enumerate(RISKS):
    r = 32 + i
    vals = [rk[0], rk[1], rk[2], rk[3], rk[5], rk[6]]
    for col, v in enumerate(vals, 1):
        put(ws, r, col, v)
# 审批包组成
ws.cell(row=43, column=1, value="审批包组成").font = Font(bold=True, size=11)
manifest = [
    f"1. {ATT1}：版本注册表、任务总账、12项必交定义",
    f"2. {ATT2}：6部门×12项提交明细、会签意见、提交规则",
    f"3. {ATT3}：5渠道×6品类矩阵、费率参数、2026实际基数",
    f"4. {ATT4}：14项关键假设、8项敏感性情景、现金流参数",
    f"5. {ATT5}：收入/利润差异桥、10项风险预案、审批路由与合规规范",
    "6. 本工作簿：审批包总览、损益预算表、渠道品类预算矩阵、预算差异桥、"
    "敏感性分析、部门提交与会签核对、合规检查与审批路由、审批摘要与留痕（8表）",
]
for i, t in enumerate(manifest):
    ws.cell(row=44 + i, column=1, value=t)
    ws.merge_cells(start_row=44 + i, start_column=1, end_row=44 + i, end_column=6)
autowidth(ws, [8, 12, 30, 20, 16, 50])
wrap_all(ws)
print("log sheet done")

# ============================================================
# 十五、保存交付物并做语义复核
# ============================================================
DELIV = os.path.join(ROOT, "answers", TID, "deliverables")
os.makedirs(DELIV, exist_ok=True)
deliv_name = "棉朵BloomBaby_2027年度经营预算审批包.xlsx"
deliv_path = os.path.join(DELIV, deliv_name)
expected_cache = save_with_cache(wb, deliv_path)
cache_errors = verify_formula_cache(deliv_path, expected_cache)
assert not cache_errors, "公式缓存回读误差: " + "; ".join(cache_errors[:10])
print("deliverable saved; formula cache verified")

# 语义复核：重读交付物，对关键公式单元格用 Python 复算
wb2 = openpyxl.load_workbook(deliv_path, data_only=False)
wbv = openpyxl.load_workbook(deliv_path, data_only=True)
ws_mxv = wbv["渠道品类预算矩阵"]
ws_plv = wbv["损益预算表"]
ws_brv = wbv["预算差异桥"]
ws_snv = wbv["敏感性分析"]
ws_dpv = wbv["部门提交与会签核对"]
ws_cpv = wbv["合规检查与审批路由"]
ws_lgv = wbv["审批摘要与留痕"]
ws_sumv = wbv["审批包总览"]

errors = []
def close(a, b, tol=Decimal("0.005")):
    return abs(D(a) - D(b)) <= tol

# 1) 矩阵：30格行列合计
n_detail = sum(1 for i in range(MX_FIRST, MX_LAST + 1) if ws_mxv.cell(row=i, column=1).value)
if n_detail != 30:
    errors.append(f"矩阵明细行数 {n_detail} != 30")
for i, ch in enumerate(CHANNELS):
    r = CH_SUM_FIRST + i
    if not close(ws_mxv.cell(row=r, column=3).value, CH_GMV[ch[0]]):
        errors.append(f"渠道{ch[0]} GMV合计不符")
    if not close(ws_mxv.cell(row=r, column=4).value, CH_GP[ch[0]]):
        errors.append(f"渠道{ch[0]} 毛利合计不符")
for i, cat in enumerate(CATEGORIES):
    r = CAT_SUM_FIRST + i
    if not close(ws_mxv.cell(row=r, column=3).value, CAT_GMV[cat[0]]):
        errors.append(f"品类{cat[0]} GMV合计不符")
    if not close(ws_mxv.cell(row=r, column=4).value, CAT_GP[cat[0]]):
        errors.append(f"品类{cat[0]} 毛利合计不符")
# 2) 损益表
pl_checks = [
    (4, TOTAL_GMV), (5, TOTAL_GP), (6, PLATFORM_FEE), (7, GROSS_MARGIN),
    (13, OPEX_TOTAL), (14, OPERATING_PROFIT), (18, OCF), (20, FCF),
    (22, CASH_CLOSE),
]
for rr, exp in pl_checks:
    v = ws_plv.cell(row=rr, column=2).value
    if v is None or not close(v, exp):
        errors.append(f"损益表B{rr}={v} 期望{exp}")
# 3) 差异桥闭合
for coord, exp in [("C15", "闭合"), ("C30", "闭合")]:
    v = ws_brv[coord].value
    if v != exp:
        errors.append(f"差异桥{coord}={v} 期望{exp}")
if not close(ws_brv["C14"].value, 0):
    errors.append(f"收入桥尾差={ws_brv['C14'].value}")
if not close(ws_brv["C29"].value, PROFIT_DELTA):
    errors.append(f"利润桥合计={ws_brv['C29'].value} 期望{PROFIT_DELTA}")
# 4) 敏感性
for i, s in enumerate(SENS):
    r = 11 + i
    v = ws_snv.cell(row=r, column=4).value
    if v is None or not close(v, SENS_DELTA[s[0]]):
        errors.append(f"敏感性{s[0]}利润变动={v} 期望{SENS_DELTA[s[0]]}")
# 5) 部门核对
if ws_dpv["C87"].value != N_SUBMIT or ws_dpv["D87"].value != N_OK \
        or ws_dpv["E87"].value != N_VERSION_BAD or ws_dpv["F87"].value != N_MISSING:
    errors.append(f"部门汇总合计不符: {ws_dpv['C87'].value},{ws_dpv['D87'].value},"
                  f"{ws_dpv['E87'].value},{ws_dpv['F87'].value}")
# 6) 合规判定
verd = [ws_cpv.cell(row=r, column=3).value for r in range(5, 15)]
if verd != [CHECK_VERDICTS[c[0]] for c in COMPLIANCE]:
    errors.append(f"合规判定={verd} 期望={[CHECK_VERDICTS[c[0]] for c in COMPLIANCE]}")
# 7) 路由
if ws_cpv["B25"].value != ROUTE_LEVEL or ws_cpv["B26"].value != ROUTE_NAME:
    errors.append(f"路由={ws_cpv['B25'].value},{ws_cpv['B26'].value}")
# 8) 总览关键指标（值列=B列，行5-10）
if not close(ws_sumv["B9"].value, OPERATING_PROFIT):
    errors.append(f"总览经营利润={ws_sumv['B9'].value}")
if not close(ws_sumv["B10"].value, CASH_CLOSE):
    errors.append(f"总览期末现金={ws_sumv['B10'].value}")
assert not errors, "语义复核失败: " + "; ".join(errors)
print("semantic recheck OK")

# ============================================================
# 十六、统计与断言
# ============================================================
stats = {
    "tid": TID,
    "entity": ENTITY,
    "budget_year": BUDGET_YEAR,
    "submit_version": VERSION_SUBMIT,
    "channels": len(CHANNELS),
    "categories": len(CATEGORIES),
    "dept_count": len(DEPTS),
    "required_items_per_dept": len(REQ_ITEMS),
    "submission_rows": N_SUBMIT,
    "submitted_ok": N_OK,
    "version_mismatch": N_VERSION_BAD,
    "missing_items": N_MISSING,
    "signoff_agree": N_SIGNOFF_AGREE,
    "signoff_conditional": N_SIGNOFF_COND,
    "compliance": {"PASS": N_PASS, "WARN": N_WARN, "FAIL": N_FAIL},
    "submit_verdict": SUBMIT_VERDICT,
    "route_level": ROUTE_LEVEL,
    "route_name": ROUTE_NAME,
    "total_gmv": float(TOTAL_GMV),
    "total_gp": float(TOTAL_GP),
    "platform_fee": float(PLATFORM_FEE),
    "gross_margin": float(GROSS_MARGIN),
    "opex_total": float(OPEX_TOTAL),
    "operating_profit": float(OPERATING_PROFIT),
    "profit_rate": float(PROFIT_RATE),
    "ocf": float(OCF),
    "fcf": float(FCF),
    "cash_close": float(CASH_CLOSE),
    "cash_floor": float(CASH_FLOOR),
    "gmv_2026": float(GMV_2026),
    "profit_2026": float(PROFIT_26),
    "profit_2026_rate": float(PROFIT_26_RATE),
    "rev_bridge_delta": float(REV_DELTA),
    "profit_bridge_delta": float(PROFIT_DELTA),
    "channel_gmv": {c[0]: float(CH_GMV[c[0]]) for c in CHANNELS},
    "channel_gp": {c[0]: float(CH_GP[c[0]]) for c in CHANNELS},
    "category_gmv": {c[0]: float(CAT_GMV[c[0]]) for c in CATEGORIES},
    "category_gp": {c[0]: float(CAT_GP[c[0]]) for c in CATEGORIES},
    "sensitivity_deltas": {k: float(v) for k, v in SENS_DELTA.items()},
    "attachments": [ATT1, ATT2, ATT3, ATT4, ATT5],
    "deliverable": deliv_name,
    "assertions": {
        "matrix_rows_eq_30": n_detail == 30,
        "channel_rows_sum_to_target": all(
            q2(sum(MATRIX[(ch[0], c[0])]["gmv"] for c in CATEGORIES)) == CH_GMV[ch[0]]
            for ch in CHANNELS),
        "col_sums_eq_row_sums": q2(sum(CAT_GMV.values())) == TOTAL_GMV
            and q2(sum(CAT_GP.values())) == TOTAL_GP,
        "pl_gross_margin": GROSS_MARGIN == q2(TOTAL_GP - PLATFORM_FEE),
        "pl_profit": OPERATING_PROFIT == q2(GROSS_MARGIN - OPEX_TOTAL),
        "opex_rate_total": OPEX_RATE27 == D("0.255"),
        "cash_close_ge_floor": CASH_CLOSE >= CASH_FLOOR,
        "rev_bridge_closed": REV_BRIDGE_SUM == REV_DELTA,
        "profit_bridge_closed": PROFIT_BRIDGE_SUM == PROFIT_DELTA,
        "submit_counts": (N_OK, N_VERSION_BAD, N_MISSING) == (58, 12, 2),
        "signoff_counts": (N_SIGNOFF_AGREE, N_SIGNOFF_COND) == (5, 1),
        "check_verdicts": (N_PASS, N_WARN, N_FAIL) == (7, 1, 2),
        "route_is_l3": ROUTE_LEVEL == 3,
        "sens_count": len(SENS) == 8,
        "trace_count": len(TRACE) == 14,
        "risk_count": len(RISKS) == 10,
    },
}
# 公式缓存核对（节点计数 + 回读缓存值比对）
formula_nodes = 0
cached_formula_nodes = 0
for wsx in wb2.worksheets:
    wsv = wbv[wsx.title]
    for row in wsx.iter_rows():
        for cell in row:
            if isinstance(cell.value, str) and cell.value.startswith("="):
                formula_nodes += 1
                if wsv.cell(row=cell.row, column=cell.column).value is not None:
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
for _p in [os.path.join(ATT, f) for f in os.listdir(ATT) if f.endswith(".xlsx")] + [deliv_path]:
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

# ============================================================
# 十七、spec.json（P2 meta_hit=false，无 ability 预置）
# ============================================================
ATT_FILES = [ATT1, ATT2, ATT3, ATT4, ATT5]
ATTACH_LIST = "；".join(ATT_FILES)
fmt_amt = lambda x: f"{float(x):,.2f}"
top_ch = max(CHANNELS, key=lambda c: CH_GMV[c[0]])
top_cat = max(CATEGORIES, key=lambda c: CAT_GMV[c[0]])
ch_name = {c[0]: c[1] for c in CHANNELS}
cat_name = {c[0]: c[1] for c in CATEGORIES}

prompt = f"""你是{ENTITY}（{LEGAL_ENTITY}）财务共享中心预算管理组的资深预算审批专家。公司2027年度经营预算已进入管理层审批提交环节：财务、渠道运营、商品、供应链、营销、客服6个部门的预算包已按版本{VERSION_SUBMIT}归集完毕，需要完成提交前核对并输出可流转的经营预算审批包。请仅依据附件01-05独立完成核对，不要使用外部资料。

必须完成的工作：
1. 按附件01口径核对提交版本一致性：全部有效提交项必须声明{VERSION_SUBMIT}，识别版本不符项与缺失项，输出72项应交清单的逐项核对结果。
2. 核对预算勾稽：5渠道×6品类=30格矩阵的行合计=渠道GMV目标、列合计=分品类预算、全公司合计=收入目标；再核对损益表「收入-采购成本-平台费-五项费用=经营利润」逐级勾稽，差异必须=0.00元。
3. 完成P&L与现金流测算：商品毛利额、平台佣金及支付手续费、营业毛利、五项运营费用、经营利润、利润率，以及经营现金流、自由现金流、期末现金余额与最低现金安全线校验。
4. 复核两座差异桥：收入桥（2026实际→2027预算）五项驱动合计与变动额闭合；利润桥按七项损益行变动分解，合计=经营利润变动额，尾差=0.00元。
5. 按附件04情景定义完成8项敏感性分析，输出各情景利润变动额与情景后利润。
6. 核对部门会签完整性（6部门）与合规检查10项（版本一致性、附件完整性、收入/P&L勾稽、现金流安全线、差异桥闭合、会签完整性、审批路由匹配、留痕时间戳、提交权限），给出PASS/WARN/FAIL判定。
7. 按附件05路由规则实算审批层级：应达层级=满足条件的最高层级，核对与管理层计划路由是否一致；校验全部提交人职务权限。
8. 生成《{deliv_name}》结构化Excel审批包，包含提交清单、缺失项清单、审批摘要、留痕时间戳与风险预案汇总；交付物须含真实Excel公式（SUM/SUMIFS/COUNTIFS/IF/ROUND等）与可回读缓存值，关键汇总可由明细逐层复算。

注意：附件02中供应链部版本声明、客服部与营销中心的缺失状态、营销中心会签条件均为输入事实，必须如实识别，不得假设全部提交有效。金额保留2位小数、比率保留6位小数。"""

steps = [
    "读取附件01-05，锁定提交版本V2.0、72项必交口径、5渠道×6品类矩阵、费率参数、关键假设与审批路由规则。",
    "按附件02逐项核对72行提交明细：统计已提交/缺失/版本不符，识别供应链部V1.1版本异常与2项缺失，汇总6部门会签结论。",
    "按附件03矩阵实算分渠道与分品类预算：30格GMV×商品毛利率得毛利额，行列双向汇总并与渠道目标勾稽。",
    "按费率参数实算P&L：平台费=Σ渠道GMV×费率，五项费用=收入×费率，得营业毛利、经营利润与利润率；再算现金流三件套与安全线校验。",
    "复核收入差异桥五项驱动闭合与利润差异桥七项损益行变动分解，尾差必须=0.00元。",
    "按附件04情景定义实算8项敏感性分析的利润变动额。",
    "执行10项合规检查与审批路由判定：版本/完整性FAIL、会签WARN、其余PASS；路由应达L3总经理审批。",
    "汇总生成审批包：提交清单、缺失项、审批摘要、留痕时间戳、风险预案，落成8表结构化Excel并做公式缓存与语义复算核验。",
]

golden = f"""已完成{ENTITY}2027年度经营预算审批提交核对，交付文件为《{deliv_name}》。本次核对基于6部门{N_SUBMIT}项预算包资料（5渠道×6品类矩阵、费率参数、关键假设、差异桥与审批规范），未引入外部数据。

一、提交清单与缺失项
- 应交{N_SUBMIT}项（6部门×12必交项），有效提交{N_OK}项、缺失{N_MISSING}项、版本不符{N_VERSION_BAD}项。
- 缺失项：客服部「风险预案」（R11）、营销中心「敏感性分析」（R10）。
- 版本异常：供应链部12项预算包全部声明{VERSION_PREV}，须按{VERSION_SUBMIT}重报。
- 会签：6部门全部会签，同意{N_SIGNOFF_AGREE}项、有条件同意{N_SIGNOFF_COND}项（营销中心，条件=补交敏感性分析后复核）。

二、预算勾稽与P&L
- 收入{fmt_amt(TOTAL_GMV)}元：分渠道5渠道合计=分品类6品类合计=损益表收入，三层勾稽差0.00元；30格矩阵行列闭合。
- 商品毛利额{fmt_amt(TOTAL_GP)}元、平台佣金及支付手续费{fmt_amt(PLATFORM_FEE)}元、营业毛利{fmt_amt(GROSS_MARGIN)}元、运营费用{fmt_amt(OPEX_TOTAL)}元（费率合计25.5%）、经营利润{fmt_amt(OPERATING_PROFIT)}元、利润率{pct6_percent(OPERATING_PROFIT, TOTAL_GMV)}。
- 现金流：经营现金流{fmt_amt(OCF)}元、自由现金流{fmt_amt(FCF)}元、期末现金{fmt_amt(CASH_CLOSE)}元≥安全线{fmt_amt(CASH_FLOOR)}元，校验达标。

三、差异桥与敏感性
- 收入桥：2026实际{fmt_amt(GMV_2026)}元→2027预算{fmt_amt(TOTAL_GMV)}元，变动{fmt_amt(REV_DELTA)}元由新品/渠道结构/价格结构/复购/竞争五项驱动闭合，尾差0.00元。
- 利润桥：利润变动{fmt_amt(PROFIT_DELTA)}元由七项损益行变动精确分解（2026利润{fmt_amt(PROFIT_26)}元→2027利润{fmt_amt(OPERATING_PROFIT)}元），闭合。
- 敏感性8情景：最不利组合情景（收入-5%且毛利率-1pp）利润变动{fmt_amt(SENS_DELTA['S08'])}元；单因素最大冲击为关税情景{fmt_amt(SENS_DELTA['S07'])}元。

四、合规检查与审批路由
- 10项合规检查：PASS {N_PASS}项、WARN {N_WARN}项（会签有条件）、FAIL {N_FAIL}项（版本一致性、附件完整性）。
- 审批路由：应达层级L3总经理审批（收入{TOTAL_GMV/100000000:.2f}亿命中≥2亿档），与管理层计划一致；L4董事会备案未触发；全部提交人职务为经理/总监级，权限合规。
- 审批结论：暂缓提交、待补正后流转——补正2项缺失+供应链部按V2.0重报后，按L3总经理审批节点流转。全程14条留痕时间戳完整。"""

long_attach1 = "5份附件分别承载预算编制任务与版本总账、6部门×12项提交明细与会签意见、5渠道×6品类预算矩阵与损益参数、14项关键假设与8项敏感性情景、差异桥测算与10项风险预案及审批路由合规规范。预算勾稽、版本核对、完整性判定、路由实算必须跨附件关联提交状态、矩阵数据、费率参数与规则，缺少任一附件都无法唯一复算，故必须作为长附件提供。"
long_attach2 = "理想回复附件是完整Excel经营预算审批包，内含30格矩阵双向勾稽、P&L与现金流实算、收入/利润双差异桥闭合、8项敏感性情景、72行提交明细核对、10项合规检查、审批路由判定与14条留痕时间戳，并使用真实公式与缓存值支撑复算；仅文本回复无法承载逐项证据链与勾稽验证，故必须提供。"

rubrics = [
    [
        "提交范围与版本口径识别",
        "正确识别本次审批提交版本FY2027-BUD-V2.0、预算年度2027、6个提交部门（财务/渠道运营/商品/供应链/营销/客服）、5渠道×6品类矩阵粒度与72项必交口径（每部门12项），不混入滚动预测或其他版本口径。",
        "审批提交的首要控制点是批次边界与版本口径；版本错用或范围错配会使全部下游核对失真。",
        "附件01「版本注册表」「任务总账」「必交项定义」；交付物「部门提交与会签核对」明细区。",
        "应交72项=6部门×12项；提交版本=V2.0；矩阵=5×6=30格；计数容差0。",
        "部门顺序、必交项排序可调整，但版本号、部门集合、12项清单不得改变；V1.0/V1.1仅作历史版本识别。",
        "把V1.1当作有效提交版本、漏掉供应链部版本异常、把6部门写成5个或把30格写成其他粒度，均为核心失败。",
    ],
    [
        "缺失项与版本一致性核对",
        "逐项核对72行提交明细，正确得出：有效提交58项、缺失2项（客服部R11风险预案、营销中心R10敏感性分析）、版本不符12项（供应链部全部误用V1.1），并在缺失项清单中点名。",
        "完整性核对是审批放行的硬闸门；漏报缺失或把版本不符当已提交，会让不完整预算包进入管理层。",
        "附件02「提交明细」72行；交付物「部门提交与会签核对」汇总区与「审批包总览」异常清单。",
        f"缺失=2项、版本不符=12项、有效提交=58项；合计72闭合，容差0。",
        "缺失项可表述为清单或按部门归纳，但两项内容（客服风险预案、营销敏感性分析）不得遗漏或张冠李戴。",
        "只报总数不点名缺失项、把版本不符计入有效提交、漏掉供应链部12项版本异常、把缺失误判为已提交，均为核心失败。",
    ],
    [
        "分渠道分品类预算勾稽",
        "按30格矩阵实算：每格毛利额=GMV×商品毛利率（ROUND_HALF_UP 2位）；渠道行合计=渠道GMV目标（合计{fmt_amt(TOTAL_GMV)}元）、品类列合计=分品类预算、全公司合计三层勾稽差=0.00元。",
        "矩阵是预算数据的最小颗粒度；行列双向勾稽能同时验证渠道目标与品类结构两个口径。",
        "附件03「预算矩阵」「分渠道预算」「分品类预算」；交付物「渠道品类预算矩阵」明细与汇总区。",
        f"矩阵30格；GMV合计{fmt_amt(TOTAL_GMV)}元；毛利额合计{fmt_amt(TOTAL_GP)}元；勾稽差0.00元。",
        "格内毛利率允许在基准±0.8pp内波动；渠道/品类合计顺序可调整，但合计值必须精确一致。",
        "行合计≠渠道目标、列合计≠全公司合计、毛利额直接写死不乘毛利率、漏算尾格残差，均为核心失败。",
    ],
    [
        "P&L与现金流测算",
        f"实算损益链：商品毛利{fmt_amt(TOTAL_GP)}元、平台费{fmt_amt(PLATFORM_FEE)}元、营业毛利{fmt_amt(GROSS_MARGIN)}元、五项费用{fmt_amt(OPEX_TOTAL)}元（合计费率25.5%）、经营利润{fmt_amt(OPERATING_PROFIT)}元、利润率{pct6_percent(OPERATING_PROFIT, TOTAL_GMV)}；现金流得经营现金流{fmt_amt(OCF)}元、自由现金流{fmt_amt(FCF)}元、期末现金{fmt_amt(CASH_CLOSE)}元并通过安全线校验。",
        "P&L是预算包核心结论；费率口径、平台费分渠道计提、现金流三段式（经营-资本开支-期末余额）任一环节错都导致利润失真。",
        "附件03「损益参数」「2026实际基数」；附件04「现金流参数」；交付物「损益预算表」。",
        f"经营利润{fmt_amt(OPERATING_PROFIT)}元、利润率{pct6_percent(OPERATING_PROFIT, TOTAL_GMV)}、期末现金{fmt_amt(CASH_CLOSE)}元；金额容差0.00元。",
        "费用可合并列示但五项费率须可溯；现金流顺序（经营现金流→减资本开支→加期初）不得颠倒。",
        "平台费按统一费率而非分渠道、费用率用错基数（如用毛利而非收入）、现金流漏加折旧摊销或减营运资金变动方向写反，均为核心失败。",
    ],
    [
        "预算差异桥复核",
        f"收入桥：2026实际{fmt_amt(GMV_2026)}元→2027预算{fmt_amt(TOTAL_GMV)}元，变动{fmt_amt(REV_DELTA)}元由五项驱动闭合、尾差0.00元；利润桥：{fmt_amt(PROFIT_26)}元→{fmt_amt(OPERATING_PROFIT)}元，变动{fmt_amt(PROFIT_DELTA)}元由七项损益行变动精确分解闭合。",
        "差异桥回答「预算为什么变」；闭合性是桥接可信度的硬指标，分解口径必须与P&L行一致。",
        "附件05「收入差异桥」「利润差异桥口径」；交付物「预算差异桥」。",
        f"收入变动{fmt_amt(REV_DELTA)}元、利润变动{fmt_amt(PROFIT_DELTA)}元；两桥尾差=0.00元，容差0。",
        "收入桥驱动可表述为量/价/结构/复购/竞争组合，但合计必须等于收入变动；利润桥可用损益行分解或等价驱动分解。",
        "桥不闭合仍判通过、利润桥漏项导致合计≠利润变动、把2026实际值当2027预算值、尾差用四舍五入掩盖，均为核心失败。",
    ],
    [
        "敏感性分析执行",
        "按附件04八项情景逐项实算利润变动额与情景后利润：收入±5%、商品毛利率±1pp、费用率+1pp、平台费率+0.5pp、关税-2pp、组合情景；最不利组合情景利润变动-4,057,205.68元。",
        "敏感性分析是预算韧性的量化表达；情景参数必须与附件04定义一一对应，计算须复用P&L模型口径。",
        "附件04「敏感性情景」；交付物「敏感性分析」表。",
        f"8情景齐全；组合情景利润变动{fmt_amt(SENS_DELTA['S08'])}元、关税情景{fmt_amt(SENS_DELTA['S07'])}元；金额容差0.01元。",
        "情景可增删非核心项，但附件04定义的8项必须全覆盖；利润变动方向与参数变动方向必须一致。",
        "漏做组合情景、利润变动方向写反、用绝对值代替带符号变动、敏感性结果与P&L基准利润不衔接，均为核心失败。",
    ],
    [
        "会签与合规检查判定",
        "执行10项合规检查并给出判定：版本一致性FAIL（供应链12项V1.1）、附件完整性FAIL（缺失2项）、会签完整性WARN（营销有条件同意）、其余7项PASS；判定须有公式或逐项依据支撑。",
        "合规检查是审批包的质量闸门；WARN/FAIL必须如实呈现而非全部PASS，判定依据要可回查。",
        "附件02「提交明细」「部门会签」；附件05「合规检查规范」；交付物「合规检查与审批路由」。",
        "10项检查齐全；判定分布PASS 7/WARN 1/FAIL 2；容差0。",
        "检查项可合并表述但10个主题（版本/完整性/收入勾稽/P&L勾稽/现金流/差异桥/会签/路由/留痕/权限）不得缺项。",
        "全部判PASS掩盖异常、把WARN写成FAIL或反之、检查项缺漏、判定无依据，均为核心失败。",
    ],
    [
        "审批路由与权限核对",
        f"按附件05路由规则实算：L2触发（收入≥1亿）、L3触发（收入≥2亿）、L4未触发（收入<{TOTAL_GMV/100000000:.0f}亿档未达8亿），应达层级=L3总经理审批，与管理层计划一致；6部门提交人职务均为经理/总监级，权限合规。",
        "路由决定预算包流向哪一级审批；层级判定必须由金额/利润阈值规则推导而非拍脑袋，权限校验防止越权提交。",
        "附件05「审批路由规则」；附件02「提交明细」职务列；交付物「合规检查与审批路由」路由块。",
        f"应达层级=L3、路由名称=总经理审批、L4未触发；权限违规数=0；容差0。",
        "路由表述可写L1-L4或层级名称，但触发条件引用的收入/利润阈值不得改动。",
        "路由级别与金额档不匹配、把L4误触发、忽略职务权限校验、只写结论不给触发条件推导，均为核心失败。",
    ],
    [
        "留痕时间戳与审批摘要完整性",
        "输出完整留痕链：V1.0/V1.1/V2.0版本节点、提交窗口、6部门提交时间（最晚客服部2027-01-08 17:30）、清单生成核对、L2/L3审批计划节点；审批摘要须含提交规模、勾稽结论、缺失项、路由与补正要求。",
        "留痕是审批包可审计性的基础；时间戳缺失或摘要缺关键结论会使包无法流转追溯。",
        "交付物「审批摘要与留痕」表；附件02提交时间列。",
        "留痕节点≥10条且含版本/提交/核对/审批四类；摘要含缺失项与路由结论；容差0。",
        "时间戳可精确到分钟或日期级，但版本冻结、窗口开关、各部门提交、核对生成、审批节点不得缺环。",
        "只写结论无时间戳、漏掉供应链部版本异常的留痕备注、摘要缺补正要求或路由结论，均为核心失败。",
    ],
    [
        "交付物结构、真实公式与可复算性（加分项）",
        "交付物为单一xlsx，含审批包总览、损益预算表、渠道品类预算矩阵、预算差异桥、敏感性分析、部门提交与会签核对、合规检查与审批路由、审批摘要与留痕8张工作表；关键汇总、勾稽差异、检查判定、路由推导使用真实Excel公式（SUM/SUMIFS/COUNTIFS/IF/ROUND等）并保留可回读缓存值，重算结果与缓存一致。",
        "交付物是审批包的唯一载体；公式化使每个结论可由附件独立复算，是审批底稿可审计性的硬要求。加分项考察从算得对到可复核的完整度。",
        "交付物全部8表；tmp/stats.json「formula_verification」。",
        "8表齐全；公式单元格数百个且缓存回读零误差；语义复核零误差；金额2位小数、比率6位小数。",
        "汇总指标允许用公式引用明细区；判定文字允许用IF公式或常量但须与阈值口径一致；缓存值必须等于公式真实计算结果。",
        "只放静态数值无公式、公式引用错列错行、缓存值与公式结果不符、缺少留痕或风险预案表、比率小数位不足6位，均为核心失败。",
    ],
]

spec = {
    "tid": TID,
    "s2": "年度预算与滚动预测工作流",
    "s3": "提交经营预算审批",
    "industry": "零售电商",
    "meta_hit": False,
    "skill_desc": "",
    "roles": "",
    "ability": "待领题后按平台技能能力选项勾选（spec-pending）",
    "ability_pick": [],
    "qualification": "8年以上快消电商财务预算与经营分析经验，主导过年度预算编制、分渠道分品类预算矩阵搭建、预算差异桥、敏感性分析、合规检查与多级审批流转；熟悉GMV收入口径、商品毛利率、平台佣金分渠道计提、现金流三段式测算和Excel实算底稿，能够把6部门预算包核对转化为可审计的经营预算审批包。",
    "prompt": prompt,
    "attach_list": ATTACH_LIST,
    "long_attach1": long_attach1,
    "steps": steps,
    "golden": golden,
    "deliverable": deliv_name,
    "long_attach2": long_attach2,
    "rubrics": rubrics,
    "online": False,
    "difficulty": "high",
    "position": "预算编制与经营分析专家",
}
assert len(spec["rubrics"]) == 10 and all(len(x) == 7 for x in spec["rubrics"])
assert spec["meta_hit"] is False
with open(os.path.join(TMP, "stats.json"), "w", encoding="utf-8") as f:
    json.dump(stats, f, ensure_ascii=False, indent=2, default=str)
with open(os.path.join(TMP, "spec.json"), "w", encoding="utf-8") as fo:
    json.dump(spec, fo, ensure_ascii=False, indent=1)
print("stats.json + spec.json written")
print("ALL DONE")

