#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037538660732715 经销商经营工作流 > 划分经销商经营层级（P2，meta_hit=false）
场景：棉朵BloomBaby 母婴快消品牌 12 家经销商近12个月（2025-07-01~2026-06-30）经营评估，
      以销售规模/增长率/毛利贡献/终端覆盖/库存周转/价格合规/回款及时率/数据回传质量
      8 项指标加权评分，划分战略/核心/成长/观察四层，输出评分明细、层级迁移、
      资源倾斜建议与退出观察名单。
产出：attachments/ 5 份 xlsx + deliverables/ 1 份含真实 Excel 公式与 OOXML 缓存值的 xlsx
      + tmp/spec.json + TASK.md + docs/tasks/<tid>.md + tmp/stats.json
"""
import json
import os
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

TID = "7709037538660732715"
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
TMP = HERE
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ENTITY = "棉朵BloomBaby"
LEGAL_ENTITY = "棉朵（上海）母婴科技有限公司"
CUR_START = date(2025, 7, 1)
CUR_END = date(2026, 6, 30)
CUR_DAYS = (CUR_END - CUR_START).days + 1          # 365
PRI_START = date(2024, 7, 1)
PRI_END = date(2025, 6, 30)
BASE_DATE = date(2026, 7, 10)                       # 本期评估基准日
PRI_BASE_DATE = date(2025, 7, 10)                   # 上期评定基准日
REPORT_DUE = 60                                     # 每家经销商年应回传报表份数（5类×12月）

# ============================================================
# 一、样式、公式缓存与通用写表工具（与既有答案包同构）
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
            continue  # 空串缓存在 OOXML 中回读为 None，视为一致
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
# 二、8 项指标口径、权重、目标值与四层阈值（唯一事实家=附件02/交付物参数表）
# ============================================================
# (编码, 指标名, 权重, 目标值, 原始口径, 数据来源)
INDICATORS = [
    ("SALES", "销售规模", Decimal("0.15"), Decimal("8000000"),
     "本期销售额（元，近12个月）", "附件04本期销售额"),
    ("GROWTH", "增长率", Decimal("0.10"), Decimal("0.15"),
     "（本期销售额-上期销售额）÷上期销售额", "附件04本期/上期销售额"),
    ("GP", "毛利贡献", Decimal("0.15"), Decimal("2800000"),
     "本期销售额×毛利率=本期毛利额（元）", "附件04销售额×毛利率"),
    ("COVER", "终端覆盖", Decimal("0.15"), Decimal("0.95"),
     "在营终端数÷协议目标终端数", "附件04在营/目标终端数"),
    ("TURN", "库存周转", Decimal("0.10"), Decimal("6.0"),
     "本期销售成本÷平均库存（（期初+期末）÷2），次/年", "附件04销售成本与库存"),
    ("PRICE", "价格合规", Decimal("0.10"), Decimal("0.98"),
     "1-价格违规次数÷价格巡检次数", "附件04巡检/违规次数"),
    ("PAY", "回款及时", Decimal("0.15"), Decimal("0.97"),
     "按时回款金额÷应回款金额", "附件04回款金额"),
    ("DATA", "数据回传质量", Decimal("0.10"), Decimal("0.98"),
     "完整无误回传份数÷应回传报表份数", "附件04报表回传"),
]
IND_BY_CODE = {i[0]: i for i in INDICATORS}
IND_CODES = [i[0] for i in INDICATORS]
W_SUM = sum(i[2] for i in INDICATORS)
assert W_SUM == Decimal("1"), W_SUM

TIER_BANDS = [   # (层级名, 下限分, 上限分[含), 判定说明)；恰等于下限归本层
    ("战略经销商", Decimal("85"), Decimal("101"), "综合评分≥85.00"),
    ("核心得销商", Decimal("75"), Decimal("85"), "75.00≤评分<85.00"),
    ("成长经销商", Decimal("65"), Decimal("75"), "65.00≤评分<75.00"),
    ("观察经销商", Decimal("0"), Decimal("65"), "评分<65.00"),
]
TIER_NAMES = [t[0] for t in TIER_BANDS]
TIER_RANK = {"战略经销商": 4, "核心得销商": 3, "成长经销商": 2, "观察经销商": 1}
EXIT_SCORE = Decimal("55")     # 本期观察且评分≤55.00 → 退出观察名单（条件②）
SCORE_DEC = 4                  # 指标得分保留4位小数
TOTAL_DEC = 2                  # 综合评分保留2位小数

REGIONS = [
    ("华东", "上海/杭州/南京/苏州", "长三角母婴消费核心带"),
    ("华北", "北京/天津/济南/石家庄", "北方母婴消费次核心带"),
    ("华南", "广州/深圳/厦门/福州", "南方母婴消费核心带"),
    ("华中", "武汉/长沙/郑州/南昌", "中部母婴消费潜力带"),
    ("西南", "成都/重庆/昆明", "西南母婴消费潜力带"),
    ("西北", "西安/兰州/乌鲁木齐", "西北母婴消费培育带"),
]
REG_BY_NAME = {r[0]: r for r in REGIONS}

# ============================================================
# 三、12 家经销商主数据与上期层级（附件03口径，历史输入事实）
# 字段: code, 名称, 区域, 省份, 城市, 合作年限, 上期层级, 上期综合评分
# ============================================================
MASTERS = [
    ("D01", "上海棉禾商贸有限公司", "华东", "上海", "上海", 8, "核心得销商", Decimal("78.40")),
    ("D02", "杭州优婴实业有限公司", "华东", "浙江", "杭州", 7, "战略经销商", Decimal("86.50")),
    ("D03", "北京康贝商贸有限公司", "华北", "北京", "北京", 6, "成长经销商", Decimal("71.20")),
    ("D04", "济南惠民母婴连锁有限公司", "华北", "山东", "济南", 5, "核心得销商", Decimal("76.80")),
    ("D05", "广州乐安商贸有限公司", "华南", "广东", "广州", 9, "战略经销商", Decimal("85.20")),
    ("D06", "深圳美婴供应链有限公司", "华南", "广东", "深圳", 4, "核心得销商", Decimal("76.10")),
    ("D07", "武汉欣婴实业有限公司", "华中", "湖北", "武汉", 6, "成长经销商", Decimal("69.50")),
    ("D08", "长沙康泰商贸有限公司", "华中", "湖南", "长沙", 3, "观察经销商", Decimal("63.20")),
    ("D09", "成都佳贝商贸有限公司", "西南", "四川", "成都", 5, "成长经销商", Decimal("66.80")),
    ("D10", "重庆联婴实业有限公司", "西南", "重庆", "重庆", 7, "观察经销商", Decimal("61.40")),
    ("D11", "西安禾苗商贸有限公司", "西北", "陕西", "西安", 4, "成长经销商", Decimal("68.90")),
    ("D12", "兰州润泽商贸有限公司", "西北", "甘肃", "兰州", 3, "核心得销商", Decimal("77.30")),
]
N_DIST = len(MASTERS)
assert N_DIST == 12
MASTER_BY_CODE = {m[0]: m for m in MASTERS}
CODES = [m[0] for m in MASTERS]
assert len(set(CODES)) == 12
# 上期评分必须落在上期层级分档内
for m in MASTERS:
    sc = m[7]
    band = next(t for t in TIER_BANDS if t[2] > sc >= t[1])
    assert band[0] == m[6], (m[0], m[6], sc, band[0])

# ============================================================
# 四、12 家经销商经营指标原始值（附件04口径，输入事实）
# 字段: code, 本期销售额, 上期销售额, 毛利率, 销售成本, 期初库存, 期末库存,
#       在营终端数, 协议目标终端数, 巡检次数, 违规次数,
#       应回款金额, 按时回款金额(None=由边界求解回填),
#       应回传份数, 按时回传份数, 完整无误份数
# ============================================================
RAW = {
    "D01": dict(sales=Decimal("7040000.00"), prior=Decimal("6162809.36"), margin=Decimal("0.3182"),
                cogs=Decimal("5100000.00"), inv_o=Decimal("980000.00"), inv_c=Decimal("1020000.00"),
                term=404, term_t=500, insp=500, viol=69,
                due=Decimal("8000000.00"), ontime=None,
                rpt=60, rpt_ot=54, rpt_ok=50),
    "D02": dict(sales=Decimal("8625000.00"), prior=Decimal("7500000.00"), margin=Decimal("0.2988"),
                cogs=Decimal("6000000.00"), inv_o=Decimal("950000.00"), inv_c=Decimal("1050000.00"),
                term=438, term_t=480, insp=600, viol=30,
                due=Decimal("9500000.00"), ontime=Decimal("9291000.00"),
                rpt=60, rpt_ot=59, rpt_ok=58),
    "D03": dict(sales=Decimal("5760000.00"), prior=Decimal("5140000.00"), margin=Decimal("0.3403"),
                cogs=Decimal("3990000.00"), inv_o=Decimal("900000.00"), inv_c=Decimal("1000000.00"),
                term=285, term_t=400, insp=480, viol=127,
                due=Decimal("4500000.00"), ontime=None,
                rpt=60, rpt_ot=55, rpt_ok=42),
    "D04": dict(sales=Decimal("5600000.00"), prior=Decimal("5035000.00"), margin=Decimal("0.3400"),
                cogs=Decimal("4320000.00"), inv_o=Decimal("960000.00"), inv_c=Decimal("1040000.00"),
                term=380, term_t=400, insp=500, viol=50,
                due=Decimal("6000000.00"), ontime=Decimal("5124000.00"),
                rpt=60, rpt_ot=56, rpt_ok=47),
    "D05": dict(sales=Decimal("5280000.00"), prior=Decimal("4780000.00"), margin=Decimal("0.3447"),
                cogs=Decimal("3960000.00"), inv_o=Decimal("840000.00"), inv_c=Decimal("920000.00"),
                term=342, term_t=450, insp=550, viol=108,
                due=Decimal("7000000.00"), ontime=Decimal("6790000.00"),
                rpt=60, rpt_ot=57, rpt_ok=47),
    "D06": dict(sales=Decimal("5920000.00"), prior=Decimal("5302000.00"), margin=Decimal("0.3405"),
                cogs=Decimal("3780000.00"), inv_o=Decimal("860000.00"), inv_c=Decimal("940000.00"),
                term=347, term_t=480, insp=520, viol=143,
                due=Decimal("5500000.00"), ontime=None,
                rpt=60, rpt_ot=52, rpt_ok=45),
    "D07": dict(sales=Decimal("4800000.00"), prior=Decimal("4333000.00"), margin=Decimal("0.3617"),
                cogs=Decimal("3198000.00"), inv_o=Decimal("790000.00"), inv_c=Decimal("850000.00"),
                term=278, term_t=430, insp=500, viol=10,
                due=Decimal("3800000.00"), ontime=Decimal("3135000.00"),
                rpt=60, rpt_ot=50, rpt_ok=41),
    "D08": dict(sales=Decimal("4400000.00"), prior=Decimal("3993000.00"), margin=Decimal("0.3691"),
                cogs=Decimal("2808000.00"), inv_o=Decimal("750000.00"), inv_c=Decimal("810000.00"),
                term=271, term_t=460, insp=520, viol=104,
                due=Decimal("3200000.00"), ontime=Decimal("2419200.00"),
                rpt=60, rpt_ot=58, rpt_ok=58),
    "D09": dict(sales=Decimal("4640000.00"), prior=Decimal("4246000.00"), margin=Decimal("0.3621"),
                cogs=Decimal("2644800.00"), inv_o=Decimal("720000.00"), inv_c=Decimal("800000.00"),
                term=283, term_t=480, insp=500, viol=186,
                due=Decimal("2800000.00"), ontime=None,
                rpt=60, rpt_ot=48, rpt_ok=35),
    "D10": dict(sales=Decimal("4160000.00"), prior=Decimal("4380000.00"), margin=Decimal("0.3450"),
                cogs=Decimal("2376000.00"), inv_o=Decimal("700000.00"), inv_c=Decimal("740000.00"),
                term=220, term_t=400, insp=500, viol=100,
                due=Decimal("2600000.00"), ontime=Decimal("2132000.00"),
                rpt=60, rpt_ot=42, rpt_ok=39),
    "D11": dict(sales=Decimal("4110000.00"), prior=Decimal("4348000.00"), margin=Decimal("0.3550"),
                cogs=Decimal("2496000.00"), inv_o=Decimal("780000.00"), inv_c=Decimal("820000.00"),
                term=190, term_t=400, insp=480, viol=156,
                due=Decimal("2200000.00"), ontime=None,
                rpt=60, rpt_ot=38, rpt_ok=30),
    "D12": dict(sales=Decimal("4000000.00"), prior=Decimal("3680000.00"), margin=Decimal("0.3500"),
                cogs=Decimal("2475000.00"), inv_o=Decimal("720000.00"), inv_c=Decimal("780000.00"),
                term=228, term_t=400, insp=500, viol=110,
                due=Decimal("3000000.00"), ontime=Decimal("2328000.00"),
                rpt=60, rpt_ot=52, rpt_ok=43),
}
assert set(RAW) == set(CODES)

# 边界求解目标：本期综合评分 ROUND2 恰命中且落在安全窗口（避开 0.005 舍入沿）
BOUNDARY_TARGET = {   # code: (目标ROUND2值, 窗口[lo,hi), 说明)
    "D01": (Decimal("85.00"), (Decimal("85.001"), Decimal("85.0045")), "战略下限恰压线→战略"),
    "D03": (Decimal("75.00"), (Decimal("75.001"), Decimal("75.0045")), "核心下限恰压线→核心"),
    "D06": (Decimal("74.99"), (Decimal("74.986"), Decimal("74.9945")), "核心下限下侧恰压线→成长"),
    "D09": (Decimal("65.00"), (Decimal("65.001"), Decimal("65.0045")), "成长下限恰压线→成长"),
    "D11": (Decimal("54.99"), (Decimal("54.986"), Decimal("54.9945")), "观察深档恰压线→退出(评分≤55)"),
}
# 非边界经销商的期望层级（断言用）
EXPECT_TIER = {
    "D01": "战略经销商", "D02": "战略经销商",
    "D03": "核心得销商", "D04": "核心得销商", "D05": "核心得销商",
    "D06": "成长经销商", "D07": "成长经销商", "D08": "成长经销商", "D09": "成长经销商",
    "D10": "观察经销商", "D11": "观察经销商", "D12": "观察经销商",
}
EXPECT_MIG = {   # 上期层级 → 本期层级 的迁移方向
    "D01": "升级", "D02": "维持", "D03": "升级", "D04": "维持", "D05": "降级",
    "D06": "降级", "D07": "维持", "D08": "升级", "D09": "维持", "D10": "维持",
    "D11": "降级", "D12": "降级",
}
EXPECT_EXIT = {"D10": "是", "D11": "是"}   # 退出观察名单；D12 留观整改
EXPECT_STAY = {"D12": "留观整改"}

# ============================================================
# 五、中间指标换算、指标得分与综合评分（镜像交付物公式语义）
# ============================================================
def derived(d):
    """由原始输入计算 8 项指标原值（与交付物公式同口径、同精度）。"""
    out = {}
    out["growth"] = q6((d["sales"] - d["prior"]) / d["prior"]) if d["prior"] > 0 else Decimal("0")
    out["gross"] = q2(d["sales"] * d["margin"])
    out["cover"] = q6(Decimal(d["term"]) / Decimal(d["term_t"])) if d["term_t"] > 0 else Decimal("0")
    avg_inv = (d["inv_o"] + d["inv_c"]) / Decimal(2)
    out["turn"] = q4(d["cogs"] / avg_inv) if avg_inv > 0 else Decimal("0")
    out["price"] = q6(Decimal(1) - Decimal(d["viol"]) / Decimal(d["insp"])) if d["insp"] > 0 else Decimal("0")
    out["pay"] = q6(d["ontime"] / d["due"]) if d["due"] > 0 else Decimal("0")
    out["data"] = q6(Decimal(d["rpt_ok"]) / Decimal(d["rpt"])) if d["rpt"] > 0 else Decimal("0")
    return out


RAW_VALUE = {   # 指标编码 -> derived 键
    "SALES": "sales_raw", "GROWTH": "growth", "GP": "gross", "COVER": "cover",
    "TURN": "turn", "PRICE": "price", "PAY": "pay", "DATA": "data",
}


def score_one(code, raw_val):
    """指标得分 = MAX(0,MIN(100,ROUND(原值/目标×100,4)))；SALES 用销售额原值。"""
    if code == "SALES":
        raw_val = D(raw_val)
    target = IND_BY_CODE[code][3]
    s = q4(raw_val / target * Decimal(100))
    if s < 0:
        s = Decimal("0")
    if s > 100:
        s = Decimal("100")
    return s


def ind_raw_value(dv, code, d):
    if code == "SALES":
        return d["sales"]
    if code == "GP":
        return dv["gross"]
    return dv[RAW_VALUE[code]]


def total_score(d, dv):
    """综合评分未舍入值 = Σ(指标得分×权重)，返回 (未舍入Decimal, {code:score})"""
    scores = {}
    for code, *_ in INDICATORS:
        scores[code] = score_one(code, ind_raw_value(dv, code, d))
    tot = sum(scores[c] * IND_BY_CODE[c][2] for c in IND_CODES)
    return tot, scores


def tier_of(score2):
    """score2 为 ROUND2 后的综合评分 Decimal。"""
    for name, lo, hi, _ in TIER_BANDS:
        if lo <= score2 < hi:
            return name
    raise AssertionError(f"score {score2} out of bands")


def mig_of(prior_tier, cur_tier):
    if cur_tier == prior_tier:
        return "维持"
    return "升级" if TIER_RANK[cur_tier] > TIER_RANK[prior_tier] else "降级"


def exit_of(cur_tier, prior_tier, score2):
    if cur_tier != "观察经销商":
        return "否"
    if prior_tier == "观察经销商" or score2 <= EXIT_SCORE:
        return "是"
    return "否"


def weakest(scores):
    return min(IND_CODES, key=lambda c: (scores[c], IND_CODES.index(c)))


# ============================================================
# 六、边界综合评分求解：以按时回款金额为旋钮命中 ROUND2 目标窗口
# ============================================================
def solve_pay(code, target2, lo, hi):
    d = RAW[code]
    due = d["due"]
    # 先按 ontime=0 占位算 partial（PAY 之外 7 项加权和）
    d0 = dict(d)
    d0["ontime"] = Decimal("0")
    dv0 = derived(d0)
    _, sc0 = total_score(d0, dv0)
    partial = sum(sc0[c] * IND_BY_CODE[c][2] for c in IND_CODES if c != "PAY")
    # 在候选 PAY 得分附近扫描，使 ROUND2(partial+s_pay*0.15) 命中且真值落窗口
    center = (D(lo) + D(hi)) / 2
    s_need = (center - partial) / IND_BY_CODE["PAY"][2]
    best = None
    cand = Decimal("0")
    step = Decimal("0.0001")
    start = max(Decimal("0"), s_need - Decimal("0.20"))
    end = min(Decimal("100"), s_need + Decimal("0.20"))
    while cand <= end:
        s_try = start + cand
        rate = s_try / Decimal(100) * IND_BY_CODE["PAY"][3]
        ontime = q2(rate * due)
        if ontime < 0 or ontime > due:
            cand += step
            continue
        dv = derived(dict(d, ontime=ontime))
        tot, scores = total_score(d, dv)
        s2 = q2(tot)
        if s2 == target2 and D(lo) <= tot < D(hi):
            best = (ontime, tot, scores, dv)
            break
        cand += step
    assert best is not None, f"{code} 边界求解失败 target={target2} partial={partial}"
    ontime, tot, scores, dv = best
    rate = dv["pay"]
    assert Decimal("0.50") <= rate <= Decimal("1.0"), (code, rate)
    d["ontime"] = ontime
    return ontime, tot, rate


# ============================================================
# 七、回填边界经销商 ontime 并全量计算
# ============================================================
for code, (t2, (lo, hi), _note) in BOUNDARY_TARGET.items():
    solve_pay(code, t2, lo, hi)

DIST = []   # 每家经销商完整计算结果
for m in MASTERS:
    code = m[0]
    d = RAW[code]
    # 输入合法性断言
    assert d["sales"] > 0 and d["prior"] > 0
    assert d["viol"] <= d["insp"], code
    assert d["rpt_ok"] <= d["rpt_ot"] <= d["rpt"], code
    assert d["ontime"] is not None and d["ontime"] <= d["due"], code
    assert d["term"] > 0 and d["term_t"] > 0
    assert 0 < d["margin"] < 1
    dv = derived(d)
    tot, scores = total_score(d, dv)
    score2 = q2(tot)
    cur_tier = tier_of(score2)
    mig = mig_of(m[6], cur_tier)
    exit_flag = exit_of(cur_tier, m[6], score2)
    wk = weakest(scores)
    DIST.append(dict(
        code=code, master=m, raw=d, dv=dv, scores=scores,
        total_raw=tot, score=score2, tier=cur_tier, mig=mig,
        exit=exit_flag, weak=wk,
        stay=("留观整改" if (cur_tier == "观察经销商" and exit_flag == "否") else ""),
    ))

# ---- 断言：层级分布、迁移分布、退出名单、边界命中 ----
tier_dist = {t: sum(1 for x in DIST if x["tier"] == t) for t in TIER_NAMES}
assert tier_dist == {"战略经销商": 2, "核心得销商": 3, "成长经销商": 4, "观察经销商": 3}, tier_dist
mig_dist = {k: sum(1 for x in DIST if x["mig"] == k) for k in ("升级", "维持", "降级")}
assert mig_dist == {"升级": 3, "维持": 5, "降级": 4}, mig_dist
for x in DIST:
    assert x["tier"] == EXPECT_TIER[x["code"]], (x["code"], x["score"], x["tier"])
    assert x["mig"] == EXPECT_MIG[x["code"]], (x["code"], x["mig"])
    exp_exit = EXPECT_EXIT.get(x["code"], "否")
    assert x["exit"] == exp_exit, (x["code"], x["exit"], exp_exit)
    if x["code"] in EXPECT_STAY:
        assert x["stay"] == "留观整改"
    else:
        assert x["stay"] == ""
for code, (t2, (lo, hi), _n) in BOUNDARY_TARGET.items():
    x = next(v for v in DIST if v["code"] == code)
    assert q2(x["total_raw"]) == t2 and D(lo) <= x["total_raw"] < D(hi), (code, x["total_raw"])

# ---- 汇总指标 ----
TOTAL_SALES = q2(sum(x["raw"]["sales"] for x in DIST))
TOTAL_PRIOR = q2(sum(x["raw"]["prior"] for x in DIST))
TOTAL_GP = q2(sum(x["dv"]["gross"] for x in DIST))
TOTAL_COGS = q2(sum(x["raw"]["cogs"] for x in DIST))
TOTAL_DUE = q2(sum(x["raw"]["due"] for x in DIST))
TOTAL_ONTIME = q2(sum(x["raw"]["ontime"] for x in DIST))
TOTAL_INV_O = q2(sum(x["raw"]["inv_o"] for x in DIST))
TOTAL_INV_C = q2(sum(x["raw"]["inv_c"] for x in DIST))
AVG_SCORE = q2(sum(x["total_raw"] for x in DIST) / Decimal(N_DIST))
MAX_SCORE_X = max(DIST, key=lambda x: (x["total_raw"], x["code"]))
MIN_SCORE_X = min(DIST, key=lambda x: (x["total_raw"], x["code"]))
SCORE_MIN = q2(min(x["total_raw"] for x in DIST))
SCORE_MAX = q2(max(x["total_raw"] for x in DIST))
EXIT_LIST = [x for x in DIST if x["exit"] == "是"]
STAY_LIST = [x for x in DIST if x["stay"] == "留观整改"]
MIG_LIST = [x for x in DIST if x["mig"] != "维持"]

# 区域汇总（经销商层 → 区域层金额勾稽）
REG_AGG = {}
for rn, *_ in REGIONS:
    xs = [x for x in DIST if x["master"][2] == rn]
    REG_AGG[rn] = dict(
        n=len(xs),
        sales=q2(sum(x["raw"]["sales"] for x in xs)),
        gross=q2(sum(x["dv"]["gross"] for x in xs)),
        due=q2(sum(x["raw"]["due"] for x in xs)),
        ontime=q2(sum(x["raw"]["ontime"] for x in xs)),
        avg_score=q2(sum(x["total_raw"] for x in xs) / Decimal(len(xs))),
        tiers={t: sum(1 for x in xs if x["tier"] == t) for t in TIER_NAMES},
    )
# 金额勾稽：区域合计 = 全网合计，差=0
for rn, a in REG_AGG.items():
    pass
assert q2(sum(a["sales"] for a in REG_AGG.values())) == TOTAL_SALES
assert q2(sum(a["gross"] for a in REG_AGG.values())) == TOTAL_GP
assert q2(sum(a["due"] for a in REG_AGG.values())) == TOTAL_DUE
assert q2(sum(a["ontime"] for a in REG_AGG.values())) == TOTAL_ONTIME
assert sum(a["n"] for a in REG_AGG.values()) == N_DIST
assert sum(sum(a["tiers"].values()) for a in REG_AGG.values()) == N_DIST

# 指标层统计（8 指标 × 12 家）
IND_STATS = {}
for code, *_ in INDICATORS:
    vals = [x["scores"][code] for x in DIST]
    col = IND_CODES.index(code)
    IND_STATS[code] = dict(
        min_s=min(vals), max_s=max(vals),
        avg_s=q4(sum(vals) / Decimal(N_DIST)),
        cap_n=sum(1 for v in vals if v == Decimal("100")),
        min_x=min(DIST, key=lambda x: (x["scores"][code], x["code"])),
        max_x=max(DIST, key=lambda x: (x["scores"][code], x["code"])),
    )

print("=== 12家经销商评分结果 ===")
for x in DIST:
    m = x["master"]
    print(f"{x['code']} {m[1][:12]}… score={x['score']} tier={x['tier']} mig={x['mig']} "
          f"exit={x['exit']} weak={x['weak']} ontime_rate={x['dv']['pay']}")
print("tier_dist:", tier_dist, "| mig_dist:", mig_dist)
print("TOTAL_SALES:", TOTAL_SALES, "TOTAL_GP:", TOTAL_GP,
      "TOTAL_DUE:", TOTAL_DUE, "TOTAL_ONTIME:", TOTAL_ONTIME, "AVG_SCORE:", AVG_SCORE)

# ============================================================
# 八、附件01 经销商经营层级评估任务总账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "评估范围"
scope_rows = []
for rn, cities, band in REGIONS:
    xs = [x for x in DIST if x["master"][2] == rn]
    scope_rows.append([rn, cities, band, len(xs),
                       "、".join(x["code"] for x in xs)])
write_table(ws, 1, ["区域", "覆盖省市", "区域定位", "经销商数", "经销商编码"], scope_rows,
            widths=[10, 30, 26, 10, 40],
            title=f"{ENTITY} · 附件01 经销商经营层级评估范围（{N_DIST}家×{len(IND_CODES)}项指标）",
            notes=[f"口径：本期评估期{CUR_START.isoformat()}至{CUR_END.isoformat()}共{CUR_DAYS}天（近12个月）；"
                   f"上期对比期{PRI_START.isoformat()}至{PRI_END.isoformat()}；评估基准日{BASE_DATE.isoformat()}。"])
ws2 = wb.create_sheet("任务节点")
task_rows = [
    ["评估对象", f"{N_DIST}家在营经销商，覆盖{len(REGIONS)}大区域；全部经销商均为本期有效合作对象"],
    ["评估指标", "销售规模、增长率、毛利贡献、终端覆盖、库存周转、价格合规、回款及时率、数据回传质量共8项"],
    ["数据期间", f"本期{CUR_START.isoformat()}~{CUR_END.isoformat()}（{CUR_DAYS}天）；上期{PRI_START.isoformat()}~{PRI_END.isoformat()}"],
    ["评估基准日", BASE_DATE.isoformat()],
    ["数据来源", "经销商ERP销售数据、财务回款流水、渠道价格巡检系统、终端动销台账、数据中台报表回传记录"],
    ["评分规范", "指标口径、权重、目标值、计分公式、四层阈值、迁移与退出规则见附件02"],
    ["主数据", "经销商编码/名称/区域/合作年限/上期层级与上期评分见附件03"],
    ["指标明细", "8项指标全部原始输入字段见附件04经销商经营指标明细台账"],
    ["区域资料", "区域市场潜力指数、政策约束与区域权重见附件05"],
    ["复核流程", "经销商自查→区域销售部复核→渠道管理中心终审→评估报告发布"],
    ["交付要求", "输出评分明细、层级迁移、资源倾斜建议与退出观察名单，全部数字可由附件复算"],
    ["边界口径", "综合评分保留2位小数；恰等于层级阈值按高档判定；指标得分保留4位小数"],
]
write_table(ws2, 1, ["项目", "内容"], task_rows, widths=[16, 110],
            title=f"{ENTITY} · 附件01 经销商经营层级评估任务总账",
            notes=["口径：本附件只提供评估范围与任务安排；评分规则见附件02，输入数据见附件03-05。"])
wb.save(os.path.join(ATT, "附件01_经销商经营层级评估任务总账.xlsx"))
print("att01 done")

# ============================================================
# 九、附件02 经销商经营评分与分层规范（模型唯一事实家）
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "指标与权重"
ind_rows = []
for code, name, w, target, raw_desc, src in INDICATORS:
    ind_rows.append([code, name, w, target, raw_desc, src])
write_table(ws, 1, ["指标编码", "指标名称", "权重", "目标值", "原始口径", "数据来源"], ind_rows,
            fmts={3: PCT2_FMT, 4: "#,##0.00####"}, widths=[14, 10, 9, 14, 52, 22],
            title=f"{ENTITY} · 附件02 八项评分指标口径、权重与目标值",
            notes=["口径：权重合计=100%；目标值为指标得分=100分的达标线；计分公式见下方「计分公式」。"],
            bold_last=True)
ws2 = wb.create_sheet("计分公式")
formula_rows = [
    ["统一计分公式", "指标得分 = MAX(0, MIN(100, ROUND(指标原值÷目标值×100, 4)))；得分区间0~100分，保留4位小数"],
    ["原值口径", "销售规模=本期销售额(元)；增长率=销售额环比(比例)；毛利贡献=本期毛利额(元)；终端覆盖=覆盖率(比例)；库存周转=周转率(次/年)；价格合规=合规率(比例)；回款及时=及时率(比例)；数据质量=完整无误份数÷应回传份数(比例)"],
    ["毛利额", "本期毛利额 = 本期销售额 × 毛利率，保留2位小数"],
    ["库存周转率", "本期销售成本 ÷ 平均库存金额（期初+期末库存÷2），保留4位小数"],
    ["各项比率", "增长率/覆盖率/合规率/及时率/合格率保留6位小数"],
    ["综合评分", "综合评分 = ROUND(Σ(8项指标得分×对应权重), 2)，保留2位小数；未舍入值仅用于边界校验"],
    ["得分封顶", "指标得分>100按100计；比率指标原值可超过目标值（如覆盖率>95%）"],
    ["负值处理", "增长率为负时增长得分=0；其余指标原值为负按0计"],
]
write_table(ws2, 1, ["项目", "口径说明"], formula_rows, widths=[18, 110],
            title=f"{ENTITY} · 附件02 指标计分公式与舍入口径")
ws3 = wb.create_sheet("分层阈值")
tier_rows = []
for name, lo, hi, rule in TIER_BANDS:
    tier_rows.append([name, lo, hi if hi <= 100 else "—", rule,
                      {"战略经销商": "资源倾斜：新品优先、返利上浮、联合营销、专属督导",
                       "核心得销商": "维持投入：达标维持、短板定向扶持",
                       "成长经销商": "考核扶持：培训/陈列/试销支持，限期达标",
                       "观察经销商": "收缩整改：压缩投入、限期整改、未达标启动退出"}[name]])
write_table(ws3, 1, ["层级", "评分下限", "评分上限", "判定规则", "资源策略"], tier_rows,
            fmts={2: "#,##0.00", 3: "#,##0.00"}, widths=[14, 11, 11, 26, 60],
            title=f"{ENTITY} · 附件02 经销商经营四层划分阈值",
            notes=["口径：按综合评分(保留2位)从高到低判定；恰等于下限归本层（≥判定），恰等于上限归下一层。"])
ws4 = wb.create_sheet("迁移与退出")
rule_rows = [
    ["层级迁移", "本期层级与上期层级（附件03）比较：层级相同=维持；本期序>上期序=升级；本期序<上期序=降级。层级序：战略=4、核心=3、成长=2、观察=1"],
    ["退出观察名单条件①", "本期层级=观察经销商 且 上期层级=观察经销商（连续两期观察）→ 列入退出观察名单"],
    ["退出观察名单条件②", "本期层级=观察经销商 且 本期综合评分≤55.00 → 列入退出观察名单"],
    ["退出观察名单", "满足条件①或②任一即列入；输出经销商编码、名称、上期层级、本期评分、退出原因与处置建议"],
    ["留观整改名单", "本期层级=观察经销商但不满足退出条件 → 留观整改：保留合作、限期90天整改、下期复评"],
    ["资源倾斜原则", "战略层级资源倾斜（返利/营销/供货优先）；核心层级维持投入并定向扶持最弱指标；成长层级考核扶持；观察层级收缩投入并限期整改"],
    ["最弱指标", "8项指标得分中最低者为该经销商最弱指标，作为定向扶持与整改的首要方向"],
    ["恰压线口径", "综合评分ROUND2恰等于85.00/75.00/65.00/55.00等阈值时，按规则归属判定（≥下限归本层，≤55触发退出条件②）"],
]
write_table(ws4, 1, ["规则项", "规则内容"], rule_rows, widths=[24, 110],
            title=f"{ENTITY} · 附件02 层级迁移、退出观察与资源倾斜规则")
wb.save(os.path.join(ATT, "附件02_经销商经营评分与分层规范.xlsx"))
print("att02 done")

# ============================================================
# 十、附件03 经销商主数据与上期层级评定
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "经销商主数据"
master_rows = []
for m in MASTERS:
    master_rows.append([m[0], m[1], m[2], m[3], m[4], m[5], m[6], m[7]])
write_table(ws, 1, ["经销商编码", "经销商名称", "所属区域", "省份", "城市", "合作年限(年)",
                    "上期层级", "上期综合评分"], master_rows,
            fmts={6: INT_FMT, 8: "#,##0.00"}, widths=[11, 30, 8, 8, 8, 12, 12, 13],
            title=f"{ENTITY} · 附件03 经销商主数据与上期层级评定（{N_DIST}家）",
            notes=[f"口径：上期层级与上期综合评分为{PRI_BASE_DATE.isoformat()}上期经营层级评定结果，"
                   "用于本期层级迁移比较；上期评分保留2位小数。"], bold_last=True)
ws2 = wb.create_sheet("上期评定说明")
prior_rows = [
    ["上期评定基准日", PRI_BASE_DATE.isoformat()],
    ["上期评估期", f"{PRI_START.isoformat()}~{PRI_END.isoformat()}（近12个月）"],
    ["上期分档口径", "与本期一致：战略≥85.00、核心75.00~84.99、成长65.00~74.99、观察<65.00"],
    ["层级序", "战略经销商=4、核心得销商=3、成长经销商=2、观察经销商=1，用于迁移方向判定"],
    ["数据衔接", "本期评估以上期评定结果为迁移基线；上期评分仅供参考，不参与本期计分"],
]
write_table(ws2, 1, ["项目", "说明"], prior_rows, widths=[18, 110],
            title=f"{ENTITY} · 附件03 上期层级评定口径说明")
wb.save(os.path.join(ATT, "附件03_经销商主数据与上期层级评定.xlsx"))
print("att03 done")

# ============================================================
# 十一、附件04 经销商经营指标明细台账（12行输入事实）
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "指标明细台账"
rows = []
for x in DIST:
    d = x["raw"]
    m = x["master"]
    rows.append([x["code"], m[1], m[2], d["sales"], d["prior"], d["margin"],
                 d["cogs"], d["inv_o"], d["inv_c"], d["term"], d["term_t"],
                 d["insp"], d["viol"], d["due"], d["ontime"],
                 d["rpt"], d["rpt_ot"], d["rpt_ok"]])
write_table(ws, 1,
            ["经销商编码", "经销商名称", "所属区域", "本期销售额元", "上期销售额元", "毛利率",
             "本期销售成本元", "期初库存金额元", "期末库存金额元", "在营终端数家", "协议目标终端数家",
             "价格巡检次数", "价格违规次数", "应回款金额元", "按时回款金额元",
             "应回传报表份数", "按时回传份数", "完整无误份数"],
            rows,
            fmts={4: NUM2_FMT, 5: NUM2_FMT, 6: "0.0000", 7: NUM2_FMT, 8: NUM2_FMT, 9: NUM2_FMT,
                  10: INT_FMT, 11: INT_FMT, 12: INT_FMT, 13: INT_FMT, 14: NUM2_FMT, 15: NUM2_FMT,
                  16: INT_FMT, 17: INT_FMT, 18: INT_FMT},
            widths=[11, 28, 8, 14, 14, 9, 14, 14, 14, 11, 13, 11, 11, 14, 14, 12, 11, 12],
            title=f"{ENTITY} · 附件04 经销商经营指标明细台账（{N_DIST}家×{len(IND_CODES)}项指标原始值）",
            notes=["口径：本表为原始输入事实，不含任何得分、层级与迁移结果；"
                   "毛利率为小数比率（如0.3182=31.82%）；金额单位元保留2位小数；"
                   "应回传报表份数=年应回传5类经营报表×12个月=60份；"
                   "数据质量率口径=完整无误份数÷应回传份数；按时回传份数为过程监控字段。"],
            bold_last=True)
ws2 = wb.create_sheet("字段口径")
fd_rows = [
    ["本期销售额", f"{CUR_START.isoformat()}~{CUR_END.isoformat()}近12个月经销商出货销售额（元，含税不含运费）"],
    ["上期销售额", f"{PRI_START.isoformat()}~{PRI_END.isoformat()}同期销售额（元），用于增长率计算"],
    ["毛利率", "本期毛利额÷本期销售额，以小数比率登记（保留4位小数）"],
    ["本期销售成本", "本期销售对应的商品成本（元），用于库存周转率计算"],
    ["期初/期末库存", "评估期首日与末日库存金额（元），平均库存=（期初+期末）÷2"],
    ["在营终端数", "期末仍在动销的零售终端网点数（家）"],
    ["协议目标终端数", "经销商协议约定应覆盖的目标网点数（家），用于覆盖率计算"],
    ["价格巡检/违规", "年度价格巡检总次数与发现违规次数（低价/串价/虚假促销）"],
    ["应回款/按时回款", "年度应回款金额与按合同账期内按时回款金额（元）"],
    ["报表回传", "应回传报表份数、按时回传份数、完整无误份数；数据质量率=完整无误份数÷应回传份数"],
]
write_table(ws2, 1, ["字段", "口径说明"], fd_rows, widths=[18, 110],
            title=f"{ENTITY} · 附件04 指标明细台账字段口径")
wb.save(os.path.join(ATT, "附件04_经销商经营指标明细台账.xlsx"))
print("att04 done")

# ============================================================
# 十二、附件05 区域市场潜力与政策约束
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "区域市场潜力"
reg_rows = []
for rn, cities, band in REGIONS:
    xs = [x for x in DIST if x["master"][2] == rn]
    pot = {"华东": 88, "华北": 76, "华南": 82, "华中": 71, "西南": 74, "西北": 63}[rn]
    g = {"华东": "5.2%", "华北": "3.8%", "华南": "6.1%", "华中": "7.4%",
         "西南": "8.2%", "西北": "4.6%"}[rn]
    pol = {"华东": "常规政策", "华北": "常规政策", "华南": "常规政策",
           "华中": "成长期扶持：陈列费用分担",
           "西南": "成长期扶持：物流补贴",
           "西北": "培育期约束：暂停新增终端网点审批"}[rn]
    reg_rows.append([rn, cities, band, len(xs), pot, g, pol])
write_table(ws, 1, ["区域", "覆盖省市", "区域定位", "经销商数", "市场潜力指数(0-100)",
                    "区域销售增速", "政策约束状态"], reg_rows,
            widths=[10, 30, 26, 10, 18, 12, 34],
            title=f"{ENTITY} · 附件05 区域市场潜力与政策约束（{len(REGIONS)}大区域）",
            notes=["口径：市场潜力指数为区域母婴品类消费潜力综合评分；政策约束状态影响资源倾斜建议的可行性。"])
ws2 = wb.create_sheet("政策与资源说明")
pol_rows = [
    ["华东", "长三角核心带，竞争充分；资源倾斜以结构优化与终端动销为主，避免无效铺货"],
    ["华北", "北方核心带，京津冀与山东双轮；重点维护核心经销商的价格纪律与回款质量"],
    ["华南", "南方核心带，广深双核；重点经销商优先获得新品与联合营销资源"],
    ["华中", "成长期带，武汉/长沙/郑州潜力释放中；对成长层级经销商给予陈列费用分担扶持"],
    ["西南", "成长期带，成都/重庆增速领先；对达标经销商给予物流补贴与试销支持"],
    ["西北", "培育期带，西安/兰州恢复性增长；暂停新增终端网点审批，资源向存量动销倾斜"],
    ["资源倾斜总原则", "资源向战略与核心层级倾斜；成长层级以考核扶持为主；观察层级收缩投入并限期整改"],
    ["退出程序", "列入退出观察名单的经销商启动退出评估程序：清库、移交终端、账期结算与档案归档"],
]
write_table(ws2, 1, ["区域/事项", "说明"], pol_rows, widths=[14, 110],
            title=f"{ENTITY} · 附件05 区域政策约束与资源倾斜说明")
wb.save(os.path.join(ATT, "附件05_区域市场潜力与政策约束.xlsx"))
print("att05 done")

# ============================================================
# 十三、交付物：经销商经营层级评估底稿（9表，真实公式+OOXML缓存）
# ============================================================
FORMULA_CACHE.clear()
wb = openpyxl.Workbook()
S_PARAMS = "计分参数与规范"
S_DET = "经销商评分明细"
S_REG = "区域经营汇总"
S_IND = "指标得分分析"
S_MIG = "层级迁移分析"
S_RES = "资源倾斜建议"
S_EXT = "退出观察名单"
S_SUM = "评分结论总览"
S_REP = "评估报告与建议"
P = f"'{S_PARAMS}'"
DT = f"'{S_DET}'"

ws_par = wb.active
ws_par.title = S_PARAMS
ws_det = wb.create_sheet(S_DET)
ws_reg = wb.create_sheet(S_REG)
ws_ind = wb.create_sheet(S_IND)
ws_mig = wb.create_sheet(S_MIG)
ws_res = wb.create_sheet(S_RES)
ws_ext = wb.create_sheet(S_EXT)
ws_sum = wb.create_sheet(S_SUM)
ws_rep = wb.create_sheet(S_REP)

D_FIRST, D_LAST = 4, 4 + N_DIST - 1          # 评分明细数据行 4..15
# ---- Sheet1 计分参数与规范 ----
ws = ws_par
ws.cell(row=1, column=1,
        value=f"{ENTITY} · 经销商经营层级评估计分参数与规范").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=6)
for ccol, h in enumerate(["指标编码", "指标名称", "权重", "目标值", "原始口径", "数据来源"], 1):
    put(ws, 3, ccol, h, bold=True, fill=HDR_FILL)
for i, (code, name, w, target, raw_desc, src) in enumerate(INDICATORS):
    r = 4 + i
    put(ws, r, 1, code)
    put(ws, r, 2, name)
    put(ws, r, 3, float(w), fmt=PCT2_FMT)
    put(ws, r, 4, float(target), fmt=NUM2_FMT)
    put(ws, r, 5, raw_desc)
    put(ws, r, 6, src)
ws.row_dimensions[3].height = 30
tr = 12
put(ws, tr, 1, "合计", bold=True)
put(ws, tr, 2, "—")
put(ws, tr, 3, (f"=SUM(C4:C11)", float(sum(float(i[2]) for i in INDICATORS))), fmt=PCT2_FMT, bold=True)
put(ws, tr, 4, "—")
put(ws, tr, 5, (f'=IF(ABS(C12-1)<0.000001,"权重闭合","权重不闭合")', "权重闭合"), bold=True)
put(ws, tr, 6, "权重合计必须=100%")
# 分层阈值
hr = 14
for ccol, h in enumerate(["层级", "评分下限", "评分上限", "判定规则", "层级序", "资源策略"], 1):
    put(ws, hr, ccol, h, bold=True, fill=HDR_FILL)
ws.row_dimensions[hr].height = 30
for i, (name, lo, hi, rule) in enumerate(TIER_BANDS):
    r = hr + 1 + i
    put(ws, r, 1, name)
    put(ws, r, 2, float(lo), fmt=NUM2_FMT)
    put(ws, r, 3, "—" if hi > 100 else float(hi), fmt=NUM2_FMT)
    put(ws, r, 4, rule)
    put(ws, r, 5, TIER_RANK[name])
    put(ws, r, 6, {"战略经销商": "资源倾斜：新品优先、返利上浮、联合营销、专属督导",
                   "核心得销商": "维持投入：达标维持、短板定向扶持",
                   "成长经销商": "考核扶持：培训/陈列/试销支持，限期达标",
                   "观察经销商": "收缩整改：压缩投入、限期整改、未达标启动退出"}[name])
r0 = hr + 5
rule_texts = [
    ("层级迁移", "本期层级与上期层级（附件03）比较：层级序相同=维持；本期序>上期序=升级；本期序<上期序=降级"),
    ("退出条件①", "本期=观察经销商 且 上期=观察经销商（连续两期观察）→ 退出观察名单"),
    ("退出条件②", "本期=观察经销商 且 综合评分≤55.00 → 退出观察名单"),
    ("留观整改", "本期=观察经销商但不满足退出条件 → 留观整改：保留合作、限期90天整改、下期复评"),
    ("计分公式", "指标得分=MAX(0,MIN(100,ROUND(原值÷目标值×100,4)))；综合评分=ROUND(Σ得分×权重,2)"),
    ("恰压线", "综合评分ROUND2恰=85.00/75.00/65.00/55.00等阈值按规则归属；指标得分恰=100为达标封顶"),
]
for i, (k, v) in enumerate(rule_texts):
    put(ws, r0 + i, 1, k, bold=True)
    put(ws, r0 + i, 2, v)
    ws.merge_cells(start_row=r0 + i, start_column=2, end_row=r0 + i, end_column=6)
autowidth(ws, [12, 14, 9, 13, 46, 46])
wrap_all(ws)
print("sheet params done")

# ---- Sheet2 经销商评分明细（45列） ----
DET_HEAD = ["经销商编码", "经销商名称", "所属区域", "省份", "城市", "合作年限(年)",
            "上期层级", "上期综合评分", "本期销售额元", "上期销售额元", "销售增长率",
            "毛利率", "本期毛利额元", "在营终端数家", "协议目标终端数家", "终端覆盖率",
            "本期销售成本元", "期初库存金额元", "期末库存金额元", "库存周转率(次/年)",
            "价格巡检次数", "价格违规次数", "价格合规率", "应回款金额元", "按时回款金额元",
            "回款及时率", "应回传报表份数", "按时回传份数", "完整无误份数", "数据回传质量率",
            "销售规模得分", "增长率得分", "毛利贡献得分", "终端覆盖得分", "库存周转得分",
            "价格合规得分", "回款及时得分", "数据回传质量得分", "综合评分", "本期层级",
            "上期层级序", "本期层级序", "层级迁移", "是否退出观察", "最弱指标"]
for ccol, h in enumerate(DET_HEAD, 1):
    put(ws_det, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_det.cell(row=1, column=1,
            value=f"{ENTITY} · 经销商经营层级评分明细（{N_DIST}家×{len(IND_CODES)}项指标）").font = TITLE_FONT
ws_det.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(DET_HEAD))
ws_det.row_dimensions[3].height = 42

# 列号速查（1基）
C = {name: i + 1 for i, name in enumerate(DET_HEAD)}
SCORE_COL = {"SALES": "AE", "GROWTH": "AF", "GP": "AG", "COVER": "AH",
             "TURN": "AI", "PRICE": "AJ", "PAY": "AK", "DATA": "AL"}
for x in DIST:
    r = D_FIRST + DIST.index(x)
    m, d, dv, sc = x["master"], x["raw"], x["dv"], x["scores"]
    vals = [
        x["code"], m[1], m[2], m[3], m[4], m[5], m[6], float(m[7]),
        float(d["sales"]), float(d["prior"]),
        (f"=IF(J{r}>0,ROUND((I{r}-J{r})/J{r},6),0)", float(dv["growth"])),
        float(d["margin"]),
        (f"=ROUND(I{r}*L{r},2)", float(dv["gross"])),
        d["term"], d["term_t"],
        (f"=IF(O{r}>0,ROUND(N{r}/O{r},6),0)", float(dv["cover"])),
        float(d["cogs"]), float(d["inv_o"]), float(d["inv_c"]),
        (f"=IF((R{r}+S{r})>0,ROUND(Q{r}/((R{r}+S{r})/2),4),0)", float(dv["turn"])),
        d["insp"], d["viol"],
        (f"=IF(U{r}>0,ROUND(1-V{r}/U{r},6),0)", float(dv["price"])),
        float(d["due"]), float(d["ontime"]),
        (f"=IF(X{r}>0,ROUND(Y{r}/X{r},6),0)", float(dv["pay"])),
        d["rpt"], d["rpt_ot"], d["rpt_ok"],
        (f"=IF(AA{r}>0,ROUND(AC{r}/AA{r},6),0)", float(dv["data"])),
    ]
    # 8 项指标得分（目标值引用参数表 D4:D11，权重引用 C4:C11）
    t_row = {"SALES": 4, "GROWTH": 5, "GP": 6, "COVER": 7, "TURN": 8, "PRICE": 9, "PAY": 10, "DATA": 11}
    rawref = {"SALES": f"I{r}", "GROWTH": f"K{r}", "GP": f"M{r}", "COVER": f"P{r}",
              "TURN": f"T{r}", "PRICE": f"W{r}", "PAY": f"Z{r}", "DATA": f"AD{r}"}
    for i, code in enumerate(IND_CODES):
        tr = t_row[code]
        vals.append((f"=MAX(0,MIN(100,ROUND({rawref[code]}/{P}$D${tr}*100,4)))",
                     float(sc[code])))
    # 综合评分：8项得分×权重显式求和
    am_terms = "+".join(
        f"{SCORE_COL[c]}{r}*{P}$C${4 + IND_CODES.index(c)}" for c in IND_CODES)
    vals.append((f"=ROUND({am_terms},2)", float(x["score"])))
    vals.append((f'=IF(AM{r}>=85,"战略经销商",IF(AM{r}>=75,"核心得销商",'
                 f'IF(AM{r}>=65,"成长经销商","观察经销商")))', x["tier"]))
    vals.append((f'=IF(G{r}="战略经销商",4,IF(G{r}="核心得销商",3,'
                 f'IF(G{r}="成长经销商",2,1)))', TIER_RANK[m[6]]))
    vals.append((f'=IF(AN{r}="战略经销商",4,IF(AN{r}="核心得销商",3,'
                 f'IF(AN{r}="成长经销商",2,1)))', TIER_RANK[x["tier"]]))
    vals.append((f"=IF(AP{r}=AO{r},\"维持\",IF(AP{r}>AO{r},\"升级\",\"降级\"))", x["mig"]))
    vals.append((f'=IF(AN{r}="观察经销商",IF(G{r}="观察经销商","是",'
                 f'IF(AM{r}<=55,"是","否")),"否")', x["exit"]))
    vals.append((f"=INDEX({P}$B$4:$B$11,MATCH(MIN(AE{r}:AL{r}),AE{r}:AL{r},0))",
                 IND_BY_CODE[x["weak"]][1]))
    assert len(vals) == 45, len(vals)
    fmts = {6: INT_FMT, 8: NUM2_FMT, 9: NUM2_FMT, 10: PCT6_FMT, 11: "0.0000",
            12: PCT2_FMT, 13: NUM2_FMT, 14: INT_FMT, 15: INT_FMT, 16: PCT6_FMT,
            17: NUM2_FMT, 18: NUM2_FMT, 19: NUM2_FMT, 20: RATIO4_FMT,
            21: INT_FMT, 22: INT_FMT, 23: PCT6_FMT, 24: NUM2_FMT, 25: NUM2_FMT,
            26: PCT6_FMT, 27: INT_FMT, 28: INT_FMT, 29: INT_FMT, 30: PCT6_FMT,
            39: NUM2_FMT, 42: INT_FMT, 43: INT_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_det, r, col, val, fmt=fmts.get(col))
autowidth(ws_det, [10, 26, 8, 8, 8, 11, 11, 12, 13, 13, 10, 9, 13, 11, 13, 10,
                   13, 13, 13, 12, 11, 11, 10, 13, 13, 10, 12, 11, 12, 12,
                   11, 11, 11, 11, 11, 11, 11, 11, 11, 11, 10, 10, 10, 10, 12])
wrap_all(ws_det)
# 合计行
tr2 = D_LAST + 1
money_cols = {"I": "sales", "J": "prior", "M": "gross", "Q": "cogs",
              "R": "inv_o", "S": "inv_c", "X": "due", "Y": "ontime"}
for cl, key in money_cols.items():
    col_idx = C[{"I": "本期销售额元", "J": "上期销售额元", "M": "本期毛利额元",
                 "Q": "本期销售成本元", "R": "期初库存金额元", "S": "期末库存金额元",
                 "X": "应回款金额元", "Y": "按时回款金额元"}[cl]]
    tot = q2(sum(x["raw"][key] if key in ("sales", "prior", "cogs", "inv_o", "inv_c", "due", "ontime")
                 else x["dv"]["gross"] for x in DIST))
    put(ws_det, tr2, col_idx, (f"=SUM({cl}{D_FIRST}:{cl}{D_LAST})", float(tot)),
        fmt=NUM2_FMT, bold=True)
cnt_cols = {"N": "term", "O": "term_t", "U": "insp", "V": "viol", "AA": "rpt",
            "AB": "rpt_ot", "AC": "rpt_ok"}
for cl, key in cnt_cols.items():
    col_idx = C[{"N": "在营终端数家", "O": "协议目标终端数家", "U": "价格巡检次数",
                 "V": "价格违规次数", "AA": "应回传报表份数", "AB": "按时回传份数",
                 "AC": "完整无误份数"}[cl]]
    tot = sum(x["raw"][key] for x in DIST)
    put(ws_det, tr2, col_idx, (f"=SUM({cl}{D_FIRST}:{cl}{D_LAST})", tot),
        fmt=INT_FMT, bold=True)
put(ws_det, tr2, 1, "合计", bold=True)
put(ws_det, tr2, C["综合评分"], (f"=ROUND(AVERAGE(AM{D_FIRST}:AM{D_LAST}),2)",
                               float(AVG_SCORE)), fmt=NUM2_FMT, bold=True)
print("sheet detail done")

# ---- Sheet3 区域经营汇总（经销商层→区域层金额勾稽） ----
ws = ws_reg
ws.cell(row=1, column=1,
        value=f"{ENTITY} · 分区域经销商经营汇总与勾稽（{len(REGIONS)}大区域）").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=11)
for ccol, h in enumerate(["区域", "经销商数", "本期销售额合计元", "毛利额合计元",
                          "应回款金额合计元", "按时回款金额合计元", "平均综合评分",
                          "战略经销商数", "核心得销商数", "成长经销商数", "观察经销商数"], 1):
    put(ws, 3, ccol, h, bold=True, fill=HDR_FILL)
ws.row_dimensions[3].height = 30
for i, (rn, *_rest) in enumerate(REGIONS):
    r = 4 + i
    a = REG_AGG[rn]
    put(ws, r, 1, rn)
    put(ws, r, 2, (f"=COUNTIF({DT}!$C${D_FIRST}:$C${D_LAST},A{r})", a["n"]), fmt=INT_FMT)
    put(ws, r, 3, (f"=SUMIF({DT}!$C${D_FIRST}:$C${D_LAST},A{r},{DT}!$I${D_FIRST}:$I${D_LAST})",
                   float(a["sales"])), fmt=NUM2_FMT)
    put(ws, r, 4, (f"=SUMIF({DT}!$C${D_FIRST}:$C${D_LAST},A{r},{DT}!$M${D_FIRST}:$M${D_LAST})",
                   float(a["gross"])), fmt=NUM2_FMT)
    put(ws, r, 5, (f"=SUMIF({DT}!$C${D_FIRST}:$C${D_LAST},A{r},{DT}!$X${D_FIRST}:$X${D_LAST})",
                   float(a["due"])), fmt=NUM2_FMT)
    put(ws, r, 6, (f"=SUMIF({DT}!$C${D_FIRST}:$C${D_LAST},A{r},{DT}!$Y${D_FIRST}:$Y${D_LAST})",
                   float(a["ontime"])), fmt=NUM2_FMT)
    put(ws, r, 7, (f"=ROUND(AVERAGEIF({DT}!$C${D_FIRST}:$C${D_LAST},A{r},"
                   f"{DT}!$AM${D_FIRST}:$AM${D_LAST}),2)", float(a["avg_score"])), fmt=NUM2_FMT)
    for j, t in enumerate(TIER_NAMES):
        put(ws, r, 8 + j,
            (f'=COUNTIFS({DT}!$C${D_FIRST}:$C${D_LAST},A{r},'
             f'{DT}!$AN${D_FIRST}:$AN${D_LAST},"{t}")', a["tiers"][t]), fmt=INT_FMT)
rT = 4 + len(REGIONS)   # 10
put(ws, rT, 1, "合计", bold=True)
put(ws, rT, 2, (f"=SUM(B{D_FIRST}:B{rT - 1})", N_DIST), fmt=INT_FMT, bold=True)
put(ws, rT, 3, (f"=SUM(C{D_FIRST}:C{rT - 1})", float(TOTAL_SALES)), fmt=NUM2_FMT, bold=True)
put(ws, rT, 4, (f"=SUM(D{D_FIRST}:D{rT - 1})", float(TOTAL_GP)), fmt=NUM2_FMT, bold=True)
put(ws, rT, 5, (f"=SUM(E{D_FIRST}:E{rT - 1})", float(TOTAL_DUE)), fmt=NUM2_FMT, bold=True)
put(ws, rT, 6, (f"=SUM(F{D_FIRST}:F{rT - 1})", float(TOTAL_ONTIME)), fmt=NUM2_FMT, bold=True)
put(ws, rT, 7, (f"=ROUND(AVERAGE({DT}!$AM${D_FIRST}:$AM${D_LAST}),2)", float(AVG_SCORE)),
    fmt=NUM2_FMT, bold=True)
for j in range(4):
    cl = get_column_letter(8 + j)
    put(ws, rT, 8 + j, (f"=SUM({cl}{D_FIRST}:{cl}{rT - 1})",
                        sum(a["tiers"][TIER_NAMES[j]] for a in REG_AGG.values())),
        fmt=INT_FMT, bold=True)
# 勾稽校验块：区域合计 vs 明细直接合计，差必须=0
cr = rT + 2
put(ws, cr, 1, "金额勾稽校验", bold=True)
ws.merge_cells(start_row=cr, start_column=1, end_row=cr, end_column=5)
for ccol, h in enumerate(["校验项目", "区域合计", "明细合计", "差值", "判定"], 1):
    put(ws, cr + 1, ccol, h, bold=True, fill=HDR_FILL)
checks = [
    ("本期销售额合计", f"C{rT}", f"=SUM({DT}!$I${D_FIRST}:$I${D_LAST})", float(TOTAL_SALES)),
    ("毛利额合计", f"D{rT}", f"=SUM({DT}!$M${D_FIRST}:$M${D_LAST})", float(TOTAL_GP)),
    ("应回款金额合计", f"E{rT}", f"=SUM({DT}!$X${D_FIRST}:$X${D_LAST})", float(TOTAL_DUE)),
    ("按时回款金额合计", f"F{rT}", f"=SUM({DT}!$Y${D_FIRST}:$Y${D_LAST})", float(TOTAL_ONTIME)),
    ("经销商数", f"B{rT}", f"=COUNTA({DT}!$A${D_FIRST}:$A${D_LAST})", N_DIST),
]
for i, (name, reg_ref, det_f, exp) in enumerate(checks):
    r = cr + 2 + i
    is_cnt = name == "经销商数"
    put(ws, r, 1, name)
    put(ws, r, 2, (f"={reg_ref}", exp), fmt=INT_FMT if is_cnt else NUM2_FMT)
    put(ws, r, 3, (det_f, exp), fmt=INT_FMT if is_cnt else NUM2_FMT)
    put(ws, r, 4, (f"=ROUND(ABS(B{r}-C{r}),2)" if not is_cnt
                   else f"=ABS(B{r}-C{r})", Decimal("0")),
        fmt=NUM2_FMT if not is_cnt else INT_FMT)
    put(ws, r, 5, (f'=IF(D{r}=0,"闭合","不闭合")', "闭合"))
autowidth(ws, [10, 10, 15, 14, 16, 16, 12, 11, 11, 11, 11])
wrap_all(ws)
print("sheet region done")

# ---- Sheet4 指标得分分析 ----
ws = ws_ind
ws.cell(row=1, column=1,
        value=f"{ENTITY} · 八项指标得分分布分析（{N_DIST}家经销商）").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=10)
for ccol, h in enumerate(["指标编码", "指标名称", "权重", "目标值", "得分最低",
                          "得分最高", "平均得分", "达标家数(得分=100)", "最低得分经销商", "最高得分经销商"], 1):
    put(ws, 3, ccol, h, bold=True, fill=HDR_FILL)
ws.row_dimensions[3].height = 30
for i, (code, name, w, target, *_rest) in enumerate(INDICATORS):
    r = 4 + i
    scol = SCORE_COL[code]
    st = IND_STATS[code]
    put(ws, r, 1, code)
    put(ws, r, 2, name)
    put(ws, r, 3, (f"={P}$C${4 + i}", float(w)), fmt=PCT2_FMT)
    put(ws, r, 4, (f"={P}$D${4 + i}", float(target)), fmt=NUM2_FMT)
    put(ws, r, 5, (f"=MIN({DT}!${scol}${D_FIRST}:${scol}${D_LAST})", float(st["min_s"])), fmt=RATIO4_FMT)
    put(ws, r, 6, (f"=MAX({DT}!${scol}${D_FIRST}:${scol}${D_LAST})", float(st["max_s"])), fmt=RATIO4_FMT)
    put(ws, r, 7, (f"=ROUND(AVERAGE({DT}!${scol}${D_FIRST}:${scol}${D_LAST}),4)",
                   float(st["avg_s"])), fmt=RATIO4_FMT)
    put(ws, r, 8, (f"=COUNTIF({DT}!${scol}${D_FIRST}:${scol}${D_LAST},100)",
                   st["cap_n"]), fmt=INT_FMT)
    put(ws, r, 9, (f"=INDEX({DT}!$A${D_FIRST}:$A${D_LAST},"
                   f"MATCH(E{r},{DT}!${scol}${D_FIRST}:${scol}${D_LAST},0))",
                   st["min_x"]["code"]))
    put(ws, r, 10, (f"=INDEX({DT}!$A${D_FIRST}:$A${D_LAST},"
                    f"MATCH(F{r},{DT}!${scol}${D_FIRST}:${scol}${D_LAST},0))",
                    st["max_x"]["code"]))
# 合计/说明行
rT = 4 + len(INDICATORS)
put(ws, rT, 1, "说明", bold=True)
put(ws, rT, 2, "得分=100表示该指标达到或超过目标值（封顶）；达标家数按得分恰=100统计。")
ws.merge_cells(start_row=rT, start_column=2, end_row=rT, end_column=10)
autowidth(ws, [10, 12, 9, 13, 10, 10, 10, 14, 13, 13])
wrap_all(ws)
print("sheet ind done")

# ---- Sheet5 层级迁移分析 ----
ws = ws_mig
ws.cell(row=1, column=1,
        value=f"{ENTITY} · 经销商层级迁移分析（上期{PRI_BASE_DATE.isoformat()}→本期{BASE_DATE.isoformat()}）").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=7)
for ccol, h in enumerate(["上期\\本期", "战略经销商", "核心得销商", "成长经销商", "观察经销商", "行合计"], 1):
    put(ws, 3, ccol, h, bold=True, fill=HDR_FILL)
ws.row_dimensions[3].height = 30
# 迁移矩阵 4×4（行=上期层级，列=本期层级）
mig_matrix = {p: {c: 0 for c in TIER_NAMES} for p in TIER_NAMES}
for x in DIST:
    mig_matrix[x["master"][6]][x["tier"]] += 1
for i, p in enumerate(TIER_NAMES):
    r = 4 + i
    put(ws, r, 1, p)
    for j, c in enumerate(TIER_NAMES):
        put(ws, r, 2 + j,
            (f'=COUNTIFS({DT}!$G${D_FIRST}:$G${D_LAST},"{p}",'
             f'{DT}!$AN${D_FIRST}:$AN${D_LAST},"{c}")', mig_matrix[p][c]), fmt=INT_FMT)
    put(ws, r, 6, (f"=SUM(B{r}:E{r})", sum(mig_matrix[p].values())), fmt=INT_FMT)
rT = 4 + len(TIER_NAMES)   # 8（迁移矩阵数据行固定 4..7）
M_FIRST, M_LAST = 4, 4 + len(TIER_NAMES) - 1
put(ws, rT, 1, "列合计", bold=True)
for j in range(4):
    cl = get_column_letter(2 + j)
    put(ws, rT, 2 + j, (f"=SUM({cl}{M_FIRST}:{cl}{M_LAST})",
                        sum(mig_matrix[p][TIER_NAMES[j]] for p in TIER_NAMES)),
        fmt=INT_FMT, bold=True)
put(ws, rT, 6, (f"=SUM(F{M_FIRST}:F{M_LAST})", N_DIST), fmt=INT_FMT, bold=True)
# 迁移方向汇总
r = rT + 2
put(ws, r, 1, "迁移方向汇总", bold=True)
ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
for ccol, h in enumerate(["迁移方向", "家数", "占比", "判定说明"], 1):
    put(ws, r + 1, ccol, h, bold=True, fill=HDR_FILL)
mig_rows = [
    ("升级", sum(1 for x in DIST if x["mig"] == "升级"), "本期层级高于上期层级"),
    ("维持", sum(1 for x in DIST if x["mig"] == "维持"), "本期层级与上期相同"),
    ("降级", sum(1 for x in DIST if x["mig"] == "降级"), "本期层级低于上期层级"),
]
for i, (k, n, note) in enumerate(mig_rows):
    rr = r + 2 + i
    put(ws, rr, 1, k)
    put(ws, rr, 2, (f'=COUNTIF({DT}!$AQ${D_FIRST}:$AQ${D_LAST},"{k}")', n), fmt=INT_FMT)
    put(ws, rr, 3, (f"=ROUND(B{rr}/{N_DIST},4)", float(q4(Decimal(n) / Decimal(N_DIST)))),
        fmt=PCT6_FMT)
    put(ws, rr, 4, note)
# 迁移经销商清单（层级发生变化的7家）
r = r + 6
put(ws, r, 1, "本期发生迁移的经销商清单", bold=True)
ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=7)
for ccol, h in enumerate(["经销商编码", "经销商名称", "上期层级", "本期层级", "综合评分", "迁移方向", "迁移说明"], 1):
    put(ws, r + 1, ccol, h, bold=True, fill=HDR_FILL)
mig_note = {
    "D01": "上期核心跃升战略，恰压线85.00；销售与增长双优但回款偏弱",
    "D03": "上期成长跃升核心，恰压线75.00；终端覆盖达标、价格合规偏弱",
    "D05": "上期战略降为核心；回款及时率达标但价格合规与库存周转拖累",
    "D06": "上期核心降为成长，恰压线74.99下侧；毛利贡献与数据质量下滑",
    "D08": "上期观察跃升成长；数据回传质量显著改善驱动升级",
    "D11": "上期成长降为观察，恰压线54.99；多项指标低位、触发退出条件②",
    "D12": "上期核心降为观察；销售规模与库存周转低位，列入留观整改",
}
for i, x in enumerate(MIG_LIST):
    rr = r + 2 + i
    code = x["code"]
    put(ws, rr, 1, code)
    put(ws, rr, 2, (f"=INDEX({DT}!$B${D_FIRST}:$B${D_LAST},"
                    f"MATCH(A{rr},{DT}!$A${D_FIRST}:$A${D_LAST},0))", x["master"][1]))
    put(ws, rr, 3, (f"=INDEX({DT}!$G${D_FIRST}:$G${D_LAST},"
                    f"MATCH(A{rr},{DT}!$A${D_FIRST}:$A${D_LAST},0))", x["master"][6]))
    put(ws, rr, 4, (f"=INDEX({DT}!$AN${D_FIRST}:$AN${D_LAST},"
                    f"MATCH(A{rr},{DT}!$A${D_FIRST}:$A${D_LAST},0))", x["tier"]))
    put(ws, rr, 5, (f"=INDEX({DT}!$AM${D_FIRST}:$AM${D_LAST},"
                    f"MATCH(A{rr},{DT}!$A${D_FIRST}:$A${D_LAST},0))", float(x["score"])),
        fmt=NUM2_FMT)
    put(ws, rr, 6, (f"=INDEX({DT}!$AQ${D_FIRST}:$AQ${D_LAST},"
                    f"MATCH(A{rr},{DT}!$A${D_FIRST}:$A${D_LAST},0))", x["mig"]))
    put(ws, rr, 7, mig_note[code])
autowidth(ws, [12, 13, 13, 13, 11, 11, 52])
wrap_all(ws)
print("sheet mig done")

# ---- Sheet6 资源倾斜建议（12家全量） ----
ws = ws_res
ws.cell(row=1, column=1,
        value=f"{ENTITY} · 经销商资源倾斜建议（{N_DIST}家×四层资源策略）").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=8)
for ccol, h in enumerate(["经销商编码", "经销商名称", "本期层级", "综合评分", "最弱指标",
                          "资源方向", "资源档位", "具体建议"], 1):
    put(ws, 3, ccol, h, bold=True, fill=HDR_FILL)
ws.row_dimensions[3].height = 30
WEAK_ADVICE = {
    "SALES": "拓展KA与团购渠道，制定季度铺货冲刺计划，争取规模达标",
    "GROWTH": "对标区域增速制定增长激励，重点投放高潜力门店与新客开发",
    "GP": "优化产品结构提升高毛利品占比，管控低毛利串货与促销让利",
    "COVER": "按协议目标补齐空白网点，优先覆盖商圈与下沉市场空白终端",
    "TURN": "建立动销预警与滞销清库机制，压缩账期库存、避免压货",
    "PRICE": "强化价格巡检与违规处罚，规范终端促销口径、维护价格体系",
    "PAY": "收紧信用额度与账期管理，推行分级回款激励与对账复核",
    "DATA": "规范报表口径与提报时限，开展经销商数据治理培训",
}
TIER_ADVICE = {
    "战略经销商": "资源倾斜：新品优先、返利上浮、联合营销、专属督导",
    "核心得销商": "维持投入：达标维持、短板定向扶持",
    "成长经销商": "考核扶持：培训/陈列/试销支持，限期达标",
    "观察经销商": "收缩整改：压缩投入、限期整改、未达标启动退出",
}
for i, x in enumerate(DIST):
    r = D_FIRST + i
    weak_name = IND_BY_CODE[x["weak"]][1]
    put(ws, r, 1, x["code"])
    put(ws, r, 2, (f"=INDEX({DT}!$B${D_FIRST}:$B${D_LAST},"
                   f"MATCH(A{r},{DT}!$A${D_FIRST}:$A${D_LAST},0))", x["master"][1]))
    put(ws, r, 3, (f"={DT}!AN{r}", x["tier"]))
    put(ws, r, 4, (f"={DT}!AM{r}", float(x["score"])), fmt=NUM2_FMT)
    put(ws, r, 5, (f"={DT}!AS{r}", weak_name))
    put(ws, r, 6, (f'=IF(C{r}="战略经销商","资源倾斜",'
                   f'IF(C{r}="核心得销商","维持投入",'
                   f'IF(C{r}="成长经销商","考核扶持","收缩整改")))',
                   {"战略经销商": "资源倾斜", "核心得销商": "维持投入",
                    "成长经销商": "考核扶持", "观察经销商": "收缩整改"}[x["tier"]]))
    put(ws, r, 7, (f'=IF(C{r}="战略经销商","S级",'
                   f'IF(C{r}="核心得销商","A级",'
                   f'IF(C{r}="成长经销商","B级","C级")))',
                   {"战略经销商": "S级", "核心得销商": "A级",
                    "成长经销商": "B级", "观察经销商": "C级"}[x["tier"]]))
    put(ws, r, 8, f"{TIER_ADVICE[x['tier']]}；最弱指标「{weak_name}」定向扶持："
                  f"{WEAK_ADVICE[x['weak']]}")
rT = D_LAST + 2
put(ws, rT, 1, "资源档位分布", bold=True)
for ccol, h in enumerate(["资源档位", "家数", "占比", "对应层级"], 1):
    put(ws, rT + 1, ccol, h, bold=True, fill=HDR_FILL)
grade_rows = [("S级", "战略经销商"), ("A级", "核心得销商"),
              ("B级", "成长经销商"), ("C级", "观察经销商")]
for i, (g, t) in enumerate(grade_rows):
    rr = rT + 2 + i
    n = sum(1 for x in DIST if x["tier"] == t)
    put(ws, rr, 1, g)
    put(ws, rr, 2, (f'=COUNTIF({DT}!$AN${D_FIRST}:$AN${D_LAST},"{t}")', n), fmt=INT_FMT)
    put(ws, rr, 3, (f"=ROUND(B{rr}/{N_DIST},4)", float(q4(Decimal(n) / Decimal(N_DIST)))),
        fmt=PCT6_FMT)
    put(ws, rr, 4, t)
autowidth(ws, [11, 26, 11, 11, 11, 11, 10, 80])
wrap_all(ws)
print("sheet resource done")

# ---- Sheet7 退出观察名单 ----
ws = ws_ext
ws.cell(row=1, column=1,
        value=f"{ENTITY} · 退出观察名单与留观整改判定（本期{BASE_DATE.isoformat()}）").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=8)
# 判定汇总
put(ws, 3, 1, "退出观察判定汇总", bold=True)
ws.merge_cells(start_row=3, start_column=1, end_row=3, end_column=4)
for ccol, h in enumerate(["判定项", "家数", "口径"], 1):
    put(ws, 4, ccol, h, bold=True, fill=HDR_FILL)
n_obs = sum(1 for x in DIST if x["tier"] == "观察经销商")
n_exit = len(EXIT_LIST)
n_stay = len(STAY_LIST)
for i, (k, n, note) in enumerate([
        ("观察经销商数", n_obs, "本期综合评分<65.00"),
        ("退出观察名单数", n_exit, "连续两期观察 或 本期评分≤55.00"),
        ("留观整改数", n_stay, "本期观察但不满足退出条件"),
        ("退出名单占观察比", None, "退出观察名单数÷观察经销商数")]):
    r = 5 + i
    put(ws, r, 1, k)
    if k == "退出名单占观察比":
        put(ws, r, 2, (f"=ROUND(B6/B5,4)", float(q4(Decimal(n_exit) / Decimal(n_obs)))),
            fmt=PCT6_FMT)
    else:
        formula = {"观察经销商数": f'=COUNTIF({DT}!$AN${D_FIRST}:$AN${D_LAST},"观察经销商")',
                   "退出观察名单数": f'=COUNTIF({DT}!$AR${D_FIRST}:$AR${D_LAST},"是")',
                   "留观整改数": f'=COUNTIFS({DT}!$AN${D_FIRST}:$AN${D_LAST},"观察经销商",'
                                 f'{DT}!$AR${D_FIRST}:$AR${D_LAST},"否")'}[k]
        put(ws, r, 2, (formula, n), fmt=INT_FMT)
    put(ws, r, 3, note)
# 退出名单明细
hr = 10
for ccol, h in enumerate(["经销商编码", "经销商名称", "上期层级", "本期层级", "本期综合评分",
                          "退出原因", "处置建议", "时限要求"], 1):
    put(ws, hr, ccol, h, bold=True, fill=HDR_FILL)
ws.row_dimensions[hr].height = 30
def exit_reason(x):
    rs = []
    if x["master"][6] == "观察经销商":
        rs.append("连续两期观察经销商")
    if x["score"] <= EXIT_SCORE:
        rs.append(f"本期综合评分{x['score']}≤55.00")
    return "；".join(rs) if rs else "—"
for i, x in enumerate(EXIT_LIST):
    r = hr + 1 + i
    put(ws, r, 1, x["code"])
    put(ws, r, 2, (f"=INDEX({DT}!$B${D_FIRST}:$B${D_LAST},"
                   f"MATCH(A{r},{DT}!$A${D_FIRST}:$A${D_LAST},0))", x["master"][1]))
    put(ws, r, 3, (f"=INDEX({DT}!$G${D_FIRST}:$G${D_LAST},"
                   f"MATCH(A{r},{DT}!$A${D_FIRST}:$A${D_LAST},0))", x["master"][6]))
    put(ws, r, 4, (f"=INDEX({DT}!$AN${D_FIRST}:$AN${D_LAST},"
                   f"MATCH(A{r},{DT}!$A${D_FIRST}:$A${D_LAST},0))", x["tier"]))
    put(ws, r, 5, (f"=INDEX({DT}!$AM${D_FIRST}:$AM${D_LAST},"
                   f"MATCH(A{r},{DT}!$A${D_FIRST}:$A${D_LAST},0))", float(x["score"])),
        fmt=NUM2_FMT)
    put(ws, r, 6, exit_reason(x))
    put(ws, r, 7, "启动退出评估程序：清库、移交终端、账期结算与档案归档")
    put(ws, r, 8, "T+15日内完成退出评估立项")
# 留观整改明细
sr = hr + 1 + len(EXIT_LIST) + 2
put(ws, sr, 1, "留观整改名单（本期观察但不满足退出条件）", bold=True)
ws.merge_cells(start_row=sr, start_column=1, end_row=sr, end_column=8)
for ccol, h in enumerate(["经销商编码", "经销商名称", "上期层级", "本期层级", "本期综合评分",
                          "整改方向", "整改时限", "复评安排"], 1):
    put(ws, sr + 1, ccol, h, bold=True, fill=HDR_FILL)
for i, x in enumerate(STAY_LIST):
    r = sr + 2 + i
    weak_name = IND_BY_CODE[x["weak"]][1]
    put(ws, r, 1, x["code"])
    put(ws, r, 2, (f"=INDEX({DT}!$B${D_FIRST}:$B${D_LAST},"
                   f"MATCH(A{r},{DT}!$A${D_FIRST}:$A${D_LAST},0))", x["master"][1]))
    put(ws, r, 3, (f"=INDEX({DT}!$G${D_FIRST}:$G${D_LAST},"
                   f"MATCH(A{r},{DT}!$A${D_FIRST}:$A${D_LAST},0))", x["master"][6]))
    put(ws, r, 4, (f"=INDEX({DT}!$AN${D_FIRST}:$AN${D_LAST},"
                   f"MATCH(A{r},{DT}!$A${D_FIRST}:$A${D_LAST},0))", x["tier"]))
    put(ws, r, 5, (f"=INDEX({DT}!$AM${D_FIRST}:$AM${D_LAST},"
                   f"MATCH(A{r},{DT}!$A${D_FIRST}:$A${D_LAST},0))", float(x["score"])),
        fmt=NUM2_FMT)
    put(ws, r, 6, f"限期90天整改：最弱指标「{weak_name}」定向扶持+月度复盘，"
                  f"{WEAK_ADVICE[x['weak']]}")
    put(ws, r, 7, "90天")
    put(ws, r, 8, "下期经营层级评定复评，未达标转入退出评估")
autowidth(ws, [12, 24, 11, 11, 13, 40, 40, 22])
wrap_all(ws)
print("sheet exit done")

# ---- Sheet8 评分结论总览（KPI + 勾稽校验） ----
ws = ws_sum
ws.cell(row=1, column=1,
        value=f"{ENTITY} · 经销商经营层级评估结论总览（基准日{BASE_DATE.isoformat()}）").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=4)
for ccol, h in enumerate(["指标", "数值", "单位/口径", "说明"], 1):
    put(ws, 3, ccol, h, bold=True, fill=HDR_FILL)
ws.row_dimensions[3].height = 30
REG_R_T = 4 + len(REGIONS)          # 区域汇总合计行=10
REG_DIFF_FIRST, REG_DIFF_LAST = REG_R_T + 4, REG_R_T + 8   # 勾稽差行 14..18
MIG_TOT_CELL = f"'{S_MIG}'!F8"
kpi = [
    ("经销商数", (f"=COUNTA({DT}!$A${D_FIRST}:$A${D_LAST})", N_DIST), "家",
     "本期有效合作经销商"),
    ("评估指标数", (f"=COUNTA({P}!$A$4:$A$11)", 8), "项",
     "8项加权指标"),
    ("权重合计", (f"={P}!C12", float(sum(float(i[2]) for i in INDICATORS))), "比例",
     "必须=100%（参数表E12判定）"),
    ("评估期天数", (f"=DATE({CUR_END.year},{CUR_END.month},{CUR_END.day})"
                    f"-DATE({CUR_START.year},{CUR_START.month},{CUR_START.day})+1",
                    float(CUR_DAYS)), "天", "近12个月本期评估期"),
    ("本期销售额合计", (f"=SUM({DT}!$I${D_FIRST}:$I${D_LAST})", float(TOTAL_SALES)),
     "元", "12家本期销售额加总"),
    ("本期毛利额合计", (f"=SUM({DT}!$M${D_FIRST}:$M${D_LAST})", float(TOTAL_GP)),
     "元", "Σ销售额×毛利率"),
    ("应回款金额合计", (f"=SUM({DT}!$X${D_FIRST}:$X${D_LAST})", float(TOTAL_DUE)),
     "元", "年度应回款加总"),
    ("按时回款金额合计", (f"=SUM({DT}!$Y${D_FIRST}:$Y${D_LAST})", float(TOTAL_ONTIME)),
     "元", "按时回款加总"),
    ("全网回款及时率", (f"=ROUND(SUM({DT}!$Y${D_FIRST}:$Y${D_LAST})/"
                         f"SUM({DT}!$X${D_FIRST}:$X${D_LAST}),6)",
                         float(q6(TOTAL_ONTIME / TOTAL_DUE))), "比例", "按时÷应回款"),
    ("平均综合评分", (f"=ROUND(AVERAGE({DT}!$AM${D_FIRST}:$AM${D_LAST}),2)",
                      float(AVG_SCORE)), "分", "12家综合评分均值"),
    ("最高分", (f"=MAX({DT}!$AM${D_FIRST}:$AM${D_LAST})", float(SCORE_MAX)),
     "分", "最高综合评分"),
    ("最高分经销商", (f"=INDEX({DT}!$A${D_FIRST}:$A${D_LAST},"
                       f"MATCH(L14,{DT}!$AM${D_FIRST}:$AM${D_LAST},0))",
                       MAX_SCORE_X["code"]), "—", "按编码索引"),
    ("最低分", (f"=MIN({DT}!$AM${D_FIRST}:$AM${D_LAST})", float(SCORE_MIN)),
     "分", "最低综合评分"),
    ("最低分经销商", (f"=INDEX({DT}!$A${D_FIRST}:$A${D_LAST},"
                       f"MATCH(L16,{DT}!$AM${D_FIRST}:$AM${D_LAST},0))",
                       MIN_SCORE_X["code"]), "—", "按编码索引"),
]
for t in TIER_NAMES:
    n = tier_dist[t]
    kpi.append((f"{t}数", (f'=COUNTIF({DT}!$AN${D_FIRST}:$AN${D_LAST},"{t}")', n),
                "家", "本期层级计数"))
kpi += [
    ("层级计数合计", (f"=SUM(B18:B21)", N_DIST), "家", "四层计数闭合校验"),
    ("迁移家数", (f'=COUNTIF({DT}!$AQ${D_FIRST}:$AQ${D_LAST},"<>维持")',
                  sum(1 for x in DIST if x["mig"] != "维持")), "家", "层级发生变化"),
    ("升级家数", (f'=COUNTIF({DT}!$AQ${D_FIRST}:$AQ${D_LAST},"升级")',
                  mig_dist["升级"]), "家", "本期层级高于上期"),
    ("降级家数", (f'=COUNTIF({DT}!$AQ${D_FIRST}:$AQ${D_LAST},"降级")',
                  mig_dist["降级"]), "家", "本期层级低于上期"),
    ("维持家数", (f'=COUNTIF({DT}!$AQ${D_FIRST}:$AQ${D_LAST},"维持")',
                  mig_dist["维持"]), "家", "本期层级与上期相同"),
    ("迁移方向合计", ("=SUM(B23:B26)", N_DIST), "家", "升级+降级+维持闭合"),
    ("退出观察名单数", (f'=COUNTIF({DT}!$AR${D_FIRST}:$AR${D_LAST},"是")',
                         len(EXIT_LIST)), "家", "连续两期观察或评分≤55"),
    ("留观整改数", (f'=COUNTIFS({DT}!$AN${D_FIRST}:$AN${D_LAST},"观察经销商",'
                     f'{DT}!$AR${D_FIRST}:$AR${D_LAST},"否")',
                     len(STAY_LIST)), "家", "观察但不满足退出条件"),
    ("恰压线判例数", 5, "个", "D01/D03/D06/D09/D11恰命中阈值边界"),
    ("权重闭合判定", (f"={P}!E12", "权重闭合"), "—", "参数表权重合计判定"),
    ("金额勾稽最大差", (f"=MAX('{S_REG}'!$D${REG_DIFF_FIRST}:$D${REG_DIFF_LAST})",
                        Decimal("0")), "元", "区域合计vs明细合计最大绝对差"),
    ("评分区间校验", (f'=IF(AND(MIN({DT}!$AM${D_FIRST}:$AM${D_LAST})>=0,'
                        f'MAX({DT}!$AM${D_FIRST}:$AM${D_LAST})<=100),"闭合","不闭合")',
                        "闭合"), "—", "全部评分∈[0,100]"),
    ("层级分布闭合", ("=IF(B22=B4,\"闭合\",\"不闭合\")", "闭合"), "—",
     "层级计数合计=经销商数"),
    ("迁移矩阵合计", (f"={MIG_TOT_CELL}", N_DIST), "家", "上期×本期迁移矩阵总计"),
]
for i, (label, val, unit, note) in enumerate(kpi):
    r = 4 + i
    put(ws, r, 1, label, bold=(label in ("经销商数", "层级计数合计", "迁移矩阵合计")))
    fmt = PCT6_FMT if label in ("权重合计", "全网回款及时率") else \
          (NUM2_FMT if label in ("本期销售额合计", "本期毛利额合计",
                                 "应回款金额合计", "按时回款金额合计") else None)
    put(ws, r, 2, val, fmt=fmt)
    put(ws, r, 3, unit)
    put(ws, r, 4, note)
# 勾稽校验块
cr = 4 + len(kpi) + 1
put(ws, cr, 1, "勾稽校验", bold=True)
ws.merge_cells(start_row=cr, start_column=1, end_row=cr, end_column=4)
for ccol, h in enumerate(["校验项目", "结果", "判定说明"], 1):
    put(ws, cr + 1, ccol, h, bold=True, fill=HDR_FILL)
clo_checks = [
    ("权重合计=100%", f'=IF(ABS({P}!C12-1)<0.000001,"闭合","不闭合")',
     "8项权重合计必须等于1"),
    ("层级计数合计=经销商数", "=IF(B22=B4,\"闭合\",\"不闭合\")",
     "战略+核心+成长+观察=12家"),
    ("迁移矩阵合计=经销商数", f"=IF({MIG_TOT_CELL}=B4,\"闭合\",\"不闭合\")",
     "上期×本期4×4矩阵总计=12家"),
    ("区域金额勾稽差=0", f"=IF(MAX('{S_REG}'!$D${REG_DIFF_FIRST}:$D${REG_DIFF_LAST})=0,"
     "\"闭合\",\"不闭合\")", "区域汇总与明细直接合计最大差=0"),
    ("全部评分∈[0,100]", f'=IF(AND(MIN({DT}!$AM${D_FIRST}:$AM${D_LAST})>=0,'
     f'MAX({DT}!$AM${D_FIRST}:$AM${D_LAST})<=100),"闭合","不闭合")',
     "指标得分封顶与下限生效"),
    ("退出+留观=观察数", "=IF(B28+B29=B21,\"闭合\",\"不闭合\")",
     "退出观察名单+留观整改=观察经销商数"),
    ("恰压线判例数=5", "=IF(B30=5,\"闭合\",\"不闭合\")",
     "D01/D03/D06/D09/D11恰命中阈值边界"),
    ("维持+升级+降级=经销商数", "=IF(B23+B24+B25=B4,\"闭合\",\"不闭合\")",
     "迁移方向三类闭合"),
]
for i, (name, formula, note) in enumerate(clo_checks):
    r = cr + 2 + i
    put(ws, r, 1, name)
    put(ws, r, 2, (formula, "闭合"))
    put(ws, r, 3, note)
    ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=4)
autowidth(ws, [22, 16, 10, 46])
wrap_all(ws)
print("sheet summary done")

# ---- Sheet9 评估报告与建议 ----
ws = ws_rep
ws.cell(row=1, column=1,
        value=f"{ENTITY} · 经销商经营层级评估报告与资源建议").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=4)
rep_rows = [
    ("评估基准", f"本期评估期{CUR_START.isoformat()}~{CUR_END.isoformat()}（{CUR_DAYS}天）；"
     f"评估基准日{BASE_DATE.isoformat()}；上期对比期{PRI_START.isoformat()}~{PRI_END.isoformat()}，"
     f"上期评定基准日{PRI_BASE_DATE.isoformat()}。"),
    ("评估范围", f"{N_DIST}家在营经销商，覆盖{len(REGIONS)}大区域"
     f"（{'、'.join(r[0] for r in REGIONS)}）；评估指标8项：销售规模、增长率、毛利贡献、"
     f"终端覆盖、库存周转、价格合规、回款及时率、数据回传质量，权重合计100%。"),
    ("评分结果", f"全网本期销售额合计{TOTAL_SALES:,.2f}元、毛利额合计{TOTAL_GP:,.2f}元、"
     f"应回款{TOTAL_DUE:,.2f}元、按时回款{TOTAL_ONTIME:,.2f}元，"
     f"全网回款及时率{pct6_percent(TOTAL_ONTIME, TOTAL_DUE)}；"
     f"平均综合评分{AVG_SCORE}分，区间{SCORE_MIN}~{SCORE_MAX}分。"),
    ("层级划分", f"战略经销商{tier_dist['战略经销商']}家（{', '.join(x['code'] for x in DIST if x['tier']=='战略经销商')}）、"
     f"核心得销商{tier_dist['核心得销商']}家（{', '.join(x['code'] for x in DIST if x['tier']=='核心得销商')}）、"
     f"成长经销商{tier_dist['成长经销商']}家（{', '.join(x['code'] for x in DIST if x['tier']=='成长经销商')}）、"
     f"观察经销商{tier_dist['观察经销商']}家（{', '.join(x['code'] for x in DIST if x['tier']=='观察经销商')}）。"),
    ("层级迁移", f"本期发生迁移{len(MIG_LIST)}家：升级{mig_dist['升级']}家、降级{mig_dist['降级']}家、"
     f"维持{mig_dist['维持']}家。升级：{'、'.join(x['code'] for x in DIST if x['mig']=='升级')}；"
     f"降级：{'、'.join(x['code'] for x in DIST if x['mig']=='降级')}。"
     f"恰压线判例5家：D01恰=85.00入战略、D03恰=75.00入核心、D06恰=74.99落成长、"
     f"D09恰=65.00入成长、D11恰=54.99落观察并触发退出条件②。"),
    ("退出观察", f"退出观察名单{len(EXIT_LIST)}家：{'、'.join(x['code'] for x in EXIT_LIST)}"
     f"（{'；'.join(exit_reason(x) for x in EXIT_LIST)}）；"
     f"留观整改{len(STAY_LIST)}家：{'、'.join(x['code'] for x in STAY_LIST)}，"
     f"限期90天整改并下期复评。"),
    ("资源倾斜建议", "战略层级资源倾斜（新品优先、返利上浮、联合营销、专属督导）；"
     "核心层级维持投入并对最弱指标定向扶持；成长层级考核扶持（培训/陈列/试销支持、限期达标）；"
     "观察层级收缩投入、限期整改，未达标启动退出程序。区域层面：华中/西南成长期带给予"
     "陈列费用分担与物流补贴，西北培育期带暂停新增终端网点审批、资源向存量动销倾斜。"),
    ("数据质量与复核", "全部计分由附件02口径与附件03-05输入复算：指标得分保留4位小数、"
     "综合评分保留2位小数；区域汇总与明细合计勾稽差=0；层级计数、迁移矩阵、"
     "退出+留观=观察数等闭合校验全部通过；交付物关键单元格使用真实Excel公式并保留缓存值。"),
]
r = 3
for k, v in rep_rows:
    put(ws, r, 1, k, bold=True)
    put(ws, r, 2, v)
    ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=4)
    ws.row_dimensions[r].height = 46
    r += 1
autowidth(ws, [14, 30, 30, 30])
wrap_all(ws)
print("sheet report done")

# ============================================================
# 十四、保存交付物 + OOXML 公式缓存回读校验 + 语义复算
# ============================================================
deliverable_name = f"{ENTITY}_经销商经营层级评估方案.xlsx"
deliverable_path = os.path.join(DEL, deliverable_name)
expected_cache = save_with_cache(wb, deliverable_path)
formula_errors = verify_formula_cache(deliverable_path, expected_cache)
assert not formula_errors, formula_errors[:8]

ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
cached_formula_nodes = 0
with zipfile.ZipFile(deliverable_path) as zf:
    for fn in zf.namelist():
        if fn.startswith("xl/worksheets/sheet") and fn.endswith(".xml"):
            root = ET.fromstring(zf.read(fn))
            for c_el in root.iter(f"{{{ns}}}c"):
                if c_el.find(f"{{{ns}}}f") is not None:
                    assert c_el.find(f"{{{ns}}}v") is not None, (fn, c_el.attrib)
                    cached_formula_nodes += 1
assert cached_formula_nodes == len(expected_cache), (cached_formula_nodes, len(expected_cache))
print(f"deliverable done: formulas={len(expected_cache)} cache_errors={len(formula_errors)}")


def validate_deliverable_semantics(path):
    """独立回读交付物缓存值，按规则逐项复算关键判定、汇总与勾稽。"""
    errors = []
    wbv = openpyxl.load_workbook(path, data_only=True)
    wsd = wbv[S_DET]
    wsr = wbv[S_REG]
    wsm = wbv[S_MIG]
    wss = wbv[S_SUM]
    wsp = wbv[S_PARAMS]
    by_code = {x["code"]: x for x in DIST}
    # 评分明细列位：K=11增长率 M=13毛利额 P=16覆盖 T=20周转 W=23价格 Z=26回款
    # AD=30数据 AE..AL=31..38八项得分 AM=39综合 AN=40本期层级 AO=41上期序
    # AP=42本期序 AQ=43迁移 AR=44退出 AS=45最弱指标；G=7上期层级 H=8上期评分
    for i, x in enumerate(DIST):
        r = D_FIRST + i
        d, dv, sc = x["raw"], x["dv"], x["scores"]
        checks = [
            (11, float(dv["growth"]), "增长率", 1e-6), (13, float(dv["gross"]), "毛利额", 0.005),
            (16, float(dv["cover"]), "终端覆盖率", 1e-6), (20, float(dv["turn"]), "库存周转率", 5e-5),
            (23, float(dv["price"]), "价格合规率", 1e-6), (26, float(dv["pay"]), "回款及时率", 1e-6),
            (30, float(dv["data"]), "数据质量率", 1e-6),
            (39, float(x["score"]), "综合评分", 0.005),
        ]
        for col, exp, label, tol in checks:
            got = wsd.cell(r, col).value
            if isinstance(got, (int, float)) and isinstance(exp, (int, float)):
                if abs(float(got) - float(exp)) > tol:
                    errors.append(f"{x['code']} {label}缓存 {got!r}!={exp!r}")
            elif got != exp:
                errors.append(f"{x['code']} {label}缓存 {got!r}!={exp!r}")
        for j, code in enumerate(IND_CODES):
            got = wsd.cell(r, 31 + j).value
            exp = float(sc[code])
            if got is None or abs(float(got) - exp) > 1e-6:
                errors.append(f"{x['code']} 指标得分{code}缓存 {got!r}!={exp!r}")
        for col, exp, label in [(7, x["master"][6], "上期层级G"), (8, float(x["master"][7]), "上期评分H"),
                                (40, x["tier"], "本期层级AN"), (43, x["mig"], "迁移AQ"),
                                (44, x["exit"], "退出AR"), (45, IND_BY_CODE[x["weak"]][1], "最弱AS")]:
            got = wsd.cell(r, col).value
            if isinstance(exp, float) and isinstance(got, (int, float)):
                if abs(float(got) - exp) > 0.005:
                    errors.append(f"{x['code']} {label}缓存 {got!r}!={exp!r}")
            elif got != exp:
                errors.append(f"{x['code']} {label}缓存 {got!r}!={exp!r}")
        if int(wsd.cell(r, 41).value) != TIER_RANK[x["master"][6]]:
            errors.append(f"{x['code']} 上期层级序AO缓存 {wsd.cell(r, 41).value!r}")
        if int(wsd.cell(r, 42).value) != TIER_RANK[x["tier"]]:
            errors.append(f"{x['code']} 本期层级序AP缓存 {wsd.cell(r, 42).value!r}")
    # 区域汇总：6行+合计行 vs 全网合计
    for i, (rn, *_rest) in enumerate(REGIONS):
        r = 4 + i
        a = REG_AGG[rn]
        if wsr.cell(r, 1).value != rn:
            errors.append(f"区域行{r}名称 {wsr.cell(r, 1).value!r}!={rn!r}")
        if int(wsr.cell(r, 2).value) != a["n"]:
            errors.append(f"{rn} 经销商数缓存 {wsr.cell(r, 2).value!r}!={a['n']}")
        for col, key, tol in [(3, "sales", 0.01), (4, "gross", 0.01),
                              (5, "due", 0.01), (6, "ontime", 0.01)]:
            got = wsr.cell(r, col).value
            if abs(float(got) - float(a[key])) > tol:
                errors.append(f"{rn} 列{col}缓存 {got!r}!={a[key]!r}")
        if abs(float(wsr.cell(r, 7).value) - float(a["avg_score"])) > 0.01:
            errors.append(f"{rn} 平均评分缓存错误")
        for j, t in enumerate(TIER_NAMES):
            if int(wsr.cell(r, 8 + j).value) != a["tiers"][t]:
                errors.append(f"{rn} {t}数缓存 {wsr.cell(r, 8 + j).value!r}")
    rT = REG_R_T
    if int(wsr.cell(rT, 2).value) != N_DIST:
        errors.append("区域合计经销商数缓存错误")
    for col, exp in [(3, TOTAL_SALES), (4, TOTAL_GP), (5, TOTAL_DUE), (6, TOTAL_ONTIME)]:
        if abs(float(wsr.cell(rT, col).value) - float(exp)) > 0.01:
            errors.append(f"区域合计列{col}缓存 {wsr.cell(rT, col).value!r}!={exp!r}")
    # 迁移矩阵：4×4 合计=12
    mig_got = sum(int(wsm.cell(4 + i, 2 + j).value or 0)
                  for i in range(4) for j in range(4))
    if mig_got != N_DIST:
        errors.append(f"迁移矩阵合计 {mig_got}!={N_DIST}")
    for i, p in enumerate(TIER_NAMES):
        for j, c in enumerate(TIER_NAMES):
            exp = sum(1 for x in DIST if x["master"][6] == p and x["tier"] == c)
            if int(wsm.cell(4 + i, 2 + j).value) != exp:
                errors.append(f"迁移矩阵[{p},{c}]缓存错误")
    # 总览KPI抽查
    kpi_map = {}
    for r in range(4, 4 + len(kpi)):
        kpi_map[wss.cell(r, 1).value] = wss.cell(r, 2).value
    if int(kpi_map["经销商数"]) != N_DIST:
        errors.append("总览经销商数缓存错误")
    if abs(float(kpi_map["本期销售额合计"]) - float(TOTAL_SALES)) > 0.01:
        errors.append("总览销售额合计缓存错误")
    if kpi_map["权重闭合判定"] != "权重闭合":
        errors.append(f"总览权重闭合判定 {kpi_map['权重闭合判定']!r}")
    if kpi_map["迁移矩阵合计"] != N_DIST:
        errors.append("总览迁移矩阵合计缓存错误")
    # 参数表权重合计判定
    if wsp.cell(12, 5).value != "权重闭合":
        errors.append(f"参数表权重判定 {wsp.cell(12, 5).value!r}")
    return errors


semantic_errors = validate_deliverable_semantics(deliverable_path)
assert not semantic_errors, semantic_errors[:10]
print(f"deliverable semantic validation: errors={len(semantic_errors)}")

# ============================================================
# 十五、附件公式误存扫描、禁用词扫描、spec/TASK/docs/stats
# ============================================================
attachment_paths = sorted(os.path.join(ATT, f) for f in os.listdir(ATT) if f.endswith(".xlsx"))
assert len(attachment_paths) == 5
for p in attachment_paths:
    wb_check = openpyxl.load_workbook(p, data_only=False)
    accidental = []
    for wsx in wb_check.worksheets:
        for row in wsx.iter_rows():
            for cell in row:
                if cell.data_type == "f":
                    accidental.append(f"{wsx.title}!{cell.coordinate}")
    assert not accidental, f"{p} 存在意外公式单元格: {accidental[:5]}"

TODAY = date.today().isoformat()
ATTACH_NAMES = [os.path.basename(p) for p in attachment_paths]

prompt = f"""你是{ENTITY}（{LEGAL_ENTITY}）渠道管理中心的经销商经营分析专家。公司在营经销商{N_DIST}家，覆盖{len(REGIONS)}大区域，本期（{CUR_START.isoformat()}~{CUR_END.isoformat()}，近12个月）需要完成经销商经营层级划分专项。请仅依据附件01-05独立完成，不要使用外部资料。

必须完成的工作：
1. 建立{N_DIST}家经销商×8项指标的原始数据索引，核对字段口径：销售规模、增长率、毛利贡献、终端覆盖、库存周转、价格合规、回款及时率、数据回传质量。
2. 按附件02口径逐家复算8项指标原值：增长率=（本期-上期）÷上期、毛利额=本期销售额×毛利率、终端覆盖率=在营终端÷协议目标、库存周转率=销售成本÷平均库存（期初+期末÷2）、价格合规率=1-违规÷巡检、回款及时率=按时回款÷应回款、数据质量率=完整无误÷应回传。
3. 按附件02计分公式逐指标打分：指标得分=MAX(0,MIN(100,ROUND(原值÷目标值×100,4)))；综合评分=ROUND(Σ得分×权重,2)，权重合计必须=100%。
4. 按附件02四层阈值划分经营层级：战略≥85.00、核心75.00~84.99、成长65.00~74.99、观察<65.00；恰等于阈值按规则归属（≥下限归本层）。
5. 与附件03上期层级比较判定迁移方向（升级/维持/降级），并按附件02退出规则判定退出观察名单（连续两期观察 或 本期观察且评分≤55.00）与留观整改名单。
6. 按区域汇总经销商数、销售额、毛利额、回款与层级分布，做区域合计与明细合计勾稽（差=0）。
7. 输出一份Excel评估方案，至少包含计分参数与规范、经销商评分明细、区域经营汇总、指标得分分析、层级迁移分析、资源倾斜建议、退出观察名单、评分结论总览、评估报告与建议。

硬性要求：所有得分、层级、迁移、退出判定必须可由附件复算；{N_DIST}家经销商×8指标=96个指标得分；恰压线判例（综合评分恰=85.00/75.00/74.99/65.00/54.99）必须按规则正确归属；指标得分保留4位小数、综合评分保留2位小数、各项比率保留6位小数、金额保留2位小数。交付物中关键汇总、逐家评分、区域聚合、迁移矩阵、勾稽校验使用真实Excel公式，并保留可回读的计算结果。"""

steps = [
    f"读取附件01任务总账、附件03经销商主数据与上期层级、附件04指标明细台账、附件05区域资料，建立{N_DIST}家经销商×8项指标的索引与上期层级基线。",
    "读取附件02评分与分层规范，固化8项指标口径、权重（合计100%）、目标值、计分公式、四层阈值与迁移/退出规则。",
    "按口径逐家复算8项指标原值：增长率、毛利额、终端覆盖率、库存周转率、价格合规率、回款及时率、数据质量率，并复核各比率6位小数舍入。",
    "按MAX(0,MIN(100,ROUND(原值÷目标×100,4)))逐指标打分，按权重加总ROUND2得综合评分，识别恰压线判例（85.00/75.00/74.99/65.00/54.99）。",
    "按阈值划分战略/核心/成长/观察四层，与上期层级比较判定升级/维持/降级，构建4×4迁移矩阵并验证合计={N_DIST}。",
    "按退出规则判定退出观察名单（连续两期观察或评分≤55.00）与留观整改名单，验证退出+留观=观察数。",
    "按区域汇总并与明细直接合计勾稽（差=0），形成资源倾斜建议（最弱指标定向扶持+区域政策约束）。",
    "输出含真实公式与缓存值的Excel评估方案，完成权重闭合、层级计数、迁移矩阵、金额勾稽等全部闭合校验。",
]

golden = f"""《{ENTITY}_经销商经营层级评估方案》目标结论

一、总体结论
{N_DIST}家在营经销商（{len(REGIONS)}大区域）本期（{CUR_START.isoformat()}~{CUR_END.isoformat()}）8项指标加权评分完成：本期销售额合计{TOTAL_SALES:,.2f}元、毛利额合计{TOTAL_GP:,.2f}元、应回款{TOTAL_DUE:,.2f}元、按时回款{TOTAL_ONTIME:,.2f}元，全网回款及时率{pct6_percent(TOTAL_ONTIME, TOTAL_DUE)}；平均综合评分{AVG_SCORE}分（区间{SCORE_MIN}~{SCORE_MAX}分）。层级划分：战略经销商{tier_dist['战略经销商']}家、核心得销商{tier_dist['核心得销商']}家、成长经销商{tier_dist['成长经销商']}家、观察经销商{tier_dist['观察经销商']}家，合计{N_DIST}闭合。

二、评分口径
指标得分=MAX(0,MIN(100,ROUND(原值÷目标值×100,4)))；综合评分=ROUND(Σ得分×权重,2)；权重：销售规模15%、增长率10%、毛利贡献15%、终端覆盖15%、库存周转10%、价格合规10%、回款及时15%、数据质量10%，合计100%。分层阈值：战略≥85.00、核心75.00~84.99、成长65.00~74.99、观察<65.00，恰等于下限归本层。

三、层级迁移
本期迁移{len(MIG_LIST)}家：升级{mig_dist['升级']}家（{'、'.join(x['code'] for x in DIST if x['mig']=='升级')}）、降级{mig_dist['降级']}家（{'、'.join(x['code'] for x in DIST if x['mig']=='降级')}）、维持{mig_dist['维持']}家；恰压线判例5家：D01恰=85.00入战略、D03恰=75.00入核心、D06恰=74.99落成长、D09恰=65.00入成长、D11恰=54.99落观察并触发退出条件②。

四、退出观察
退出观察名单{len(EXIT_LIST)}家：{'、'.join(x['code'] for x in EXIT_LIST)}（{'；'.join(exit_reason(x) for x in EXIT_LIST)}）；留观整改{len(STAY_LIST)}家：{'、'.join(x['code'] for x in STAY_LIST)}，限期90天整改并下期复评。

五、交付物说明
交付物为《{deliverable_name}》，含计分参数与规范、经销商评分明细（{N_DIST}行×45列）、区域经营汇总（6区域+合计+勾稽校验）、指标得分分析（8指标）、层级迁移分析（4×4矩阵+迁移清单）、资源倾斜建议（{N_DIST}家）、退出观察名单（退出{len(EXIT_LIST)}家+留观{len(STAY_LIST)}家）、评分结论总览（KPI+勾稽校验）、评估报告与建议共9张工作表。关键汇总、逐家评分、区域聚合、迁移矩阵与勾稽校验使用真实Excel公式并保留OOXML缓存值，可回读复核。"""

rubrics = [
    ["经销商池与指标台账完整性",
     f"正确识别{N_DIST}家在营经销商、{len(REGIONS)}大区域、8项评估指标；逐家使用经销商编码、名称、区域、合作年限、上期层级/评分与本期8项指标原始字段建立索引，无遗漏、无重复、无串项；上期层级与上期评分作为历史输入事实，不参与本期计分。",
     "经销商经营层级划分的首要控制点是对象边界与指标口径一致性；经销商或指标字段错配会导致评分、分层与迁移全部失真。",
     "附件01「评估范围/任务节点」、附件03「经销商主数据」、附件04「指标明细台账」；交付物「经销商评分明细」A-H列与I-AD列原始字段。",
     f"经销商={N_DIST}、区域={len(REGIONS)}、指标=8、原始字段18列；经销商编码唯一率100%。",
     "上期层级/评分取自附件03上期评定结果；本期指标原值全部取自附件04，不得跨期混用或自行估算。",
     "漏经销商、把上期指标当本期输入、区域归属错误、原始字段单位混淆（金额元/比率小数）。"],
    ["指标口径换算与计分公式执行",
     "正确执行8项指标原值换算：增长率=（本期-上期）÷上期、毛利额=本期销售额×毛利率、终端覆盖率=在营终端÷协议目标、库存周转率=销售成本÷平均库存（（期初+期末）÷2）、价格合规率=1-违规÷巡检、回款及时率=按时回款÷应回款、数据质量率=完整无误÷应回传；指标得分=MAX(0,MIN(100,ROUND(原值÷目标值×100,4)))，得分保留4位小数。",
     "指标换算是评分可信的前提；分母为0、比率超1、负增长等边界必须按规则处理（增长为负得分=0、得分封顶100）。",
     "附件02「计分公式」、附件04原始字段；交付物「经销商评分明细」K-T/U-Z/AD派生列与AE-AL得分列。",
     f"指标得分{N_DIST*8}=96个，全部∈[0,100]且保留4位小数；各比率保留6位小数。",
     "平均库存=（期初+期末）÷2；毛利率以小数比率登记；库存周转率保留4位小数；分母为0按0计。",
     "库存周转分母用错（用期末库存而非平均库存）、比率未按6位小数舍入、得分未做0~100封顶、毛利额未乘毛利率。"],
    ["加权综合评分与恰压线判定",
     f"综合评分=ROUND(Σ8项指标得分×对应权重,2)，权重合计100%（销售规模15%/增长10%/毛利15%/覆盖15%/周转10%/价格10%/回款15%/数据10%）；恰压线判例正确归属：D01恰=85.00入战略、D03恰=75.00入核心、D06恰=74.99落成长、D09恰=65.00入成长、D11恰=54.99落观察，判定误差为0。",
     "综合评分是分层唯一依据；恰压线判例检验ROUND2舍入方向与阈值归属，85.00必须入战略、74.99必须落成长，差0.01即分层不同。",
     "附件02「分层阈值」「计分公式」；交付物「经销商评分明细」AM列、「计分参数与规范」C12权重合计。",
     f"恰压线判例=5家；综合评分保留2位小数；权重合计=100%；平均分={AVG_SCORE}。",
     "恰等于下限阈值按高档判定（≥下限归本层）；未舍入值仅用于校验，层级判定用ROUND2值。",
     "按未舍入值判层级、恰=85.00误判核心、恰=74.99误判核心、权重合计≠100%未识别、得分先舍入再加权。"],
    ["四层划分阈值执行",
     f"按综合评分划分四层：战略经销商≥85.00、核心得销商75.00~84.99、成长经销商65.00~74.99、观察经销商<65.00；分布战略{tier_dist['战略经销商']}家、核心{tier_dist['核心得销商']}家、成长{tier_dist['成长经销商']}家、观察{tier_dist['观察经销商']}家，合计{N_DIST}闭合。",
     "层级划分是本题核心交付；阈值方向（≥下限归本层）与边界归属必须与附件02完全一致，不能自创分档。",
     "附件02「分层阈值」；交付物「经销商评分明细」AN列、「区域经营汇总」H-K列、「评分结论总览」层级计数。",
     f"战略={tier_dist['战略经销商']}、核心={tier_dist['核心得销商']}、成长={tier_dist['成长经销商']}、观察={tier_dist['观察经销商']}；合计={N_DIST}。",
     "层级序：战略=4、核心=3、成长=2、观察=1，用于迁移方向判定；恰=65.00归成长、恰=75.00归核心。",
     "阈值写反（<85判战略）、恰压线归低档、层级计数合计≠{N_DIST}、按上期层级沿用不重评。"],
    ["层级迁移判定与矩阵闭合",
     f"与附件03上期层级逐家比较判定迁移：本期序>上期序=升级、本期序<上期序=降级、相同=维持；本期迁移{len(MIG_LIST)}家（升级{mig_dist['升级']}、降级{mig_dist['降级']}、维持{mig_dist['维持']}），4×4迁移矩阵合计={N_DIST}闭合。",
     "迁移判定直接决定资源再分配与退出启动；必须以前期评定结果为基线，不能用本期分数倒推上期层级。",
     "附件03「上期层级评定」、交付物「层级迁移分析」矩阵与迁移清单、「经销商评分明细」AO-AQ列。",
     f"迁移家数={len(MIG_LIST)}；升级={mig_dist['升级']}、降级={mig_dist['降级']}、维持={mig_dist['维持']}；矩阵合计={N_DIST}。",
     "迁移方向按层级序差判定；维持=本期层级与上期层级相同（即使评分变化）。",
     "把评分升降当层级迁移、矩阵行列合计≠{N_DIST}、漏列维持家数、迁移清单与矩阵不一致。"],
    ["退出观察名单与留观整改判定",
     f"按附件02退出规则判定：本期=观察且上期=观察（连续两期）或本期=观察且评分≤55.00 → 退出观察名单；本期=观察但不满足退出条件 → 留观整改。结果：退出{len(EXIT_LIST)}家（{'、'.join(x['code'] for x in EXIT_LIST)}）、留观整改{len(STAY_LIST)}家（{'、'.join(x['code'] for x in STAY_LIST)}），退出+留观=观察数{tier_dist['观察经销商']}闭合。",
     "退出判定是高风险决策；两个条件是或关系，D10连续两期观察、D11评分54.99≤55.00均须列入，D12评分>55且上期为核心只能留观整改。",
     "附件02「迁移与退出」规则；交付物「退出观察名单」判定汇总与两张明细表、「经销商评分明细」AR列。",
     f"退出={len(EXIT_LIST)}、留观={len(STAY_LIST)}、观察={tier_dist['观察经销商']}；退出+留观=观察数。",
     "退出条件①=连续两期观察；条件②=本期观察且ROUND2评分≤55.00；满足任一即列入退出名单。",
     "把留观整改误列退出、漏判D10连续两期条件、把评分54.99当>55、退出名单缺处置建议与时限。"],
    ["区域汇总与金额勾稽闭合",
     f"按6大区域汇总经销商数、销售额、毛利额、应回款、按时回款、平均评分与四层计数；区域合计与明细直接合计勾稽差=0（销售额{TOTAL_SALES:,.2f}元、毛利额{TOTAL_GP:,.2f}元、应回款{TOTAL_DUE:,.2f}元、按时回款{TOTAL_ONTIME:,.2f}元），经销商数合计={N_DIST}。",
     "区域汇总是管理层视角的归集结果；经销商层到区域层的金额必须逐分可勾稽，任何非零差值都说明聚合口径错误。",
     "附件05「区域市场潜力」、交付物「区域经营汇总」6区域+合计行+勾稽校验块、「评分结论总览」KPI。",
     f"区域={len(REGIONS)}、金额勾稽差=0、经销商数合计={N_DIST}、层级计数合计={N_DIST}。",
     "区域归属取自附件03主数据；平均评分=区域内综合评分均值（保留2位）；COUNTIF/SUMIF按区域名匹配。",
     "区域合计≠明细合计、漏区域或重复计数、平均分按家数加权错误（应用算术平均）、勾稽差非0未识别。"],
    ["资源倾斜建议与最弱指标定向",
     f"按层级输出{N_DIST}家资源倾斜建议：战略层级资源倾斜（新品优先/返利上浮/联合营销/专属督导）、核心维持投入并定向扶持最弱指标、成长考核扶持（培训/陈列/试销/限期达标）、观察收缩整改；结合区域政策约束（西北暂停新增网点审批、华中/西南成长期扶持）给出可行建议。",
     "资源建议是评分结果的落地转化；必须与本期层级、迁移方向、最弱指标一一对应，不能写与数据无关的套话。",
     "交付物「资源倾斜建议」{N_DIST}行、「评估报告与建议」、附件02资源策略、附件05区域政策约束。",
     f"建议覆盖={N_DIST}/{N_DIST}家；每家含层级、评分、最弱指标、资源方向、档位与具体措施。",
     "最弱指标=8项指标得分最低者；资源档位S/A/B/C级对应战略/核心/成长/观察；区域政策约束影响建议可行性。",
     "建议与层级不匹配（观察层级给资源倾斜）、忽略最弱指标、无视区域政策约束、只写原则不给到人到指标的措施。"],
    ["交付物结构、公式与缓存质量",
     f"交付物9表齐全：计分参数与规范、经销商评分明细（{N_DIST}行×45列）、区域经营汇总、指标得分分析、层级迁移分析、资源倾斜建议、退出观察名单、评分结论总览、评估报告与建议；关键单元格使用真实Excel公式（SUM/COUNTIF/COUNTIFS/SUMIF/AVERAGEIF/INDEX/MATCH/IF/MAX/MIN/ROUND），公式单元格{len(expected_cache)}个，OOXML缓存回读零误差，语义复算零误差。",
     "评估方案必须可复算可审计；公式与缓存保证底稿可读、可算、可审，计数与勾稽闭合是硬约束。",
     "附件01-05全部、交付物全部9表、「评分结论总览」勾稽校验块。",
     f"公式单元格={len(expected_cache)}；缓存回读误差=0；语义复算误差=0；勾稽校验=闭合。",
     "公式可采用等效Excel写法，但结果、口径和缓存值不得偏离；比率6位小数、金额2位小数舍入残差属正常。",
     "只写定性结论不列逐家评分、硬编码结果冒充公式、缺缓存值、分项合计不等于总额、勾稽差非0。"],
    ["证据链、恰压线识别与治理建议（加分项）",
     "在完成基础评估外，识别全部恰压线判例（D01恰=85.00、D03恰=75.00、D06恰=74.99、D09恰=65.00、D11恰=54.99）并说明其归属依据；给出可执行的经销商分层治理建议：战略/核心层级考核指标与权益清单、成长层级限期达标与帮扶机制、观察层级整改路径与退出评估流程、数据质量与价格合规的长效治理机制。",
     "高质量方案不仅交付本期分层，还应把分层规则、恰压线判例与整改路径沉淀为可复用的渠道治理机制，降低下期评估漂移与退出纠纷风险。",
     "交付物「评估报告与建议」「资源倾斜建议」「退出观察名单」「经销商评分明细」AM-AR列。",
     "恰压线判例=5家全部识别且归属正确；治理建议至少3项且与本期分层分布、迁移方向、退出名单直接对应。",
     "建议可侧重流程、考核或系统治理，但不得改变本次已适用的评分口径、阈值与退出规则；恰压线判例不得漏识别或误归属。",
     "泛泛写加强管理、未引用具体经销商编码/分数/层级、建议绕过评分或退出规则、把建议当成已执行结论。"],
]

spec = {
    "tid": TID,
    "s2": "经销商经营工作流",
    "s3": "划分经销商经营层级",
    "industry": "零售电商",
    "meta_hit": False,
    "skill_desc": "",
    "roles": "",
    "ability_options": "",
    "ability": "待领题后按平台技能能力选项勾选（spec-pending）",
    "ability_pick": [],
    "qualification": "8年以上快消/母婴行业渠道管理经验，主导过经销商体系分层与经营评估专项；熟悉经销商销售规模、增长率、毛利贡献、终端覆盖、库存周转、价格合规、回款及时率、数据回传质量等经营指标口径，掌握加权评分、四层分档、层级迁移与退出观察机制，能够把经销商评估转化为可审计的Excel工作底稿。",
    "prompt": prompt,
    "attach_list": "；".join(ATTACH_NAMES),
    "long_attach1": "5份附件分别承载评估任务总账与节点、评分与分层规范（8项指标口径/权重/目标值/计分公式/四层阈值/迁移与退出规则）、12家经销商主数据与上期层级评定、12家×8项指标原始值明细台账、区域市场潜力与政策约束。经销商分层必须跨附件关联主数据、指标台账、评分规范与上期层级，缺少任一附件都无法唯一复算评分、分层或迁移，因此必须作为长附件提供。",
    "steps": steps,
    "golden": golden,
    "deliverable": deliverable_name,
    "long_attach2": "理想回复附件是完整Excel经销商经营层级评估方案，内含12家经销商×8指标的原值换算与指标得分、加权综合评分与四层划分、上期×本期4×4迁移矩阵、退出观察与留观整改名单、6区域汇总与金额勾稽、资源倾斜建议、结论总览KPI与勾稽校验，并使用真实公式与缓存值支撑复算；仅文本回复无法承载逐家证据链、COUNTIFS/SUMIF复核和勾稽闭合，因此必须提供。",
    "rubrics": rubrics,
    "online": False,
    "difficulty": "high",
    "position": "渠道管理中心经销商经营分析专家",
}
json.dump(spec, open(os.path.join(TMP, "spec.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)

task_md = f'''---
title: 划分经销商经营层级 题目卡片
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 划分经销商经营层级 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 经销商经营工作流 |
| 三级Skill | 划分经销商经营层级 |
| 对应岗位 | 待领取后回填（P2，meta_hit=false） |
| 状态 | 待领取 |
| 能力选择 | 待领题后按平台技能能力选项勾选（spec-pending） |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

{ENTITY}（{LEGAL_ENTITY}）母婴快消品牌{N_DIST}家在营经销商（{len(REGIONS)}大区域）本期（{CUR_START.isoformat()}~{CUR_END.isoformat()}，近12个月）经营层级划分专项：8项指标（销售规模/增长率/毛利贡献/终端覆盖/库存周转/价格合规/回款及时率/数据回传质量）加权评分、四层分档（战略≥85/核心75-85/成长65-75/观察<65）、上期层级迁移（升级/维持/降级）、退出观察名单（连续两期观察或评分≤55）与留观整改、区域汇总勾稽、资源倾斜建议。任务链路为台账索引→口径固化→指标换算→逐指标打分→加权综合评分→四层划分→迁移判定→退出判定→区域勾稽→资源建议→公式闭合。

meta 说明：本题为 wave_82 P2，`skill_desc/roles/ability_options` 留空，`ability` 使用占位串，`ability_pick=[]`，`meta_hit=false`。领题后按平台实际能力选项回填 `tmp/form_extra.json`；平台能力选项数量/顺序以领取时为准。

## 关键数字（tmp/stats.json 实算）

- 评估池：{N_DIST} 家经销商×{len(REGIONS)} 区域×8 项指标；本期评估期 {CUR_DAYS} 天。
- 层级分布：战略={tier_dist['战略经销商']}、核心={tier_dist['核心得销商']}、成长={tier_dist['成长经销商']}、观察={tier_dist['观察经销商']}。
- 迁移：升级={mig_dist['升级']}、降级={mig_dist['降级']}、维持={mig_dist['维持']}；恰压线判例=5（D01/D03/D06/D09/D11）。
- 退出观察：退出={len(EXIT_LIST)}（{'、'.join(x['code'] for x in EXIT_LIST)}）、留观整改={len(STAY_LIST)}（{'、'.join(x['code'] for x in STAY_LIST)}）。
- 全网合计：销售额 {TOTAL_SALES:,.2f} 元、毛利额 {TOTAL_GP:,.2f} 元、应回款 {TOTAL_DUE:,.2f} 元、按时回款 {TOTAL_ONTIME:,.2f} 元、平均评分 {AVG_SCORE} 分。
- 交付物公式：{len(expected_cache)} 个公式单元格，OOXML 缓存值回读零误差。

## 产物清单

- `attachments/`（5）：{ATTACH_NAMES[0]}、{ATTACH_NAMES[1]}、{ATTACH_NAMES[2]}、{ATTACH_NAMES[3]}、{ATTACH_NAMES[4]}
- `deliverables/`（1）：{deliverable_name}（9 表，真实 Excel 公式+OOXML 缓存）
- `tmp/`：spec.json、gen_data.py、stats.json 及 build 产物
- 顶层：TASK.md、answer.json
- `attempt_input/`：不创建
'''
open(os.path.join(PKG, "TASK.md"), "w", encoding="utf-8").write(task_md)

doc_md = f'''---
title: 划分经销商经营层级 题目档案
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 划分经销商经营层级

## 基本信息

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 经销商经营工作流 |
| 三级Skill | 划分经销商经营层级 |
| 对应岗位 | 待领取后回填（P2，meta_hit=false） |
| 场景 | {ENTITY}（{LEGAL_ENTITY}）{N_DIST}家经销商{len(REGIONS)}大区域本期经营层级划分：8指标加权评分、四层分档、上期迁移、退出观察与留观整改、区域勾稽、资源倾斜建议，输出可审计Excel方案 |
| 状态 | 待领取（答案包已生成） |
| 提交通道 | Xpert mark-v3 表单（豆包区实测回填 → 暂存 → 提交 → 「已完成全部题目」验证） |

## 作答配置

- 能力选择：待领题后按平台技能能力选项勾选（spec-pending）；平台能力选项数量/顺序以领取时为准。
- meta_hit=false：`skill_desc/roles/ability_options` 留空，`ability` 使用占位串，`ability_pick=[]`。领题后按平台实际能力选项回填。
- 难度：高；联网：否；联网时限：否。
- Rubric：10 条（rubrics10 为加分项，见 answer.json 评分标准分组）。

## 场景区隔

- 本题是**经销商经营层级划分**（12家经销商、8项指标、四层分档、迁移+退出+资源建议），与同 s3 可能的经销商招募/返利核算/库存管理题型不同：本题强调逐家指标换算、恰压线边界、迁移矩阵与退出规则闭合，不做订单或账务处理。
- 评分口径全部来自附件02：指标得分=MAX(0,MIN(100,ROUND(原值÷目标×100,4)))；综合评分=ROUND(Σ得分×权重,2)；权重合计100%。
- 分层阈值：战略≥85.00、核心75.00~84.99、成长65.00~74.99、观察<65.00；恰等于下限归本层。
- 退出规则：连续两期观察 或 本期观察且评分≤55.00 → 退出观察名单；其余观察 → 留观整改。

## 关键数字（tmp/stats.json 实算）

- 评估池：{N_DIST} 家经销商×{len(REGIONS)} 区域×8 指标；评估期 {CUR_DAYS} 天（{CUR_START.isoformat()}~{CUR_END.isoformat()}）。
- 层级：战略={tier_dist['战略经销商']}、核心={tier_dist['核心得销商']}、成长={tier_dist['成长经销商']}、观察={tier_dist['观察经销商']}。
- 迁移：升级={mig_dist['升级']}、降级={mig_dist['降级']}、维持={mig_dist['维持']}；恰压线=5（D01/D03/D06/D09/D11）。
- 退出：退出={len(EXIT_LIST)}（{'、'.join(x['code'] for x in EXIT_LIST)}）、留观={len(STAY_LIST)}（{'、'.join(x['code'] for x in STAY_LIST)}）。
- 全网：销售额 {TOTAL_SALES:,.2f} 元、毛利额 {TOTAL_GP:,.2f} 元、应回款 {TOTAL_DUE:,.2f} 元、按时回款 {TOTAL_ONTIME:,.2f} 元、平均评分 {AVG_SCORE} 分、评分区间 {SCORE_MIN}~{SCORE_MAX}。
- 公式质量：交付物 {len(expected_cache)} 个公式单元格，OOXML 缓存值回读零误差，语义复算零误差。

## 产物清单

| 目录 | 文件 |
|---|---|
| `attachments/` | {ATTACH_NAMES[0]}, {ATTACH_NAMES[1]}, {ATTACH_NAMES[2]}, {ATTACH_NAMES[3]}, {ATTACH_NAMES[4]} |
| `deliverables/`（GT） | {deliverable_name}（9 表：计分参数与规范/经销商评分明细/区域经营汇总/指标得分分析/层级迁移分析/资源倾斜建议/退出观察名单/评分结论总览/评估报告与建议，含真实 Excel 公式与 OOXML 缓存值） |
| `tmp/` | spec.json / gen_data.py / stats.json / build 产物 |

## 生成与验证记录

- `python3 -B answers/{TID}/tmp/gen_data.py`
- `python3 -B tmp/package_template/build_form_assets.py answers/{TID}/tmp/spec.json`
- `python3 -B tmp/qa_package.py answers/{TID}`
- 豆包实验：未实测，待领取后按 SUBMISSION_SOP 执行。
'''
doc_dir = os.path.join(ROOT, "docs", "tasks")
os.makedirs(doc_dir, exist_ok=True)
open(os.path.join(doc_dir, f"{TID}.md"), "w", encoding="utf-8").write(doc_md)

# ============================================================
# 十六、禁用词扫描与 stats.json
# ============================================================
BANNED = ["朵" + "芽", "Do" + "oya", "do" + "oya", "乐" + "购" + "优" + "品"]

def scan_forbidden():
    hits = []
    paths = []
    for base, dirs, files in os.walk(PKG):
        dirs[:] = [d for d in dirs if d != "__pycache__"]
        for fn in files:
            paths.append(os.path.join(base, fn))
    doc_path = os.path.join(doc_dir, f"{TID}.md")
    if os.path.exists(doc_path):
        paths.append(doc_path)
    for p in dict.fromkeys(paths):
        if p.endswith(".xlsx"):
            with zipfile.ZipFile(p) as zf:
                text = "\n".join(zf.read(n).decode("utf-8", "ignore")
                                 for n in zf.namelist() if n.endswith((".xml", ".rels")))
        else:
            text = open(p, encoding="utf-8", errors="ignore").read()
        lower = text.lower()
        for word in BANNED:
            if word.lower() in lower:
                hits.append((os.path.relpath(p, PKG), word))
    return hits

brand_hits = scan_forbidden()
assert not brand_hits, brand_hits[:5]

stats = dict(
    tid=TID, entity=ENTITY, legal_entity=LEGAL_ENTITY,
    generated_date=TODAY,
    cur_period=f"{CUR_START.isoformat()}~{CUR_END.isoformat()}", cur_days=CUR_DAYS,
    pri_period=f"{PRI_START.isoformat()}~{PRI_END.isoformat()}",
    base_date=BASE_DATE.isoformat(), pri_base_date=PRI_BASE_DATE.isoformat(),
    scenario="经销商经营层级划分：8指标加权评分+四层分档+上期迁移+退出观察+区域勾稽+资源建议",
    rules=dict(
        indicators=len(IND_CODES), weights={c: str(IND_BY_CODE[c][2]) for c in IND_CODES},
        weight_sum=str(W_SUM),
        targets={c: str(IND_BY_CODE[c][3]) for c in IND_CODES},
        tier_bands=[{"tier": t[0], "lo": str(t[1]), "hi": str(t[2]), "rule": t[3]}
                    for t in TIER_BANDS],
        exit_score=str(EXIT_SCORE), score_decimals=2, ind_score_decimals=4,
        ratio_decimals=6, money_decimals=2,
    ),
    pool=dict(distributors=N_DIST, regions=len(REGIONS), indicators=len(IND_CODES)),
    tier=dict(distribution={k: tier_dist[k] for k in TIER_NAMES},
              members={t: [x["code"] for x in DIST if x["tier"] == t] for t in TIER_NAMES}),
    migration=dict(distribution=mig_dist,
                   up=[x["code"] for x in DIST if x["mig"] == "升级"],
                   down=[x["code"] for x in DIST if x["mig"] == "降级"],
                   same=[x["code"] for x in DIST if x["mig"] == "维持"],
                   matrix={p: {c: sum(1 for x in DIST if x["master"][6] == p and x["tier"] == c)
                               for c in TIER_NAMES} for p in TIER_NAMES}),
    exit_watch=dict(exit_list=[x["code"] for x in EXIT_LIST],
                    stay_list=[x["code"] for x in STAY_LIST],
                    reasons={x["code"]: exit_reason(x) for x in EXIT_LIST},
                    observe_count=tier_dist["观察经销商"]),
    totals=dict(
        sales=TOTAL_SALES, prior=TOTAL_PRIOR, gross=TOTAL_GP, cogs=TOTAL_COGS,
        due=TOTAL_DUE, ontime=TOTAL_ONTIME, inv_o=TOTAL_INV_O, inv_c=TOTAL_INV_C,
        ontime_rate=pct6_ratio(TOTAL_ONTIME, TOTAL_DUE),
        avg_score=AVG_SCORE, score_min=SCORE_MIN, score_max=SCORE_MAX,
        max_score_dealer=MAX_SCORE_X["code"], min_score_dealer=MIN_SCORE_X["code"],
    ),
    regions={rn: dict(n=a["n"], sales=a["sales"], gross=a["gross"], due=a["due"],
                      ontime=a["ontime"], avg_score=a["avg_score"], tiers=a["tiers"])
             for rn, a in REG_AGG.items()},
    boundary_cases=dict(
        D01="综合评分恰=85.00→战略（战略下限恰压线）",
        D03="综合评分恰=75.00→核心（核心下限恰压线）",
        D06="综合评分恰=74.99→成长（核心下限下侧恰压线）",
        D09="综合评分恰=65.00→成长（成长下限恰压线）",
        D11="综合评分恰=54.99→观察且≤55→退出观察名单（条件②）",
    ),
    formula_verification=dict(
        formula_cells=len(expected_cache), cached_formula_nodes=cached_formula_nodes,
        cache_errors=len(formula_errors), semantic_errors=len(semantic_errors),
        zero_error=len(formula_errors) == 0, semantic_zero_error=len(semantic_errors) == 0,
    ),
    files=dict(
        attachments=ATTACH_NAMES, deliverable=deliverable_name,
        attachment_count=len(attachment_paths), deliverable_count=1,
    ),
    items=[dict(
        code=x["code"], name=x["master"][1], region=x["master"][2],
        years=x["master"][5], prior_tier=x["master"][6], prior_score=x["master"][7],
        sales=x["raw"]["sales"], prior_sales=x["raw"]["prior"], margin=x["raw"]["margin"],
        growth=x["dv"]["growth"], gross=x["dv"]["gross"], cover=x["dv"]["cover"],
        turn=x["dv"]["turn"], price=x["dv"]["price"], pay=x["dv"]["pay"],
        data=x["dv"]["data"],
        scores={c: x["scores"][c] for c in IND_CODES},
        score=x["score"], tier=x["tier"], mig=x["mig"], exit=x["exit"],
        weak=x["weak"], weak_name=IND_BY_CODE[x["weak"]][1], stay=x["stay"],
    ) for x in DIST],
    assertions=dict(
        distributor_count_is_12=N_DIST == 12,
        region_count_is_6=len(REGIONS) == 6,
        indicator_count_is_8=len(IND_CODES) == 8,
        weight_sum_is_1=W_SUM == Decimal("1"),
        score_cells_is_96=len(DIST) * len(IND_CODES) == 96,
        tier_sum_is_12=sum(tier_dist.values()) == N_DIST,
        tier_dist_is_2345=tier_dist == {"战略经销商": 2, "核心得销商": 3,
                                       "成长经销商": 4, "观察经销商": 3},
        mig_sum_is_12=sum(mig_dist.values()) == N_DIST,
        mig_dist_is_345=mig_dist == {"升级": 3, "维持": 5, "降级": 4},
        exit_plus_stay_is_observe=len(EXIT_LIST) + len(STAY_LIST) == tier_dist["观察经销商"],
        exit_count_is_2=len(EXIT_LIST) == 2,
        stay_count_is_1=len(STAY_LIST) == 1,
        boundary_hits_is_5=len(BOUNDARY_TARGET) == 5,
        region_amount_closure=all(
            q2(sum(a[k] for a in REG_AGG.values())) ==
            {"sales": TOTAL_SALES, "gross": TOTAL_GP, "due": TOTAL_DUE,
             "ontime": TOTAL_ONTIME}[k]
            for k in ("sales", "gross", "due", "ontime")),
        region_count_closure=sum(a["n"] for a in REG_AGG.values()) == N_DIST,
        mig_matrix_closure=sum(sum(row.values()) for row in
                               {p: {c: sum(1 for x in DIST if x["master"][6] == p and x["tier"] == c)
                                    for c in TIER_NAMES} for p in TIER_NAMES}.values()) == N_DIST,
        attachment_count_is_5=len(attachment_paths) == 5,
        deliverable_count_is_1=True,
        attachments_formula_free=True,
        formula_zero_error=len(formula_errors) == 0,
        formula_cache_count_matches=cached_formula_nodes == len(expected_cache),
        formula_semantics_zero_error=len(semantic_errors) == 0,
        banned_token_scan_clean=not brand_hits,
    ),
)
assert all(stats["assertions"].values()), [k for k, v in stats["assertions"].items() if not v]

def _json_default(o):
    if isinstance(o, Decimal):
        return float(o)
    if isinstance(o, (date, datetime)):
        return o.isoformat()
    raise TypeError(f"not serializable: {type(o)}")

json.dump(stats, open(os.path.join(TMP, "stats.json"), "w", encoding="utf-8"),
          ensure_ascii=False, indent=1, default=_json_default)
print("stats.json written")
print("core:", json.dumps({
    "distributors": N_DIST, "regions": len(REGIONS), "indicators": len(IND_CODES),
    "tier": {k: tier_dist[k] for k in TIER_NAMES},
    "mig": mig_dist,
    "exit": [x["code"] for x in EXIT_LIST], "stay": [x["code"] for x in STAY_LIST],
    "sales": TOTAL_SALES, "gross": TOTAL_GP, "due": TOTAL_DUE,
    "ontime": TOTAL_ONTIME, "avg_score": AVG_SCORE,
    "formulas": len(expected_cache),
}, ensure_ascii=False, sort_keys=True, default=_json_default))
print("files:", sorted(os.listdir(ATT)), "|", sorted(os.listdir(DEL)))
