#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037398815149843 品牌定位与传播规划工作流 > 定义品牌目标受众（P2，meta_hit=false）
场景：棉朵BloomBaby 核心品类（纸尿裤/棉柔巾）存量目标受众体系精细化定义，覆盖人群分层、
      年龄/城市线级/消费力/决策因子画像量化、需求场景映射、TAM/SAM/SOM 与平台可触达人群测算。
产出：attachments/ 5 份 xlsx + deliverables/ 1 份含真实 Excel 公式与 OOXML 缓存值的 xlsx + tmp/stats.json
"""
import json
import os
import sys
import zipfile
import xml.etree.ElementTree as ET
from collections import Counter, defaultdict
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

TID = "7709037398815149843"
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
TMP = HERE
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ENTITY = "棉朵BloomBaby"
LEGAL_ENTITY = "棉朵（上海）母婴科技有限公司"
PROJECT = "2026核心品类目标受众定义"
DATA_WINDOW = "2025-02-01至2026-01-31"
SNAPSHOT_DATE = date(2026, 1, 31)
POP_UNIT = "万人"
MOTHER_ROLE = "宝妈主决策"
CARE_ROLE = "家庭协同主购"
TOTAL_SAMPLE_N = 2600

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
NUM3_FMT = "#,##0.000"
RATIO6_FMT = "0.000000"
PCT6_FMT = "0.000000%"


def D(x):
    return Decimal(str(x))


def q2(x):
    return D(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def q3(x):
    return D(x).quantize(Decimal("0.001"), rounding=ROUND_HALF_UP)


def q4(x):
    return D(x).quantize(Decimal("0.0001"), rounding=ROUND_HALF_UP)


def q6(x):
    return D(x).quantize(Decimal("0.000001"), rounding=ROUND_HALF_UP)


def fnum(x):
    return float(x) if isinstance(x, Decimal) else x


def clamp_decimal(x, low, high):
    x = D(x)
    return max(D(low), min(D(high), x))


def pct6_ratio(a, b):
    return float(q6(D(a) / D(b))) if b else 0.0


def pct6_percent(a, b):
    return f"{q6(D(a) * D(100) / D(b)):.6f}%" if b else "0.000000%"


def fmt_wan(x):
    return f"{q2(x):.2f}"


def fmt_yi(x):
    return f"{q2(x):.2f}"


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
    wbf = openpyxl.load_workbook(path, data_only=False, read_only=True)
    wbv = openpyxl.load_workbook(path, data_only=True, read_only=True)
    errors = []
    for (sheet, coord), exp in expected.items():
        fval = wbf[sheet][coord].value
        cval = wbv[sheet][coord].value
        if not (isinstance(fval, str) and fval.startswith("=")):
            errors.append(f"{sheet}!{coord} 未保留公式: {fval!r}")
            continue
        if isinstance(exp, (int, float)) and isinstance(cval, (int, float)):
            if abs(float(cval) - float(exp)) > 1e-7:
                errors.append(f"{sheet}!{coord} 缓存 {cval!r} != {exp!r}")
        elif cval != exp:
            errors.append(f"{sheet}!{coord} 缓存 {cval!r} != {exp!r}")
    return errors


# ============================================================
# 一、人口基盘、画像、场景与测算口径输入
# ============================================================
STAGES = [
    dict(key="PREG", name="孕晚期备货", scope="孕28周至分娩", total_units=41000, mother_pct=90,
         segment="孕晚期备货准宝妈", growth=D("0.068"), spend_base=D("820"),
         diaper_base=D("0.3800"), cotton_base=D("0.5800")),
    dict(key="NEW03", name="产后0-3月龄", scope="0-3月龄", total_units=33000, mother_pct=88,
         segment="产后0-3月龄新手宝妈", growth=D("0.055"), spend_base=D("1760"),
         diaper_base=D("0.9600"), cotton_base=D("0.8200")),
    dict(key="INF412", name="4-12月龄", scope="4-12月龄", total_units=89000, mother_pct=86,
         segment="4-12月龄高频护理宝妈", growth=D("0.041"), spend_base=D("2480"),
         diaper_base=D("0.9800"), cotton_base=D("0.8400")),
    dict(key="TOD1324", name="13-24月龄", scope="13-24月龄", total_units=108000, mother_pct=84,
         segment="13-24月龄学步期宝妈", growth=D("0.026"), spend_base=D("2040"),
         diaper_base=D("0.9400"), cotton_base=D("0.7800")),
    dict(key="TOD2536", name="25-36月龄", scope="25-36月龄", total_units=109000, mother_pct=82,
         segment="25-36月龄如厕训练宝妈", growth=D("0.018"), spend_base=D("1260"),
         diaper_base=D("0.6800"), cotton_base=D("0.7200")),
]
STAGE_BY_NAME = {s["name"]: s for s in STAGES}
SEGMENTS = [s["segment"] for s in STAGES] + ["0-3岁家庭协同主购层"]
SEGMENT_IDS = {seg: f"A{i + 1}" for i, seg in enumerate(SEGMENTS)}
SEGMENT_SCOPE = {
    "孕晚期备货准宝妈": "孕28周至分娩，宝妈为首要购买决策者",
    "产后0-3月龄新手宝妈": "0-3月龄，宝妈为首要购买决策者",
    "4-12月龄高频护理宝妈": "4-12月龄，宝妈为首要购买决策者",
    "13-24月龄学步期宝妈": "13-24月龄，宝妈为首要购买决策者",
    "25-36月龄如厕训练宝妈": "25-36月龄，宝妈为首要购买决策者",
    "0-3岁家庭协同主购层": "孕晚期至36月龄，宝爸/祖辈等家庭协同角色为首要购买决策者",
}

CITY_TIERS = ["一线", "新一线", "二线", "三线及以下"]
CONSUMPTION_TIERS = ["高消费力", "中高消费力", "大众消费力"]
# 每行城市线级、每列消费力的联合分布权重，权重合计100；单位为0.01万人的整数分配保证闭合。
MOTHER_WEIGHTS = [4, 7, 4, 6, 10, 7, 7, 13, 12, 5, 11, 14]
CARE_WEIGHTS = [3, 6, 5, 5, 9, 9, 6, 12, 14, 4, 10, 17]
assert sum(MOTHER_WEIGHTS) == sum(CARE_WEIGHTS) == 100

SERVICE_RATES = {
    ("一线", "高消费力"): D("1.00"), ("一线", "中高消费力"): D("0.95"), ("一线", "大众消费力"): D("0.75"),
    ("新一线", "高消费力"): D("0.95"), ("新一线", "中高消费力"): D("0.90"), ("新一线", "大众消费力"): D("0.65"),
    ("二线", "高消费力"): D("0.85"), ("二线", "中高消费力"): D("0.75"), ("二线", "大众消费力"): D("0.45"),
    ("三线及以下", "高消费力"): D("0.60"), ("三线及以下", "中高消费力"): D("0.40"), ("三线及以下", "大众消费力"): D("0.15"),
}
PLATFORM_CITY_RATE = {"一线": D("0.78"), "新一线": D("0.74"), "二线": D("0.68"), "三线及以下": D("0.57")}
PLATFORM_CONS_ADJ = {"高消费力": D("0.06"), "中高消费力": D("0.02"), "大众消费力": D("-0.03")}
CAPTURE_RATES = {
    "孕晚期备货准宝妈": D("0.038"),
    "产后0-3月龄新手宝妈": D("0.052"),
    "4-12月龄高频护理宝妈": D("0.060"),
    "13-24月龄学步期宝妈": D("0.046"),
    "25-36月龄如厕训练宝妈": D("0.032"),
    "0-3岁家庭协同主购层": D("0.024"),
}
CITY_SPEND_MULT = {"一线": D("1.08"), "新一线": D("1.04"), "二线": D("1.00"), "三线及以下": D("0.92")}
CONS_SPEND_MULT = {"高消费力": D("1.35"), "中高消费力": D("1.00"), "大众消费力": D("0.72")}
ROLE_SPEND_MULT = {MOTHER_ROLE: D("1.00"), CARE_ROLE: D("0.92")}

AGE_BANDS = ["20-24岁", "25-29岁", "30-34岁", "35-39岁", "40岁及以上"]
AGE_MIDPOINTS = [D("22"), D("27"), D("32"), D("37"), D("45")]
AGE_WEIGHTS = {
    ("孕晚期备货", MOTHER_ROLE): [8, 38, 36, 15, 3],
    ("产后0-3月龄", MOTHER_ROLE): [7, 35, 38, 17, 3],
    ("4-12月龄", MOTHER_ROLE): [5, 30, 40, 21, 4],
    ("13-24月龄", MOTHER_ROLE): [4, 25, 41, 25, 5],
    ("25-36月龄", MOTHER_ROLE): [3, 21, 40, 29, 7],
    ("孕晚期备货", CARE_ROLE): [3, 15, 27, 23, 32],
    ("产后0-3月龄", CARE_ROLE): [3, 14, 27, 24, 32],
    ("4-12月龄", CARE_ROLE): [2, 13, 27, 25, 33],
    ("13-24月龄", CARE_ROLE): [2, 12, 26, 26, 34],
    ("25-36月龄", CARE_ROLE): [2, 11, 25, 27, 35],
}
for weights in AGE_WEIGHTS.values():
    assert sum(weights) == 100

SCENARIOS = [
    ("S01", "产前囤货与待产包准备"),
    ("S02", "新生儿敏感肌高频更换"),
    ("S03", "夜间防漏与安睡"),
    ("S04", "外出便携与换洗"),
    ("S05", "学步期活动防勒防漏"),
    ("S06", "如厕训练过渡减量"),
    ("S07", "棉柔巾多用途清洁"),
    ("S08", "家庭协同补货与囤货管理"),
]
SCENARIO_BASE = {
    "孕晚期备货": [4.8, 3.3, 3.4, 2.5, 1.4, 1.2, 4.1, 3.6],
    "产后0-3月龄": [3.8, 4.9, 4.7, 3.5, 1.5, 1.2, 4.8, 4.1],
    "4-12月龄": [2.0, 4.3, 4.8, 4.2, 2.8, 1.4, 4.5, 4.4],
    "13-24月龄": [1.2, 2.8, 4.4, 4.6, 4.9, 2.1, 4.0, 4.2],
    "25-36月龄": [0.9, 1.8, 3.7, 4.0, 3.6, 4.9, 3.8, 3.7],
}
SAFETY_BASE = {"孕晚期备货": D("4.55"), "产后0-3月龄": D("4.85"), "4-12月龄": D("4.75"),
               "13-24月龄": D("4.58"), "25-36月龄": D("4.42")}
ABSORB_BASE = {"孕晚期备货": D("4.15"), "产后0-3月龄": D("4.78"), "4-12月龄": D("4.82"),
               "13-24月龄": D("4.65"), "25-36月龄": D("4.05")}
PRICE_BASE = {"孕晚期备货": D("3.65"), "产后0-3月龄": D("3.45"), "4-12月龄": D("3.72"),
              "13-24月龄": D("4.05"), "25-36月龄": D("4.28")}
BRAND_BASE = {"孕晚期备货": D("4.00"), "产后0-3月龄": D("4.15"), "4-12月龄": D("4.05"),
              "13-24月龄": D("3.95"), "25-36月龄": D("3.85")}
CONVENIENCE_BASE = {"孕晚期备货": D("4.35"), "产后0-3月龄": D("4.55"), "4-12月龄": D("4.42"),
                    "13-24月龄": D("4.20"), "25-36月龄": D("4.05")}
WOM_BASE = {"孕晚期备货": D("4.45"), "产后0-3月龄": D("4.40"), "4-12月龄": D("4.20"),
            "13-24月龄": D("4.00"), "25-36月龄": D("3.85")}


def apportion_units(total_units, weights):
    """把整数人口单元按百分权重分配；余数按最大小数位补齐，合计严格闭合。"""
    raw = [total_units * w / 100 for w in weights]
    floors = [int(x) for x in raw]
    remainder = total_units - sum(floors)
    order = sorted(range(len(weights)), key=lambda i: (raw[i] - floors[i], weights[i], -i), reverse=True)
    out = floors[:]
    for idx in order[:remainder]:
        out[idx] += 1
    assert sum(out) == total_units
    return out


def allocate_sample(cells, total_n=2600, min_n=8):
    """按人口规模分配调研样本；每格至少min_n，合计严格等于total_n。"""
    base = [min_n] * len(cells)
    remaining = total_n - min_n * len(cells)
    assert remaining >= 0
    total_pop = sum(c["tam_population_wan"] for c in cells)
    raw_extra = []
    for c in cells:
        raw = remaining * c["tam_population_wan"] / total_pop
        integer = int(raw)
        raw_extra.append((raw - integer, integer, c["cell_id"]))
    extras = [x[1] for x in raw_extra]
    rem = remaining - sum(extras)
    order = sorted(range(len(cells)), key=lambda i: (raw_extra[i][0], cells[i]["tam_population_wan"], -i), reverse=True)
    for i in order[:rem]:
        extras[i] += 1
    sample = [base[i] + extras[i] for i in range(len(cells))]
    assert sum(sample) == total_n
    return sample


def behavior_rate(base, seq, city, consumption, role, high_effect=D("0.018"), mass_effect=D("-0.020")):
    noise = D(((seq * 7) % 9) - 4) / D("1000")
    city_adj = {"一线": D("0.012"), "新一线": D("0.008"), "二线": D("0.000"), "三线及以下": D("-0.012")}[city]
    cons_adj = high_effect if consumption == "高消费力" else D("0.000") if consumption == "中高消费力" else mass_effect
    role_adj = D("-0.010") if role == CARE_ROLE else D("0.000")
    return q4(clamp_decimal(D(base) + noise + city_adj + cons_adj + role_adj, D("0.0500"), D("0.9950")))


def factor_score(base, seq, consumption, role, price_factor=False):
    noise = D(((seq * 5) % 7) - 3) / D("100")
    cons_adj = D("0.00")
    if price_factor:
        cons_adj = {"高消费力": D("-0.25"), "中高消费力": D("0.00"), "大众消费力": D("0.25")}[consumption]
    role_adj = D("0.00")
    if role == CARE_ROLE:
        role_adj = D("0.15") if price_factor else D("-0.06")
    return q2(clamp_decimal(D(base) + noise + cons_adj + role_adj, D("1.00"), D("5.00")))


# 生成120个互斥且穷尽的人口画像细胞：5生命周期 × 4城市线级 × 3消费力 × 2主购角色。
cells = []
seq = 0
for stage in STAGES:
    mother_units = stage["total_units"] * stage["mother_pct"] // 100
    assert mother_units * 100 == stage["total_units"] * stage["mother_pct"]
    role_units = [(MOTHER_ROLE, mother_units, MOTHER_WEIGHTS),
                  (CARE_ROLE, stage["total_units"] - mother_units, CARE_WEIGHTS)]
    for role, units, weights in role_units:
        allocations = apportion_units(units, weights)
        k = 0
        for city in CITY_TIERS:
            for consumption in CONSUMPTION_TIERS:
                seq += 1
                cell_units = allocations[k]
                k += 1
                pop_wan = D(cell_units) / D("100")
                segment = stage["segment"] if role == MOTHER_ROLE else "0-3岁家庭协同主购层"
                service_rate = SERVICE_RATES[(city, consumption)]
                platform_rate = PLATFORM_CITY_RATE[city] + PLATFORM_CONS_ADJ[consumption]
                capture_rate = CAPTURE_RATES[segment]
                sam_wan = q6(pop_wan * service_rate)
                reach_wan = q6(sam_wan * platform_rate)
                som_wan = q6(sam_wan * capture_rate)
                growth = stage["growth"] + (D("0.006") if role == CARE_ROLE else D("0.000"))
                spend_noise = D((seq % 5) - 2) / D("100")
                annual_spend = q2(stage["spend_base"] * CITY_SPEND_MULT[city] * CONS_SPEND_MULT[consumption]
                                  * ROLE_SPEND_MULT[role] * (D("1") + spend_noise))
                diaper_pen = behavior_rate(stage["diaper_base"], seq, city, consumption, role)
                cotton_pen = behavior_rate(stage["cotton_base"], seq + 2, city, consumption, role,
                                           high_effect=D("0.015"), mass_effect=D("-0.018"))
                dual_overlap = q4(clamp_decimal(min(diaper_pen, cotton_pen) * D("0.82") + D(seq % 4) / D("1000"),
                                                D("0.0200"), D("0.9600")))
                awareness = behavior_rate(D("0.4600") + stage["growth"] * D("2.0"), seq + 3, city, consumption, role,
                                          high_effect=D("0.035"), mass_effect=D("-0.030"))
                consideration = q4(clamp_decimal(awareness * D("0.58") + (D("0.04") if consumption == "高消费力" else D("0.00")),
                                                 D("0.0500"), D("0.9000")))
                online_research = behavior_rate(D("0.7200"), seq + 4, city, consumption, role,
                                                high_effect=D("0.030"), mass_effect=D("-0.025"))
                content_influence = q2(clamp_decimal(D("3.60") + stage["growth"] * D("10") + D((seq % 5) - 2) / D("20"),
                                                     D("1.00"), D("5.00")))
                age_weights = AGE_WEIGHTS[(stage["name"], role)]
                age_shares = [q4(D(w) / D(100)) for w in age_weights]
                mean_age = q2(sum(share * mid for share, mid in zip(age_shares, AGE_MIDPOINTS)))
                scenario_scores = []
                for si, base_score in enumerate(SCENARIO_BASE[stage["name"]], 1):
                    sc_noise = D(((seq + si) % 5) - 2) / D("25")
                    role_adj = D("0.35") if (role == CARE_ROLE and si == 8) else D("-0.15") if (role == CARE_ROLE and si == 1) else D("0.00")
                    cons_adj = D("0.08") if (consumption == "高消费力" and si in {2, 3, 7}) else D("0.00")
                    scenario_scores.append(q2(clamp_decimal(D(str(base_score)) + sc_noise + role_adj + cons_adj, D("1.00"), D("5.00"))))
                value_yi = q6(pop_wan * annual_spend / D("10000"))
                cells.append(dict(
                    seq=seq,
                    cell_id=f"AU26-{seq:03d}",
                    stage_key=stage["key"], stage=stage["name"], stage_scope=stage["scope"],
                    city=city, consumption=consumption, role=role, segment=segment,
                    population_units=cell_units, tam_population_wan=pop_wan,
                    service_fit_rate=service_rate, sam_population_wan=sam_wan,
                    platform_reach_rate=platform_rate, platform_reachable_wan=reach_wan,
                    som_capture_rate=capture_rate, som_population_wan=som_wan,
                    audience_growth_rate=growth, annual_category_spend_yuan=annual_spend,
                    age_shares=age_shares, mean_age=mean_age,
                    safety_importance=factor_score(SAFETY_BASE[stage["name"]], seq, consumption, role),
                    absorbency_importance=factor_score(ABSORB_BASE[stage["name"]], seq + 1, consumption, role),
                    price_value_importance=factor_score(PRICE_BASE[stage["name"]], seq + 2, consumption, role, price_factor=True),
                    brand_trust_importance=factor_score(BRAND_BASE[stage["name"]], seq + 3, consumption, role),
                    convenience_importance=factor_score(CONVENIENCE_BASE[stage["name"]], seq + 4, consumption, role),
                    word_of_mouth_importance=factor_score(WOM_BASE[stage["name"]], seq + 5, consumption, role),
                    diaper_penetration=diaper_pen, cotton_towel_penetration=cotton_pen,
                    dual_category_overlap=dual_overlap, brand_awareness=awareness,
                    brand_consideration=consideration, online_research_share=online_research,
                    content_influence_index=content_influence,
                    scenario_scores=scenario_scores, annual_category_value_yi=value_yi,
                ))

assert len(cells) == 120
sample_sizes = allocate_sample(cells, TOTAL_SAMPLE_N, 8)
for c, n in zip(cells, sample_sizes):
    c["sample_n"] = n

TOTAL_TAM = sum(c["tam_population_wan"] for c in cells)
TOTAL_SAM = sum(c["sam_population_wan"] for c in cells)
TOTAL_REACH = sum(c["platform_reachable_wan"] for c in cells)
TOTAL_SOM = sum(c["som_population_wan"] for c in cells)
TOTAL_VALUE_YI = sum(c["annual_category_value_yi"] for c in cells)
assert TOTAL_TAM == D("3800.00")
assert sum(c["sample_n"] for c in cells) == TOTAL_SAMPLE_N
assert sum(c["population_units"] for c in cells) == 380000


def match_cell(c, segment):
    if segment == "0-3岁家庭协同主购层":
        return c["role"] == CARE_ROLE
    stage = next(s for s in STAGES if s["segment"] == segment)
    return c["stage"] == stage["name"] and c["role"] == MOTHER_ROLE


def cells_for(segment):
    return [c for c in cells if match_cell(c, segment)]


def sum_metric(segment, field):
    return sum(c[field] for c in cells_for(segment))


def weighted_avg(segment, field, precision=6):
    subset = cells_for(segment)
    den = sum(c["tam_population_wan"] for c in subset)
    val = sum(c["tam_population_wan"] * c[field] for c in subset) / den
    return q6(val) if precision == 6 else q2(val)


def weighted_avg_custom(segment, value_func, precision=6):
    subset = cells_for(segment)
    den = sum(c["tam_population_wan"] for c in subset)
    val = sum(c["tam_population_wan"] * value_func(c) for c in subset) / den
    return q6(val) if precision == 6 else q2(val)


segment_agg = {}
for seg in SEGMENTS:
    subset = cells_for(seg)
    tam = sum(c["tam_population_wan"] for c in subset)
    sam = sum(c["sam_population_wan"] for c in subset)
    reach = sum(c["platform_reachable_wan"] for c in subset)
    som = sum(c["som_population_wan"] for c in subset)
    value = sum(c["annual_category_value_yi"] for c in subset)
    growth = weighted_avg(seg, "audience_growth_rate", 6)
    sample = sum(c["sample_n"] for c in subset)
    city_shares = {}
    cons_shares = {}
    for city in CITY_TIERS[:-1]:
        city_pop = sum(c["tam_population_wan"] for c in subset if c["city"] == city)
        city_shares[city] = q6(city_pop / tam)
    city_shares[CITY_TIERS[-1]] = q6(D("1") - sum(city_shares.values()))
    for cons in CONSUMPTION_TIERS[:-1]:
        cons_pop = sum(c["tam_population_wan"] for c in subset if c["consumption"] == cons)
        cons_shares[cons] = q6(cons_pop / tam)
    cons_shares[CONSUMPTION_TIERS[-1]] = q6(D("1") - sum(cons_shares.values()))
    age_mean = weighted_avg(seg, "mean_age", 2)
    metrics = {field: weighted_avg(seg, field, 6) for field in [
        "diaper_penetration", "cotton_towel_penetration", "dual_category_overlap",
        "brand_awareness", "brand_consideration", "online_research_share"]}
    scores = {field: weighted_avg(seg, field, 2) for field in [
        "safety_importance", "absorbency_importance", "price_value_importance",
        "brand_trust_importance", "convenience_importance", "word_of_mouth_importance",
        "content_influence_index"]}
    annual_category_spend_avg = weighted_avg(seg, "annual_category_spend_yuan", 2)
    scenario_avg = []
    for si in range(len(SCENARIOS)):
        scenario_avg.append(q2(sum(c["tam_population_wan"] * c["scenario_scores"][si] for c in subset) / tam))
    top_order = sorted(range(len(SCENARIOS)), key=lambda i: (scenario_avg[i], -i), reverse=True)
    segment_agg[seg] = dict(
        tam=tam, sam=sam, reach=reach, som=som, value=value, growth=growth, sample=sample,
        tam_share=q6(tam / TOTAL_TAM), sam_rate=q6(sam / tam), reach_rate=q6(reach / sam),
        som_rate=q6(som / sam), value_share=q6(value / TOTAL_VALUE_YI),
        city_shares=city_shares, consumption_shares=cons_shares, mean_age=age_mean,
        annual_category_spend_avg=annual_category_spend_avg, metrics=metrics, scores=scores,
        scenario_avg=scenario_avg, top1_idx=top_order[0], top2_idx=top_order[1],
        mean_top2=q2((scenario_avg[top_order[0]] + scenario_avg[top_order[1]]) / D("2")),
    )

# 分层占比用前五层独立ROUND、末层残差收口，保证工作表SUM占比严格闭合。
for share_key, total_value in [("tam_share", TOTAL_TAM), ("value_share", TOTAL_VALUE_YI)]:
    numerator_key = "tam" if share_key == "tam_share" else "value"
    for seg in SEGMENTS[:-1]:
        segment_agg[seg][share_key] = q6(segment_agg[seg][numerator_key] / total_value)
    segment_agg[SEGMENTS[-1]][share_key] = q6(D("1") - sum(segment_agg[seg][share_key] for seg in SEGMENTS[:-1]))

assert sum(segment_agg[s]["tam"] for s in SEGMENTS) == TOTAL_TAM
assert sum(segment_agg[s]["sam"] for s in SEGMENTS) == TOTAL_SAM
assert sum(segment_agg[s]["reach"] for s in SEGMENTS) == TOTAL_REACH
assert sum(segment_agg[s]["som"] for s in SEGMENTS) == TOTAL_SOM
assert sum(segment_agg[s]["value"] for s in SEGMENTS) == TOTAL_VALUE_YI
for seg in SEGMENTS:
    assert sum(segment_agg[seg]["city_shares"].values()) == Decimal("1.000000"), (seg, segment_agg[seg]["city_shares"])
    assert sum(segment_agg[seg]["consumption_shares"].values()) == Decimal("1.000000"), (seg, segment_agg[seg]["consumption_shares"])

stage_agg = {}
for st in STAGES:
    subset = [c for c in cells if c["stage"] == st["name"]]
    mother_pop = sum(c["tam_population_wan"] for c in subset if c["role"] == MOTHER_ROLE)
    care_pop = sum(c["tam_population_wan"] for c in subset if c["role"] == CARE_ROLE)
    stage_agg[st["name"]] = dict(
        tam=sum(c["tam_population_wan"] for c in subset),
        mother_tam=mother_pop, care_tam=care_pop,
        sam=sum(c["sam_population_wan"] for c in subset),
        reach=sum(c["platform_reachable_wan"] for c in subset),
        som=sum(c["som_population_wan"] for c in subset),
    )
    assert stage_agg[st["name"]]["tam"] == mother_pop + care_pop

# 优先级评分。分项先按工作表口径两位小数 rounding，再按权重合成，确保公式缓存可复算。
max_tam = max(segment_agg[s]["tam"] for s in SEGMENTS)
max_spend = max(segment_agg[s]["annual_category_spend_avg"] for s in SEGMENTS)
max_growth = max(segment_agg[s]["growth"] for s in SEGMENTS)
for seg in SEGMENTS:
    a = segment_agg[seg]
    size_score = q2(a["tam"] / max_tam * D("100"))
    value_score = q2(a["annual_category_spend_avg"] / max_spend * D("100"))
    need_score = q2(a["mean_top2"] / D("5") * D("100"))
    reach_score = q2(a["reach"] / a["sam"] * D("100"))
    growth_score = q2(a["growth"] / max_growth * D("100"))
    composite = q2(size_score * D("0.25") + value_score * D("0.25") + need_score * D("0.20")
                   + reach_score * D("0.20") + growth_score * D("0.10"))
    if composite >= D("70"):
        tier = "核心主攻"
    elif composite >= D("55"):
        tier = "增长优先"
    elif composite >= D("40"):
        tier = "效率维护"
    else:
        tier = "观察补充"
    a.update(size_score=size_score, value_score=value_score, need_score=need_score,
             reach_score=reach_score, growth_score=growth_score, composite_score=composite, priority_tier=tier)

priority_counts = Counter(segment_agg[s]["priority_tier"] for s in SEGMENTS)
assert sum(priority_counts.values()) == len(SEGMENTS)

STRATEGIC_ROLES = {
    "孕晚期备货准宝妈": "心智前置与首单拦截入口",
    "产后0-3月龄新手宝妈": "高转化新手建立与敏感肌信任入口",
    "4-12月龄高频护理宝妈": "核心规模与高频复购主阵地",
    "13-24月龄学步期宝妈": "规模延展与夜用/学步场景主阵地",
    "25-36月龄如厕训练宝妈": "训练裤过渡与棉柔巾留存阵地",
    "0-3岁家庭协同主购层": "家庭协同补货、礼赠与拼单转化阵地",
}
ACTIONS = {
    "孕晚期备货准宝妈": "待产包内容种草、试用装派发、首单券与新生儿尺码教育",
    "产后0-3月龄新手宝妈": "敏感肌证据、夜间防漏演示、育儿顾问式复购提醒",
    "4-12月龄高频护理宝妈": "纸尿裤+棉柔巾组合装、订阅补货、尺码升级提醒",
    "13-24月龄学步期宝妈": "学步期防勒防漏证据、夜用场景内容、大包装质价比",
    "25-36月龄如厕训练宝妈": "训练裤过渡教育、棉柔巾多用途留存、低频但高客单补货",
    "0-3岁家庭协同主购层": "家庭装、礼赠装、清单化补货与长辈可理解的安全证据",
}

# ============================================================
# 二、附件01 核心品类人口基盘台账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "人口基盘明细"
rows = []
for c in cells:
    rows.append([c["cell_id"], c["stage"], c["stage_scope"], c["city"], c["consumption"], c["role"],
                 c["tam_population_wan"], c["population_units"], SNAPSHOT_DATE,
                 "人口 cohort 估计、平台母婴标签与CRM结构三方校准", f"POP/{c['stage_key']}/{c['seq']:03d}"])
write_table(ws, 1,
            ["人口细胞ID", "生命周期层", "年龄/孕周范围", "城市线级", "消费力", "主购角色", "TAM人口万人",
             "人口分配单元0.01万人", "基盘快照日", "估算依据", "证据位置"],
            rows,
            fmts={7: NUM2_FMT, 8: INT_FMT, 9: DATE_FMT},
            widths=[12, 14, 16, 12, 12, 14, 12, 16, 12, 58, 20],
            title=f"{ENTITY} · 附件01 核心品类人口基盘台账（120个互斥细胞）",
            notes=["口径：TAM人口为2026-01-31存量可营销看护/购买决策者快照，单位为万人；5个生命周期层互斥穷尽，宝妈主决策与家庭协同主购互斥穷尽。本附件只提供输入细胞，不给出目标受众汇总结论。"])
ws2 = wb.create_sheet("生命周期定义")
stage_rows = []
for st in STAGES:
    stage_rows.append([st["key"], st["name"], st["scope"], st["mother_pct"] / 100,
                       "孕产期或婴童月龄决定核心品类需求强度；主购角色决定沟通对象", "存量核心品类受众，不含新品类延展人群"])
write_table(ws2, 1,
            ["生命周期编码", "生命周期层", "年龄/孕周范围", "宝妈主决策占比", "定义说明", "边界说明"], stage_rows,
            fmts={4: PCT6_FMT}, widths=[12, 16, 18, 14, 72, 62],
            title=f"{ENTITY} · 附件01 生命周期层定义")
ws3 = wb.create_sheet("城市消费权重")
weight_rows = []
for role, weights in [(MOTHER_ROLE, MOTHER_WEIGHTS), (CARE_ROLE, CARE_WEIGHTS)]:
    idx = 0
    for city in CITY_TIERS:
        for cons in CONSUMPTION_TIERS:
            weight_rows.append([role, city, cons, weights[idx] / 100, "联合分布输入权重"])
            idx += 1
write_table(ws3, 1,
            ["主购角色", "城市线级", "消费力", "联合分布权重", "说明"], weight_rows,
            fmts={4: PCT6_FMT}, widths=[16, 12, 12, 14, 44],
            title=f"{ENTITY} · 附件01 城市线级×消费力联合分布输入权重",
            notes=["约束：每个主购角色下12个权重合计100%；人口分配采用0.01万人整数单元最大余数法，保证分层合计闭合。"])
wb.save(os.path.join(ATT, "附件01_核心品类人口基盘台账.xlsx"))
print("att01 done")

# ============================================================
# 三、附件02 画像量化调研样本台账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "画像调研明细"
rows = []
for c in cells:
    rows.append([c["cell_id"], c["stage"], c["city"], c["consumption"], c["role"], c["sample_n"],
                 c["annual_category_spend_yuan"], c["diaper_penetration"], c["cotton_towel_penetration"],
                 c["dual_category_overlap"], c["brand_awareness"], c["brand_consideration"], c["online_research_share"],
                 c["safety_importance"], c["absorbency_importance"], c["price_value_importance"],
                 c["brand_trust_importance"], c["convenience_importance"], c["word_of_mouth_importance"],
                 c["content_influence_index"], c["age_shares"][0], c["age_shares"][1], c["age_shares"][2],
                 c["age_shares"][3], c["age_shares"][4], f"SURVEY/{c['seq']:03d}"])
write_table(ws, 1,
            ["人口细胞ID", "生命周期层", "城市线级", "消费力", "主购角色", "调研样本数", "年品类消费元",
             "纸尿裤渗透率", "棉柔巾渗透率", "双品类重合率", "品牌认知率", "品牌考虑率", "线上研究占比",
             "安全温和权重", "吸量防漏权重", "价格质价比权重", "品牌信任权重", "便利补货权重", "口碑推荐权重",
             "内容影响指数", "20-24岁占比", "25-29岁占比", "30-34岁占比", "35-39岁占比", "40岁及以上占比", "证据位置"],
            rows,
            fmts={6: INT_FMT, 7: NUM2_FMT, 8: PCT6_FMT, 9: PCT6_FMT, 10: PCT6_FMT, 11: PCT6_FMT, 12: PCT6_FMT,
                  13: PCT6_FMT, 14: NUM2_FMT, 15: NUM2_FMT, 16: NUM2_FMT, 17: NUM2_FMT, 18: NUM2_FMT,
                  19: NUM2_FMT, 20: NUM2_FMT, 21: PCT6_FMT, 22: PCT6_FMT, 23: PCT6_FMT, 24: PCT6_FMT, 25: PCT6_FMT},
            widths=[12, 14, 12, 12, 14, 10, 14, 12, 12, 12, 12, 12, 12, 12, 12, 12, 12, 12, 12, 12, 11, 11, 11, 11, 13, 18],
            title=f"{ENTITY} · 附件02 画像量化调研样本台账",
            notes=[f"调研窗口：{DATA_WINDOW}；样本按人口规模配额分配，每格至少8个样本，合计{TOTAL_SAMPLE_N}个。占比为输入比例，决策因子为1-5分。"])
ws2 = wb.create_sheet("调研质量控制")
qc_rows = [
    ["样本总数", TOTAL_SAMPLE_N, "个", "120个人口细胞配额合计"],
    ["人口细胞数", len(cells), "个", "5生命周期×4城市线级×3消费力×2主购角色"],
    ["年龄分布闭合细胞数", sum(1 for c in cells if sum(c["age_shares"]) == Decimal("1.0000")), "个", "每个细胞5个年龄段占比合计=1"],
    ["最小单格样本", min(c["sample_n"] for c in cells), "个", "配额下限"],
    ["最大单格样本", max(c["sample_n"] for c in cells), "个", "按人口规模分配"],
]
write_table(ws2, 1, ["指标", "数值", "单位", "说明"], qc_rows,
            fmts={2: INT_FMT}, widths=[22, 12, 10, 80], title=f"{ENTITY} · 附件02 调研质量控制")
ws3 = wb.create_sheet("字段口径")
field_rows = [
    ["年品类消费元", "纸尿裤与棉柔巾合计年度消费金额，单位为元/人/年"],
    ["渗透率", "过去12个月购买或使用该品类的人群比例"],
    ["双品类重合率", "同一决策家庭同时购买纸尿裤与棉柔巾的比例"],
    ["决策因子权重", "1=完全不重要，5=极其重要；按主购者自报重要性"],
    ["内容影响指数", "内容触达对品牌考虑的影响强度，1-5分"],
]
write_table(ws3, 1, ["字段", "定义"], field_rows, widths=[22, 110], title=f"{ENTITY} · 附件02 字段口径")
wb.save(os.path.join(ATT, "附件02_画像量化调研样本台账.xlsx"))
print("att02 done")

# ============================================================
# 四、附件03 需求场景行为证据矩阵
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "场景行为明细"
rows = []
for c in cells:
    rows.append([c["cell_id"], c["stage"], c["city"], c["consumption"], c["role"], *c["scenario_scores"],
                 f"SCENE/{c['stage_key']}/{c['seq']:03d}"])
write_table(ws, 1,
            ["人口细胞ID", "生命周期层", "城市线级", "消费力", "主购角色"] + [f"{code} {name}" for code, name in SCENARIOS] + ["证据位置"],
            rows,
            fmts={i: NUM2_FMT for i in range(6, 14)},
            widths=[12, 14, 12, 12, 14] + [17] * 8 + [24],
            title=f"{ENTITY} · 附件03 需求场景行为证据矩阵",
            notes=["场景评分为1-5分：1=弱需求，5=强需求；评分由场景发生频次、痛点强度和购买触发证据合成。本附件提供输入证据，不输出分受众Top场景结论。"])
ws2 = wb.create_sheet("场景定义")
scene_rows = [
    ["S01", "产前囤货与待产包准备", "待产清单、试用装、尺码认知、首单囤货", "纸尿裤/棉柔巾"],
    ["S02", "新生儿敏感肌高频更换", "红屁屁担忧、柔软亲肤、高频更换", "纸尿裤/棉柔巾"],
    ["S03", "夜间防漏与安睡", "夜间长时间穿戴、反渗、漏尿、睡眠中断", "纸尿裤"],
    ["S04", "外出便携与换洗", "外出换尿布、便携湿擦、临时清洁", "纸尿裤/棉柔巾"],
    ["S05", "学步期活动防勒防漏", "大动作活动、腰围腿围贴合、防漏", "纸尿裤/训练裤"],
    ["S06", "如厕训练过渡减量", "白天戒尿布、夜间过渡、使用频次下降", "训练裤/纸尿裤"],
    ["S07", "棉柔巾多用途清洁", "洗脸、洗屁屁、擦拭、干湿两用", "棉柔巾"],
    ["S08", "家庭协同补货与囤货管理", "家庭装、拼单、礼赠、定期补货、库存管理", "纸尿裤/棉柔巾"],
]
write_table(ws2, 1, ["场景编码", "场景名称", "需求定义", "核心品类"], scene_rows,
            widths=[10, 28, 90, 22], title=f"{ENTITY} · 附件03 需求场景定义")
ws3 = wb.create_sheet("证据来源")
src_rows = [
    ["CRM订单行为", "近12个月尺码、件数、组合装和复购间隔", "用于校准场景发生频次"],
    ["平台搜索与内容互动", "待产包、红屁屁、夜用防漏、学步裤、棉柔巾用途等关键词互动", "用于校准痛点强度"],
    ["调研自报", "过去30天场景发生、购买触发与未满足需求", "用于校准购买触发"],
]
write_table(ws3, 1, ["证据来源", "内容", "用途"], src_rows, widths=[22, 88, 48], title=f"{ENTITY} · 附件03 证据来源")
wb.save(os.path.join(ATT, "附件03_需求场景行为证据矩阵.xlsx"))
print("att03 done")

# ============================================================
# 五、附件04 受众分层与规模测算规则
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "分层规则"
seg_rows = []
for i, seg in enumerate(SEGMENTS, 1):
    if seg == "0-3岁家庭协同主购层":
        rule = "主购角色=家庭协同主购；覆盖全部5个生命周期层"
    else:
        st = next(s for s in STAGES if s["segment"] == seg)
        rule = f"生命周期层={st['name']}；主购角色=宝妈主决策"
    seg_rows.append([SEGMENT_IDS[seg], seg, rule, "互斥穷尽", "任一人口细胞只能进入一个目标受众层"])
write_table(ws, 1, ["受众层ID", "目标受众层", "纳入规则", "分层属性", "边界控制"], seg_rows,
            widths=[10, 30, 66, 12, 62], title=f"{ENTITY} · 附件04 目标受众分层规则",
            notes=["计数闭合要求：6个目标受众层TAM合计=120个人口细胞TAM总盘；5个生命周期层TAM也各自等于宝妈主决策+家庭协同主购。"])
ws2 = wb.create_sheet("规模测算口径")
scale_rows = [
    ["TAM", "核心品类理论受众总盘", "2026-01-31孕晚期至36月龄且具备纸尿裤/棉柔巾购买或照护决策角色的人群存量", "万人"],
    ["SAM", "品牌可服务受众", "TAM×服务适配率；服务适配率由城市线级和消费力决定", "万人"],
    ["平台可触达人群", "可在主要平台触达的SAM", "SAM×平台触达率；触达率由城市线级和消费力决定", "万人"],
    ["SOM", "2026年度现实可获得受众", "SAM×分层转化捕获率；转化捕获率见附件05", "万人"],
    ["年品类消费规模", "核心品类年消费金额估计", "TAM人口万人×年品类消费元/10000，单位为亿元", "亿元"],
]
write_table(ws2, 1, ["指标", "定义", "计算口径", "单位"], scale_rows,
            widths=[18, 30, 96, 10], title=f"{ENTITY} · 附件04 TAM/SAM/SOM与消费规模口径")
ws3 = wb.create_sheet("优先级评分规则")
score_rows = [
    ["规模得分", "受众层TAM/最大受众层TAM×100", 0.25],
    ["消费价值得分", "受众层人均年品类消费/最高人均年品类消费×100", 0.25],
    ["需求场景得分", "Top2需求场景均值/5×100", 0.20],
    ["触达效率得分", "平台可触达人群/SAM×100", 0.20],
    ["增长得分", "受众层加权年增长率/最高加权年增长率×100", 0.10],
]
write_table(ws3, 1, ["分项", "计算口径", "权重"], score_rows,
            fmts={3: PCT6_FMT}, widths=[20, 96, 12], title=f"{ENTITY} · 附件04 优先级评分规则",
            notes=["综合优先级得分=规模×25%+消费价值×25%+需求场景×20%+触达效率×20%+增长×10%；≥70核心主攻，55-69.999999增长优先，40-54.999999效率维护，<40观察补充。"])
wb.save(os.path.join(ATT, "附件04_受众分层与规模测算规则.xlsx"))
print("att04 done")

# ============================================================
# 六、附件05 平台触达与经营证据索引
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "服务适配与触达系数"
rate_rows = []
for city in CITY_TIERS:
    for cons in CONSUMPTION_TIERS:
        rate_rows.append([city, cons, SERVICE_RATES[(city, cons)], PLATFORM_CITY_RATE[city],
                          PLATFORM_CONS_ADJ[cons], PLATFORM_CITY_RATE[city] + PLATFORM_CONS_ADJ[cons],
                          "平台母婴标签覆盖率、城市媒介库存与消费能力适配联合估计"])
write_table(ws, 1,
            ["城市线级", "消费力", "服务适配率", "平台基础触达率", "消费力触达调整", "平台触达率", "依据"],
            rate_rows,
            fmts={3: PCT6_FMT, 4: PCT6_FMT, 5: PCT6_FMT, 6: PCT6_FMT},
            widths=[12, 12, 12, 14, 14, 12, 78], title=f"{ENTITY} · 附件05 服务适配与平台触达系数")
ws2 = wb.create_sheet("分层捕获率")
capture_rows = []
for seg in SEGMENTS:
    capture_rows.append([SEGMENT_IDS[seg], seg, CAPTURE_RATES[seg], "2026年度核心品类现实可获得受众占SAM比例输入", STRATEGIC_ROLES[seg]])
write_table(ws2, 1, ["受众层ID", "目标受众层", "SOM捕获率", "口径", "战略角色"], capture_rows,
            fmts={3: PCT6_FMT}, widths=[10, 30, 12, 66, 64], title=f"{ENTITY} · 附件05 分层SOM捕获率输入")
ws3 = wb.create_sheet("经营证据索引")
evidence_rows = [
    ["EV-01", "人口 cohort 基盘", "孕周/月龄、城市线级、家庭角色", "附件01人口基盘明细", "高"],
    ["EV-02", "调研样本", "年龄、消费力、决策因子、品类渗透", "附件02画像调研明细", "高"],
    ["EV-03", "场景行为", "8类需求场景评分", "附件03场景行为明细", "中高"],
    ["EV-04", "平台触达", "母婴标签覆盖、媒介库存、消费力调整", "附件05服务适配与触达系数", "中高"],
    ["EV-05", "CRM经营", "组合装、复购、尺码迁移、家庭装购买", "用于捕获率校准", "中"],
]
write_table(ws3, 1, ["证据编号", "证据域", "内容", "位置", "可信度"], evidence_rows,
            widths=[10, 18, 76, 42, 10], title=f"{ENTITY} · 附件05 经营证据索引")
wb.save(os.path.join(ATT, "附件05_平台触达与经营证据索引.xlsx"))
print("att05 done")

# ============================================================
# 七、交付物：核心品类目标受众体系定义报告（真实公式+缓存）
# ============================================================
FORMULA_CACHE.clear()
wb = openpyxl.Workbook()
ws_sum = wb.active
ws_sum.title = "结论总览"
ws_seg = wb.create_sheet("人群分层规模明细")
ws_detail = wb.create_sheet("人群基盘与画像明细")
ws_persona = wb.create_sheet("画像量化矩阵")
ws_scene = wb.create_sheet("需求场景映射")
ws_scale = wb.create_sheet("TAM-SAM-SOM测算")
ws_priority = wb.create_sheet("平台触达与优先级")
ws_report = wb.create_sheet("受众定义报告与动作")

DETAIL_FIRST = 4
DETAIL_LAST = DETAIL_FIRST + len(cells) - 1
SEG_FIRST = 4
SEG_LAST = SEG_FIRST + len(SEGMENTS) - 1
SEG_TOTAL_ROW = SEG_LAST + 1
LIFE_FIRST = 4
LIFE_LAST = LIFE_FIRST + len(STAGES) - 1

DETAIL_HEADERS = [
    ("cell_id", "人口细胞ID"), ("stage", "生命周期层"), ("city", "城市线级"), ("consumption", "消费力"),
    ("role", "主购角色"), ("tam_population_wan", "TAM人口万人"), ("service_fit_rate", "服务适配率"),
    ("sam_population_wan", "SAM人口万人"), ("platform_reach_rate", "平台触达率"),
    ("platform_reachable_wan", "平台可触达万人"), ("som_capture_rate", "SOM捕获率"),
    ("som_population_wan", "SOM人口万人"), ("audience_growth_rate", "受众年增长率"),
    ("sample_n", "调研样本数"), ("age_20_24_share", "20-24岁占比"), ("age_25_29_share", "25-29岁占比"),
    ("age_30_34_share", "30-34岁占比"), ("age_35_39_share", "35-39岁占比"), ("age_40_plus_share", "40岁及以上占比"),
    ("annual_category_spend_yuan", "年品类消费元"), ("diaper_penetration", "纸尿裤渗透率"),
    ("cotton_towel_penetration", "棉柔巾渗透率"), ("dual_category_overlap", "双品类重合率"),
    ("brand_awareness", "品牌认知率"), ("brand_consideration", "品牌考虑率"), ("online_research_share", "线上研究占比"),
    ("safety_importance", "安全温和权重"), ("absorbency_importance", "吸量防漏权重"),
    ("price_value_importance", "价格质价比权重"), ("brand_trust_importance", "品牌信任权重"),
    ("convenience_importance", "便利补货权重"), ("word_of_mouth_importance", "口碑推荐权重"),
    ("content_influence_index", "内容影响指数"),
]
for code, name in SCENARIOS:
    DETAIL_HEADERS.append((f"scenario_{code.lower()}", f"{code}{name}"))
DETAIL_HEADERS.extend([("mean_age", "主购者平均年龄岁"), ("annual_category_value_yi", "年品类消费规模亿元")])
COL = {key: get_column_letter(i) for i, (key, _) in enumerate(DETAIL_HEADERS, 1)}
COLIDX = {key: i for i, (key, _) in enumerate(DETAIL_HEADERS, 1)}

def rng(key):
    col = COL[key]
    return f"'人群基盘与画像明细'!${col}${DETAIL_FIRST}:${col}${DETAIL_LAST}"


def segment_sumifs(value_key, seg):
    if seg == "0-3岁家庭协同主购层":
        return f"SUMIFS({rng(value_key)},{rng('role')},\"{CARE_ROLE}\")"
    st = next(s for s in STAGES if s["segment"] == seg)
    return (f"SUMIFS({rng(value_key)},{rng('stage')},\"{st['name']}\","
            f"{rng('role')},\"{MOTHER_ROLE}\")")


def segment_weighted_product(metric_key, seg, row):
    metric = rng(metric_key)
    pop = rng("tam_population_wan")
    if seg == "0-3岁家庭协同主购层":
        crit = f"({rng('role')}=\"{CARE_ROLE}\")"
    else:
        st = next(s for s in STAGES if s["segment"] == seg)
        crit = f"({rng('stage')}=\"{st['name']}\")*({rng('role')}=\"{MOTHER_ROLE}\")"
    return f"ROUND(SUMPRODUCT({crit}*{pop}*{metric})/{get_column_letter(5)}{row},6)"


# ---- Sheet3 人群基盘与画像明细 ----
headers = [h for _, h in DETAIL_HEADERS]
for ccol, h in enumerate(headers, 1):
    put(ws_detail, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_detail.cell(row=1, column=1, value=f"{ENTITY} · {PROJECT} 人群基盘与画像明细").font = TITLE_FONT
ws_detail.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers))
for r, c in enumerate(cells, DETAIL_FIRST):
    values = []
    for key, _ in DETAIL_HEADERS:
        if key == "sam_population_wan":
            values.append((f"=ROUND({COL['tam_population_wan']}{r}*{COL['service_fit_rate']}{r},6)", c["sam_population_wan"]))
        elif key == "platform_reachable_wan":
            values.append((f"=ROUND({COL['sam_population_wan']}{r}*{COL['platform_reach_rate']}{r},6)", c["platform_reachable_wan"]))
        elif key == "som_population_wan":
            values.append((f"=ROUND({COL['sam_population_wan']}{r}*{COL['som_capture_rate']}{r},6)", c["som_population_wan"]))
        elif key.startswith("scenario_"):
            si = int(key.split("_s")[-1]) - 1
            values.append(c["scenario_scores"][si])
        elif key == "mean_age":
            values.append((f"=ROUND({COL['age_20_24_share']}{r}*22+{COL['age_25_29_share']}{r}*27+{COL['age_30_34_share']}{r}*32+{COL['age_35_39_share']}{r}*37+{COL['age_40_plus_share']}{r}*45,2)", c["mean_age"]))
        elif key == "annual_category_value_yi":
            values.append((f"=ROUND({COL['tam_population_wan']}{r}*{COL['annual_category_spend_yuan']}{r}/10000,6)", c["annual_category_value_yi"]))
        elif key.startswith("age_"):
            age_index = {"age_20_24_share": 0, "age_25_29_share": 1, "age_30_34_share": 2,
                         "age_35_39_share": 3, "age_40_plus_share": 4}[key]
            values.append(c["age_shares"][age_index])
        else:
            values.append(c[key])
    for col, val in enumerate(values, 1):
        fmt = None
        key = DETAIL_HEADERS[col - 1][0]
        if key in {"tam_population_wan", "sam_population_wan", "platform_reachable_wan", "som_population_wan"}:
            fmt = NUM3_FMT
        elif key in {"service_fit_rate", "platform_reach_rate", "som_capture_rate", "audience_growth_rate",
                     "diaper_penetration", "cotton_towel_penetration", "dual_category_overlap", "brand_awareness",
                     "brand_consideration", "online_research_share"} or key.startswith("age_"):
            fmt = PCT6_FMT
        elif key in {"annual_category_spend_yuan", "mean_age", "annual_category_value_yi",
                     "safety_importance", "absorbency_importance", "price_value_importance", "brand_trust_importance",
                     "convenience_importance", "word_of_mouth_importance", "content_influence_index"} or key.startswith("scenario_"):
            fmt = NUM2_FMT
        elif key == "sample_n":
            fmt = INT_FMT
        put(ws_detail, r, col, val, fmt=fmt)
autowidth(ws_detail, [12, 14, 11, 12, 14, 12, 11, 12, 11, 13, 11, 12, 11, 10, 11, 11, 11, 11, 13,
                      13, 12, 12, 12, 11, 11, 12, 12, 12, 12, 12, 12, 12, 12] + [16] * 8 + [12, 14])
wrap_all(ws_detail)

# ---- Sheet2 人群分层规模明细 ----
seg_headers = ["受众层ID", "目标受众层", "生命周期范围", "主购角色口径", "TAM人口万人", "SAM人口万人",
               "平台可触达万人", "SOM人口万人", "TAM占比", "SAM转化率", "平台触达率", "SOM捕获率",
               "加权年增长率", "调研样本数", "年品类消费规模亿元", "消费规模占比", "分层计数校验"]
for ccol, h in enumerate(seg_headers, 1):
    put(ws_seg, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_seg.cell(row=1, column=1, value=f"{ENTITY} · {PROJECT} 人群分层规模明细").font = TITLE_FONT
ws_seg.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(seg_headers))
for r, seg in enumerate(SEGMENTS, SEG_FIRST):
    a = segment_agg[seg]
    scope = SEGMENT_SCOPE[seg]
    tam_share_formula = (f"=ROUND(1-SUM(I{SEG_FIRST}:I{SEG_LAST - 1}),6)" if seg == SEGMENTS[-1]
                         else f"=ROUND(E{r}/$E${SEG_TOTAL_ROW},6)")
    value_share_formula = (f"=ROUND(1-SUM(P{SEG_FIRST}:P{SEG_LAST - 1}),6)" if seg == SEGMENTS[-1]
                           else f"=ROUND(O{r}/$O${SEG_TOTAL_ROW},6)")
    vals = [
        SEGMENT_IDS[seg], seg, scope, CARE_ROLE if seg == "0-3岁家庭协同主购层" else MOTHER_ROLE,
        (f"=ROUND({segment_sumifs('tam_population_wan', seg)},6)", a["tam"]),
        (f"=ROUND({segment_sumifs('sam_population_wan', seg)},6)", a["sam"]),
        (f"=ROUND({segment_sumifs('platform_reachable_wan', seg)},6)", a["reach"]),
        (f"=ROUND({segment_sumifs('som_population_wan', seg)},6)", a["som"]),
        (tam_share_formula, a["tam_share"]),
        (f"=ROUND(F{r}/E{r},6)", a["sam_rate"]),
        (f"=ROUND(G{r}/F{r},6)", a["reach_rate"]),
        (f"=ROUND(H{r}/F{r},6)", a["som_rate"]),
        ("=" + segment_weighted_product("audience_growth_rate", seg, r), a["growth"]),
        (f"=ROUND({segment_sumifs('sample_n', seg)},0)", a["sample"]),
        (f"=ROUND({segment_sumifs('annual_category_value_yi', seg)},6)", a["value"]),
        (value_share_formula, a["value_share"]),
        (f"=IF(E{r}>0,\"有效\",\"异常\")", "有效"),
    ]
    for col, val in enumerate(vals, 1):
        fmt = None
        if col in {5, 6, 7, 8, 15}:
            fmt = NUM3_FMT
        elif col in {9, 10, 11, 12, 13, 16}:
            fmt = PCT6_FMT
        elif col == 14:
            fmt = INT_FMT
        put(ws_seg, r, col, val, fmt=fmt)
# 合计行
row = SEG_TOTAL_ROW
totals = [
    "合计", "全部目标受众层", "孕晚期至36月龄", "两类主购角色",
    (f"=SUM(E{SEG_FIRST}:E{SEG_LAST})", TOTAL_TAM),
    (f"=SUM(F{SEG_FIRST}:F{SEG_LAST})", TOTAL_SAM),
    (f"=SUM(G{SEG_FIRST}:G{SEG_LAST})", TOTAL_REACH),
    (f"=SUM(H{SEG_FIRST}:H{SEG_LAST})", TOTAL_SOM),
    (f"=SUM(I{SEG_FIRST}:I{SEG_LAST})", Decimal("1.000000")),
    (f"=ROUND(F{row}/E{row},6)", q6(TOTAL_SAM / TOTAL_TAM)),
    (f"=ROUND(G{row}/F{row},6)", q6(TOTAL_REACH / TOTAL_SAM)),
    (f"=ROUND(H{row}/F{row},6)", q6(TOTAL_SOM / TOTAL_SAM)),
    (f"=ROUND(SUMPRODUCT(E{SEG_FIRST}:E{SEG_LAST},M{SEG_FIRST}:M{SEG_LAST})/E{row},6)",
     q6(sum(segment_agg[s]["tam"] * segment_agg[s]["growth"] for s in SEGMENTS) / TOTAL_TAM)),
    (f"=SUM(N{SEG_FIRST}:N{SEG_LAST})", TOTAL_SAMPLE_N),
    (f"=SUM(O{SEG_FIRST}:O{SEG_LAST})", TOTAL_VALUE_YI),
    (f"=SUM(P{SEG_FIRST}:P{SEG_LAST})", Decimal("1.000000")),
    (f"=IF(AND(ABS(E{row}-SUM({rng('tam_population_wan')}))<0.000001,ABS(O{row}-SUM({rng('annual_category_value_yi')}))<0.000001),\"闭合\",\"不闭合\")", "闭合"),
]
for col, val in enumerate(totals, 1):
    fmt = NUM3_FMT if col in {5, 6, 7, 8, 15} else PCT6_FMT if col in {9, 10, 11, 12, 13, 16} else INT_FMT if col == 14 else None
    put(ws_seg, row, col, val, fmt=fmt, bold=True)
# 勾稽差行
recon_rows = [
    ("TAM分层勾稽差", f"=ROUND(E{SEG_TOTAL_ROW}-SUM({rng('tam_population_wan')}),6)", D("0")),
    ("SAM分层勾稽差", f"=ROUND(F{SEG_TOTAL_ROW}-SUM({rng('sam_population_wan')}),6)", D("0")),
    ("SOM分层勾稽差", f"=ROUND(H{SEG_TOTAL_ROW}-SUM({rng('som_population_wan')}),6)", D("0")),
    ("消费规模勾稽差", f"=ROUND(O{SEG_TOTAL_ROW}-SUM({rng('annual_category_value_yi')}),6)", D("0")),
]
for offset, (label, formula, cache) in enumerate(recon_rows, 1):
    rr = SEG_TOTAL_ROW + offset
    put(ws_seg, rr, 1, label, bold=True)
    put(ws_seg, rr, 2, (formula, cache), fmt=NUM3_FMT)
autowidth(ws_seg, [10, 30, 58, 14, 13, 13, 14, 13, 11, 11, 11, 11, 12, 11, 17, 12, 12])
wrap_all(ws_seg)

# ---- Sheet4 画像量化矩阵 ----
persona_headers = ["受众层ID", "目标受众层", "平均年龄岁", "一线占比", "新一线占比", "二线占比", "三线及以下占比",
                   "高消费力占比", "中高消费力占比", "大众消费力占比", "年品类消费元", "纸尿裤渗透率", "棉柔巾渗透率",
                   "双品类重合率", "品牌认知率", "品牌考虑率", "线上研究占比", "安全温和", "吸量防漏", "价格质价比",
                   "品牌信任", "便利补货", "口碑推荐", "内容影响指数", "画像样本数", "画像闭合校验"]
for ccol, h in enumerate(persona_headers, 1):
    put(ws_persona, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_persona.cell(row=1, column=1, value=f"{ENTITY} · {PROJECT} 画像量化矩阵").font = TITLE_FONT
ws_persona.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(persona_headers))

def weighted_formula(metric_key, seg, r, scale_col="E"):
    metric = rng(metric_key)
    pop = rng("tam_population_wan")
    if seg == "0-3岁家庭协同主购层":
        crit = f"({rng('role')}=\"{CARE_ROLE}\")"
    else:
        st = next(s for s in STAGES if s["segment"] == seg)
        crit = f"({rng('stage')}=\"{st['name']}\")*({rng('role')}=\"{MOTHER_ROLE}\")"
    return f"SUMPRODUCT({crit}*{pop}*{metric})/'人群分层规模明细'!{scale_col}{r}"


def city_sum_formula(seg, city, r):
    if city == CITY_TIERS[-1]:
        return f"ROUND(1-SUM(D{r}:F{r}),6)"
    pop = rng("tam_population_wan")
    city_range = rng("city")
    if seg == "0-3岁家庭协同主购层":
        expr = f"SUMIFS({pop},{rng('role')},\"{CARE_ROLE}\",{city_range},\"{city}\")"
    else:
        st = next(s for s in STAGES if s["segment"] == seg)
        expr = f"SUMIFS({pop},{rng('stage')},\"{st['name']}\",{rng('role')},\"{MOTHER_ROLE}\",{city_range},\"{city}\")"
    return f"ROUND({expr}/'人群分层规模明细'!E{r},6)"


def cons_sum_formula(seg, cons, r):
    if cons == CONSUMPTION_TIERS[-1]:
        return f"ROUND(1-SUM(H{r}:I{r}),6)"
    pop = rng("tam_population_wan")
    cons_range = rng("consumption")
    if seg == "0-3岁家庭协同主购层":
        expr = f"SUMIFS({pop},{rng('role')},\"{CARE_ROLE}\",{cons_range},\"{cons}\")"
    else:
        st = next(s for s in STAGES if s["segment"] == seg)
        expr = f"SUMIFS({pop},{rng('stage')},\"{st['name']}\",{rng('role')},\"{MOTHER_ROLE}\",{cons_range},\"{cons}\")"
    return f"ROUND({expr}/'人群分层规模明细'!E{r},6)"

for r, seg in enumerate(SEGMENTS, SEG_FIRST):
    a = segment_agg[seg]
    vals = [
        SEGMENT_IDS[seg], seg,
        ("=ROUND(" + weighted_formula("mean_age", seg, r) + ",2)", a["mean_age"]),
        ("=" + city_sum_formula(seg, "一线", r), a["city_shares"]["一线"]),
        ("=" + city_sum_formula(seg, "新一线", r), a["city_shares"]["新一线"]),
        ("=" + city_sum_formula(seg, "二线", r), a["city_shares"]["二线"]),
        ("=" + city_sum_formula(seg, "三线及以下", r), a["city_shares"]["三线及以下"]),
        ("=" + cons_sum_formula(seg, "高消费力", r), a["consumption_shares"]["高消费力"]),
        ("=" + cons_sum_formula(seg, "中高消费力", r), a["consumption_shares"]["中高消费力"]),
        ("=" + cons_sum_formula(seg, "大众消费力", r), a["consumption_shares"]["大众消费力"]),
        ("=ROUND(" + weighted_formula("annual_category_spend_yuan", seg, r) + ",2)", a["annual_category_spend_avg"]),
        ("=ROUND(" + weighted_formula("diaper_penetration", seg, r) + ",6)", a["metrics"]["diaper_penetration"]),
        ("=ROUND(" + weighted_formula("cotton_towel_penetration", seg, r) + ",6)", a["metrics"]["cotton_towel_penetration"]),
        ("=ROUND(" + weighted_formula("dual_category_overlap", seg, r) + ",6)", a["metrics"]["dual_category_overlap"]),
        ("=ROUND(" + weighted_formula("brand_awareness", seg, r) + ",6)", a["metrics"]["brand_awareness"]),
        ("=ROUND(" + weighted_formula("brand_consideration", seg, r) + ",6)", a["metrics"]["brand_consideration"]),
        ("=ROUND(" + weighted_formula("online_research_share", seg, r) + ",6)", a["metrics"]["online_research_share"]),
        ("=ROUND(" + weighted_formula("safety_importance", seg, r) + ",2)", a["scores"]["safety_importance"]),
        ("=ROUND(" + weighted_formula("absorbency_importance", seg, r) + ",2)", a["scores"]["absorbency_importance"]),
        ("=ROUND(" + weighted_formula("price_value_importance", seg, r) + ",2)", a["scores"]["price_value_importance"]),
        ("=ROUND(" + weighted_formula("brand_trust_importance", seg, r) + ",2)", a["scores"]["brand_trust_importance"]),
        ("=ROUND(" + weighted_formula("convenience_importance", seg, r) + ",2)", a["scores"]["convenience_importance"]),
        ("=ROUND(" + weighted_formula("word_of_mouth_importance", seg, r) + ",2)", a["scores"]["word_of_mouth_importance"]),
        ("=ROUND(" + weighted_formula("content_influence_index", seg, r) + ",2)", a["scores"]["content_influence_index"]),
        (f"='人群分层规模明细'!N{r}", a["sample"]),
        (f"=IF(AND(ABS(SUM(D{r}:G{r})-1)<0.000001,ABS(SUM(H{r}:J{r})-1)<0.000001),\"闭合\",\"不闭合\")", "闭合"),
    ]
    for col, val in enumerate(vals, 1):
        fmt = None
        if col in {4, 5, 6, 7, 8, 9, 10, 12, 13, 14, 15, 16, 17}:
            fmt = PCT6_FMT
        elif col in {3, 11, 18, 19, 20, 21, 22, 23, 24}:
            fmt = NUM2_FMT
        elif col == 25:
            fmt = INT_FMT
        put(ws_persona, r, col, val, fmt=fmt)
autowidth(ws_persona, [10, 30, 11, 10, 10, 10, 13, 12, 13, 13, 13, 12, 12, 12, 11, 11, 12, 10, 10, 10, 10, 10, 10, 12, 11, 12])
wrap_all(ws_persona)

# ---- Sheet5 需求场景映射 ----
scene_headers = ["受众层ID", "目标受众层"] + [code for code, _ in SCENARIOS] + ["Top1场景", "Top2场景", "Top2均值", "主需求解释"]
for ccol, h in enumerate(scene_headers, 1):
    put(ws_scene, 3, ccol, h, bold=True, fill=HDR_FILL)
for idx, (code, name) in enumerate(SCENARIOS, 3):
    ws_scene.cell(row=2, column=idx, value=name).font = NOTE_FONT
ws_scene.cell(row=1, column=1, value=f"{ENTITY} · {PROJECT} 需求场景映射").font = TITLE_FONT
ws_scene.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(scene_headers))
scene_key_by_index = {i: f"scenario_{code.lower()}" for i, (code, _) in enumerate(SCENARIOS)}
# DETAIL_HEADERS 的场景列顺序与SCENARIOS一致。
for r, seg in enumerate(SEGMENTS, SEG_FIRST):
    a = segment_agg[seg]
    vals = [SEGMENT_IDS[seg], seg]
    for si, (code, name) in enumerate(SCENARIOS):
        key = scene_key_by_index[si]
        vals.append(("=ROUND(" + weighted_formula(key, seg, r) + ",2)", a["scenario_avg"][si]))
    top1_name = SCENARIOS[a["top1_idx"]][1]
    top2_name = SCENARIOS[a["top2_idx"]][1]
    vals.extend([
        (f"=INDEX(C$2:J$2,MATCH(MAX(C{r}:J{r}),C{r}:J{r},0))", top1_name),
        (f"=INDEX(C$2:J$2,MATCH(LARGE(C{r}:J{r},2),C{r}:J{r},0))", top2_name),
        (f"=ROUND((LARGE(C{r}:J{r},1)+LARGE(C{r}:J{r},2))/2,2)", a["mean_top2"]),
        f"{top1_name}为第一触发场景，{top2_name}为第二触发场景；沟通与货盘组合优先围绕两者展开。",
    ])
    for col, val in enumerate(vals, 1):
        fmt = NUM2_FMT if (3 <= col <= 10 or col == 13) else None
        put(ws_scene, r, col, val, fmt=fmt)
autowidth(ws_scene, [10, 30] + [10] * 8 + [26, 26, 10, 88])
wrap_all(ws_scene)

# ---- Sheet6 TAM-SAM-SOM测算 ----
scale_headers = ["生命周期层", "TAM总盘万人", "宝妈主决策TAM万人", "家庭协同主购TAM万人", "SAM万人", "平台可触达万人",
                 "SOM万人", "角色拆分勾稽差", "SAM转化率", "SOM/SAM", "计数闭合校验"]
for ccol, h in enumerate(scale_headers, 1):
    put(ws_scale, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_scale.cell(row=1, column=1, value=f"{ENTITY} · {PROJECT} TAM-SAM-SOM测算").font = TITLE_FONT
ws_scale.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(scale_headers))
for r, st in enumerate(STAGES, LIFE_FIRST):
    sa = stage_agg[st["name"]]

    def stage_sum(value_key, role=None):
        if role:
            return f"SUMIFS({rng(value_key)},{rng('stage')},\"{st['name']}\",{rng('role')},\"{role}\")"
        return f"SUMIFS({rng(value_key)},{rng('stage')},\"{st['name']}\")"

    vals = [
        st["name"],
        (f"=ROUND({stage_sum('tam_population_wan')},6)", sa["tam"]),
        (f"=ROUND({stage_sum('tam_population_wan', MOTHER_ROLE)},6)", sa["mother_tam"]),
        (f"=ROUND({stage_sum('tam_population_wan', CARE_ROLE)},6)", sa["care_tam"]),
        (f"=ROUND({stage_sum('sam_population_wan')},6)", sa["sam"]),
        (f"=ROUND({stage_sum('platform_reachable_wan')},6)", sa["reach"]),
        (f"=ROUND({stage_sum('som_population_wan')},6)", sa["som"]),
        (f"=ROUND(B{r}-C{r}-D{r},6)", D("0")),
        (f"=ROUND(E{r}/B{r},6)", q6(sa["sam"] / sa["tam"])),
        (f"=ROUND(G{r}/E{r},6)", q6(sa["som"] / sa["sam"])),
        (f"=IF(ABS(H{r})<0.000001,\"闭合\",\"不闭合\")", "闭合"),
    ]
    for col, val in enumerate(vals, 1):
        fmt = NUM3_FMT if col in {2, 3, 4, 5, 6, 7, 8} else PCT6_FMT if col in {9, 10} else None
        put(ws_scale, r, col, val, fmt=fmt)
life_total = LIFE_LAST + 1
life_total_vals = [
    "合计",
    (f"=SUM(B{LIFE_FIRST}:B{LIFE_LAST})", TOTAL_TAM),
    (f"=SUM(C{LIFE_FIRST}:C{LIFE_LAST})", sum(sa["mother_tam"] for sa in stage_agg.values())),
    (f"=SUM(D{LIFE_FIRST}:D{LIFE_LAST})", sum(sa["care_tam"] for sa in stage_agg.values())),
    (f"=SUM(E{LIFE_FIRST}:E{LIFE_LAST})", TOTAL_SAM),
    (f"=SUM(F{LIFE_FIRST}:F{LIFE_LAST})", TOTAL_REACH),
    (f"=SUM(G{LIFE_FIRST}:G{LIFE_LAST})", TOTAL_SOM),
    (f"=ROUND(B{life_total}-C{life_total}-D{life_total},6)", D("0")),
    (f"=ROUND(E{life_total}/B{life_total},6)", q6(TOTAL_SAM / TOTAL_TAM)),
    (f"=ROUND(G{life_total}/E{life_total},6)", q6(TOTAL_SOM / TOTAL_SAM)),
    (f"=IF(AND(ABS(B{life_total}-SUM({rng('tam_population_wan')}))<0.000001,ABS(H{life_total})<0.000001),\"闭合\",\"不闭合\")", "闭合"),
]
for col, val in enumerate(life_total_vals, 1):
    fmt = NUM3_FMT if col in {2, 3, 4, 5, 6, 7, 8} else PCT6_FMT if col in {9, 10} else None
    put(ws_scale, life_total, col, val, fmt=fmt, bold=True)
notes_row = life_total + 3
notes = [
    ["TAM定义", "核心品类理论受众总盘：孕晚期至36月龄且具备纸尿裤/棉柔巾购买或照护决策角色的人群存量。"],
    ["SAM定义", "TAM×服务适配率；服务适配率反映品牌价格带、城市覆盖和消费能力适配。"],
    ["SOM定义", "SAM×2026年度分层转化捕获率；平台可触达人群是SAM中可由主要平台触点触达的部分。"],
    ["T7区隔", "本表只定义纸尿裤/棉柔巾核心品类存量受众，不把婴童出行等新品类增量人群并入TAM。"],
]
for i, rowv in enumerate(notes, notes_row):
    put(ws_scale, i, 1, rowv[0], bold=True)
    put(ws_scale, i, 2, rowv[1])
    ws_scale.merge_cells(start_row=i, start_column=2, end_row=i, end_column=8)
autowidth(ws_scale, [18, 14, 18, 20, 13, 15, 13, 15, 12, 12, 14])
wrap_all(ws_scale)

# ---- Sheet7 平台触达与优先级 ----
priority_headers = ["受众层ID", "目标受众层", "TAM万人", "SAM万人", "SOM万人", "平台可触达万人", "规模得分",
                    "消费价值得分", "需求场景得分", "触达效率得分", "增长得分", "综合优先级得分", "优先级分层",
                    "战略角色", "核心运营动作"]
for ccol, h in enumerate(priority_headers, 1):
    put(ws_priority, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_priority.cell(row=1, column=1, value=f"{ENTITY} · {PROJECT} 平台触达与优先级").font = TITLE_FONT
ws_priority.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(priority_headers))
for r, seg in enumerate(SEGMENTS, SEG_FIRST):
    a = segment_agg[seg]
    vals = [
        SEGMENT_IDS[seg], seg,
        (f"='人群分层规模明细'!E{r}", a["tam"]),
        (f"='人群分层规模明细'!F{r}", a["sam"]),
        (f"='人群分层规模明细'!H{r}", a["som"]),
        (f"='人群分层规模明细'!G{r}", a["reach"]),
        (f"=ROUND(C{r}/MAX($C${SEG_FIRST}:$C${SEG_LAST})*100,2)", a["size_score"]),
        (f"=ROUND('画像量化矩阵'!K{r}/MAX('画像量化矩阵'!$K${SEG_FIRST}:$K${SEG_LAST})*100,2)", a["value_score"]),
        (f"=ROUND('需求场景映射'!M{r}/5*100,2)", a["need_score"]),
        (f"=ROUND(F{r}/D{r}*100,2)", a["reach_score"]),
        (f"=ROUND('人群分层规模明细'!M{r}/MAX('人群分层规模明细'!$M${SEG_FIRST}:$M${SEG_LAST})*100,2)", a["growth_score"]),
        (f"=ROUND(G{r}*0.25+H{r}*0.25+I{r}*0.2+J{r}*0.2+K{r}*0.1,2)", a["composite_score"]),
        (f"=IF(L{r}>=70,\"核心主攻\",IF(L{r}>=55,\"增长优先\",IF(L{r}>=40,\"效率维护\",\"观察补充\")))", a["priority_tier"]),
        STRATEGIC_ROLES[seg], ACTIONS[seg],
    ]
    for col, val in enumerate(vals, 1):
        fmt = NUM3_FMT if col in {3, 4, 5, 6} else NUM2_FMT if col in {7, 8, 9, 10, 11, 12} else None
        put(ws_priority, r, col, val, fmt=fmt)
autowidth(ws_priority, [10, 30, 12, 12, 12, 14, 10, 13, 13, 13, 10, 15, 12, 46, 82])
wrap_all(ws_priority)

# ---- Sheet1 结论总览 ----
summary_rows = []
max_tam_seg = max(SEGMENTS, key=lambda s: (segment_agg[s]["tam"], s))
max_som_seg = max(SEGMENTS, key=lambda s: (segment_agg[s]["som"], s))
summary_rows = [
    ("核心品类TAM总盘", (f"='人群分层规模明细'!E{SEG_TOTAL_ROW}", TOTAL_TAM), "万人", "孕晚期至36月龄核心品类存量受众总盘"),
    ("SAM可服务受众", (f"='人群分层规模明细'!F{SEG_TOTAL_ROW}", TOTAL_SAM), "万人", "TAM×服务适配率"),
    ("平台可触达人群", (f"='人群分层规模明细'!G{SEG_TOTAL_ROW}", TOTAL_REACH), "万人", "SAM×平台触达率"),
    ("SOM现实可获得受众", (f"='人群分层规模明细'!H{SEG_TOTAL_ROW}", TOTAL_SOM), "万人", "SAM×分层捕获率"),
    ("年品类消费规模", (f"='人群分层规模明细'!O{SEG_TOTAL_ROW}", TOTAL_VALUE_YI), "亿元", "TAM人口×人均年品类消费"),
    ("目标受众分层数", (f"=COUNTA('人群分层规模明细'!B{SEG_FIRST}:B{SEG_LAST})", len(SEGMENTS)), "层", "5个宝妈生命周期层+1个家庭协同主购层"),
    ("生命周期层数", (f"=COUNTA('TAM-SAM-SOM测算'!A{LIFE_FIRST}:A{LIFE_LAST})", len(STAGES)), "层", "孕晚期、0-3、4-12、13-24、25-36月龄"),
    ("TAM分层勾稽差", (f"='人群分层规模明细'!B{SEG_TOTAL_ROW + 1}", D("0")), "万人", "6层合计-人口细胞总盘，应为0"),
    ("SAM分层勾稽差", (f"='人群分层规模明细'!B{SEG_TOTAL_ROW + 2}", D("0")), "万人", "6层合计-人口细胞SAM，应为0"),
    ("SOM分层勾稽差", (f"='人群分层规模明细'!B{SEG_TOTAL_ROW + 3}", D("0")), "万人", "6层合计-人口细胞SOM，应为0"),
    ("消费规模勾稽差", (f"='人群分层规模明细'!B{SEG_TOTAL_ROW + 4}", D("0")), "亿元", "6层合计-人口细胞消费规模，应为0"),
    ("TAM→SAM转化率", (f"=ROUND(B5/B4,6)", q6(TOTAL_SAM / TOTAL_TAM)), "比例", "SAM/TAM"),
    ("SAM→SOM捕获率", (f"=ROUND(B7/B5,6)", q6(TOTAL_SOM / TOTAL_SAM)), "比例", "SOM/SAM"),
    ("平台触达效率", (f"=ROUND(B6/B5,6)", q6(TOTAL_REACH / TOTAL_SAM)), "比例", "平台可触达/SAM"),
    ("TAM最大受众层", (f"=INDEX('人群分层规模明细'!B{SEG_FIRST}:B{SEG_LAST},MATCH(MAX('人群分层规模明细'!E{SEG_FIRST}:E{SEG_LAST}),'人群分层规模明细'!E{SEG_FIRST}:E{SEG_LAST},0))", max_tam_seg), "文本", "按TAM排序"),
    ("SOM最大受众层", (f"=INDEX('人群分层规模明细'!B{SEG_FIRST}:B{SEG_LAST},MATCH(MAX('人群分层规模明细'!H{SEG_FIRST}:H{SEG_LAST}),'人群分层规模明细'!H{SEG_FIRST}:H{SEG_LAST},0))", max_som_seg), "文本", "按2026年度可获得受众排序"),
    ("核心主攻层数", (f"=COUNTIF('平台触达与优先级'!M{SEG_FIRST}:M{SEG_LAST},\"核心主攻\")", priority_counts["核心主攻"]), "层", "综合优先级≥70"),
    ("增长优先层数", (f"=COUNTIF('平台触达与优先级'!M{SEG_FIRST}:M{SEG_LAST},\"增长优先\")", priority_counts["增长优先"]), "层", "55≤综合优先级<70"),
    ("效率维护层数", (f"=COUNTIF('平台触达与优先级'!M{SEG_FIRST}:M{SEG_LAST},\"效率维护\")", priority_counts["效率维护"]), "层", "40≤综合优先级<55"),
    ("观察补充层数", (f"=COUNTIF('平台触达与优先级'!M{SEG_FIRST}:M{SEG_LAST},\"观察补充\")", priority_counts["观察补充"]), "层", "综合优先级<40"),
    ("调研样本总数", (f"='人群分层规模明细'!N{SEG_TOTAL_ROW}", TOTAL_SAMPLE_N), "个", "画像量化调研样本"),
    ("优先级分层闭合", (f"=IF(B20+B21+B22+B23=6,\"闭合\",\"不闭合\")", "闭合"), "校验", "四类优先级合计=6层"),
]
for ccol, h in enumerate(["指标", "数值", "单位", "口径"], 1):
    put(ws_sum, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_sum.cell(row=1, column=1, value=f"{ENTITY} · {PROJECT} 结论总览").font = TITLE_FONT
ws_sum.merge_cells(start_row=1, start_column=1, end_row=1, end_column=4)
for ri, rowv in enumerate(summary_rows, 4):
    for col, val in enumerate(rowv, 1):
        fmt = None
        if col == 2 and ri in {4, 5, 6, 7, 11, 12, 13}:
            fmt = NUM3_FMT
        elif col == 2 and ri == 8:
            fmt = NUM2_FMT
        elif col == 2 and ri in {15, 16, 17}:
            fmt = PCT6_FMT
        elif col == 2 and ri in {9, 10, 20, 21, 22, 23, 24}:
            fmt = INT_FMT
        put(ws_sum, ri, col, val, fmt=fmt)
autowidth(ws_sum, [28, 30, 12, 96])
wrap_all(ws_sum)

# ---- Sheet8 受众定义报告与动作 ----
core_segments = [seg for seg in SEGMENTS if segment_agg[seg]["priority_tier"] == "核心主攻"]
core_segments_text = "、".join(core_segments)
scenario_summary_text = "；".join(
    f"{seg}Top1/Top2为{SCENARIOS[segment_agg[seg]['top1_idx']][1]}/{SCENARIOS[segment_agg[seg]['top2_idx']][1]}"
    for seg in SEGMENTS
)
report_rows = [
    ["总盘结论", f"核心品类TAM总盘{fmt_wan(TOTAL_TAM)}万人，SAM {fmt_wan(TOTAL_SAM)}万人，平台可触达{fmt_wan(TOTAL_REACH)}万人，2026年度SOM {fmt_wan(TOTAL_SOM)}万人；TAM/SAM/SOM分层合计全部闭合。", "结论总览、TAM-SAM-SOM测算"],
    ["最大规模层", f"{max_tam_seg}为TAM最大受众层（{fmt_wan(segment_agg[max_tam_seg]['tam'])}万人）；{max_som_seg}为SOM最大受众层（{fmt_wan(segment_agg[max_som_seg]['som'])}万人）。", "人群分层规模明细"],
    ["分层体系", "受众体系采用5个宝妈生命周期层+1个家庭协同主购层；任一人口细胞只进入一个层，避免人群重复计数。", "人群分层规模明细"],
    ["画像量化", "年龄、城市线级、消费力、年消费、品类渗透、品牌认知/考虑、线上研究、内容影响和六类决策因子全部按TAM加权输出。", "画像量化矩阵"],
    ["需求场景", "8类需求场景按受众层输出Top1/Top2映射；产前囤货、敏感肌、夜间防漏、学步防勒、如厕训练、棉柔巾多用和家庭协同补货分别对应不同生命周期任务。", "需求场景映射"],
    ["优先级", f"优先级分层：核心主攻{priority_counts['核心主攻']}层、增长优先{priority_counts['增长优先']}层、效率维护{priority_counts['效率维护']}层、观察补充{priority_counts['观察补充']}层；优先级合计6层闭合。", "平台触达与优先级"],
    ["消费规模", f"核心品类年消费规模估计{fmt_yi(TOTAL_VALUE_YI)}亿元；消费规模勾稽差0.00亿元，仅作为受众商业价值量化，不改变人群边界。", "结论总览"],
    ["T7区隔", "本题是纸尿裤/棉柔巾核心品类存量受众精细化定义；新品类拓展增量受众属于T7，不并入本题TAM、SAM、SOM或平台触达测算。", "TAM-SAM-SOM测算"],
    ["动作一", f"优先把{core_segments_text}作为规模主阵地，围绕夜间防漏、学步防勒、外出便携、如厕训练过渡与组合装复购配置内容。", "需求场景映射、平台触达与优先级"],
    ["动作二", "孕晚期与产后0-3月龄承担首单拦截和敏感肌信任建立，使用待产包、试用装和新生儿尺码教育缩短首次决策链。", "画像量化矩阵"],
    ["动作三", "25-36月龄与家庭协同主购层侧重训练裤过渡、棉柔巾多用途、家庭装与清单化补货，避免用同一套新生儿话术覆盖所有人群。", "受众定义报告与动作"],
]
write_table(ws_report, 1, ["主题", "结论与动作", "依据位置"], report_rows,
            widths=[18, 132, 42], title=f"{ENTITY} · {PROJECT} 受众定义报告与后续动作",
            notes=[f"出具主体：{LEGAL_ENTITY}品牌增长与消费者洞察联合组；数据窗口{DATA_WINDOW}，人口快照日{SNAPSHOT_DATE.isoformat()}。"])

deliverable_name = f"{ENTITY}_核心品类目标受众体系定义报告.xlsx"
deliverable_path = os.path.join(DEL, deliverable_name)
expected_cache = save_with_cache(wb, deliverable_path)
formula_errors = verify_formula_cache(deliverable_path, expected_cache)
assert not formula_errors, formula_errors[:8]

# 所有带 <f> 的公式格都必须有缓存值。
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


def close_dec(a, b, tol=Decimal("0.000001")):
    return abs(D(a) - D(b)) <= tol


def validate_deliverable_semantics(path):
    """独立回读交付物缓存，复算关键规模、画像、场景、优先级和勾稽关系。"""
    errors = []
    wbv = openpyxl.load_workbook(path, data_only=True, read_only=True)
    wbf = openpyxl.load_workbook(path, data_only=False, read_only=True)
    wsd = wbv["人群基盘与画像明细"]
    wss = wbv["人群分层规模明细"]
    wsp = wbv["画像量化矩阵"]
    wsc = wbv["需求场景映射"]
    wspr = wbv["平台触达与优先级"]
    wsum = wbv["结论总览"]
    for i, c in enumerate(cells, DETAIL_FIRST):
        if wsd.cell(i, 1).value != c["cell_id"]:
            errors.append(f"第{i}行人口细胞ID错位")
            continue
        if not close_dec(wsd.cell(i, COLIDX["sam_population_wan"]).value, c["sam_population_wan"]):
            errors.append(f"{c['cell_id']} SAM缓存错误")
        if not close_dec(wsd.cell(i, COLIDX["platform_reachable_wan"]).value, c["platform_reachable_wan"]):
            errors.append(f"{c['cell_id']} 平台触达缓存错误")
        if not close_dec(wsd.cell(i, COLIDX["som_population_wan"]).value, c["som_population_wan"]):
            errors.append(f"{c['cell_id']} SOM缓存错误")
        if not close_dec(wsd.cell(i, COLIDX["mean_age"]).value, c["mean_age"], Decimal("0.01")):
            errors.append(f"{c['cell_id']} 平均年龄缓存错误")
        if not close_dec(wsd.cell(i, COLIDX["annual_category_value_yi"]).value, c["annual_category_value_yi"]):
            errors.append(f"{c['cell_id']} 消费规模缓存错误")
    for r, seg in enumerate(SEGMENTS, SEG_FIRST):
        a = segment_agg[seg]
        for col, key in [(5, "tam"), (6, "sam"), (7, "reach"), (8, "som"), (15, "value")]:
            if not close_dec(wss.cell(r, col).value, a[key]):
                errors.append(f"{seg} 人群分层{key}缓存错误")
        if int(wss.cell(r, 14).value) != a["sample"]:
            errors.append(f"{seg} 样本数缓存错误")
        if not close_dec(wss.cell(r, 13).value, a["growth"]):
            errors.append(f"{seg} 增长率缓存错误")
        if wss.cell(r, 17).value != "有效":
            errors.append(f"{seg} 分层有效性错误")
        for col, key in [(3, "mean_age"), (11, "annual_category_spend_avg")]:
            if not close_dec(wsp.cell(r, col).value, a[key], Decimal("0.01")):
                errors.append(f"{seg} 画像{key}缓存错误")
        if wsp.cell(r, 26).value != "闭合":
            errors.append(f"{seg} 画像闭合错误")
        for si in range(len(SCENARIOS)):
            if not close_dec(wsc.cell(r, 3 + si).value, a["scenario_avg"][si], Decimal("0.01")):
                errors.append(f"{seg} 场景{si + 1}缓存错误")
        if wsc.cell(r, 11).value != SCENARIOS[a["top1_idx"]][1] or wsc.cell(r, 12).value != SCENARIOS[a["top2_idx"]][1]:
            errors.append(f"{seg} Top场景缓存错误")
        expected_top1_formula = f"=INDEX(C$2:J$2,MATCH(MAX(C{r}:J{r}),C{r}:J{r},0))"
        expected_top2_formula = f"=INDEX(C$2:J$2,MATCH(LARGE(C{r}:J{r},2),C{r}:J{r},0))"
        if wbf["需求场景映射"].cell(r, 11).value != expected_top1_formula:
            errors.append(f"{seg} Top1场景公式漂移")
        if wbf["需求场景映射"].cell(r, 12).value != expected_top2_formula:
            errors.append(f"{seg} Top2场景公式漂移")
        if not close_dec(wspr.cell(r, 12).value, a["composite_score"], Decimal("0.01")):
            errors.append(f"{seg} 综合优先级缓存错误")
        if wspr.cell(r, 13).value != a["priority_tier"]:
            errors.append(f"{seg} 优先级分层缓存错误")
    for col, total in [(5, TOTAL_TAM), (6, TOTAL_SAM), (7, TOTAL_REACH), (8, TOTAL_SOM), (15, TOTAL_VALUE_YI)]:
        if not close_dec(wss.cell(SEG_TOTAL_ROW, col).value, total):
            errors.append(f"人群分层合计列{col}错误")
    if not close_dec(wss.cell(SEG_TOTAL_ROW, 9).value, D("1")) or not close_dec(wss.cell(SEG_TOTAL_ROW, 16).value, D("1")):
        errors.append("TAM占比或消费规模占比合计不闭合")
    for rr in range(SEG_TOTAL_ROW + 1, SEG_TOTAL_ROW + 5):
        if not close_dec(wss.cell(rr, 2).value, D("0")):
            errors.append(f"勾稽差行{rr}非零")
    if not close_dec(wsum["B4"].value, TOTAL_TAM) or not close_dec(wsum["B5"].value, TOTAL_SAM) or not close_dec(wsum["B7"].value, TOTAL_SOM):
        errors.append("结论总览核心规模错误")
    if wsum["B25"].value != "闭合":
        errors.append("优先级分层闭合错误")
    expected_key_formulas = {
        ("人群分层规模明细", f"E{SEG_TOTAL_ROW}"): f"=SUM(E{SEG_FIRST}:E{SEG_LAST})",
        ("人群分层规模明细", f"B{SEG_TOTAL_ROW + 1}"): f"=ROUND(E{SEG_TOTAL_ROW}-SUM({rng('tam_population_wan')}),6)",
        ("结论总览", "B15"): "=ROUND(B5/B4,6)",
        ("人群分层规模明细", f"M{SEG_FIRST}"): "=" + segment_weighted_product("audience_growth_rate", SEGMENTS[0], SEG_FIRST),
        ("人群分层规模明细", f"P{SEG_LAST}"): f"=ROUND(1-SUM(P{SEG_FIRST}:P{SEG_LAST - 1}),6)",
        ("平台触达与优先级", f"L{SEG_FIRST}"): f"=ROUND(G{SEG_FIRST}*0.25+H{SEG_FIRST}*0.25+I{SEG_FIRST}*0.2+J{SEG_FIRST}*0.2+K{SEG_FIRST}*0.1,2)",
    }
    for (sheet, coord), formula in expected_key_formulas.items():
        if wbf[sheet][coord].value != formula:
            errors.append(f"{sheet}!{coord} 关键公式漂移: {wbf[sheet][coord].value!r}")
    return errors


semantic_errors = validate_deliverable_semantics(deliverable_path)
assert not semantic_errors, semantic_errors[:10]
print(f"deliverable semantic validation: errors={len(semantic_errors)}")

# ============================================================
# 八、附件公式误存扫描、spec/TASK/docs
# ============================================================
attachment_paths = sorted(os.path.join(ATT, f) for f in os.listdir(ATT) if f.endswith(".xlsx"))
assert len(attachment_paths) == 5
for p in attachment_paths:
    wb_check = openpyxl.load_workbook(p, data_only=False, read_only=True)
    accidental = []
    for wsx in wb_check.worksheets:
        for row in wsx.iter_rows():
            for cell in row:
                if cell.data_type == "f":
                    accidental.append(f"{wsx.title}!{cell.coordinate}")
    assert not accidental, f"{p} 存在意外公式单元格: {accidental[:5]}"

TODAY = date.today().isoformat()
prompt = f"""你是{ENTITY}品牌增长与消费者洞察联合组的资深品牌受众策略专家。公司需要在2026年度重新定义核心品类（纸尿裤/棉柔巾）的目标受众体系。请仅依据附件01-05独立完成受众分层、画像量化、需求场景映射和规模测算，不要使用外部资料。

必须完成的工作：
1. 建立120个人口细胞索引，核对5个生命周期层、4个城市线级、3档消费力、2类主购角色、TAM人口、调研样本和证据位置。
2. 按附件04规则把人口细胞映射为6个互斥穷尽目标受众层：孕晚期备货准宝妈、产后0-3月龄新手宝妈、4-12月龄高频护理宝妈、13-24月龄学步期宝妈、25-36月龄如厕训练宝妈、0-3岁家庭协同主购层。
3. 量化画像：平均年龄、城市线级分布、消费力分布、年品类消费、纸尿裤/棉柔巾渗透率、双品类重合率、品牌认知/考虑、线上研究、内容影响、安全温和/吸量防漏/价格质价比/品牌信任/便利补货/口碑推荐六类决策因子。
4. 完成8类需求场景映射，输出每个受众层Top1/Top2场景与主需求解释，区分产前囤货、敏感肌、夜间防漏、外出便携、学步防勒、如厕训练、棉柔巾多用和家庭协同补货。
5. 按附件04/05口径实算TAM、SAM、平台可触达人群、SOM与年品类消费规模；解释TAM/SAM/SOM定义，不把新品类拓展增量人群并入本题。
6. 输出受众优先级：规模、消费价值、需求场景、触达效率、增长五个分项按25%/25%/20%/20%/10%加权，给出核心主攻/增长优先/效率维护/观察补充分层与运营动作。
7. 输出一份Excel报告，至少包含结论总览、人群分层规模明细、人群基盘与画像明细、画像量化矩阵、需求场景映射、TAM-SAM-SOM测算、平台触达与优先级、受众定义报告与动作。

硬性要求：所有总数、分项数、比例和金额必须可由附件复算；6个目标受众层TAM合计=人口细胞TAM总盘；5个生命周期层TAM=宝妈主决策+家庭协同主购；SAM、平台可触达、SOM、消费规模分层勾稽差=0。比例保留6位小数，金额/规模用Decimal与ROUND_HALF_UP。交付物中人口细胞派生指标、分层汇总、画像加权、场景均值、TAM/SAM/SOM、优先级评分和勾稽差使用真实Excel公式，并保留可回读的计算结果。"""

steps = [
    "读取附件01人口基盘，确认120个人口细胞的5生命周期×4城市线级×3消费力×2主购角色结构互斥穷尽。",
    "读取附件04分层规则，把人口细胞映射为6个目标受众层，并复核5个生命周期层的宝妈/家庭协同角色拆分。",
    "读取附件02画像调研样本，按TAM人口加权计算年龄、城市线级、消费力、品类行为、品牌漏斗和六类决策因子。",
    "读取附件03场景行为证据，计算8类需求场景加权均值，输出每个受众层Top1/Top2场景和主需求解释。",
    "读取附件04/05服务适配率、平台触达率和SOM捕获率，逐细胞实算SAM、平台可触达人群、SOM和年品类消费规模。",
    "按规模、消费价值、需求场景、触达效率、增长五个分项计算优先级得分，划分核心主攻/增长优先/效率维护/观察补充。",
    "完成计数闭合、金额勾稽、公式缓存和关键口径复核，形成可审计Excel目标受众体系定义报告。",
]

golden = f"""《{ENTITY}_核心品类目标受众体系定义报告》目标结论

一、总体规模
核心品类（纸尿裤/棉柔巾）TAM总盘{fmt_wan(TOTAL_TAM)}万人，SAM可服务受众{fmt_wan(TOTAL_SAM)}万人，平台可触达人群{fmt_wan(TOTAL_REACH)}万人，2026年度SOM现实可获得受众{fmt_wan(TOTAL_SOM)}万人。TAM→SAM转化率为{pct6_percent(TOTAL_SAM, TOTAL_TAM)}，SAM→SOM捕获率为{pct6_percent(TOTAL_SOM, TOTAL_SAM)}，平台触达效率为{pct6_percent(TOTAL_REACH, TOTAL_SAM)}。核心品类年消费规模估计{fmt_yi(TOTAL_VALUE_YI)}亿元。

二、互斥穷尽的人群分层
本题采用5个宝妈生命周期层+1个家庭协同主购层。各层TAM为：孕晚期备货准宝妈{fmt_wan(segment_agg['孕晚期备货准宝妈']['tam'])}万人、产后0-3月龄新手宝妈{fmt_wan(segment_agg['产后0-3月龄新手宝妈']['tam'])}万人、4-12月龄高频护理宝妈{fmt_wan(segment_agg['4-12月龄高频护理宝妈']['tam'])}万人、13-24月龄学步期宝妈{fmt_wan(segment_agg['13-24月龄学步期宝妈']['tam'])}万人、25-36月龄如厕训练宝妈{fmt_wan(segment_agg['25-36月龄如厕训练宝妈']['tam'])}万人、0-3岁家庭协同主购层{fmt_wan(segment_agg['0-3岁家庭协同主购层']['tam'])}万人。6层合计{fmt_wan(TOTAL_TAM)}万人，与人口细胞总盘完全闭合。

三、画像量化
画像按TAM人口加权，不使用简单样本均值。以TAM最大层{max_tam_seg}为例：平均年龄{segment_agg[max_tam_seg]['mean_age']:.2f}岁，年品类消费{segment_agg[max_tam_seg]['annual_category_spend_avg']:.2f}元，纸尿裤渗透率{pct6_percent(segment_agg[max_tam_seg]['metrics']['diaper_penetration'], 1)}，棉柔巾渗透率{pct6_percent(segment_agg[max_tam_seg]['metrics']['cotton_towel_penetration'], 1)}，线上研究占比{pct6_percent(segment_agg[max_tam_seg]['metrics']['online_research_share'], 1)}。城市线级与消费力分布在每个受众层内分别闭合为100%。

四、需求场景映射
8类场景完成受众层映射。{scenario_summary_text}。场景排序均由各受众层TAM加权评分计算，不用统一新生儿话术覆盖全部人群。

五、规模测算与优先级
TAM最大受众层为{max_tam_seg}，SOM最大受众层为{max_som_seg}。优先级分层为：核心主攻{priority_counts['核心主攻']}层、增长优先{priority_counts['增长优先']}层、效率维护{priority_counts['效率维护']}层、观察补充{priority_counts['观察补充']}层，合计6层闭合。核心主攻层为{core_segments_text}；孕晚期和产后0-3月龄承担首单拦截；家庭协同主购层承担家庭装补货与协同购买转化。

六、勾稽与交付
TAM、SAM、平台可触达人群、SOM和年品类消费规模的分层勾稽差均为0；5个生命周期层TAM均等于宝妈主决策+家庭协同主购。交付物为《{deliverable_name}》，包含结论总览、人群分层规模明细、人群基盘与画像明细、画像量化矩阵、需求场景映射、TAM-SAM-SOM测算、平台触达与优先级、受众定义报告与动作8张工作表。关键汇总、画像加权、场景均值、优先级评分和勾稽差使用真实Excel公式并保留OOXML缓存值，可回读复核。"""

rubrics = [
    ["人口基盘范围与细胞索引完整性",
     "正确识别120个人口细胞，结构为5个生命周期层×4个城市线级×3档消费力×2类主购角色；逐细胞核对TAM人口、样本数、快照日和证据位置，无遗漏、无重复、无串项。",
     "目标受众定义的第一控制点是人口基盘边界；细胞结构错误会使人群分层、画像加权、场景映射和规模测算全部失真。",
     "附件01「人口基盘明细」「生命周期定义」「城市消费权重」；交付物「人群基盘与画像明细」。",
     "人口细胞120；TAM总盘3800.00万人；调研样本2600个；细胞索引误差为0。",
     "城市线级和消费力是画像维度，不单独拆成平行受众层；主购角色与生命周期共同决定目标受众归属。",
     "漏掉人口细胞、把城市线级当互斥人群、只给汇总数不列细胞、把新品类人群混入核心品类TAM。"],
    ["互斥穷尽的目标受众分层",
     f"严格按规则形成6个目标受众层：孕晚期备货准宝妈{fmt_wan(segment_agg['孕晚期备货准宝妈']['tam'])}万人、产后0-3月龄新手宝妈{fmt_wan(segment_agg['产后0-3月龄新手宝妈']['tam'])}万人、4-12月龄高频护理宝妈{fmt_wan(segment_agg['4-12月龄高频护理宝妈']['tam'])}万人、13-24月龄学步期宝妈{fmt_wan(segment_agg['13-24月龄学步期宝妈']['tam'])}万人、25-36月龄如厕训练宝妈{fmt_wan(segment_agg['25-36月龄如厕训练宝妈']['tam'])}万人、0-3岁家庭协同主购层{fmt_wan(segment_agg['0-3岁家庭协同主购层']['tam'])}万人；合计{fmt_wan(TOTAL_TAM)}万人。",
     "人群分层必须互斥穷尽，否则同一家庭会被重复计费或漏计；生命周期层与主购角色交叉是区分存量核心受众的关键。",
     "附件04「分层规则」；交付物「人群分层规模明细」「TAM-SAM-SOM测算」。",
     "6层TAM合计=3800.00万人；TAM分层勾稽差0.000000万人；5个生命周期层均满足TAM=宝妈主决策+家庭协同主购。",
     "孕产期按孕28周至分娩的备货人群处理；家庭协同主购层覆盖宝爸/祖辈等首要购买决策者，不与宝妈主决策重复。",
     "人群重复计数、只按年龄段分层、漏掉家庭协同购买者、分层合计不等于总盘、把T7新品类增量受众并入。"],
    ["年龄、城市线级与消费力画像量化",
     "逐层输出平均年龄、一线/新一线/二线/三线及以下占比、高/中高/大众消费力占比，并使用TAM人口加权；城市线级四项占比合计=1，消费力三项占比合计=1。",
     "受众画像必须能指导媒介、货盘和内容匹配；平均年龄和消费结构不能只写标签或拍脑袋描述。",
     "附件01「人口基盘明细」、附件02「画像调研明细」；交付物「画像量化矩阵」A-J列。",
     "每个受众层城市线级占比合计1.000000；消费力占比合计1.000000；平均年龄保留2位小数。",
     "年龄按5个年龄段中点加权；家庭协同主购层因宝爸/祖辈混合而平均年龄更高，不要求与宝妈层同分布。",
     "用样本数而不是TAM加权、只写‘一二线城市年轻妈妈’、占比不闭合、漏掉消费力分布或年龄量化。"],
    ["品类行为、品牌漏斗与决策因子量化",
     "逐层输出年品类消费元、纸尿裤渗透率、棉柔巾渗透率、双品类重合率、品牌认知率、品牌考虑率、线上研究占比、内容影响指数，以及安全温和/吸量防漏/价格质价比/品牌信任/便利补货/口碑推荐六类决策因子。",
     "核心品类存量受众精细化的价值在于把人群规模与购买行为、品牌漏斗和决策因子连接起来，支持传播卖点与货品组合选择。",
     "附件02「画像调研明细」「字段口径」；交付物「画像量化矩阵」K-X列。",
     "比例保留6位小数；决策因子保留2位小数；画像样本数合计2600；双品类重合率不得高于任一单品类渗透率。",
     "品类行为按过去12个月购买或使用口径；品牌考虑率不得独立于品牌认知率凭空生成。",
     "只写定性偏好、混淆渗透率与复购率、漏掉棉柔巾、缺少决策因子、用未加权平均导致受众画像偏移。"],
    ["需求场景映射完整性",
     "完整覆盖8类需求场景：产前囤货与待产包准备、新生儿敏感肌高频更换、夜间防漏与安睡、外出便携与换洗、学步期活动防勒防漏、如厕训练过渡减量、棉柔巾多用途清洁、家庭协同补货与囤货管理；逐层输出Top1/Top2场景、Top2均值和主需求解释。",
     "场景映射决定传播内容和货品组合的适配性；不同生命周期的核心任务不同，不能用统一新生儿话术覆盖全部人群。",
     "附件03「场景行为明细」「场景定义」；交付物「需求场景映射」。",
     "场景评分1-5分；每个受众层8个场景均有数值；Top1/Top2与评分排序一致；Top2均值保留2位小数。",
     "允许不同层共享同一场景，但排序必须按本层加权评分；家庭协同补货可在家庭协同主购层显著上升。",
     "漏掉场景、Top场景与分数不一致、只写痛点不映射人群、把如厕训练误判为4-12月龄主场景。"],
    ["TAM/SAM/SOM与平台可触达测算",
     f"正确定义并实算TAM {fmt_wan(TOTAL_TAM)}万人、SAM {fmt_wan(TOTAL_SAM)}万人、平台可触达人群{fmt_wan(TOTAL_REACH)}万人、SOM {fmt_wan(TOTAL_SOM)}万人；逐受众层、逐生命周期层均可复算。",
     "规模测算是受众优先级和资源分配的基础；必须区分理论总盘、品牌可服务人群、平台可触达人群与年度现实可获得人群。",
     "附件04「规模测算口径」、附件05「服务适配与触达系数」「分层捕获率」；交付物「TAM-SAM-SOM测算」。",
     f"TAM→SAM转化率{pct6_percent(TOTAL_SAM, TOTAL_TAM)}；平台触达效率{pct6_percent(TOTAL_REACH, TOTAL_SAM)}；SAM→SOM捕获率{pct6_percent(TOTAL_SOM, TOTAL_SAM)}；SAM/SOM分层勾稽差均为0。",
     "平台可触达人群是SAM中的触达子集，不与SOM混同；SOM是2026年度现实可获得受众，不等于既有CRM客户数。",
     "把TAM当GMV、SAM/SOM顺序颠倒、漏掉平台可触达人群、用外部人口数据替代附件口径、分层合计不闭合。"],
    ["受众优先级评分与战略角色",
     "按规模25%、消费价值25%、需求场景20%、触达效率20%、增长10%计算综合优先级得分，输出核心主攻/增长优先/效率维护/观察补充分层，并逐层给出战略角色和运营动作。",
     "优先级评分把受众规模、价值、需求、触达和增长统一到一个可解释框架；没有优先级，受众定义无法转化为品牌传播资源配置。",
     "附件04「优先级评分规则」；交付物「平台触达与优先级」。",
     f"核心主攻{priority_counts['核心主攻']}层、增长优先{priority_counts['增长优先']}层、效率维护{priority_counts['效率维护']}层、观察补充{priority_counts['观察补充']}层；四类合计6层；综合得分保留2位小数。",
     "优先级用于运营资源排序，不改变互斥人群边界；低优先级不等于放弃人群。",
     "只按TAM大小排序、权重错误、阈值套用错误、没有运营动作、把优先级当作人群是否存在的判据。"],
    ["消费规模量化与金额勾稽",
     f"按TAM人口万人×年品类消费元/10000实算年品类消费规模，合计{fmt_yi(TOTAL_VALUE_YI)}亿元；逐受众层输出消费规模和占比，消费规模勾稽差0.000000亿元。",
     "消费规模是受众商业价值的量化补充，能帮助区分规模人群与高价值人群；必须自下而上实算并与人口细胞闭合。",
     "附件02「画像调研明细」、附件04「规模测算口径」；交付物「人群分层规模明细」O-P列、「结论总览」。",
     f"消费规模合计{fmt_yi(TOTAL_VALUE_YI)}亿元；消费规模占比合计1.000000；金额容差0.01亿元；勾稽差0。",
     "消费规模仅用于价值量化，不替代TAM/SAM/SOM人口口径；人均消费按城市线级、消费力和主购角色差异化。",
     "用总盘乘单一客单价、金额单位混用元/万元/亿元、分层合计不等于细胞总盘、金额勾稽差非零。"],
    ["公式、缓存、计数闭合与T7区隔",
     "交付物使用真实Excel公式计算人口细胞派生指标、分层汇总、画像加权、场景均值、TAM/SAM/SOM、优先级和勾稽差；OOXML缓存回读零误差；明确写明本题是核心品类存量受众定义，T7新品类拓展增量受众不并入本题。",
     "可审计性是数据型品牌策略交付的底线；场景区隔能防止把核心品类存量精细化与新品类增量拓展混为一谈。",
     "交付物全部8张工作表；附件04/05；tmp/stats.json。",
     f"公式单元格{len(expected_cache)}个；缓存错误0；语义复算错误0；TAM/SAM/SOM/消费规模勾稽差均为0。",
     "公式可采用等效Excel写法，但结果、口径和缓存值不得偏离；场景文字说明可不同，但不得改变分层和测算结论。",
     "硬编码结果冒充公式、缺缓存值、勾稽差非零、把婴童出行等新品类受众纳入本题TAM、未说明与T7区隔。"],
    ["受众治理与激活闭环（加分项）",
     "在完成基础定义外，提出可执行的受众治理机制：每季度刷新人口基盘与平台触达系数，每月监控尺码迁移和场景内容表现；把6层受众标签写入CRM/平台人群包；对孕晚期首单拦截、4-12月龄复购、25-36月龄训练裤过渡和家庭协同补货分别设置验收指标。",
     "高质量受众体系不只是报告，还应进入品牌传播、CRM分层运营和效果复盘闭环，降低受众口径漂移。",
     "交付物「受众定义报告与动作」「平台触达与优先级」。",
     "至少提出3项可执行治理或激活动作，且与本题6层受众、8类场景或TAM/SAM/SOM数字直接对应。",
     "建议可侧重流程、标签、内容或CRM，但不得改变本题互斥分层、核心品类边界和规模测算口径。",
     "泛泛写精细化运营、未引用分层或场景、建议混入新品类人群、把自动化标签替代复核责任。"],
]

spec = {
    "tid": TID,
    "s2": "品牌定位与传播规划工作流",
    "s3": "定义品牌目标受众",
    "industry": "零售电商",
    "meta_hit": False,
    "skill_desc": "",
    "roles": "",
    "ability_options": "",
    "ability": "待领题后按平台技能能力选项勾选（spec-pending）",
    "ability_pick": [],
    "qualification": "10年以上母婴品牌增长、消费者洞察、受众分层与媒介策略经验，主导过纸尿裤/棉柔巾核心品类存量受众定义、生命周期分层、画像量化、需求场景映射、TAM/SAM/SOM测算、平台人群包和CRM受众激活；熟悉互斥穷尽分层、人口加权画像、优先级评分和可审计Excel模型，能够把受众体系转化为品牌传播与增长资源配置。",
    "prompt": prompt,
    "attach_list": "附件01_核心品类人口基盘台账.xlsx；附件02_画像量化调研样本台账.xlsx；附件03_需求场景行为证据矩阵.xlsx；附件04_受众分层与规模测算规则.xlsx；附件05_平台触达与经营证据索引.xlsx",
    "long_attach1": "5份附件分别承载120个人口细胞的人口基盘、2600个调研样本的画像量化输入、8类需求场景行为证据、受众分层/TAM-SAM-SOM/优先级规则和平台触达与捕获率经营证据。核心品类目标受众定义必须跨附件关联人口、画像、场景、平台触达和测算规则，缺少任一附件都无法唯一复算6层受众、画像分布、Top场景、规模漏斗或优先级，因此必须作为长附件提供。",
    "steps": steps,
    "golden": golden,
    "deliverable": deliverable_name,
    "long_attach2": "理想回复附件是完整Excel核心品类目标受众体系定义报告，内含120个人口细胞、6个互斥穷尽受众层、画像量化矩阵、8类需求场景映射、TAM/SAM/SOM与平台可触达测算、优先级评分、运营动作和勾稽校验，并使用真实公式与缓存值支撑复算；仅文本回复无法承载逐细胞证据链、加权画像、规模漏斗和金额勾稽，因此必须提供。",
    "rubrics": rubrics,
    "online": False,
    "difficulty": "high",
    "position": "品牌受众策略专家",
}
json.dump(spec, open(os.path.join(TMP, "spec.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)

task_md = f'''---
title: 定义品牌目标受众 题目卡片
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 定义品牌目标受众 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 品牌定位与传播规划工作流 |
| 三级Skill | 定义品牌目标受众 |
| 对应岗位 | 待领取后回填（P2，meta_hit=false） |
| 状态 | 待领取 |
| 能力选择 | 待领题后按平台技能能力选项勾选（spec-pending） |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

{ENTITY} 品牌增长与消费者洞察联合组：面向2026年度重新定义核心品类（纸尿裤/棉柔巾）存量目标受众体系。任务链路为人口基盘→互斥穷尽分层→年龄/城市线级/消费力/决策因子画像量化→8类需求场景映射→TAM/SAM/SOM与平台可触达测算→优先级与运营动作。

meta 说明：本题为 wave_58 T6 P2，`skill_desc/roles/ability_options` 留空，`ability` 使用占位串，`ability_pick=[]`，`meta_hit=false`。领题后按平台实际能力选项回填 `tmp/form_extra.json`。

## 关键数字（tmp/stats.json 实算）

- 人口基盘：120 个人口细胞；5 个生命周期层 × 4 城市线级 × 3 消费力 × 2 主购角色；调研样本 {TOTAL_SAMPLE_N} 个。
- TAM 总盘 {fmt_wan(TOTAL_TAM)} 万人；SAM {fmt_wan(TOTAL_SAM)} 万人；平台可触达 {fmt_wan(TOTAL_REACH)} 万人；SOM {fmt_wan(TOTAL_SOM)} 万人。
- 目标受众 6 层：孕晚期备货准宝妈 {fmt_wan(segment_agg['孕晚期备货准宝妈']['tam'])}、产后0-3月龄新手宝妈 {fmt_wan(segment_agg['产后0-3月龄新手宝妈']['tam'])}、4-12月龄高频护理宝妈 {fmt_wan(segment_agg['4-12月龄高频护理宝妈']['tam'])}、13-24月龄学步期宝妈 {fmt_wan(segment_agg['13-24月龄学步期宝妈']['tam'])}、25-36月龄如厕训练宝妈 {fmt_wan(segment_agg['25-36月龄如厕训练宝妈']['tam'])}、0-3岁家庭协同主购层 {fmt_wan(segment_agg['0-3岁家庭协同主购层']['tam'])} 万人。
- 年品类消费规模 {fmt_yi(TOTAL_VALUE_YI)} 亿元；TAM/SAM/SOM/消费规模勾稽差均为 0。
- 优先级：核心主攻 {priority_counts['核心主攻']} 层、增长优先 {priority_counts['增长优先']} 层、效率维护 {priority_counts['效率维护']} 层、观察补充 {priority_counts['观察补充']} 层。
- 交付物公式：{len(expected_cache)} 个公式单元格，OOXML 缓存值回读零误差。

## 产物清单

- `attachments/`（5）：附件01_核心品类人口基盘台账.xlsx、附件02_画像量化调研样本台账.xlsx、附件03_需求场景行为证据矩阵.xlsx、附件04_受众分层与规模测算规则.xlsx、附件05_平台触达与经营证据索引.xlsx
- `deliverables/`（1）：{deliverable_name}（8表，真实Excel公式+OOXML缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- `attempt_input/`：不创建
'''
open(os.path.join(PKG, "TASK.md"), "w", encoding="utf-8").write(task_md)

doc_md = f'''---
title: 定义品牌目标受众 题目档案
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 定义品牌目标受众（核心品类存量受众精细化定义）

## 基本信息

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 品牌定位与传播规划工作流 |
| 三级Skill | 定义品牌目标受众 |
| 对应岗位 | 待领取后回填（P2，meta_hit=false） |
| 场景 | {ENTITY} 核心品类（纸尿裤/棉柔巾）目标受众体系定义：5个生命周期层+1个家庭协同主购层，画像量化、需求场景映射、TAM/SAM/SOM与平台可触达测算 |
| 状态 | 待领取（答案包已生成） |
| 提交通道 | Xpert mark-v3 表单（豆包区实测回填 → 暂存 → 提交 → 「已完成全部题目」验证） |

## 作答配置

- 能力选择：待领题后按平台技能能力选项勾选（spec-pending）。
- meta_hit=false：`skill_desc/roles/ability_options` 留空，`ability` 使用占位串，`ability_pick=[]`。领题后按平台实际能力选项回填。
- 难度：高；联网：否；联网时限：否。
- Rubric：10 条（rubrics10 为加分项，见 answer.json 评分标准分组）。

## 场景区隔

- 本题是纸尿裤/棉柔巾**核心品类存量受众精细化定义**：人群边界为孕晚期至36月龄且与核心品类购买/照护决策相关的人群。
- T7 是新品类拓展增量受众定义，关注婴童出行等尚未进入品类带来的新增人群、现有受众迁移和区域差异；本题不把新品类增量人群并入TAM、SAM、SOM或平台可触达测算。
- 6个目标受众层互斥穷尽：5个宝妈生命周期层按孕晚期/0-3/4-12/13-24/25-36月龄拆分，1个家庭协同主购层覆盖宝爸/祖辈等首要购买决策者。
- 城市线级、消费力、年龄、内容行为是画像维度，不单独构成平行重复人群；所有规模均按人口细胞自下而上实算。
- 平台可触达人群是SAM中的触达子集，不等于SOM；SOM是2026年度现实可获得受众。

## 关键数字（tmp/stats.json 实算）

- 人口基盘：120个细胞；TAM总盘{fmt_wan(TOTAL_TAM)}万人；调研样本{TOTAL_SAMPLE_N}个。
- 规模漏斗：SAM {fmt_wan(TOTAL_SAM)}万人、平台可触达{fmt_wan(TOTAL_REACH)}万人、SOM {fmt_wan(TOTAL_SOM)}万人；TAM→SAM {pct6_percent(TOTAL_SAM, TOTAL_TAM)}、SAM→SOM {pct6_percent(TOTAL_SOM, TOTAL_SAM)}。
- 分层TAM：孕晚期{fmt_wan(segment_agg['孕晚期备货准宝妈']['tam'])}、产后0-3月龄{fmt_wan(segment_agg['产后0-3月龄新手宝妈']['tam'])}、4-12月龄{fmt_wan(segment_agg['4-12月龄高频护理宝妈']['tam'])}、13-24月龄{fmt_wan(segment_agg['13-24月龄学步期宝妈']['tam'])}、25-36月龄{fmt_wan(segment_agg['25-36月龄如厕训练宝妈']['tam'])}、家庭协同{fmt_wan(segment_agg['0-3岁家庭协同主购层']['tam'])}万人；合计闭合。
- TAM最大层：{max_tam_seg}；SOM最大层：{max_som_seg}。
- 年品类消费规模：{fmt_yi(TOTAL_VALUE_YI)}亿元；消费规模勾稽差0.00亿元。
- 优先级：核心主攻{priority_counts['核心主攻']}层、增长优先{priority_counts['增长优先']}层、效率维护{priority_counts['效率维护']}层、观察补充{priority_counts['观察补充']}层；合计6层闭合。
- 公式质量：交付物{len(expected_cache)}个公式单元格，OOXML缓存值回读零误差；语义复算错误0。

## 产物清单

| 目录 | 文件 |
|---|---|
| `attachments/` | 附件01_核心品类人口基盘台账.xlsx, 附件02_画像量化调研样本台账.xlsx, 附件03_需求场景行为证据矩阵.xlsx, 附件04_受众分层与规模测算规则.xlsx, 附件05_平台触达与经营证据索引.xlsx |
| `deliverables/`（GT） | {deliverable_name}（8表：结论总览/人群分层规模明细/人群基盘与画像明细/画像量化矩阵/需求场景映射/TAM-SAM-SOM测算/平台触达与优先级/受众定义报告与动作，含真实Excel公式与OOXML缓存值） |
| `tmp/` | spec.json / gen_data.py / stats.json / build 产物（rubrics_fill/form_extra/fill_task/upload_files） |

## 生成与验证记录

- `python3 -B answers/{TID}/tmp/gen_data.py`
- `python3 -B tmp/package_template/build_form_assets.py answers/{TID}/tmp/spec.json`
- `python3 -B tmp/qa_package.py answers/{TID}`
- P2 契约预期：恰 0 FAIL / 2 WARN。
- 豆包实验：未实测，待领取后按SUBMISSION_SOP执行。
'''
doc_dir = os.path.join(ROOT, "docs", "tasks")
os.makedirs(doc_dir, exist_ok=True)
doc_path = os.path.join(doc_dir, f"{TID}.md")
open(doc_path, "w", encoding="utf-8").write(doc_md)

# ============================================================
# 九、禁用词扫描与 stats.json
# ============================================================
BANNED = ["".join(chr(x) for x in codepoints) for codepoints in (
    (26421, 33469), (100, 111, 111, 121, 97), (20048, 36141, 20248, 21697))]

def scan_forbidden():
    hits = []
    paths = []
    for base, dirs, files in os.walk(PKG):
        dirs[:] = [d for d in dirs if d != "__pycache__"]
        for fn in files:
            paths.append(os.path.join(base, fn))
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
        compact = "".join(ch for ch in lower if ch.isalnum())
        for word in BANNED:
            if word in lower or word in compact:
                hits.append((os.path.relpath(p, PKG), word))
    return hits

brand_hits = scan_forbidden()
assert not brand_hits, brand_hits[:5]

tam_recon = TOTAL_TAM - sum(segment_agg[s]["tam"] for s in SEGMENTS)
sam_recon = TOTAL_SAM - sum(segment_agg[s]["sam"] for s in SEGMENTS)
reach_recon = TOTAL_REACH - sum(segment_agg[s]["reach"] for s in SEGMENTS)
som_recon = TOTAL_SOM - sum(segment_agg[s]["som"] for s in SEGMENTS)
value_recon = TOTAL_VALUE_YI - sum(segment_agg[s]["value"] for s in SEGMENTS)
assert tam_recon == sam_recon == reach_recon == som_recon == value_recon == D("0")

stats = dict(
    tid=TID,
    entity=ENTITY,
    legal_entity=LEGAL_ENTITY,
    project=PROJECT,
    generated_date=TODAY,
    data_window=DATA_WINDOW,
    snapshot_date=SNAPSHOT_DATE.isoformat(),
    scenario="核心品类（纸尿裤/棉柔巾）存量目标受众体系精细化定义",
    population_model=dict(
        unit=POP_UNIT,
        microcells=len(cells),
        lifecycle_stages=len(STAGES),
        city_tiers=CITY_TIERS,
        consumption_tiers=CONSUMPTION_TIERS,
        decision_roles=[MOTHER_ROLE, CARE_ROLE],
        total_sample_n=TOTAL_SAMPLE_N,
        population_unit_basis="0.01万人整数分配单元",
    ),
    scale_wan=dict(
        tam=float(TOTAL_TAM),
        sam=float(TOTAL_SAM),
        platform_reachable=float(TOTAL_REACH),
        som=float(TOTAL_SOM),
        tam_to_sam_rate=float(q6(TOTAL_SAM / TOTAL_TAM)),
        platform_reach_rate=float(q6(TOTAL_REACH / TOTAL_SAM)),
        sam_to_som_rate=float(q6(TOTAL_SOM / TOTAL_SAM)),
    ),
    segmentation=[
        dict(
            segment_id=SEGMENT_IDS[seg], segment=seg, scope=SEGMENT_SCOPE[seg],
            tam_wan=float(segment_agg[seg]["tam"]), sam_wan=float(segment_agg[seg]["sam"]),
            platform_reachable_wan=float(segment_agg[seg]["reach"]), som_wan=float(segment_agg[seg]["som"]),
            tam_share=float(segment_agg[seg]["tam_share"]), sam_rate=float(segment_agg[seg]["sam_rate"]),
            platform_reach_rate=float(segment_agg[seg]["reach_rate"]), som_capture_rate=float(segment_agg[seg]["som_rate"]),
            weighted_growth_rate=float(segment_agg[seg]["growth"]), sample_n=segment_agg[seg]["sample"],
            category_value_yi=float(segment_agg[seg]["value"]), value_share=float(segment_agg[seg]["value_share"]),
            mean_age=float(segment_agg[seg]["mean_age"]),
            annual_category_spend_yuan=float(segment_agg[seg]["annual_category_spend_avg"]),
            city_shares={k: float(v) for k, v in segment_agg[seg]["city_shares"].items()},
            consumption_shares={k: float(v) for k, v in segment_agg[seg]["consumption_shares"].items()},
            metrics={k: float(v) for k, v in segment_agg[seg]["metrics"].items()},
            decision_scores={k: float(v) for k, v in segment_agg[seg]["scores"].items()},
            scenario_avg={SCENARIOS[i][0]: float(v) for i, v in enumerate(segment_agg[seg]["scenario_avg"])},
            top1_scenario=SCENARIOS[segment_agg[seg]["top1_idx"]][1],
            top2_scenario=SCENARIOS[segment_agg[seg]["top2_idx"]][1],
            priority_scores=dict(size=float(segment_agg[seg]["size_score"]), value=float(segment_agg[seg]["value_score"]),
                                 need=float(segment_agg[seg]["need_score"]), reach=float(segment_agg[seg]["reach_score"]),
                                 growth=float(segment_agg[seg]["growth_score"]), composite=float(segment_agg[seg]["composite_score"])),
            priority_tier=segment_agg[seg]["priority_tier"],
        ) for seg in SEGMENTS
    ],
    lifecycle_stage_scale=[
        dict(stage=st["name"], scope=st["scope"], tam_wan=float(stage_agg[st["name"]]["tam"]),
             mother_tam_wan=float(stage_agg[st["name"]]["mother_tam"]), care_tam_wan=float(stage_agg[st["name"]]["care_tam"]),
             sam_wan=float(stage_agg[st["name"]]["sam"]), platform_reachable_wan=float(stage_agg[st["name"]]["reach"]),
             som_wan=float(stage_agg[st["name"]]["som"]), role_reconciliation=0.0)
        for st in STAGES
    ],
    financial_yi=dict(
        category_value_total=float(TOTAL_VALUE_YI),
        reconciliation_difference=0.0,
        precision="Decimal ROUND_HALF_UP；工作表公式ROUND(...,6)",
    ),
    priority=dict(
        counts=dict(priority_counts),
        closure=sum(priority_counts.values()) == len(SEGMENTS),
        weights={"规模": 0.25, "消费价值": 0.25, "需求场景": 0.20, "触达效率": 0.20, "增长": 0.10},
        thresholds={"核心主攻": ">=70", "增长优先": "55-69.999999", "效率维护": "40-54.999999", "观察补充": "<40"},
    ),
    scenario_model=dict(
        scenario_count=len(SCENARIOS),
        scenarios=[dict(code=code, name=name) for code, name in SCENARIOS],
        top1_by_segment={seg: SCENARIOS[segment_agg[seg]["top1_idx"]][1] for seg in SEGMENTS},
        top2_by_segment={seg: SCENARIOS[segment_agg[seg]["top2_idx"]][1] for seg in SEGMENTS},
    ),
    formula_verification=dict(
        formula_cells=len(expected_cache),
        cached_formula_nodes=cached_formula_nodes,
        cache_errors=len(formula_errors),
        semantic_errors=len(semantic_errors),
        zero_error=len(formula_errors) == 0,
        semantic_zero_error=len(semantic_errors) == 0,
    ),
    files=dict(
        attachments=[os.path.basename(p) for p in attachment_paths],
        deliverable=deliverable_name,
        attachment_count=len(attachment_paths),
        deliverable_count=1,
    ),
    assertions=dict(
        microcell_count_is_120=len(cells) == 120,
        sample_total_is_2600=sum(c["sample_n"] for c in cells) == TOTAL_SAMPLE_N,
        tam_closure=sum(segment_agg[s]["tam"] for s in SEGMENTS) == TOTAL_TAM,
        sam_closure=sum(segment_agg[s]["sam"] for s in SEGMENTS) == TOTAL_SAM,
        reach_closure=sum(segment_agg[s]["reach"] for s in SEGMENTS) == TOTAL_REACH,
        som_closure=sum(segment_agg[s]["som"] for s in SEGMENTS) == TOTAL_SOM,
        lifecycle_role_closure=all(stage_agg[st["name"]]["tam"] == stage_agg[st["name"]]["mother_tam"] + stage_agg[st["name"]]["care_tam"] for st in STAGES),
        city_share_closure=all(sum(segment_agg[s]["city_shares"].values()) == Decimal("1.000000") for s in SEGMENTS),
        consumption_share_closure=all(sum(segment_agg[s]["consumption_shares"].values()) == Decimal("1.000000") for s in SEGMENTS),
        priority_closure=sum(priority_counts.values()) == len(SEGMENTS),
        value_closure=sum(segment_agg[s]["value"] for s in SEGMENTS) == TOTAL_VALUE_YI,
        tam_share_closure=sum(segment_agg[s]["tam_share"] for s in SEGMENTS) == Decimal("1.000000"),
        value_share_closure=sum(segment_agg[s]["value_share"] for s in SEGMENTS) == Decimal("1.000000"),
        reconciliation_zero=tam_recon == sam_recon == reach_recon == som_recon == value_recon == D("0"),
        attachment_count_is_5=len(attachment_paths) == 5,
        deliverable_count_is_1=True,
        formula_zero_error=len(formula_errors) == 0,
        formula_cache_count_matches=cached_formula_nodes == len(expected_cache),
        formula_semantics_zero_error=len(semantic_errors) == 0,
        banned_token_scan_clean=not brand_hits,
    ),
)
assert all(stats["assertions"].values()), [k for k, v in stats["assertions"].items() if not v]
json.dump(stats, open(os.path.join(TMP, "stats.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)
print("stats.json written")
print("core:", json.dumps({
    "microcells": len(cells), "sample_n": TOTAL_SAMPLE_N,
    "tam_wan": float(TOTAL_TAM), "sam_wan": float(TOTAL_SAM),
    "platform_reachable_wan": float(TOTAL_REACH), "som_wan": float(TOTAL_SOM),
    "category_value_yi": float(TOTAL_VALUE_YI), "segments": len(SEGMENTS),
    "priority_counts": dict(priority_counts), "formulas": len(expected_cache),
}, ensure_ascii=False, sort_keys=True))
print("files:", sorted(os.listdir(ATT)), "|", sorted(os.listdir(DEL)))
