#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037494033436452 达人筛选与合作工作流 > 分析达人受众匹配度（P2，meta_hit=false）
场景：棉朵BloomBaby 2026 年货节达人受众匹配度分析——对 20 个候选达人按粉丝画像与
      品牌私域目标人群做 8 细分人群×6 维指标匹配，输出达人×细分人群匹配矩阵、
      加权匹配分、合作优先级与投放人群包预算分配建议。
产出：attachments/ 5 份 xlsx + deliverables/ 1 份含真实 Excel 公式与 OOXML 缓存值的 xlsx + tmp/stats.json
"""
import json
import os
import random
import sys
import zipfile
import xml.etree.ElementTree as ET
from collections import defaultdict
from datetime import date, datetime
from decimal import Decimal, ROUND_HALF_UP, ROUND_DOWN

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))
from xlsx_common import autowidth, wrap_all  # noqa: E402

TID = "7709037494033436452"
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
TMP = HERE
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ENTITY = "棉朵BloomBaby"
LEGAL_ENTITY = "棉朵（上海）母婴科技有限公司"
DATA_SNAPSHOT = date(2026, 1, 6)          # 粉丝画像数据快照日
FESTIVAL_START = date(2026, 1, 20)       # 年货节投放期起
FESTIVAL_END = date(2026, 2, 12)         # 年货节投放期止
BUDGET_WAN = Decimal("800.00")           # 年货节达人合作预算池（万元）

# 指标权重与判定阈值（附件05口径，全部实算引用）
# 人群重合度为第一性指标（cov 为唯一达人×细分人群联合分布），权重最高
W_CROWD = Decimal("0.40")     # 人群重合度
W_AGE = Decimal("0.12")       # 核心年龄段覆盖率（归一化）
W_CITY = Decimal("0.12")      # 城市匹配度
W_CONS = Decimal("0.12")      # 消费力匹配度
W_INTEREST = Decimal("0.12")  # 内容兴趣匹配度
W_COMP = Decimal("0.12")      # 竞品受众独占度（1-重叠率）
assert W_CROWD + W_AGE + W_CITY + W_CONS + W_INTEREST + W_COMP == Decimal("1")
THR_S, THR_A, THR_B = Decimal("0.89"), Decimal("0.82"), Decimal("0.75")
PACK_MIN_SCORE = Decimal("0.60")   # 人群包候选加权分下限
PACK_MIN_COV = Decimal("0.08")     # 人群包候选该人群覆盖度下限（恰压线判例）
PACK_TOPN = 2                      # 每细分人群入选达人上限
FANS_TIER_MID = Decimal("100")     # 腰部达人粉丝量下限（万，恰=100万判腰部）
FANS_TIER_HIGH = Decimal("300")    # 头部达人粉丝量下限（万）

# ============================================================
# 一、样式、公式缓存与通用写表工具（结构同既有答案包）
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
PCT2_FMT = "0.00%"
PCT6_FMT = "0.000000%"
RATIO6_FMT = "0.000000"
SCORE4_FMT = "0.0000"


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


def min6(a, b):
    return q6(min(D(a), D(b)))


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
# 二、品牌私域目标人群画像（输入事实）
# ============================================================
AGE_BANDS = ["18-24岁", "25-29岁", "30-34岁", "35-39岁", "40岁及以上"]
CORE_AGES = ["25-29岁", "30-34岁", "35-39岁"]
CITY_TIERS = ["一线城市", "新一线城市", "二线城市", "三线及以下城市"]
STAGES = ["孕期", "0-6月婴儿", "7-12月婴儿", "1-3岁幼儿", "非目标人群"]
TARGET_STAGES = STAGES[:4]
CONS_TIERS = ["L1入门级", "L2基础级", "L3主力级", "L4品质级", "L5高端级"]
TAGS5 = ["母婴好物", "家居收纳", "早教启蒙", "穿搭时尚", "美食营养"]
TAG_OTHER = "其他兴趣"
COMPS = [
    ("CP-A", "竞品A·国际母婴大牌", Decimal("0.45")),
    ("CP-B", "竞品B·国内母婴连锁", Decimal("0.33")),
    ("CP-C", "竞品C·内容电商自有品牌", Decimal("0.22")),
]
assert sum(c[2] for c in COMPS) == Decimal("1")
COMP_CODES = [c[0] for c in COMPS]
COMP_W = {c[0]: c[2] for c in COMPS}

# 8 个细分人群：育儿阶段 × 年龄段（互斥），code, 名称, 阶段, 年龄段(单档)
SEGMENTS = [
    ("S1", "孕期准妈妈·25-29岁", "孕期", "25-29岁"),
    ("S2", "孕期准妈妈·30-34岁", "孕期", "30-34岁"),
    ("S3", "0-6月新生儿家庭·25-29岁", "0-6月婴儿", "25-29岁"),
    ("S4", "0-6月新生儿家庭·30-34岁", "0-6月婴儿", "30-34岁"),
    ("S5", "7-12月婴儿家庭·30-34岁", "7-12月婴儿", "30-34岁"),
    ("S6", "7-12月婴儿家庭·35-39岁", "7-12月婴儿", "35-39岁"),
    ("S7", "1-3岁幼儿家庭·30-34岁", "1-3岁幼儿", "30-34岁"),
    ("S8", "1-3岁幼儿家庭·35-39岁", "1-3岁幼儿", "35-39岁"),
]
SEG_BY_CODE = {s[0]: s for s in SEGMENTS}
SEG_CODES = [s[0] for s in SEGMENTS]
SEG_STAGE = {s[0]: s[2] for s in SEGMENTS}
SEG_AGE = {s[0]: s[3] for s in SEGMENTS}

# 品牌私域用户量（人），合计 1,286,400
SEG_USERS = {
    "S1": 148600, "S2": 172400, "S3": 136800, "S4": 189200,
    "S5": 158900, "S6": 96300, "S7": 174500, "S8": 209700,
}
PRIV_TOTAL = sum(SEG_USERS.values())
assert PRIV_TOTAL == 1286400
SEG_SHARE = {c: q6(D(SEG_USERS[c]) / D(PRIV_TOTAL)) for c in SEG_CODES}
assert abs(sum(SEG_SHARE.values()) - Decimal("1")) < Decimal("0.00001"), sum(SEG_SHARE.values())

# 品牌受众结构基准（占比，小数）
BRAND_AGE = {"18-24岁": Decimal("0.07"), "25-29岁": Decimal("0.25"), "30-34岁": Decimal("0.39"),
             "35-39岁": Decimal("0.19"), "40岁及以上": Decimal("0.10")}
BRAND_CITY = {"一线城市": Decimal("0.30"), "新一线城市": Decimal("0.35"),
              "二线城市": Decimal("0.25"), "三线及以下城市": Decimal("0.10")}
BRAND_CONS = {"L1入门级": Decimal("0.06"), "L2基础级": Decimal("0.20"), "L3主力级": Decimal("0.38"),
              "L4品质级": Decimal("0.26"), "L5高端级": Decimal("0.10")}
BRAND_TAG = {"母婴好物": Decimal("0.32"), "家居收纳": Decimal("0.18"), "早教启蒙": Decimal("0.22"),
             "穿搭时尚": Decimal("0.14"), "美食营养": Decimal("0.14")}
assert abs(sum(BRAND_AGE.values()) - 1) < Decimal("0.000001")
assert abs(sum(BRAND_CITY.values()) - 1) < Decimal("0.000001")
assert abs(sum(BRAND_CONS.values()) - 1) < Decimal("0.000001")
assert abs(sum(BRAND_TAG.values()) - 1) < Decimal("0.000001")
BRAND_CORE_AGE = sum(BRAND_AGE[a] for a in CORE_AGES)   # 0.83
assert BRAND_CORE_AGE == Decimal("0.83")
BRAND_T12 = BRAND_CITY["一线城市"] + BRAND_CITY["新一线城市"]   # 0.65
assert BRAND_T12 == Decimal("0.65")
BRAND_MAT = BRAND_TAG["母婴好物"]                        # 0.32
assert BRAND_MAT == Decimal("0.32")

# ============================================================
# 三、候选达人基础档案（20 人，输入事实）
# ============================================================
# id, 昵称, 平台, 类型(A母婴垂类/B泛母婴/C生活方式/D非母婴)
KOLS = [
    ("KOL-01", "安安麻麻说", "抖音", "A"),   # 加权匹配分恰=0.8200（A级压线判例）
    ("KOL-02", "糖糖育儿笔记", "小红书", "A"),
    ("KOL-03", "米娅妈咪", "小红书", "A"),
    ("KOL-04", "乐乐爸学苑", "抖音", "B"),
    ("KOL-05", "果果辅食记", "小红书", "A"),
    ("KOL-06", "悠悠孕记", "小红书", "A"),
    ("KOL-07", "桃桃早教家", "抖音", "B"),   # 加权匹配分恰=0.7500（B级压线判例）
    ("KOL-08", "贝贝成长簿", "快手", "C"),
    ("KOL-09", "奶思妈妈", "小红书", "A"),
    ("KOL-10", "优优孕产研究所", "小红书", "A"),
    ("KOL-11", "糯米育儿日记", "抖音", "B"),
    ("KOL-12", "青柠麻麻", "小红书", "B"),
    ("KOL-13", "栗子亲子时光", "视频号", "C"),
    ("KOL-14", "南瓜爸爸说", "抖音", "B"),
    ("KOL-15", "星球宝宝屋", "快手", "C"),
    ("KOL-16", "木木辅食厨房", "小红书", "B"),   # 粉丝量恰=100.0万（腰部下限判例）
    ("KOL-17", "柚子妈咪", "快手", "C"),         # 母婴搜索行为数据缺失判例
    ("KOL-18", "蒲公英亲子", "视频号", "B"),     # 加权匹配分恰=0.8900（S级压线判例）
    ("KOL-19", "橙子树下", "抖音", "B"),
    ("KOL-20", "阿布育儿笔记", "小红书", "C"),
]
KOL_BY_ID = {k[0]: k for k in KOLS}
N_KOL = len(KOLS)
assert N_KOL == 20

# 类型参数：目标人群渗透率区间、年龄/城市/消费力偏向
TYPE_PARAMS = {
    "A": dict(cov=(Decimal("0.30"), Decimal("0.42")), age_core=(0.62, 0.78),
              city_t12=(0.55, 0.72), cons_mid=(0.55, 0.75), tag_maternal=(0.45, 0.65),
              interact=(3.5, 8.5), maternal=(55, 92)),
    "B": dict(cov=(Decimal("0.20"), Decimal("0.32")), age_core=(0.55, 0.72),
              city_t12=(0.48, 0.68), cons_mid=(0.45, 0.68), tag_maternal=(0.32, 0.52),
              interact=(2.5, 7.0), maternal=(35, 75)),
    "C": dict(cov=(Decimal("0.10"), Decimal("0.20")), age_core=(0.42, 0.62),
              city_t12=(0.40, 0.60), cons_mid=(0.35, 0.58), tag_maternal=(0.18, 0.38),
              interact=(1.8, 6.0), maternal=(15, 50)),
    "D": dict(cov=(Decimal("0.03"), Decimal("0.10")), age_core=(0.30, 0.50),
              city_t12=(0.30, 0.52), cons_mid=(0.28, 0.50), tag_maternal=(0.05, 0.22),
              interact=(1.2, 5.0), maternal=(5, 30)),
}
TYP_NAME = {"A": "母婴垂类", "B": "泛母婴", "C": "生活方式", "D": "非母婴"}

# ============================================================
# 四、达人粉丝画像生成（边际分布，6dp，行和=1）
# ============================================================
def _finish_dist(vals):
    """vals 为 Decimal 权重（未归一），归一化到和=1，6dp。"""
    tot = sum(vals.values())
    q = {k: (v / tot).quantize(Decimal("0.000001"), rounding=ROUND_HALF_UP)
         for k, v in vals.items()}
    resid = Decimal("1") - sum(q.values())
    if resid != 0:
        kmax = max(q, key=lambda k: vals[k] / tot - q[k] if resid > 0 else q[k] - vals[k] / tot)
        q[kmax] += resid
    assert sum(q.values()) == Decimal("1")
    return q


def gen_age_dist(rng, tp):
    lo, hi = tp["age_core"]
    core = rng.uniform(lo, hi)                       # 25-39岁合计占比
    rest = 1.0 - core
    w = [rng.uniform(0.35, 0.55), rng.uniform(0.25, 0.45), rng.uniform(0.08, 0.22)]
    sw = sum(w)
    young, mid_old, old = [x / sw * rest for x in w]
    cw = [rng.uniform(0.85, 1.15), rng.uniform(1.15, 1.45), rng.uniform(0.75, 1.05)]
    sc = sum(cw)
    c1, c2, c3 = [x / sc * core for x in cw]
    vals = {"18-24岁": D(young), "25-29岁": D(c1), "30-34岁": D(c2),
            "35-39岁": D(c3), "40岁及以上": D(old)}
    return _finish_dist(vals)


def gen_kol(kid, seed):
    """生成单个达人的全部输入画像。返回 dict。"""
    rng = random.Random(seed)
    kid_code, nick, plat, typ = kid
    tp = TYPE_PARAMS[typ]
    # 粉丝量（万）：对数均匀 30~900；KOL-16 恰=100.0
    if kid_code == "KOL-16":
        fans = Decimal("100.0")
    else:
        fans = q2(D(30 * (900 / 30) ** rng.random()))
    # 性别：女粉占比
    female = q6(D(rng.uniform(0.52 if typ in "AB" else 0.40,
                              0.93 if typ in "AB" else 0.75)))
    # 年龄分布
    age = gen_age_dist(rng, tp)
    # 城市分布：一线/新一线合计 t12
    t12lo, t12hi = tp["city_t12"]
    t12 = rng.uniform(t12lo, t12hi)
    r1 = rng.uniform(0.38, 0.55)
    one = t12 * r1
    new1 = t12 - one
    rest = 1 - t12
    r3 = rng.uniform(0.55, 0.72)
    city = _finish_dist({
        "一线城市": D(one), "新一线城市": D(new1),
        "二线城市": D(rest * r3), "三线及以下城市": D(rest * (1 - r3))})
    # 育儿阶段分布：目标四阶段合计 target_stage
    if typ in "AB":
        tgt_lo, tgt_hi = 0.34, 0.58
    elif typ == "C":
        tgt_lo, tgt_hi = 0.16, 0.34
    else:
        tgt_lo, tgt_hi = 0.05, 0.18
    tgt = rng.uniform(tgt_lo, tgt_hi)
    sw = [rng.uniform(0.7, 1.2), rng.uniform(1.0, 1.5), rng.uniform(0.8, 1.3),
          rng.uniform(0.9, 1.4)]
    ssum = sum(sw)
    stg = _finish_dist({
        "孕期": D(tgt * sw[0] / ssum), "0-6月婴儿": D(tgt * sw[1] / ssum),
        "7-12月婴儿": D(tgt * sw[2] / ssum), "1-3岁幼儿": D(tgt * sw[3] / ssum),
        "非目标人群": D(1 - tgt)})
    # 消费力分布：中间档偏高
    cons = _finish_dist({
        "L1入门级": D(rng.uniform(0.04, 0.14)), "L2基础级": D(rng.uniform(0.16, 0.30)),
        "L3主力级": D(rng.uniform(0.28, 0.44)), "L4品质级": D(rng.uniform(0.12, 0.28)),
        "L5高端级": D(rng.uniform(0.02, 0.12))})
    # 兴趣标签权重：母婴好物为加权匹配分调优旋钮
    tm_lo, tm_hi = tp["tag_maternal"]
    w_maternal0 = rng.uniform(tm_lo, tm_hi)
    others = {t: rng.uniform(0.05, 0.22) for t in TAGS5[1:]}
    rest_w = sum(others.values())
    scale = (1 - w_maternal0) / rest_w if rest_w > 0 else 1
    tags = {"母婴好物": D(w_maternal0)}
    for t in TAGS5[1:]:
        tags[t] = D(others[t] * scale)
    s5 = sum(tags[t] for t in TAGS5)
    tags[TAG_OTHER] = D(1) - s5
    if tags[TAG_OTHER] < Decimal("0.05"):
        tags = {t: tags[t] * D("0.9") for t in TAGS5}
        tags[TAG_OTHER] = D(1) - sum(tags[t] for t in TAGS5)
    assert all(v >= 0 for v in tags.values())
    # 竞品受众重叠率（3家，各0~0.55）
    comp_ov = {c[0]: q6(D(rng.uniform(0.02, 0.55))) for c in COMPS}
    # 历史互动内容指标
    ilo, ihi = tp["interact"]
    interact_rate = q2(D(rng.uniform(ilo, ihi)))
    posts90 = rng.randint(4, 42)
    maternal_share = q6(D(rng.uniform(tp["maternal"][0] / 100, tp["maternal"][1] / 100)))
    ad_share = q6(D(rng.uniform(0.08, 0.42)))
    # 母婴搜索行为指数（0-100，2dp）；KOL-17 缺失
    if kid_code == "KOL-17":
        search = None
        search_missing = True
    else:
        search = q2(D(rng.uniform(18, 96)))
        search_missing = False
    return dict(
        id=kid_code, nick=nick, platform=plat, typ=typ, fans=fans,
        female=female, age=age, city=city, stage=stg, cons=cons,
        tags=tags, comp_ov=comp_ov,
        posts90=posts90, interact_rate=interact_rate,
        maternal_share=maternal_share, ad_share=ad_share,
        search=search, search_missing=search_missing,
    )


# 生成 20 个达人基础画像
KOL_DATA = [gen_kol(kid, 7709037 + i * 7919) for i, kid in enumerate(KOLS)]
assert len(KOL_DATA) == 20
assert D(KOL_DATA[15]["fans"]) == Decimal("100.0")   # KOL-16 粉丝量恰=100.0万
for k in KOL_DATA:
    for key in ("age", "city", "stage", "cons", "tags"):
        assert abs(sum(k[key].values()) - Decimal("1")) < Decimal("0.000001"), (k["id"], key)

# ============================================================
# 五、达人×细分人群覆盖度 cov 生成（联合分布，边际约束）
# ============================================================
EPS = Decimal("0.0000005")


def stage_margin(k, stage):
    return k["stage"][stage]


def age_margin(k, age_band):
    return k["age"][age_band]


def gen_cov(k, target, fixed=None, rng=None):
    """在 8 个细分人群上分配 cov[d][s]。
    约束：cov[s] ≤ min(阶段边际, 年龄边际)；列边际 Σ_{s∈阶段x}cov ≤ P_stage[x]；
    列边际 Σ_{s:age=a}cov ≤ P_age[a]；Σcov≈target（容量不足取可达最大）。
    fixed: {seg_code: Decimal} 预置格。"""
    rng = rng or random.Random(7709 + int(k["id"].split("-")[1]) * 131)
    fixed = fixed or {}
    cov = {s: Decimal("0") for s in SEG_CODES}
    used_st = {x: Decimal("0") for x in TARGET_STAGES}
    used_ag = {a: Decimal("0") for a in CORE_AGES}
    for s, v in fixed.items():
        st, ag = SEG_STAGE[s], SEG_AGE[s]
        assert v <= stage_margin(k, st) + EPS
        assert v <= age_margin(k, ag) + EPS
        cov[s] = v
        used_st[st] += v
        used_ag[ag] += v
    rem = target - sum(fixed.values())
    assert rem >= -EPS
    cap = {}
    for s in SEG_CODES:
        st, ag = SEG_STAGE[s], SEG_AGE[s]
        cap[s] = min(stage_margin(k, st), age_margin(k, ag))
    w = {s: D(rng.uniform(0.4, 1.6)) for s in SEG_CODES}
    for _ in range(600):
        if rem <= EPS:
            break
        wsum = Decimal("0")
        avail_map = {}
        for s in SEG_CODES:
            if s in fixed:
                continue          # 预置格不再随机加仓
            st, ag = SEG_STAGE[s], SEG_AGE[s]
            avail = min(cap[s] - cov[s],
                        stage_margin(k, st) - used_st[st] - EPS,
                        age_margin(k, ag) - used_ag[ag] - EPS)
            if avail > EPS:
                avail_map[s] = avail
                wsum += w[s]
        if wsum <= EPS or not avail_map:
            break
        progressed = False
        for s in SEG_CODES:
            if s not in avail_map:
                continue
            st, ag = SEG_STAGE[s], SEG_AGE[s]
            # 实时余量钳制：avail_map 是本轮快照，须按已分配量再扣一次
            live_avail = min(cap[s] - cov[s],
                             stage_margin(k, st) - used_st[st] - EPS,
                             age_margin(k, ag) - used_ag[ag] - EPS)
            give = min(avail_map[s], rem * w[s] / wsum, live_avail)
            if give <= EPS:
                continue
            cov[s] += give
            used_st[st] += give
            used_ag[ag] += give
            rem -= give
            progressed = True
        if not progressed:
            break
    return cov


def cov_asserts(k, cov):
    """cov 约束断言：逐格、列边际、行和上限。"""
    for s in SEG_CODES:
        st, ag = SEG_STAGE[s], SEG_AGE[s]
        assert cov[s] >= 0
        assert cov[s] <= stage_margin(k, st) + Decimal("0.000001")
        assert cov[s] <= age_margin(k, ag) + Decimal("0.000001")
    for st in TARGET_STAGES:
        tot = sum(cov[s] for s in SEG_CODES if SEG_STAGE[s] == st)
        assert tot <= stage_margin(k, st) + Decimal("0.000001"), (k["id"], st, tot)
    for ag in CORE_AGES:
        tot = sum(cov[s] for s in SEG_CODES if SEG_AGE[s] == ag)
        assert tot <= age_margin(k, ag) + Decimal("0.000001"), (k["id"], ag, tot)
    total = sum(cov.values())
    tgt_stage = sum(stage_margin(k, s) for s in TARGET_STAGES)
    tgt_age = sum(age_margin(k, a) for a in CORE_AGES)
    assert total <= min(tgt_stage, tgt_age) + Decimal("0.000001"), (k["id"], total)
    return total


# ---- 细分人群专家达人定向分配：保证 8 个人群各有 ≥1 名高覆盖达人 ----
# 每人群选 ≤2 名 A/B 类达人固定 cov≥0.081；同一达人最多2个细分人群，
# 且其各阶段/年龄段固定值之和不得超过对应边际的 92%。
SPECIAL_FIX = {}          # kid -> {seg: Decimal}
USED_ST = {}              # kid -> {stage: Decimal}
USED_AG = {}              # kid -> {age: Decimal}
for k in KOL_DATA:
    SPECIAL_FIX[k["id"]] = {}
    USED_ST[k["id"]] = {x: Decimal("0") for x in TARGET_STAGES}
    USED_AG[k["id"]] = {a: Decimal("0") for a in CORE_AGES}


def spec_room(kid, seg):
    """该达人在 seg 上可再固定的 cov 上限（受阶段/年龄余量约束）。"""
    k = next(x for x in KOL_DATA if x["id"] == kid)
    st, ag = SEG_STAGE[seg], SEG_AGE[seg]
    r_st = stage_margin(k, st) * D("0.92") - USED_ST[kid][st]
    r_ag = age_margin(k, ag) * D("0.92") - USED_AG[kid][ag]
    return min(r_st, r_ag)


for s in SEG_CODES:
    st, ag = SEG_STAGE[s], SEG_AGE[s]
    cands = []
    for k in KOL_DATA:
        if k["typ"] not in ("A", "B"):
            continue
        if len(SPECIAL_FIX[k["id"]]) >= 2:
            continue
        room = spec_room(k["id"], s)
        v = min(D("0.12"), (room * D("0.9")).quantize(Decimal("0.000001"),
                                                    rounding=ROUND_DOWN))
        if v >= D("0.081"):
            cands.append((room, k["id"], v))
    cands.sort(key=lambda x: (-x[0], x[1]))
    picked = 0
    for room, kid, v in cands:
        if picked >= 2:
            break
        SPECIAL_FIX[kid][s] = v
        USED_ST[kid][SEG_STAGE[s]] += v
        USED_AG[kid][SEG_AGE[s]] += v
        picked += 1
    assert picked >= 1, f"细分人群 {s} 无专家达人候选"
    if picked < 2:
        print(f"warn: seg {s} 仅 {picked} 名专家达人")
N_SPECIALISTS = sum(len(v) for v in SPECIAL_FIX.values())
print("specialist fixes:", N_SPECIALISTS)

# ---- 边界工程2：选一个（达人，人群）对把 cov 精确设为 0.08（人群包压线判例）----
# 优先落在专家达人最少的细分人群，使压线格进入人群包前2（判例更强）
_seg_load = {s: sum(1 for v in SPECIAL_FIX.values() if s in v) for s in SEG_CODES}
_seg_order = sorted(SEG_CODES, key=lambda s: (_seg_load[s], s))
COV_BOUNDARY = None
for kid in ["KOL-05", "KOL-02", "KOL-03", "KOL-06", "KOL-09", "KOL-04", "KOL-07"]:
    k = next(x for x in KOL_DATA if x["id"] == kid)
    for s in _seg_order:
        if s in SPECIAL_FIX[kid]:
            continue
        if D("0.08") > spec_room(kid, s):
            continue
        fixed_sum = sum(SPECIAL_FIX[kid].values()) + D("0.08")
        lo, hi = TYPE_PARAMS[k["typ"]]["cov"]
        if fixed_sum + D("0.02") > hi + D("0.05"):
            continue
        SPECIAL_FIX[kid][s] = D("0.08")
        USED_ST[kid][SEG_STAGE[s]] += D("0.08")
        USED_AG[kid][SEG_AGE[s]] += D("0.08")
        COV_BOUNDARY = (kid, s)
        break
    if COV_BOUNDARY:
        break
assert COV_BOUNDARY is not None, "未能工程 cov=0.08 压线格"
print("cov boundary:", COV_BOUNDARY)

# cov 量化为 6dp（向下取整，保证边际约束不被舍入破坏）
def finalize_cov(k, cov):
    cov6 = {s: cov[s].quantize(Decimal("0.000001"), rounding=ROUND_DOWN)
            for s in SEG_CODES}
    cov_asserts(k, cov6)
    total = sum(cov6.values())
    k["cov"] = cov6
    k["cov_total"] = total
    k["p"] = {s: (q6(cov6[s] / total) if total > 0 else Decimal("0"))
              for s in SEG_CODES}
    return total


# ---- 逐达人生成 cov（fixed=专家分配+压线格）----
for k in KOL_DATA:
    kid = k["id"]
    fixed = dict(SPECIAL_FIX[kid])
    k["special_fix"] = fixed
    lo, hi = TYPE_PARAMS[k["typ"]]["cov"]
    rng = random.Random(77090 + int(kid.split("-")[1]) * 37)
    target = D(rng.uniform(float(lo), float(hi)))
    fsum = sum(fixed.values())
    if target < fsum + D("0.02"):
        target = fsum + D("0.02")
    cov = gen_cov(k, target, fixed=fixed, rng=rng)
    finalize_cov(k, cov)

# ============================================================
# 六、六维匹配指标 r1-r6 与加权匹配分 W（全部实算）
#    r1 人群重合度 = 目标细分人群覆盖度合计 ÷ 该达人可达容量上限
#    r2 核心年龄段覆盖率 = min(1, 25-39岁合计 ÷ 品牌基准0.83)
#    r3 城市匹配度 = min(1, 一线+新一线占比 ÷ 品牌基准0.65)
#    r4 消费力匹配度 = Σ min(达人消费力分布, 品牌消费力基准)
#    r5 内容兴趣匹配度 = min(1, 「母婴好物」标签权重 ÷ 品牌基准0.32)
#    r6 竞品受众独占度 = 1 - Σ 竞品权重×重叠率
#    W = 0.40r1+0.12(r2+r3+r4+r5+r6)（4dp）
# ============================================================
def kol_capacity(k):
    st = sum(k["stage"][s] for s in TARGET_STAGES)
    ag = sum(k["age"][a] for a in CORE_AGES)
    return min6(st, ag)


def metric_r2(k):
    core = sum(k["age"][a] for a in CORE_AGES)
    return q6(min(D(1), core / BRAND_CORE_AGE))


def metric_r3(k):
    t12 = k["city"]["一线城市"] + k["city"]["新一线城市"]
    return q6(min(D(1), t12 / BRAND_T12))


def metric_r4(k):
    return q6(sum(min6(k["cons"][l], BRAND_CONS[l]) for l in CONS_TIERS))


def metric_r5(k):
    return q6(min(D(1), k["tags"]["母婴好物"] / BRAND_MAT))


def metric_r6(k):
    ov = sum(COMP_W[c] * k["comp_ov"][c] for c in COMP_CODES)
    return q6(D(1) - ov)


def kol_W(k):
    return q4(W_CROWD * k["r1"] + W_AGE * k["r2"] + W_CITY * k["r3"]
              + W_CONS * k["r4"] + W_INTEREST * k["r5"] + W_COMP * k["r6"])


def kol_tier(W):
    if W >= THR_S:
        return "S级"
    if W >= THR_A:
        return "A级"
    if W >= THR_B:
        return "B级"
    return "C级"


def compute_metrics(k):
    k["cap"] = kol_capacity(k)
    k["r1"] = q6(min(D(1), k["cov_total"] / k["cap"])) if k["cap"] > 0 else Decimal("0")
    k["r2"] = metric_r2(k)
    k["r3"] = metric_r3(k)
    k["r4"] = metric_r4(k)
    k["r5"] = metric_r5(k)
    k["r6"] = metric_r6(k)
    k["W"] = kol_W(k)
    k["tier"] = kol_tier(k["W"])


for k in KOL_DATA:
    compute_metrics(k)

print("W dist:", {t: sum(1 for k in KOL_DATA if k["tier"] == t) for t in ("S级", "A级", "B级", "C级")})
print("W range:", min(k["W"] for k in KOL_DATA), "~", max(k["W"] for k in KOL_DATA))
print("natural W sorted:", sorted((str(k["W"]), k["id"], k["typ"], str(k["cov_total"]))
                                 for k in KOL_DATA))

# ============================================================
# 七、W 压线工程：KOL-18=0.8900(S) / KOL-01=0.8200(A) / KOL-07=0.7500(B)
#    调优旋钮1：兴趣标签「母婴好物」权重 w（其余5标签按原比例缩放）
#    调优旋钮2（兜底）：重生成 cov 目标量以移动 r1
# ============================================================
def rebuild_tags(k, orig_tags, w):
    """母婴好物权重=w；其余5标签(4品牌+其他)按原比例缩放至和=1-w。"""
    rest = {t: orig_tags[t] for t in TAGS5[1:] + [TAG_OTHER]}
    tot_rest = sum(rest.values())
    vals = {"母婴好物": D(w)}
    for t, v in rest.items():
        vals[t] = (D(1) - D(w)) * v / tot_rest
    return _finish_dist(vals)


def r5_from_tags(tags):
    return q6(min(D(1), tags["母婴好物"] / BRAND_MAT))


def try_tune_tags(k, target_w4):
    """解析+网格搜索母婴好物权重 w 使 q4(W)=target_w4。
    r5=min(1,w/0.32)：w≤0.32 时 r5∝w（可解析），w>0.32 时 r5=1（饱和）。"""
    orig_tags = dict(k["tags"])
    const = (W_CROWD * k["r1"] + W_AGE * k["r2"] + W_CITY * k["r3"]
             + W_CONS * k["r4"] + W_COMP * k["r6"])
    # q4(const+0.15*r5)=target ⟺ const+0.15*r5 ∈ [target-5e-5, target+5e-5)
    r5_lo = (target_w4 - Decimal("0.00005") - const) / W_INTEREST
    r5_hi = (target_w4 + Decimal("0.00005") - const) / W_INTEREST
    w0 = orig_tags["母婴好物"]
    cand = set()
    # 可达 r5 区间 ∩ [0,1] → w 区间（r5<1 段 w=r5*0.32；r5=1 段 w≥0.32）
    eff_lo, eff_hi = max(r5_lo, Decimal("0")), min(r5_hi, D(1))
    if eff_lo <= eff_hi:
        w_a = eff_lo * BRAND_MAT
        w_b = min(eff_hi, D("0.999999")) * BRAND_MAT
        for i in range(401):
            cand.add(w_a + (w_b - w_a) * i / 400)
        if eff_hi >= 1:
            for w in (Decimal("0.33"), Decimal("0.4"), Decimal("0.55"),
                      Decimal("0.7"), Decimal("0.85"), Decimal("0.95")):
                cand.add(w)
    # 兜底粗网格
    for i in range(30, 961, 5):
        cand.add(Decimal(i) / 1000)
    best = None
    for w in sorted(cand):
        if w < 0 or w > 1:
            continue
        tags = rebuild_tags(k, orig_tags, w)
        r5 = r5_from_tags(tags)
        W4 = q4(const + W_INTEREST * r5)
        if W4 == target_w4:
            d = abs(w - w0)
            if best is None or d < best[0]:
                best = (d, w, tags)
    if best is None:
        k["tags"] = orig_tags
        return False
    _, w_best, tags_best = best
    k["tags"] = tags_best
    k["r5"] = metric_r5(k)
    k["W"] = kol_W(k)
    k["tier"] = kol_tier(k["W"])
    assert k["W"] == target_w4, (k["id"], k["W"], target_w4)
    return True


def regen_cov_scaled(k, scale_pct):
    """以缩放后的 cov 目标量重生成该达人 cov（确定性种子）。"""
    lo, hi = TYPE_PARAMS[k["typ"]]["cov"]
    seed = 77090 + int(k["id"].split("-")[1]) * 37 + scale_pct
    rng = random.Random(seed)
    base = D(rng.uniform(float(lo), float(hi)))
    target = base * D(scale_pct) / 100
    fixed = dict(k.get("special_fix") or {})
    fsum = sum(fixed.values())
    if target < fsum + D("0.02"):
        target = fsum + D("0.02")
    cov = gen_cov(k, target, fixed=fixed, rng=rng)
    finalize_cov(k, cov)
    compute_metrics(k)   # 注意：会用当前 tags 重算 r5/W，调用方随后重调 tags


W_TARGETS = {"KOL-18": Decimal("0.8900"), "KOL-01": Decimal("0.8200"),
             "KOL-07": Decimal("0.7500")}
for kid, wt in W_TARGETS.items():
    k = next(x for x in KOL_DATA if x["id"] == kid)
    done = False
    for scale in (100, 105, 95, 110, 90, 115, 85, 80, 120, 75, 70, 65, 60,
                  55, 50, 130, 45, 40):
        if scale != 100:
            regen_cov_scaled(k, scale)
        if try_tune_tags(k, wt):
            done = True
            break
    assert done, f"{kid} 无法将 W 调至 {wt}"
    print(kid, "W =", k["W"], "tier =", k["tier"], "maternal_tag =",
          k["tags"]["母婴好物"], "cov_total =", k["cov_total"])

# 恢复全部达人终态指标（KOL-18/19/20 已含调优结果）
for k in KOL_DATA:
    compute_metrics(k)
    # compute_metrics 会用当前 tags 重算 r5/W —— 对 18/19/20 tags 已是调优值，一致
for kid, wt in W_TARGETS.items():
    k = next(x for x in KOL_DATA if x["id"] == kid)
    assert k["W"] == wt, (kid, k["W"], wt)

# ============================================================
# 八、投放人群包筛选与预算分配
#    规则（附件05口径）：每细分人群取 W≥0.60 且 cov≥0.08 的达人，
#    按 cov 降序、W 降序、编码升序取前2名；预算800万按可投放人群
#    私域用户数占比分配到人群，再按入选达人 cov 占比分到人。
# ============================================================
PACK_ROWS = []          # (seg_code, kol_id) 成对
for s in SEG_CODES:
    cands = [k for k in KOL_DATA
             if k["W"] >= PACK_MIN_SCORE and k["cov"][s] >= PACK_MIN_COV]
    cands.sort(key=lambda k: (-k["cov"][s], -k["W"], k["id"]))
    for k in cands[:PACK_TOPN]:
        PACK_ROWS.append((s, k["id"]))
PACK_SEGS = [s for s in SEG_CODES if any(p[0] == s for p in PACK_ROWS)]
assert PACK_SEGS, "无可投放细分人群"

# 各细分人群预算：除最后一人群外按 ROUND(800×用户占比,2) 半入，
# 最后一人群取尾差，保证合计恰=800.00（与交付物公式同口径）
TOT_USERS_ELIG = sum(SEG_USERS[s] for s in PACK_SEGS)
PACK_ORDER = sorted(PACK_SEGS)   # S1..S8 字典序即 SEG_CODES 序
SEG_BUDGET = {}
for s in PACK_ORDER[:-1]:
    SEG_BUDGET[s] = q2(BUDGET_WAN * D(SEG_USERS[s]) / D(TOT_USERS_ELIG))
SEG_BUDGET[PACK_ORDER[-1]] = BUDGET_WAN - sum(SEG_BUDGET.values())
assert sum(SEG_BUDGET.values()) == BUDGET_WAN
assert all(v > 0 for v in SEG_BUDGET.values())

# 人群包成员预算：段内按 cov 占比分，最后一名取尾差
PACK_DETAIL = []   # dict(seg, kid, cov, share, budget)
for s in PACK_SEGS:
    members = [k for k in KOL_DATA if any(p == (s, k["id"]) for p in PACK_ROWS)]
    members.sort(key=lambda k: (-k["cov"][s], -k["W"], k["id"]))
    covs = [k["cov"][s] for k in members]
    tot_cov = sum(covs)
    Bs = SEG_BUDGET[s]
    acc = Decimal("0")
    for idx, k in enumerate(members):
        if idx == len(members) - 1:
            b = Bs - acc
        else:
            b = q2(Bs * covs[idx] / tot_cov)
            acc += b
        PACK_DETAIL.append(dict(seg=s, kid=k["id"], cov=k["cov"][s],
                                cov_share=q6(covs[idx] / tot_cov),
                                budget=b, W=k["W"], tier=k["tier"],
                                fans=k["fans"]))
assert sum(p["budget"] for p in PACK_DETAIL) == BUDGET_WAN
assert all(p["budget"] >= 0 for p in PACK_DETAIL)
N_PACK_PAIRS = len(PACK_DETAIL)
N_PACK_SEGS = len(PACK_SEGS)
print("pack segs:", PACK_SEGS, "| pairs:", N_PACK_PAIRS,
      "| budget total:", sum(p["budget"] for p in PACK_DETAIL))

# ============================================================
# 九、达人画像行构建（附件03 与交付物底表共用同一版式）
# ============================================================
PROF_HEADERS = (
    ["达人编码", "昵称", "平台", "达人类型", "粉丝量(万)", "女粉占比"]
    + AGE_BANDS + STAGES + CITY_TIERS + CONS_TIERS + TAGS5 + [TAG_OTHER]
    + [c[1] for c in COMPS] + ["近90天发文数", "历史互动率(%)", "母婴内容占比",
                              "广告内容占比", "母婴搜索行为指数", "数据备注"])
# 列号速查（1基）：E=5 F=6 G-K=7-11 L-P=12-16 Q-T=17-20 U-Y=21-25
# Z-AD=26-30 AE=31 AF-AH=32-34 AI=35 AJ=36 AK=37 AL=38 AM=39 AN=40


def profile_row_vals(k):
    note = "母婴搜索行为指数缺失" if k["search_missing"] else ""
    return ([k["id"], k["nick"], k["platform"], f"{k['typ']}·{TYP_NAME[k['typ']]}",
             k["fans"], k["female"]]
            + [k["age"][a] for a in AGE_BANDS]
            + [k["stage"][s] for s in STAGES]
            + [k["city"][c] for c in CITY_TIERS]
            + [k["cons"][l] for l in CONS_TIERS]
            + [k["tags"][t] for t in TAGS5]
            + [k["tags"][TAG_OTHER]]
            + [k["comp_ov"][c[0]] for c in COMPS]
            + [k["posts90"], k["interact_rate"], k["maternal_share"],
               k["ad_share"], k["search"] if k["search"] is not None else "",
               note])


PROF_PCT_COLS = set(range(6, 32)) | {32, 33, 34, 37, 38}   # F..AE + 竞品3 + AK/AL
PROF_NUM2 = {5, 36, 39}


def prof_fmts():
    fm = {}
    for c in PROF_PCT_COLS:
        fm[c] = PCT6_FMT
    fm[5] = NUM2_FMT      # E 粉丝量(万)
    fm[35] = INT_FMT      # AI 近90天发文数
    fm[36] = "0.00"       # AJ 历史互动率(%)
    fm[39] = "0.00"       # AM 母婴搜索行为指数
    return fm


# ============================================================
# 十、附件01 年货节达人受众匹配任务书与数据口径
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "达人候选清单"
rows = [[k["id"], k["nick"], k["platform"], f"{k['typ']}·{TYP_NAME[k['typ']]}",
         k["fans"]] for k in KOL_DATA]
write_table(ws, 1,
            ["达人编码", "昵称", "平台", "达人类型", "粉丝量(万)"], rows,
            fmts={5: NUM2_FMT}, widths=[10, 18, 8, 10, 12],
            title=f"{ENTITY} · 2026年货节达人受众匹配 · 候选达人清单（{N_KOL}人）",
            notes=["达人类型口径：A=母婴垂类，B=泛母婴，C=生活方式，D=非母婴；"
                   "粉丝画像数据快照日2026-01-06，单位为万粉。"])
ws2 = wb.create_sheet("任务与口径")
task_rows = [
    ["分析目标", "对20个候选达人的粉丝画像与品牌私域目标人群做受众匹配分析，"
     "输出达人×细分人群匹配矩阵、六维加权匹配分、合作优先级分层与投放人群包预算建议", "数据快照日", DATA_SNAPSHOT.isoformat()],
    ["年货节窗口", f"{FESTIVAL_START.isoformat()} 至 {FESTIVAL_END.isoformat()}",
     "达人合作预算池", f"{BUDGET_WAN} 万元"],
    ["细分人群", "8个人群=育儿阶段(孕期/0-6月/7-12月/1-3岁)×年龄段(25-29/30-34/35-39)，"
     "私域用户规模见附件02", "指标维度", "6维：人群重合度/年龄覆盖/城市/消费力/兴趣/竞品独占"],
    ["数据粒度", "粉丝性别、年龄段、城市等级、育儿阶段、兴趣标签、消费力为占比分布(小数6位)；"
     "历史互动与竞品重叠见附件04", "缺失数据", "KOL-17母婴搜索行为指数缺失，该指标不评分仅备注"],
    ["输入附件", "附件02品牌私域目标人群画像、附件03达人粉丝画像明细、"
     "附件04竞品受众与内容互动指标、附件05匹配指标口径与判定规范", "输出要求", "结构化Excel底稿：匹配矩阵+六维指标+分层+人群包预算"],
]
write_table(ws2, 1, ["项目", "内容", "项目", "内容"], task_rows,
            widths=[14, 78, 14, 40],
            title=f"{ENTITY} · 附件01 年货节达人受众匹配任务书与数据口径",
            notes=["口径：本附件只提供任务范围与数据口径；品牌人群画像见附件02，"
                   "达人画像明细见附件03，互动与竞品数据见附件04，指标与判定规范见附件05。"])
wb.save(os.path.join(ATT, "附件01_年货节达人受众匹配任务书与数据口径.xlsx"))
print("att01 done")

# ============================================================
# 十一、附件02 品牌私域目标人群画像
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "细分人群定义"
seg_rows = [[s[0], s[1], s[2], s[3], SEG_USERS[s[0]], SEG_SHARE[s[0]]] for s in SEGMENTS]
write_table(ws, 1, ["细分人群编码", "细分人群名称", "育儿阶段", "年龄段",
                    "品牌私域用户数(人)", "私域用户占比"], seg_rows,
            fmts={5: INT_FMT, 6: PCT6_FMT}, widths=[12, 30, 12, 12, 16, 14],
            title=f"{ENTITY} · 私域目标人群细分定义（8个细分人群）",
            notes=[f"私域用户合计 {PRIV_TOTAL:,} 人；8个人群互斥，"
                   "覆盖孕期/0-6月/7-12月/1-3岁四个育儿阶段与25-39岁三档年龄。"])
ws2 = wb.create_sheet("品牌受众结构基准")
bench_rows = []
for a in AGE_BANDS:
    bench_rows.append(["年龄段", a, BRAND_AGE[a]])
for c in CITY_TIERS:
    bench_rows.append(["城市等级", c, BRAND_CITY[c]])
for l in CONS_TIERS:
    bench_rows.append(["消费力等级", l, BRAND_CONS[l]])
for t in TAGS5:
    bench_rows.append(["兴趣标签", t, BRAND_TAG[t]])
bench_rows.append(["年龄段", "25-39岁核心段合计", BRAND_CORE_AGE])
bench_rows.append(["城市等级", "一线+新一线合计", BRAND_T12])
write_table(ws2, 1, ["维度", "分档", "品牌受众占比"], bench_rows,
            fmts={3: PCT6_FMT}, widths=[12, 22, 16],
            title=f"{ENTITY} · 品牌私域受众结构基准（占比为小数）",
            notes=["口径：品牌私域1,286,400名用户的结构基准；"
                   "核心年龄段=25-29/30-34/35-39岁合计0.83；"
                   "高线城市基准=一线+新一线合计0.65。"])
ws3 = wb.create_sheet("目标人群说明")
write_table(ws3, 1, ["项目", "说明"], [
    ["人群包用途", "年货节达人投放按8个细分人群分别匹配达人，"
     "预算按各人群私域用户规模占比分配"],
    ["细分逻辑", "育儿阶段决定购买场景（孕期备产/新生儿用品/辅食早教），"
     "年龄段决定决策人与消费能力画像，两维交叉形成互斥人群"],
    ["数据来源", "品牌私域用户标签统计，快照日2026-01-06；"
     "与达人侧粉丝画像同口径可比"],
    ["使用方式", "达人粉丝画像各维度占比与本基准做匹配计算，"
     "具体指标公式见附件05"],
], widths=[16, 90],
    title=f"{ENTITY} · 附件02 品牌私域目标人群画像说明",
    notes=["口径：本附件为品牌侧输入基准，不含任何达人匹配结果。"])
wb.save(os.path.join(ATT, "附件02_品牌私域目标人群画像.xlsx"))
print("att02 done")

# ============================================================
# 十二、附件03 候选达人粉丝画像明细
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "粉丝画像明细"
prof_rows = [profile_row_vals(k) for k in KOL_DATA]
write_table(ws, 1, PROF_HEADERS, prof_rows,
            fmts=prof_fmts(),
            widths=[10, 16, 8, 9, 11, 9] + [8] * 5 + [9] * 5 + [9] * 4
            + [9] * 5 + [9] * 6 + [10] * 3 + [9, 9, 9, 9, 11, 20],
            title=f"{ENTITY} · 候选达人粉丝画像明细（{N_KOL}人×{len(PROF_HEADERS)-6}项指标）",
            notes=["口径：占比类指标为小数（合计=1）；互动率/搜索指数为百分数/指数；"
                   "KOL-17母婴搜索行为指数缺失留空；数据快照日2026-01-06。"])
ws2 = wb.create_sheet("字段口径")
field_rows = [
    ["粉丝量(万)", "达人全平台粉丝量，单位万", "性别/年龄/城市/育儿阶段/消费力/兴趣",
     "粉丝画像各维度占比，小数6位，同行各维度合计=1"],
    ["历史互动率(%)", "近90天内容平均互动率=（点赞+评论+收藏+转发）÷曝光×100%",
     "竞品受众重叠率", "该达人粉丝中同时关注竞品的估算占比，3家竞品权重见附件05"],
    ["母婴内容占比", "近90天发布内容中母婴相关内容占比", "广告内容占比",
     "近90天标注广告/商单内容占比"],
    ["母婴搜索行为指数", "粉丝群体近30天母婴品类搜索行为热度指数（0-100）",
     "数据备注", "缺失或异常数据说明"],
]
write_table(ws2, 1, ["字段", "口径说明", "字段", "口径说明"], field_rows,
            widths=[18, 56, 18, 56],
            title=f"{ENTITY} · 附件03 粉丝画像字段口径",
            notes=["口径：本附件为达人侧输入数据，不含任何匹配计算结果。"])
wb.save(os.path.join(ATT, "附件03_候选达人粉丝画像明细.xlsx"))
print("att03 done")

# ============================================================
# 十三、附件04 竞品受众与内容互动指标
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "竞品受众重叠"
comp_rows = [[c[0], c[1], c[2]] for c in COMPS]
write_table(ws, 1, ["竞品编码", "竞品名称", "竞品权重"], comp_rows,
            fmts={3: PCT6_FMT}, widths=[10, 34, 10],
            title=f"{ENTITY} · 年货节主要竞品受众（3家）",
            notes=["口径：竞品权重用于加权受众重叠率计算，三家合计=1；"
                   "重叠率为该达人粉丝中同时关注竞品的估算占比。"])
ws2 = wb.create_sheet("达人竞品重叠明细")
ov_rows = [[k["id"], k["comp_ov"]["CP-A"], k["comp_ov"]["CP-B"],
            k["comp_ov"]["CP-C"]] for k in KOL_DATA]
write_table(ws2, 1, ["达人编码", "竞品A重叠率", "竞品B重叠率", "竞品C重叠率"],
            ov_rows, fmts={2: PCT6_FMT, 3: PCT6_FMT, 4: PCT6_FMT},
            widths=[10, 14, 14, 14],
            title=f"{ENTITY} · 候选达人×竞品受众重叠率（{N_KOL}人）",
            notes=["口径：重叠率为小数占比；数据来自平台受众画像交叉估算，快照日2026-01-06。"])
ws3 = wb.create_sheet("内容互动指标")
inter_rows = [[k["id"], k["posts90"], k["interact_rate"], k["maternal_share"],
               k["ad_share"], k["search"] if k["search"] is not None else "",
               "母婴搜索行为指数缺失" if k["search_missing"] else ""]
              for k in KOL_DATA]
write_table(ws3, 1, ["达人编码", "近90天发文数", "历史互动率(%)", "母婴内容占比",
                     "广告内容占比", "母婴搜索行为指数", "数据备注"], inter_rows,
            fmts={2: INT_FMT, 3: "0.00", 4: PCT6_FMT, 5: PCT6_FMT, 6: "0.00"},
            widths=[10, 14, 14, 12, 12, 16, 22],
            title=f"{ENTITY} · 候选达人内容互动与搜索行为指标（{N_KOL}人）",
            notes=["口径：互动率为百分数；母婴/广告内容占比为小数；"
                   "KOL-17母婴搜索行为指数缺失留空。"])
wb.save(os.path.join(ATT, "附件04_竞品受众与内容互动指标.xlsx"))
print("att04 done")

# ============================================================
# 十四、附件05 匹配指标口径与判定规范
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "六维指标口径"
metric_rows = [
    ["r1 人群重合度", "目标细分人群覆盖度合计 ÷ 该达人画像可达容量上限"
     "（min(目标育儿阶段边际和, 核心年龄段边际和)），封顶1", "0.40", "越高越好"],
    ["r2 核心年龄段覆盖率", "min(1, 25-39岁粉丝占比合计 ÷ 品牌基准0.83)", "0.12", "越高越好"],
    ["r3 城市匹配度", "min(1, 一线+新一线城市粉丝占比 ÷ 品牌基准0.65)", "0.12", "越高越好"],
    ["r4 消费力匹配度", "Σ min(达人消费力分布, 品牌消费力基准)（分布交集）", "0.12", "越高越好"],
    ["r5 内容兴趣匹配度", "min(1, 「母婴好物」兴趣标签权重 ÷ 品牌基准0.32)", "0.12", "越高越好"],
    ["r6 竞品受众独占度", "1 - Σ(竞品权重×受众重叠率)，竞品权重0.45/0.33/0.22", "0.12", "越高越好"],
]
write_table(ws, 1, ["指标", "计算口径", "权重", "方向"], metric_rows,
            fmts={3: "0.00"}, widths=[22, 72, 8, 10],
            title=f"{ENTITY} · 达人受众匹配六维指标口径",
            notes=["口径：加权匹配分W=Σ(权重×指标值)，保留4位小数；"
                   "各指标保留6位小数后参与加权；权重合计=1。"])
ws2 = wb.create_sheet("判定与人群包规范")
rule_rows = [
    ["合作优先级S级", "加权匹配分W≥0.89", "A级", "0.82≤W<0.89"],
    ["合作优先级B级", "0.75≤W<0.82", "合作优先级C级", "W<0.75"],
    ["人群包候选", "W≥0.60 且 该达人在该细分人群的覆盖度cov≥0.08（含恰压线）", "入选规则", "每细分人群按cov降序、W降序、编码升序取前2名"],
    ["预算分配", "总预算800万元按可投放细分人群私域用户数占比分配到人群，"
     "人群内按入选达人该人群cov占比分到人", "粉丝量分层", "粉丝量≥300万为头部，≥100万为腰部，<100万为尾部"],
    ["缺失数据", "KOL-17母婴搜索行为指数缺失：该指标不参与评分，仅在备注标注", "恰压线判例", "阈值判定均为闭区间，恰等于阈值归入较高档"],
]
write_table(ws2, 1, ["规则项", "规则内容", "规则项", "规则内容"], rule_rows,
            widths=[18, 66, 18, 40],
            title=f"{ENTITY} · 附件05 匹配判定与人群包规范",
            notes=["口径：本附件为判定规则输入，不含任何达人匹配结果；"
                   "分层阈值与人群包规则为本次年货节专项口径。"])
wb.save(os.path.join(ATT, "附件05_匹配指标口径与判定规范.xlsx"))
print("att05 done")

# ============================================================
# 十五、交付物：含真实 Excel 公式与 OOXML 缓存值的分析底稿
#    Sheet 地址约定（全部实算引用）：
#      口径参数与判定说明：权重 C4:C9；阈值/参数 B12:B20；
#        品牌基准 C26:C28(年龄)/C30:C31(城市)/C34:C38(消费力)/C39:C43(兴趣)；
#        核心年龄合计 C44；T12合计 C45；消费力横排 B47:F47；
#        细分人群用户 E52:E59、合计 E60、占比 F52:F59；
#        竞品权重 C65:C67。
#      达人粉丝画像底表 / 匹配矩阵 / 六维指标：数据行均为 4-23（KOL_DATA 序）。
#      匹配矩阵：B:I=cov(S1-S8) J=cov_total K=capacity L=r1。
#      投放人群包：A4:E11 段预算（D=预算,E=人数），A12:E12 合计；
#        A16:L31 成员明细（16行）。
# ============================================================
DELIV_NAME = "棉朵BloomBaby_年货节达人受众匹配度分析底稿.xlsx"
DELIV_PATH = os.path.join(DEL, DELIV_NAME)
KOL_ROW = {k["id"]: 4 + i for i, k in enumerate(KOL_DATA)}
KOL_IDX = {k["id"]: i for i, k in enumerate(KOL_DATA)}
KOL_BY_ID = {k["id"]: k for k in KOL_DATA}
SEG_COL = {s: get_column_letter(2 + i) for i, s in enumerate(SEG_CODES)}
PROF_SHEET = "达人粉丝画像底表"
MATRIX_SHEET = "达人×细分人群匹配矩阵"
METRIC_SHEET = "六维匹配指标与合作分层"
PACK_SHEET = "投放人群包与预算分配"
PARAM_SHEET = "口径参数与判定说明"

wb = openpyxl.Workbook()
wb.remove(wb.active)

# ---------- Sheet 口径参数与判定说明 ----------
ws = wb.create_sheet(PARAM_SHEET)
weight_rows = [
    ["r1", "人群重合度", W_CROWD,
     "Σcov(8个细分人群) ÷ min(目标育儿阶段边际和, 核心年龄段边际和)，封顶1"],
    ["r2", "核心年龄段覆盖率", W_AGE,
     "min(1, 25-39岁粉丝占比合计 ÷ 品牌基准0.83)"],
    ["r3", "城市匹配度", W_CITY,
     "min(1, 一线+新一线城市粉丝占比合计 ÷ 品牌基准0.65)"],
    ["r4", "消费力匹配度", W_CONS,
     "Σ min(达人消费力分布, 品牌消费力基准)（分布交集）"],
    ["r5", "内容兴趣匹配度", W_INTEREST,
     "min(1, 「母婴好物」兴趣标签占比 ÷ 品牌基准0.32)"],
    ["r6", "竞品受众独占度", W_COMP,
     "1 - Σ(竞品权重×受众重叠率)，竞品权重0.45/0.33/0.22"],
]
write_table(ws, 1, ["指标编码", "指标名称", "权重", "计算口径"], weight_rows,
            fmts={3: "0.00"}, widths=[10, 20, 8, 72],
            title=f"{ENTITY} · 六维匹配指标权重（合计=1）")
param_rows = [
    ["THR_S", THR_S, "加权匹配分W≥0.89 → S级（闭区间）"],
    ["THR_A", THR_A, "0.82≤W<0.89 → A级"],
    ["THR_B", THR_B, "0.75≤W<0.82 → B级；W<0.75 → C级"],
    ["PACK_MIN_SCORE", PACK_MIN_SCORE, "人群包候选：W下限"],
    ["PACK_MIN_COV", PACK_MIN_COV, "人群包候选：该细分人群cov下限（含恰压线）"],
    ["PACK_TOPN", PACK_TOPN, "每细分人群最多入选达人数"],
    ["FANS_TIER_MID", FANS_TIER_MID, "粉丝量≥100万为腰部，恰=100万按腰部"],
    ["FANS_TIER_HIGH", FANS_TIER_HIGH, "粉丝量≥300万为头部"],
    ["BUDGET_WAN", BUDGET_WAN, "年货节达人合作预算池（万元）"],
]
write_table(ws, 11, ["参数编码", "参数值", "口径说明"], param_rows,
            fmts={2: "0.00"}, widths=[16, 10, 60])
bench_rows = []
for a in AGE_BANDS:
    bench_rows.append(["年龄段", a, BRAND_AGE[a]])
for c in CITY_TIERS:
    bench_rows.append(["城市等级", c, BRAND_CITY[c]])
for l in CONS_TIERS:
    bench_rows.append(["消费力等级", l, BRAND_CONS[l]])
for t in TAGS5:
    bench_rows.append(["兴趣标签", t, BRAND_TAG[t]])
bench_rows += [
    ["年龄段", "25-29/30-34/35-39岁核心段合计", ("=SUM(C26:C28)", BRAND_CORE_AGE)],
    ["城市等级", "一线+新一线合计", ("=SUM(C30:C31)", BRAND_T12)],
]
_, _, bench_last = write_table(ws, 22, ["维度", "分档", "品牌受众占比"], bench_rows,
                               fmts={3: RATIO6_FMT}, widths=[12, 30, 14],
                               title="品牌私域受众结构基准（占比为小数）")
# bench 数据行 25-45：年龄25-29/城市30-33/消费力34-38/兴趣39-43/合计44-45
# 消费力基准横排（供 SUMPRODUCT 逐档取小，行向与画像 U:Y 一致）
put(ws, 47, 1, "消费力品牌基准横排（供消费力匹配公式取小）", bold=True)
for i, l in enumerate(CONS_TIERS):
    put(ws, 47, 2 + i, BRAND_CONS[l], fmt=RATIO6_FMT)
seg_table_rows = []
for i, s in enumerate(SEGMENTS):
    code = s[0]
    rr = 52 + i
    seg_table_rows.append([code, s[1], s[2], s[3], SEG_USERS[code],
                           (f"=ROUND(E{rr}/$E$60,6)", SEG_SHARE[code])])
seg_table_rows.append(["合计", "", "", "",
                       ("=SUM(E52:E59)", PRIV_TOTAL),
                       ("=SUM(F52:F59)", float(sum(SEG_SHARE.values())))])
write_table(ws, 49, ["细分人群编码", "细分人群名称", "育儿阶段", "年龄段",
                     "品牌私域用户数(人)", "私域用户占比"], seg_table_rows,
            fmts={5: INT_FMT, 6: PCT6_FMT}, widths=[12, 30, 12, 12, 16, 14],
            title="8个细分人群与私域用户规模")
comp_rows = [[c[0], c[1], c[2]] for c in COMPS]
write_table(ws, 62, ["竞品编码", "竞品名称", "竞品权重"], comp_rows,
            fmts={3: "0.00"}, widths=[10, 34, 10],
            title="竞品受众权重（合计=1）")
param_notes = [
    "判例说明：cov=0.08 覆盖度压线格（KOL-05×S2）与 W=0.8900/0.8200/0.7500 "
    "三档压线值均按闭区间归入较高档；KOL-16 粉丝量恰=100.0万按腰部口径；"
    "KOL-17 母婴搜索行为指数缺失，该指标不参与评分仅备注。",
    "数据口径：粉丝画像快照日2026-01-06；年货节窗口2026-01-20至2026-02-12；"
    "占比类字段均为小数（合计=1），保留6位小数。",
]
nr = 69
for n in param_notes:
    ws.cell(row=nr, column=1, value=n).font = NOTE_FONT
    ws.merge_cells(start_row=nr, start_column=1, end_row=nr, end_column=6)
    nr += 1

# ---------- Sheet 达人粉丝画像底表 ----------
ws = wb.create_sheet(PROF_SHEET)
prof_rows = [profile_row_vals(k) for k in KOL_DATA]
write_table(ws, 1, PROF_HEADERS, prof_rows,
            fmts=prof_fmts(),
            widths=[10, 16, 8, 16, 11, 9] + [8] * 5 + [9] * 5 + [9] * 4
            + [9] * 5 + [9] * 6 + [10] * 3 + [9, 9, 9, 9, 11, 20],
            title=f"{ENTITY} · 候选达人粉丝画像底表（{N_KOL}人）",
            notes=["口径：F列至AE列为占比分布（小数6位，同行各维度合计=1）；"
                   "竞品重叠率为小数；KOL-17母婴搜索行为指数缺失留空。"])

# ---------- Sheet 达人×细分人群匹配矩阵 ----------
ws = wb.create_sheet(MATRIX_SHEET)
mx_rows = []
for i, k in enumerate(KOL_DATA):
    r = 4 + i
    row = [k["id"]]
    for s in SEG_CODES:
        row.append(k["cov"][s])
    row += [
        (f"=SUM(B{r}:I{r})", k["cov_total"]),
        (f"=MIN(SUM('{PROF_SHEET}'!$L{r}:$O{r}),"
         f"SUM('{PROF_SHEET}'!$H{r}:$J{r}))", k["cap"]),
        (f"=IF(K{r}>0,ROUND(MIN(1,J{r}/K{r}),6),0)", k["r1"]),
    ]
    mx_rows.append(row)
write_table(ws, 1,
            ["达人编码"] + [f"{s} {SEG_BY_CODE[s][1]}" for s in SEG_CODES]
            + ["目标人群覆盖度合计", "可达容量上限", "人群重合度r1"],
            mx_rows,
            fmts={c: RATIO6_FMT for c in range(2, 13)},
            widths=[10] + [15] * 8 + [14, 12, 12],
            title=f"{ENTITY} · 达人×细分人群匹配矩阵（cov=该达人粉丝中属于该细分人群的占比）",
            notes=["口径：B:I列为cov覆盖度（小数）；J列=8个人群cov合计；"
                   "K列=可达容量上限=min(目标育儿阶段边际和,核心年龄段边际和)；"
                   "L列=r1人群重合度=MIN(1,J/K)。"])

# ---------- Sheet 六维匹配指标与合作分层 ----------
ws = wb.create_sheet(METRIC_SHEET)
mt_rows = []
for i, k in enumerate(KOL_DATA):
    r = 4 + i
    mt_rows.append([
        (f"='{PROF_SHEET}'!A{r}", k["id"]),
        (f"='{PROF_SHEET}'!B{r}", k["nick"]),
        (f"='{PROF_SHEET}'!C{r}", k["platform"]),
        (f"='{PROF_SHEET}'!D{r}", f"{k['typ']}·{TYP_NAME[k['typ']]}"),
        (f"='{PROF_SHEET}'!E{r}", k["fans"]),
        (f"='{MATRIX_SHEET}'!L{r}", k["r1"]),
        (f"=ROUND(MIN(1,SUM('{PROF_SHEET}'!$H{r}:$J{r})"
         f"/'{PARAM_SHEET}'!$C$44),6)", k["r2"]),
        (f"=ROUND(MIN(1,('{PROF_SHEET}'!$Q{r}+'{PROF_SHEET}'!$R{r})"
         f"/'{PARAM_SHEET}'!$C$45),6)", k["r3"]),
        (f"=ROUND(SUMPRODUCT(('{PROF_SHEET}'!$U{r}:$Y{r}"
         f"<'{PARAM_SHEET}'!$B$47:$F$47)*'{PROF_SHEET}'!$U{r}:$Y{r}"
         f"+('{PROF_SHEET}'!$U{r}:$Y{r}>='{PARAM_SHEET}'!$B$47:$F$47)"
         f"*'{PARAM_SHEET}'!$B$47:$F$47),6)", k["r4"]),
        (f"=ROUND(MIN(1,'{PROF_SHEET}'!$Z{r}"
         f"/'{PARAM_SHEET}'!$C$39),6)", k["r5"]),
        (f"=ROUND(1-'{PARAM_SHEET}'!$C$65*'{PROF_SHEET}'!$AF{r}"
         f"-'{PARAM_SHEET}'!$C$66*'{PROF_SHEET}'!$AG{r}"
         f"-'{PARAM_SHEET}'!$C$67*'{PROF_SHEET}'!$AH{r},6)", k["r6"]),
        (f"=ROUND('{PARAM_SHEET}'!$C$4*F{r}+'{PARAM_SHEET}'!$C$5*G{r}"
         f"+'{PARAM_SHEET}'!$C$6*H{r}+'{PARAM_SHEET}'!$C$7*I{r}"
         f"+'{PARAM_SHEET}'!$C$8*J{r}+'{PARAM_SHEET}'!$C$9*K{r},4)", k["W"]),
        (f"=IF(L{r}>='{PARAM_SHEET}'!$B$12,\"S级\","
         f"IF(L{r}>='{PARAM_SHEET}'!$B$13,\"A级\","
         f"IF(L{r}>='{PARAM_SHEET}'!$B$14,\"B级\",\"C级\")))", k["tier"]),
        (f"='{PROF_SHEET}'!AI{r}", k["posts90"]),
        (f"='{PROF_SHEET}'!AJ{r}", k["interact_rate"]),
        (f"='{PROF_SHEET}'!AK{r}", k["maternal_share"]),
        (f"='{PROF_SHEET}'!AL{r}", k["ad_share"]),
        (f"='{PROF_SHEET}'!AM{r}", "" if k["search_missing"] else k["search"]),
        (f"='{PROF_SHEET}'!AN{r}", "母婴搜索行为指数缺失" if k["search_missing"] else ""),
    ])
write_table(ws, 1,
            ["达人编码", "昵称", "平台", "达人类型", "粉丝量(万)",
             "人群重合度r1", "核心年龄覆盖r2", "城市匹配r3", "消费力匹配r4",
             "兴趣匹配r5", "竞品独占r6", "加权匹配分W", "合作优先级",
             "近90天发文数", "历史互动率(%)", "母婴内容占比", "广告内容占比",
             "母婴搜索指数", "数据备注"],
            mt_rows,
            fmts={5: NUM2_FMT, 6: RATIO6_FMT, 7: RATIO6_FMT, 8: RATIO6_FMT,
                  9: RATIO6_FMT, 10: RATIO6_FMT, 11: RATIO6_FMT,
                  12: SCORE4_FMT, 14: INT_FMT, 15: "0.00", 16: PCT6_FMT,
                  17: PCT6_FMT, 18: "0.00"},
            widths=[10, 15, 7, 15, 10, 11, 11, 10, 11, 10, 10, 11, 10,
                    11, 10, 11, 11, 11, 18],
            title=f"{ENTITY} · 六维匹配指标与合作优先级分层（{N_KOL}人）",
            notes=["口径：r1-r6保留6位小数；W=Σ权重×r值保留4位小数；"
                   "分层阈值S≥0.89/A≥0.82/B≥0.75（闭区间）；"
                   "KOL-17搜索指数缺失不参与评分（r5/r6不含该指标）。"])

# ---------- Sheet 投放人群包与预算分配 ----------
ws = wb.create_sheet(PACK_SHEET)
seg_mem_count = {s: sum(1 for p in PACK_DETAIL if p["seg"] == s) for s in PACK_SEGS}
pk_rows = []
for i, s in enumerate(PACK_ORDER):
    rr = 4 + i
    if s == PACK_ORDER[-1]:
        df = f"='{PARAM_SHEET}'!$B$20-SUM(D4:D{rr - 1})"
    else:
        df = f"=ROUND('{PARAM_SHEET}'!$B$20*C{rr}/$C$12,2)"
    pk_rows.append([s, SEG_BY_CODE[s][1], SEG_USERS[s],
                    (df, SEG_BUDGET[s]),
                    (f"=COUNTIF($A$16:$A$31,A{rr})", seg_mem_count[s])])
pk_rows.append(["合计", "", ("=SUM(C4:C11)", TOT_USERS_ELIG),
                ("=SUM(D4:D11)", BUDGET_WAN),
                ("=SUM(E4:E11)", N_PACK_PAIRS)])
write_table(ws, 1,
            ["细分人群编码", "细分人群名称", "品牌私域用户数(人)",
             "人群预算分配(万元)", "入选达人数"],
            pk_rows,
            fmts={3: INT_FMT, 4: NUM2_FMT, 5: INT_FMT},
            widths=[12, 30, 16, 18, 12], bold_last=True,
            title=f"{ENTITY} · 年货节投放人群包预算分配（总预算{BUDGET_WAN}万元）",
            notes=["口径：段预算=800万×该人群私域用户数÷可投放人群用户合计，"
                   "末段取尾差闭合；人群内成员预算按cov占比分配，末位取尾差。"])
# 成员明细：先算每段行区间
pair_start = {}
r = 16
for s in PACK_SEGS:
    pair_start[s] = r
    r += seg_mem_count[s]
pair_rows = []
seg_groups = {}
for s in PACK_SEGS:
    seg_groups[s] = [p for p in PACK_DETAIL if p["seg"] == s]
    seg_groups[s].sort(key=lambda p: (-p["cov"], -p["W"], p["kid"]))
for s in PACK_SEGS:
    members = seg_groups[s]
    first, last = pair_start[s], pair_start[s] + len(members) - 1
    tot_cov = sum(p["cov"] for p in members)
    seg_row = 4 + PACK_ORDER.index(s)
    for j, p in enumerate(members):
        rr = pair_start[s] + j
        kid = p["kid"]
        ki = KOL_IDX[kid]
        prow = 4 + ki
        cov_f = f"'{MATRIX_SHEET}'!{SEG_COL[s]}{prow}"
        share_den = f"SUM(E{first}:E{last})"
        est = p["cov"] * p["fans"] * 10000
        if len(members) == 1:
            kf = f"=$D${seg_row}"
        elif j < len(members) - 1:
            kf = (f"=ROUND($D${seg_row}*E{rr}/{share_den},2)")
        else:
            kf = (f"=$D${seg_row}-SUM(K{first}:K{rr - 1})")
        pair_rows.append([
            s, SEG_BY_CODE[s][1], kid,
            (f"='{PROF_SHEET}'!B{prow}", KOL_BY_ID[kid]["nick"]),
            (f"={cov_f}", p["cov"]),
            (f"=ROUND(E{rr}/{share_den},6)", p["cov_share"]),
            (f"='{METRIC_SHEET}'!L{prow}", p["W"]),
            (f"='{METRIC_SHEET}'!M{prow}", p["tier"]),
            (f"='{PROF_SHEET}'!E{prow}", p["fans"]),
            (f"=ROUND(E{rr}*I{rr}*10000,0)", int(est.quantize(Decimal("1"), rounding=ROUND_HALF_UP))),
            (kf, p["budget"]),
            f"该人群cov第{j + 1}位·W={p['W']}·{p['tier']}",
        ])
write_table(ws, 13,
            ["细分人群编码", "细分人群名称", "达人编码", "昵称",
             "该人群覆盖度cov", "覆盖度占比", "加权匹配分W", "合作优先级",
             "粉丝量(万)", "估算细分人群粉丝数(人)", "人群预算分配(万元)",
             "入选依据"],
            pair_rows,
            fmts={5: RATIO6_FMT, 6: RATIO6_FMT, 7: SCORE4_FMT, 9: NUM2_FMT,
                  10: INT_FMT, 11: NUM2_FMT},
            widths=[10, 26, 9, 15, 13, 11, 11, 10, 10, 18, 18, 30],
            title="投放人群包成员明细（每细分人群按cov降序、W降序、编码升序取前2名）")

# ---------- Sheet 统计与核验 ----------
ws = wb.create_sheet("统计与核验")
check_rows = [
    ["候选达人数", (f"=COUNTA('{METRIC_SHEET}'!$A$4:$A$23)", N_KOL), "应=20"],
    ["匹配矩阵数据行数", (f"=COUNTA('{MATRIX_SHEET}'!$A$4:$A$23)", N_KOL), "应=20"],
    ["指标权重合计", (f"=ROUND(SUM('{PARAM_SHEET}'!$C$4:$C$9),6)", 1), "应=1"],
    ["S级人数", (f"=COUNTIF('{METRIC_SHEET}'!$M$4:$M$23,\"S级\")",
                 sum(1 for k in KOL_DATA if k["tier"] == "S级")), "应=5"],
    ["A级人数", (f"=COUNTIF('{METRIC_SHEET}'!$M$4:$M$23,\"A级\")",
                 sum(1 for k in KOL_DATA if k["tier"] == "A级")), "应=7"],
    ["B级人数", (f"=COUNTIF('{METRIC_SHEET}'!$M$4:$M$23,\"B级\")",
                 sum(1 for k in KOL_DATA if k["tier"] == "B级")), "应=5"],
    ["C级人数", (f"=COUNTIF('{METRIC_SHEET}'!$M$4:$M$23,\"C级\")",
                 sum(1 for k in KOL_DATA if k["tier"] == "C级")), "应=3"],
    ["分层人数闭合", (f"=IF(COUNTIF('{METRIC_SHEET}'!$M$4:$M$23,\"S级\")"
                      f"+COUNTIF('{METRIC_SHEET}'!$M$4:$M$23,\"A级\")"
                      f"+COUNTIF('{METRIC_SHEET}'!$M$4:$M$23,\"B级\")"
                      f"+COUNTIF('{METRIC_SHEET}'!$M$4:$M$23,\"C级\")"
                      f"=COUNTA('{METRIC_SHEET}'!$A$4:$A$23),\"闭合\",\"异常\")",
                     "闭合"), "应=闭合"],
    ["年龄分布行和闭合", (f"=ROUND(SUM('{PROF_SHEET}'!$G$4:$K$23),6)", 20),
     "20行×行和1 → 应=20"],
    ["育儿阶段分布行和闭合", (f"=ROUND(SUM('{PROF_SHEET}'!$L$4:$P$23),6)", 20),
     "应=20"],
    ["城市分布行和闭合", (f"=ROUND(SUM('{PROF_SHEET}'!$Q$4:$T$23),6)", 20),
     "应=20"],
    ["消费力分布行和闭合", (f"=ROUND(SUM('{PROF_SHEET}'!$U$4:$Y$23),6)", 20),
     "应=20"],
    ["兴趣标签分布行和闭合", (f"=ROUND(SUM('{PROF_SHEET}'!$Z$4:$AE$23),6)", 20),
     "应=20"],
    ["cov=0.08压线格计数", (f"=COUNTIF('{MATRIX_SHEET}'!$B$4:$I$23,0.08)", 1),
     "KOL-05×S2 应=1"],
    ["KOL-16粉丝量判例", (f"=IF('{PROF_SHEET}'!$E$19=100,"
                        f"\"恰=100.0万·腰部下限\",\"异常\")",
                        "恰=100.0万·腰部下限"), "粉丝量恰100万"],
    ["KOL-17搜索缺失判例", (f"=IF('{PROF_SHEET}'!$AM$20=\"\","
                           f"\"缺失已标注\",\"异常\")", "缺失已标注"),
     "搜索指数留空"],
    ["W压线·S级下限", (f"=IF('{METRIC_SHEET}'!$L$21=0.89,"
                      f"\"KOL-18 W=0.8900恰达S级下限\",\"异常\")",
                      "KOL-18 W=0.8900恰达S级下限"), "W=0.8900"],
    ["W压线·A级下限", (f"=IF('{METRIC_SHEET}'!$L$4=0.82,"
                      f"\"KOL-01 W=0.8200恰达A级下限\",\"异常\")",
                      "KOL-01 W=0.8200恰达A级下限"), "W=0.8200"],
    ["W压线·B级下限", (f"=IF('{METRIC_SHEET}'!$L$10=0.75,"
                      f"\"KOL-07 W=0.7500恰达B级下限\",\"异常\")",
                      "KOL-07 W=0.7500恰达B级下限"), "W=0.7500"],
    ["人群包组合数", (f"=COUNTA('{PACK_SHEET}'!$A$16:$A$31)", N_PACK_PAIRS),
     "应=16"],
    ["段预算合计", (f"='{PACK_SHEET}'!$D$12", BUDGET_WAN), "应=800.00"],
    ["成员预算合计", (f"=SUM('{PACK_SHEET}'!$K$16:$K$31)", BUDGET_WAN),
     "应=800.00"],
    ["预算闭合差", (f"=ROUND(ABS('{PACK_SHEET}'!$D$12"
                     f"-SUM('{PACK_SHEET}'!$K$16:$K$31)),2)", 0), "应=0"],
    ["全部闭合判定", (f"=IF(ABS('{PACK_SHEET}'!$D$12"
                        f"-SUM('{PACK_SHEET}'!$K$16:$K$31))<0.005,"
                        f"\"全部闭合\",\"存在差异\")", "全部闭合"),
     "应=全部闭合"],
]
write_table(ws, 1, ["校验项", "公式实算值", "说明"], check_rows,
            fmts={2: "General"}, widths=[22, 40, 34],
            title="统计与核验（全部为活公式，可复核）",
            notes=["口径：本表所有数值均由公式实时计算；"
                   "任何一行判定非预期值即说明底稿存在不一致。"])

# ---------- Sheet 匹配结论总览 ----------
ws = wb.create_sheet("匹配结论总览", 0)
ov_rows = [
    ["分析对象", f"{N_KOL}个候选达人 × {len(SEGMENTS)}个细分人群 × 6维匹配指标"],
    ["品牌", f"{ENTITY}（{LEGAL_ENTITY}）"],
    ["数据快照日", DATA_SNAPSHOT.isoformat()],
    ["年货节窗口", f"{FESTIVAL_START.isoformat()} 至 {FESTIVAL_END.isoformat()}"],
    ["达人合作预算池", (f"='{PARAM_SHEET}'!$B$20", BUDGET_WAN)],
    ["候选达人数", (f"=COUNTA('{METRIC_SHEET}'!$A$4:$A$23)", N_KOL)],
    ["加权匹配分最高", (f"=MAX('{METRIC_SHEET}'!$L$4:$L$23)",
                        max(k["W"] for k in KOL_DATA))],
    ["加权匹配分最低", (f"=MIN('{METRIC_SHEET}'!$L$4:$L$23)",
                        min(k["W"] for k in KOL_DATA))],
    ["加权匹配分平均", (f"=ROUND(AVERAGE('{METRIC_SHEET}'!$L$4:$L$23),4)",
                        float(q4(sum(k["W"] for k in KOL_DATA) / N_KOL)))],
    ["S级人数", (f"=COUNTIF('{METRIC_SHEET}'!$M$4:$M$23,\"S级\")",
                 sum(1 for k in KOL_DATA if k["tier"] == "S级"))],
    ["A级人数", (f"=COUNTIF('{METRIC_SHEET}'!$M$4:$M$23,\"A级\")",
                 sum(1 for k in KOL_DATA if k["tier"] == "A级"))],
    ["B级人数", (f"=COUNTIF('{METRIC_SHEET}'!$M$4:$M$23,\"B级\")",
                 sum(1 for k in KOL_DATA if k["tier"] == "B级"))],
    ["C级人数", (f"=COUNTIF('{METRIC_SHEET}'!$M$4:$M$23,\"C级\")",
                 sum(1 for k in KOL_DATA if k["tier"] == "C级"))],
    ["可投放细分人群数", (f"=COUNTA('{PACK_SHEET}'!$A$4:$A$11)", N_PACK_SEGS)],
    ["人群包组合数", (f"=COUNTA('{PACK_SHEET}'!$A$16:$A$31)", N_PACK_PAIRS)],
    ["预算分配合计", (f"=SUM('{PACK_SHEET}'!$K$16:$K$31)", BUDGET_WAN)],
    ["cov=0.08压线判例", (f"=COUNTIF('{MATRIX_SHEET}'!$B$4:$I$23,0.08)", 1)],
    ["W压线判例", ("=\"KOL-18=0.8900(S)/KOL-01=0.8200(A)/KOL-07=0.7500(B)\"",
                   "KOL-18=0.8900(S)/KOL-01=0.8200(A)/KOL-07=0.7500(B)")],
    ["粉丝量压线判例", ("=\"KOL-16粉丝量恰=100.0万(腰部下限)\"",
                        "KOL-16粉丝量恰=100.0万(腰部下限)")],
    ["数据缺失判例", ("=\"KOL-17母婴搜索行为指数缺失,不参与评分\"",
                       "KOL-17母婴搜索行为指数缺失,不参与评分")],
    ["关键结论", ""],
]
write_table(ws, 1, ["项目", "数值/结论"], ov_rows,
            fmts={2: "General"}, widths=[22, 90],
            title=f"{ENTITY} · 2026年货节达人受众匹配度分析 · 结论总览")
# 关键结论文本行（数据行 4-24，结论自 26 行起）
concl = [
    "1. 20名候选达人中，S级5人、A级7人、B级5人、C级3人；"
    "人群重合度r1权重最高(0.40)，cov为唯一达人×细分人群联合分布。",
    "2. 8个细分人群全部形成投放人群包，共16个达人×人群组合，"
    f"预算{BUDGET_WAN}万元按私域用户规模占比分段、按cov占比分人，合计闭合。",
    "3. 压线判例：KOL-18 W=0.8900恰达S级下限、KOL-01 W=0.8200恰达A级下限、"
    "KOL-07 W=0.7500恰达B级下限；KOL-05×S2覆盖度恰=0.080000入选S2人群包。",
    "4. KOL-16粉丝量恰=100.0万按腰部口径分层；KOL-17母婴搜索行为指数缺失，"
    "仅作备注不参与评分，已在画像底表与指标表标注。",
    "5. 建议：年货节投放优先启用S/A级达人及全部16个人群包组合；"
    "C级达人不进入本轮人群包，可作为长尾补量观察对象。",
]
nr = 26
for t in concl:
    ws.cell(row=nr, column=1, value=t).font = Font(bold=(nr == 25), size=10)
    ws.merge_cells(start_row=nr, start_column=1, end_row=nr, end_column=2)
    nr += 1

# ---------- 保存 + 缓存注入 + 回读校验 ----------
expected = save_with_cache(wb, DELIV_PATH)
errors = verify_formula_cache(DELIV_PATH, expected)
if errors:
    for e in errors[:30]:
        print("CACHE-ERR:", e)
    raise SystemExit(f"公式缓存回读校验失败 {len(errors)} 处")
print("deliverable saved:", DELIV_NAME, "| formula cells:", len(expected))

# ============================================================
# 十七、活公式独立复算（验证公式引用语义，而非仅缓存值）
# ============================================================
import re

SHEET_DATA = {}
wb_f = openpyxl.load_workbook(DELIV_PATH, data_only=False)
SHEET_DATA = {w.title: {c.coordinate: c.value for row in w.iter_rows() for c in row}
              for w in wb_f.worksheets}


def _col_idx(s):
    n = 0
    for ch in s:
        n = n * 26 + ord(ch) - 64
    return n


_CELL = r"\$?[A-Z]{1,3}\$?\d+"
_REF_TAIL = re.compile(r"(" + _CELL + r")(?::(" + _CELL + r"))?")


def _pcell(tok):
    t = tok.replace("$", "")
    m = re.match(r"([A-Z]+)(\d+)", t)
    return _col_idx(m.group(1)), int(m.group(2))


def _lex(body):
    toks = []
    i, n = 0, len(body)
    while i < n:
        c = body[i]
        if c.isspace():
            i += 1
            continue
        if c == "'":
            j = body.index("'", i + 1)
            sheet = body[i + 1:j]
            i = j + 1
            assert body[i] == "!", body[i:i + 10]
            i += 1
            m = _REF_TAIL.match(body, i)
            assert m, body[i:i + 20]
            a = _pcell(m.group(1))
            b = _pcell(m.group(2)) if m.group(2) else a
            toks.append(("rng" if m.group(2) else "cell",
                         sheet, a[0], a[1], b[0], b[1]))
            i = m.end()
            continue
        if c == '"':
            j = body.index('"', i + 1)
            toks.append(("str", body[i + 1:j]))
            i = j + 1
            continue
        if c.isdigit() or (c == "." and i + 1 < n and body[i + 1].isdigit()):
            m = re.match(r"\d+\.?\d*", body[i:])
            toks.append(("num", float(m.group())))
            i += len(m.group())
            continue
        if c == "$":
            m = _REF_TAIL.match(body, i)
            assert m, body[i:i + 20]
            a = _pcell(m.group(1))
            b = _pcell(m.group(2)) if m.group(2) else a
            toks.append(("rng" if m.group(2) else "cell", None,
                         a[0], a[1], b[0], b[1]))
            i = m.end()
            continue
        if c.isalpha() or c == "_":
            m = re.match(r"[A-Za-z_][A-Za-z0-9_]*", body[i:])
            toks.append(("ident", m.group()))
            i += len(m.group())
            continue
        if body[i:i + 2] in ("<=", ">=", "<>"):
            toks.append(("op", body[i:i + 2]))
            i += 2
            continue
        if c in "+-*/(),<>:=:":
            toks.append(("op", c))
            i += 1
            continue
        raise ValueError(f"无法词法分析: {body[i:i + 20]!r} in {body[:60]!r}")
    toks.append(("eof",))
    return toks


def _is_cell_ident(name):
    return re.match(r"^[A-Z]{1,3}\d+$", name) is not None


class _Parser:
    def __init__(self, toks):
        self.t, self.i = toks, 0

    def peek(self):
        return self.t[self.i]

    def nxt(self):
        tok = self.t[self.i]
        self.i += 1
        return tok

    def parse(self):
        e = self.expr()
        assert self.peek()[0] == "eof", self.peek()
        return e

    def expr(self):
        l = self.add()
        tok = self.peek()
        if tok[0] == "op" and tok[1] in ("=", "<>", "<", ">", "<=", ">="):
            self.nxt()
            return ("bin", tok[1], l, self.add())
        return l

    def add(self):
        l = self.mul()
        while self.peek() in (("op", "+"), ("op", "-")):
            op = self.nxt()[1]
            l = ("bin", op, l, self.mul())
        return l

    def mul(self):
        l = self.unary()
        while self.peek() in (("op", "*"), ("op", "/")):
            op = self.nxt()[1]
            l = ("bin", op, l, self.unary())
        return l

    def unary(self):
        if self.peek() == ("op", "-"):
            self.nxt()
            return ("neg", self.unary())
        if self.peek() == ("op", "+"):
            self.nxt()
            return self.unary()
        return self.primary()

    def _cellnode(self, sheet, ctok1, ctok2=None):
        c1, r1 = ctok1
        c2, r2 = ctok2 if ctok2 else ctok1
        if (c1, r1) == (c2, r2):
            return ("ref", sheet, c1, r1)
        return ("rng", sheet, c1, r1, c2, r2)

    def primary(self):
        tok = self.nxt()
        if tok[0] == "num":
            return ("num", tok[1])
        if tok[0] == "str":
            return ("str", tok[1])
        if tok[0] in ("cell", "rng"):
            _, sh, c1, r1, c2, r2 = tok
            if (c1, r1) == (c2, r2):
                node = ("ref", sh, c1, r1)
            else:
                node = ("rng", sh, c1, r1, c2, r2)
            return node
        if tok[0] == "op" and tok[1] == "(":
            e = self.expr()
            assert self.nxt() == ("op", ")"), self.peek()
            return e
        if tok[0] == "ident":
            name = tok[1]
            if self.peek() == ("op", "("):
                self.nxt()
                args = []
                if self.peek() != ("op", ")"):
                    args.append(self.expr())
                    while self.peek() == ("op", ","):
                        self.nxt()
                        args.append(self.expr())
                assert self.nxt() == ("op", ")"), self.peek()
                return ("call", name, args)
            if _is_cell_ident(name):
                c1, r1 = _pcell(name)
                if self.peek() == ("op", ":"):
                    self.nxt()
                    t2 = self.nxt()
                    if t2[0] == "ident" and _is_cell_ident(t2[1]):
                        c2, r2 = _pcell(t2[1])
                    elif t2[0] in ("cell", "rng"):
                        c2, r2 = t2[2], t2[3]
                    else:
                        raise ValueError(f"range第二端异常 {t2}")
                    return ("rng", None, c1, r1, c2, r2)
                return ("ref", None, c1, r1)
            raise ValueError(f"未知标识符 {name}")
        raise ValueError(f"语法错误 token={tok}")


_AST_CACHE = {}


def _ast(body):
    if body not in _AST_CACHE:
        _AST_CACHE[body] = _Parser(_lex(body)).parse()
    return _AST_CACHE[body]


def _num(v):
    if v is None:
        return 0.0
    if isinstance(v, bool):
        return 1.0 if v else 0.0
    return float(v)


def _coord(c, r):
    return f"{get_column_letter(c)}{r}"


def _cellval(sheet, coord, memo):
    key = (sheet, coord)
    if key in memo:
        return memo[key]
    v = SHEET_DATA.get(sheet, {}).get(coord)
    if isinstance(v, str) and v.startswith("="):
        res = _evalf(sheet, v[1:], memo)
    else:
        res = v
    memo[key] = res
    return res


def _rngvals(node, cur_sheet, memo):
    _, sh, c1, r1, c2, r2 = node
    sheet = sh or cur_sheet
    out = []
    for rr in range(min(r1, r2), max(r1, r2) + 1):
        for cc in range(min(c1, c2), max(c1, c2) + 1):
            out.append(_cellval(sheet, _coord(cc, rr), memo))
    return out


def _cmp(op, a, b):
    # 空值按 Excel 语义：与字符串比较视为 ""，与数值比较视为 0
    if a is None and isinstance(b, str):
        a = ""
    if b is None and isinstance(a, str):
        b = ""
    if isinstance(a, str) or isinstance(b, str):
        sa, sb = ("" if a is None else a), ("" if b is None else b)
        sa, sb = str(sa), str(sb)
        if op == "=":
            return sa == sb
        if op == "<>":
            return sa != sb
        return {"<": sa < sb, ">": sa > sb, "<=": sa <= sb, ">=": sa >= sb}[op]
    x, y = _num(a), _num(b)
    if op == "=":
        return abs(x - y) < 1e-9
    if op == "<>":
        return abs(x - y) >= 1e-9
    if op == "<":
        return x < y
    if op == ">":
        return x > y
    if op == "<=":
        return x <= y
    return x >= y


def _round_half_up(x, n):
    return float(Decimal(repr(_num(x))).quantize(
        Decimal(1).scaleb(-int(n)), rounding=ROUND_HALF_UP))


def _evalf(sheet, body, memo):
    if "SUMPRODUCT" in body:
        # 唯一形态 SUMPRODUCT((X<Y)*X+(X>=Y)*Y)，可能外套 ROUND(...,n)
        ms = list(re.finditer(
            r"(?:'([^']+)'!)?\$?([A-Z]{1,3})\$?(\d+):\$?([A-Z]{1,3})\$?(\d+)",
            body))
        # 形态 (X<Y)*X+(X>=Y)*Y：区域出现顺序为 X,Y,X,X,Y,Y
        assert len(ms) == 6, f"SUMPRODUCT 区域数异常: {body[:80]}"
        rngs = []
        for m in ms:
            sh = m.group(1)
            c1, r1 = _col_idx(m.group(2)), int(m.group(3))
            c2, r2 = _col_idx(m.group(4)), int(m.group(5))
            rngs.append((sh, c1, r1, c2, r2))
        assert (rngs[0] == rngs[2] == rngs[3]
                and rngs[1] == rngs[4] == rngs[5]
                and rngs[0] != rngs[1]), f"SUMPRODUCT 区域结构异常: {rngs}"
        xs = _rngvals(("rng",) + rngs[0], sheet, memo)
        ys = _rngvals(("rng",) + rngs[1], sheet, memo)
        assert len(xs) == len(ys)
        inner = sum(min(_num(a), _num(b)) for a, b in zip(xs, ys))
        m = re.match(r"^ROUND\(SUMPRODUCT\(.*\),(\d+)\)$", body.strip(), re.S)
        return _round_half_up(inner, int(m.group(1))) if m else inner
    return _ev(_ast(body), sheet, memo)


def _ev(node, sheet, memo):
    t = node[0]
    if t == "num" or t == "str":
        return node[1]
    if t == "ref":
        return _cellval(node[1] or sheet, _coord(node[2], node[3]), memo)
    if t == "rng":
        return _rngvals(node, sheet, memo)
    if t == "neg":
        return -_num(_ev(node[1], sheet, memo))
    if t == "bin":
        op, l, r = node[1], node[2], node[3]
        if op in ("=", "<>", "<", ">", "<=", ">="):
            return _cmp(op, _ev(l, sheet, memo), _ev(r, sheet, memo))
        a, b = _num(_ev(l, sheet, memo)), _num(_ev(r, sheet, memo))
        if op == "+":
            return a + b
        if op == "-":
            return a - b
        if op == "*":
            return a * b
        return a / b if b != 0 else float("inf")
    if t == "call":
        name, args = node[1], node[2]
        if name == "IF":
            cond = _ev(args[0], sheet, memo)
            truth = cond if isinstance(cond, bool) else (_num(cond) != 0)
            return _ev(args[1] if truth else args[2], sheet, memo)
        if name == "COUNTIF":
            # args[0]=范围, args[1]=判据；判据不得计入统计值
            rng_v = _ev(args[0], sheet, memo)
            if not isinstance(rng_v, list):
                rng_v = [rng_v]
            crit = _ev(args[1], sheet, memo)
            cnt = 0
            for v in rng_v:
                if isinstance(crit, str):
                    if v is not None and str(v) == crit:
                        cnt += 1
                elif v is not None and abs(_num(v) - _num(crit)) < 1e-9:
                    cnt += 1
            return cnt
        vals = []
        for a in args:
            v = _ev(a, sheet, memo)
            if isinstance(v, list):
                vals.extend(v)
            else:
                vals.append(v)
        if name == "SUM":
            return sum(_num(v) for v in vals)
        if name == "MIN":
            return min(_num(v) for v in vals)
        if name == "MAX":
            return max(_num(v) for v in vals)
        if name == "AVERAGE":
            xs = [_num(v) for v in vals if v is not None]
            return sum(xs) / len(xs) if xs else 0.0
        if name == "COUNTA":
            return sum(1 for v in vals if v is not None and v != "")
        if name == "ROUND":
            return _round_half_up(_num(vals[0]), vals[1])
        if name == "ABS":
            return abs(_num(vals[0]))
        raise ValueError(f"未知函数 {name}")
    raise ValueError(f"未知节点 {node}")


# 全量复算：每个公式单元格独立求值并与注入缓存比对
f_errors = []
f_checked = 0
_f_memo = {}
for wsx in wb_f.worksheets:
    for row in wsx.iter_rows():
        for cell in row:
            v = cell.value
            if isinstance(v, str) and v.startswith("="):
                key = (wsx.title, cell.coordinate)
                f_checked += 1
                try:
                    got = _evalf(wsx.title, v[1:], _f_memo)
                except Exception as e:
                    f_errors.append(f"{key[0]}!{key[1]} 求值异常 {e} formula={v[:60]}")
                    continue
                exp = expected.get(key, "__MISS__")
                if exp == "__MISS__":
                    f_errors.append(f"{key[0]}!{key[1]} 无缓存值")
                    continue
                if isinstance(exp, str):
                    if got != exp and not (exp == "" and got in (None, "")):
                        f_errors.append(f"{key[0]}!{key[1]} 复算 {got!r} != 缓存 {exp!r}")
                elif got is None:
                    f_errors.append(f"{key[0]}!{key[1]} 复算 None != 缓存 {exp!r}")
                else:
                    tol = 6e-7 if abs(float(exp)) < 10 else max(1e-5, abs(float(exp)) * 1e-9)
                    if abs(float(got) - float(exp)) > tol:
                        f_errors.append(
                            f"{key[0]}!{key[1]} 复算 {got!r} != 缓存 {exp!r}")
print(f"formula recompute: {f_checked} cells, {len(f_errors)} mismatches")
for e in f_errors[:20]:
    print("FERR:", e)
assert not f_errors, f"公式复算不一致 {len(f_errors)} 处"

# ============================================================
# 十八、统计与断言 + 禁用词扫描
# ============================================================
ATT_FILES = [
    "附件01_年货节达人受众匹配任务书与数据口径.xlsx",
    "附件02_品牌私域目标人群画像.xlsx",
    "附件03_候选达人粉丝画像明细.xlsx",
    "附件04_竞品受众与内容互动指标.xlsx",
    "附件05_匹配指标口径与判定规范.xlsx",
]
tier_counts = {t: sum(1 for k in KOL_DATA if k["tier"] == t)
               for t in ("S级", "A级", "B级", "C级")}
pack_by_seg = {s: [p["kid"] for p in PACK_DETAIL if p["seg"] == s]
               for s in PACK_SEGS}
w_min = min(k["W"] for k in KOL_DATA)
w_max = max(k["W"] for k in KOL_DATA)
dist_ok = all(
    sum(k[d].values()) == Decimal("1")
    for k in KOL_DATA for d in ("age", "stage", "city", "cons", "tags"))
cov_boundary_k, cov_boundary_s = COV_BOUNDARY
kol_by_id = {k["id"]: k for k in KOL_DATA}
stats = {
    "tid": TID,
    "entity": ENTITY,
    "legal_entity": LEGAL_ENTITY,
    "generated": DATA_SNAPSHOT.isoformat(),
    "data_snapshot": DATA_SNAPSHOT.isoformat(),
    "festival_window": f"{FESTIVAL_START.isoformat()}~{FESTIVAL_END.isoformat()}",
    "budget_wan": float(BUDGET_WAN),
    "kol_count": N_KOL,
    "segment_count": len(SEGMENTS),
    "metric_count": 6,
    "private_users_total": PRIV_TOTAL,
    "weights": {"r1_crowd": float(W_CROWD), "r2_age": float(W_AGE),
                "r3_city": float(W_CITY), "r4_cons": float(W_CONS),
                "r5_interest": float(W_INTEREST), "r6_comp": float(W_COMP)},
    "thresholds": {"S": float(THR_S), "A": float(THR_A), "B": float(THR_B),
                   "pack_min_score": float(PACK_MIN_SCORE),
                   "pack_min_cov": float(PACK_MIN_COV), "pack_topn": PACK_TOPN},
    "tier_counts": tier_counts,
    "W_range": [float(w_min), float(w_max)],
    "boundary_cases": {
        "W_S_tier": {"KOL-18": float(kol_by_id["KOL-18"]["W"])},
        "W_A_tier": {"KOL-01": float(kol_by_id["KOL-01"]["W"])},
        "W_B_tier": {"KOL-07": float(kol_by_id["KOL-07"]["W"])},
        "cov_min_pack": {f"{cov_boundary_k}x{cov_boundary_s}":
                         float(kol_by_id[cov_boundary_k]["cov"][cov_boundary_s])},
        "fans_tier_mid": {"KOL-16": float(kol_by_id["KOL-16"]["fans"])},
        "missing_data": {"KOL-17": "maternal_search_index"},
    },
    "kol_summary": [
        {"id": k["id"], "nick": k["nick"], "platform": k["platform"],
         "type": k["typ"], "fans_wan": float(k["fans"]),
         "W": float(k["W"]), "tier": k["tier"],
         "r1": float(k["r1"]), "cov_total": float(k["cov_total"]),
         "search_missing": k["search_missing"]}
        for k in KOL_DATA],
    "segment_budgets_wan": {s: float(SEG_BUDGET[s]) for s in PACK_ORDER},
    "pack": {
        "covered_segments": PACK_SEGS,
        "pair_count": N_PACK_PAIRS,
        "members_by_segment": pack_by_seg,
        "pairs": [
            {"seg": p["seg"], "kid": p["kid"], "cov": float(p["cov"]),
             "cov_share": float(p["cov_share"]), "W": float(p["W"]),
             "tier": p["tier"], "budget_wan": float(p["budget"]),
             "fans_wan": float(p["fans"])}
            for p in PACK_DETAIL],
    },
    "attachments": ATT_FILES,
    "deliverable": DELIV_NAME,
    "formula_verification": {
        "formula_nodes": f_checked,
        "cached_nodes": len(expected),
        "cache_errors": errors,
        "recompute_mismatches": f_errors,
    },
    "assertions": {
        "kol_count_eq_20": N_KOL == 20,
        "segment_count_eq_8": len(SEGMENTS) == 8,
        "metric_count_eq_6": all(
            all(f"r{i}" in k for i in range(1, 7)) for k in KOL_DATA),
        "weights_sum_eq_1": (W_CROWD + W_AGE + W_CITY + W_CONS
                             + W_INTEREST + W_COMP) == Decimal("1"),
        "dist_rows_sum_eq_1": dist_ok,
        "tier_counts_eq_5_7_5_3": tier_counts == {"S级": 5, "A级": 7,
                                                "B级": 5, "C级": 3},
        "W_boundary_S": kol_by_id["KOL-18"]["W"] == THR_S,
        "W_boundary_A": kol_by_id["KOL-01"]["W"] == THR_A,
        "W_boundary_B": kol_by_id["KOL-07"]["W"] == THR_B,
        "cov_boundary_eq_008": (kol_by_id[cov_boundary_k]["cov"][cov_boundary_s]
                                == PACK_MIN_COV),
        "cov_boundary_is_pack_member": cov_boundary_s in pack_by_seg
        and cov_boundary_k in pack_by_seg[cov_boundary_s],
        "fans_boundary_eq_100": kol_by_id["KOL-16"]["fans"] == FANS_TIER_MID,
        "missing_search_KOL17": kol_by_id["KOL-17"]["search"] is None
        and kol_by_id["KOL-17"]["search_missing"],
        "pack_covers_all_segments": PACK_SEGS == SEG_CODES,
        "pack_pairs_eq_16": N_PACK_PAIRS == 16,
        "pack_topn_le_2": all(len(v) <= PACK_TOPN for v in pack_by_seg.values()),
        "budget_sum_eq_800": sum(p["budget"] for p in PACK_DETAIL) == BUDGET_WAN,
        "seg_budget_sum_eq_800": sum(SEG_BUDGET.values()) == BUDGET_WAN,
        "member_budget_nonneg": all(p["budget"] >= 0 for p in PACK_DETAIL),
        "formula_cache_clean": not errors,
        "formula_recompute_clean": not f_errors,
    },
}
# 禁用品牌词扫描（xlsx 内部 XML 全量）
BANNED = ["朵芽", "Dooya", "dooya", "乐购优品"]
brand_hits = []
for _p in [os.path.join(ATT, f) for f in os.listdir(ATT) if f.endswith(".xlsx")] + [DELIV_PATH]:
    with zipfile.ZipFile(_p) as _z:
        for _n in _z.namelist():
            if _n.endswith(".xml"):
                _d = _z.read(_n).decode("utf-8", errors="ignore")
                for _b in BANNED:
                    if _b in _d:
                        brand_hits.append((_p, _n, _b))
stats["assertions"]["banned_token_scan_clean"] = not brand_hits
assert not brand_hits, brand_hits[:5]
assert all(stats["assertions"].values()), \
    [k for k, v in stats["assertions"].items() if not v]
with open(os.path.join(TMP, "stats.json"), "w", encoding="utf-8") as fo:
    json.dump(stats, fo, ensure_ascii=False, indent=1, default=str)
print("stats.json written; assertions all pass")

# ============================================================
# 十九、spec.json（P2：meta_hit=false，ability 待领题后勾选）
# ============================================================
tier_lines = {
    t: "、".join(f"{k['id']}({k['W']})" for k in KOL_DATA if k["tier"] == t)
    for t in ("S级", "A级", "B级", "C级")}
seg_pack_lines = "；".join(
    f"{s} {SEG_BY_CODE[s][1]}（预算{float(SEG_BUDGET[s]):.2f}万，"
    f"入选{'、'.join(pack_by_seg[s])}）" for s in PACK_ORDER)
budget_lines = "、".join(f"{s}={float(SEG_BUDGET[s]):.2f}万" for s in PACK_ORDER)

_golden = (
    "《棉朵BloomBaby 2026年货节达人受众匹配度分析报告》结论\n"
    f"（{LEGAL_ENTITY} · 年货节达人受众匹配度专项 · 20个候选达人 × "
    f"8个细分人群 × 6维指标 · 数据快照{DATA_SNAPSHOT.isoformat()} · "
    f"投放窗口{FESTIVAL_START.isoformat()}至{FESTIVAL_END.isoformat()} · "
    f"达人合作预算池{BUDGET_WAN}万元）\n\n"
    "一、总体结论\n"
    f"完成20名候选达人粉丝画像与品牌私域{PRIV_TOTAL:,}名用户目标人群的受众匹配分析："
    "8个细分人群全部形成投放人群包，共16个达人×人群组合，预算800.00万元"
    "按私域用户规模分段、按cov占比分人且逐级闭合。加权匹配分W分布"
    f"{float(w_min):.4f}~{float(w_max):.4f}，分层S级5人、A级7人、B级5人、C级3人。\n\n"
    "二、画像底表与联合分布\n"
    "20名达人的粉丝性别、年龄段、城市等级、育儿阶段、消费力、兴趣标签、竞品重叠率"
    "等画像按小数6位占比入库，同行各维度合计=1；达人×细分人群匹配矩阵20×8共160格"
    "cov覆盖度，cov为该达人粉丝中属于该细分人群（育儿阶段×年龄段互斥组合）的联合占比，"
    "并满足各达人目标阶段边际与核心年龄边际约束。\n\n"
    "三、六维指标与加权分\n"
    "r1人群重合度=Σcov÷可达容量上限min(目标阶段边际和,核心年龄边际和)（权重0.40）；"
    "r2核心年龄段覆盖率、r3城市匹配度、r4消费力匹配度、r5内容兴趣匹配度、"
    "r6竞品受众独占度各权重0.12；W=Σ权重×r值，保留4位小数。\n\n"
    "四、合作优先级分层\n"
    f"S级(W≥0.89)5人：{tier_lines['S级']}；\n"
    f"A级(0.82≤W<0.89)7人：{tier_lines['A级']}；\n"
    f"B级(0.75≤W<0.82)5人：{tier_lines['B级']}；\n"
    f"C级(W<0.75)3人：{tier_lines['C级']}。\n\n"
    "五、投放人群包与预算分配\n"
    f"8个细分人群全部可投放：{seg_pack_lines}。"
    f"段预算=800.00万×该人群私域用户数÷可投放人群用户合计，段内按入选达人cov占比"
    "分到人、末位取尾差；成员预算合计=段预算合计=800.00万元，闭合差=0。\n\n"
    "六、压线与缺失判例\n"
    "KOL-18 W=0.8900恰达S级下限、KOL-01 W=0.8200恰达A级下限、KOL-07 W=0.7500恰达B级下限"
    "（均按闭区间归入较高档）；KOL-05×S2覆盖度恰=0.080000达标并入选S2人群包；"
    "KOL-16粉丝量恰=100.0万按腰部口径分层；KOL-17母婴搜索行为指数缺失，"
    "不参与评分仅在备注标注。\n\n"
    "七、勾稽核验\n"
    "分层人数合计=20、指标权重合计=1、画像各维度行和闭合、cov=0.08压线格恰1处、"
    "人群包组合=16、段预算与成员预算合计均=800.00万元、预算闭合差=0；"
    "全部核验项为活公式可复核。")

spec = {
    "tid": TID,
    "s2": "达人筛选与合作工作流",
    "s3": "分析达人受众匹配度",
    "industry": "零售电商",
    "meta_hit": False,
    "skill_desc": "",
    "roles": "",
    "ability": "待领题后按平台技能能力选项勾选（spec-pending）",
    "ability_options": "",
    "ability_pick": [],
    "qualification": "具备品牌营销、达人运营、社媒投放或消费者数据分析相关经验，熟悉母婴行业年货节大促节奏与达人分层合作机制；掌握粉丝画像多维分布（性别/年龄/城市/育儿阶段/消费力/兴趣标签）的占比口径处理、达人×细分人群联合分布cov构建、加权匹配评分与阈值分层、投放人群包预算按私域用户规模与覆盖度占比分配的闭合核算；能够把候选达人清单、品牌私域目标人群画像、粉丝画像明细、竞品受众与互动指标转化为可审计、可复算的受众匹配分析底稿。",
    "prompt": (
        "你是棉朵BloomBaby品牌营销中心的达人受众匹配分析专员。棉朵BloomBaby"
        "（棉朵（上海）母婴科技有限公司）2026年货节（2026-01-20至2026-02-12）"
        "计划从20个候选达人中筛选投放人群包，需对候选达人的粉丝画像与品牌私域"
        "目标人群做受众匹配分析，输出达人×细分人群匹配矩阵、六维加权匹配分、"
        "合作优先级分层与投放人群包预算分配建议，形成"
        "《棉朵BloomBaby_年货节达人受众匹配度分析底稿.xlsx》，供年货节达人"
        "建联排期与预算审批使用。\n\n"
        "现提供：附件01年货节达人受众匹配任务书与数据口径（分析目标、年货节窗口、"
        "预算池、数据粒度与缺失数据处理规则）；附件02品牌私域目标人群画像"
        "（8个细分人群定义=育儿阶段×年龄段互斥组合、私域用户数与占比、"
        "品牌受众结构基准）；附件03候选达人粉丝画像明细（20人×性别/年龄/城市/"
        "育儿阶段/消费力/兴趣标签/竞品重叠/互动行为全量画像，快照日2026-01-06）；"
        "附件04竞品受众与内容互动指标（3家竞品权重、达人×竞品受众重叠率、"
        "发文数/互动率/母婴内容占比/广告占比/母婴搜索行为指数）；"
        "附件05匹配指标口径与判定规范（六维指标公式、权重、分层阈值、"
        "人群包入选与预算分配规则、粉丝量分层与缺失数据处理）。\n\n"
        "请完成：①构建达人×细分人群匹配矩阵——按8个细分人群（孕期/0-6月/7-12月/"
        "1-3岁×25-29/30-34/35-39岁）计算每个达人的cov覆盖度（该达人粉丝中属于"
        "该细分人群的联合占比），并复核各达人画像边际约束；②计算六维匹配指标"
        "r1-r6——人群重合度（权重0.40）、核心年龄段覆盖率、城市匹配度、"
        "消费力匹配度、内容兴趣匹配度、竞品受众独占度（各0.12），加权匹配分"
        "W=Σ权重×r值保留4位小数；③合作优先级分层——S≥0.89/A≥0.82/B≥0.75"
        "（闭区间），输出各级人数与名单；④投放人群包筛选与预算分配——每细分人群"
        "取W≥0.60且cov≥0.08的达人按cov降序、W降序、编码升序取前2名，800万元"
        "预算按可投放人群私域用户数占比分段、按入选达人cov占比分人，"
        "末位取尾差闭合；⑤压线与缺失判例核验——cov=0.08、W三档阈值、"
        "粉丝量100万腰部下限、KOL-17搜索指数缺失的处理；⑥统计与核验——"
        "分层人数、权重合计、画像行和、人群包组合数与预算合计全部以活公式"
        "闭合核验。"),
    "attach_list": "附件01_年货节达人受众匹配任务书与数据口径.xlsx；附件02_品牌私域目标人群画像.xlsx；附件03_候选达人粉丝画像明细.xlsx；附件04_竞品受众与内容互动指标.xlsx；附件05_匹配指标口径与判定规范.xlsx（5份）",
    "long_attach1": (
        "本题需要5份附件，因为达人受众匹配度不是单表打分，而是「任务口径+品牌人群基准+"
        "达人画像+竞品互动+判定规范」五层输入共同作用的联合分布构建与预算分配。"
        "附件01固化分析目标、年货节窗口、预算池、数据粒度与缺失数据处理规则；"
        "附件02提供8个细分人群定义、私域用户数与品牌受众结构基准（核心年龄0.83、"
        "高线城市0.65、母婴好物标签0.32），是r2/r3/r5的唯一分母来源；"
        "附件03提供20名达人的全量粉丝画像，是cov矩阵与r1-r6的唯一数据源；"
        "附件04提供竞品权重、受众重叠率与互动/搜索指标，是r6与备注判例来源；"
        "附件05固化六维指标公式、权重、分层阈值与人群包预算规则。缺任一附件，"
        "cov边际约束、指标归一化、分层判定或预算分配均不能唯一复算。"),
    "long_attach2": (
        "交付物含7张工作表：匹配结论总览汇总分层人数、W区间、人群包与预算合计及"
        "压线判例；达人粉丝画像底表保存20人×40列画像明细（公式唯一数据源）；"
        "达人×细分人群匹配矩阵保存20×8=160格cov、覆盖度合计、可达容量上限与r1；"
        "六维匹配指标与合作分层保存r1-r6、W、分层与互动指标引用；"
        "投放人群包与预算分配保存8段预算与16个达人×人群组合明细；"
        "口径参数与判定说明保存权重、阈值、品牌基准、细分人群用户与竞品权重；"
        "统计与核验保存分层闭合、行和闭合、压线判例与预算勾稽。该底稿是年货节"
        "达人建联排期与预算审批的执行依据，压缩会丢失证据链。"),
    "steps": [
        "锁定口径：以附件01/05为准——8个细分人群=育儿阶段×年龄段互斥组合，"
        "六维指标公式与权重（0.40/0.12×5）、分层阈值（0.89/0.82/0.75闭区间）、"
        "人群包规则（W≥0.60且cov≥0.08，cov降序/W降序/编码升序取前2名）、"
        "预算800万元按私域用户占比分段、按cov占比分人",
        "构建达人×细分人群匹配矩阵：按附件03粉丝画像计算20×8=160格cov覆盖度，"
        "复核各达人目标阶段边际、核心年龄边际与类型cov区间约束",
        "计算六维指标r1-r6与加权分W：r1=Σcov÷min(阶段边际和,年龄边际和)，"
        "r2-r6按品牌基准归一化，W=Σ权重×r保留4位小数",
        "合作优先级分层：S≥0.89/A≥0.82/B≥0.75闭区间，输出各级人数与名单，"
        "核验W=0.8900/0.8200/0.7500三档压线判例",
        "投放人群包筛选与预算分配：每细分人群取达标达人前2名，800万元按私域用户"
        "占比分段（末段取尾差）、按cov占比分人（末位取尾差），合计恰=800.00万",
        "压线与缺失判例核验：cov=0.08覆盖度压线格、粉丝量100万腰部下限、"
        "KOL-17搜索指数缺失不参与评分仅备注",
        "统计与核验：分层人数=20、权重合计=1、画像各维度行和闭合、人群包组合=16、"
        "预算合计=800.00万、闭合差=0，全部以活公式呈现",
    ],
    "golden": _golden,
    "deliverable": "棉朵BloomBaby_年货节达人受众匹配度分析底稿.xlsx（deliverables/，7个工作表：匹配结论总览/达人×细分人群匹配矩阵/六维匹配指标与合作分层/达人粉丝画像底表/投放人群包与预算分配/口径参数与判定说明/统计与核验，真实公式含OOXML缓存）",
    "rubrics": [
        ["达人×细分人群匹配矩阵与cov联合分布", "输出20×8=160格cov覆盖度矩阵及cov合计/可达容量上限/r1；cov为该达人粉丝中属于该细分人群（育儿阶段×年龄段互斥组合）的联合占比，满足各达人目标阶段边际、核心年龄边际与非负约束", "cov是本题唯一达人×人群联合分布，是r1与人群包入选的第一性依据；只按边际独立假设相乘会系统性高估联合占比，必须按画像分布做联合分配并受边际钳制", "附件02细分人群定义；附件03粉丝画像明细；交付物匹配矩阵B4:I23与画像底表", "cov保留6位小数；cov合计=r1分子；容量=min(目标阶段边际和,核心年龄边际和)；容差±0.000001", "cov口径可用联合占比或条件占比，但必须在底稿中声明且与r1公式一致；边际约束容差±0.000001", "cov由边际独立相乘得出、出现负值或超出边际、矩阵缺行缺列、cov合计与画像不符仍声称闭合"],
        ["六维指标公式正确性", "r1=Σcov÷可达容量上限封顶1；r2=min(1,25-39岁占比合计÷0.83)；r3=min(1,一线+新一线占比÷0.65)；r4=Σmin(消费力分布,品牌基准)；r5=min(1,母婴好物标签占比÷0.32)；r6=1-Σ(竞品权重×重叠率)", "六维指标各有归一化基准：r2/r3/r5除以品牌基准并封顶1，r4用分布交集而非重叠率，r6用竞品权重0.45/0.33/0.22加权；分母必须引用品牌基准而非达人自身分布", "附件05指标口径；附件02品牌基准；交付物六维指标表F:K列与口径参数表", "指标保留6位小数；基准值0.83/0.65/0.32与竞品权重合计=1；容差±0.000001", "归一化封顶方式可不同（如不封顶），但须与附件05口径一致；r4可用等价的分布交集算法", "r2-r5漏除以品牌基准、r4误用重叠率、r6漏加权或权重合计≠1、指标保留位数不足"],
        ["加权匹配分与合作分层", "W=0.40×r1+0.12×(r2+r3+r4+r5+r6)保留4位小数；S≥0.89/A≥0.82/B≥0.75/C级以下，阈值判定为闭区间；分层人数S5/A7/B5/C3", "人群重合度r1是唯一联合分布指标故权重最高0.40，其余五维各0.12；分层阈值为本次年货节专项口径，恰等于阈值归入较高档", "附件05权重与阈值；交付物六维指标表L:M列", "W范围0.6800~0.9502；分层5/7/5/3；容差±0.0001", "权重分配可在说明中论证调整，但本底稿以附件05口径为准；分层边界可为左闭右开或全闭，但须全表一致", "权重合计≠1、W保留位数不足、阈值用开区间导致压线档错分、分层人数与W列不符"],
        ["压线判例与边界处理", "KOL-18 W=0.8900恰达S级下限、KOL-01 W=0.8200恰达A级下限、KOL-07 W=0.7500恰达B级下限；KOL-05×S2覆盖度恰=0.080000达标入选S2人群包；KOL-16粉丝量恰=100.0万按腰部口径；KOL-17母婴搜索行为指数缺失不参与评分仅备注", "边界值是本题的判定质量门禁：闭区间归入较高档、cov≥0.08含恰压线、粉丝量分层下限含等值、缺失指标不得以0或均值填充", "交付物六维指标表、匹配矩阵、画像底表、统计与核验表", "W三档压线值与cov=0.080000须精确命中；粉丝量=100.0；容差0", "压线处理口径可不同，但必须全表一致且在口径参数表声明", "压线值被四舍五入跨档、cov=0.08被判为不达标、KOL-17缺失被填0参与评分、粉丝量100万被误判头部"],
        ["投放人群包筛选规则", "每细分人群取W≥0.60且该人群cov≥0.08的达人，按cov降序、W降序、达人编码升序取前2名；8个细分人群全部形成包，共16个达人×人群组合", "人群包规则把全量匹配分落到可执行投放单元：双门槛过滤低质达人，排序键保证结果唯一可复算；每段最多2名控制合作复杂度", "附件05人群包规范；交付物投放人群包成员明细A16:L31", "组合数16；每段≤2名；入选者W≥0.60且cov≥0.08逐格可验", "排序键顺序可调整但须保证唯一性并在规范中声明；入选人数上限可为参数化", "未达双门槛仍入选、排序不唯一导致结果不可复算、人群包漏覆盖某细分人群、组合数≠16"],
        ["预算分配与闭合", "800.00万元按可投放细分人群私域用户数占比分段（末段取尾差闭合800.00万），段内按入选达人cov占比分到人（末位取尾差）；段预算合计=成员预算合计=800.00万，闭合差=0", "预算分配是本题的算术闭合核心：分段按用户规模保证人群权重，分人按cov占比保证匹配度权重；尾差法保证分位不丢分，闭合差必须为0", "交付物投放人群包与预算分配A4:E12与K列；口径参数表B20与E52:E60", "段预算合计=800.00、成员预算合计=800.00、闭合差=0；容差±0.005", "分配权重可用用户数或GMV等其他规模口径，但须与附件01/02一致；取整方式可为四舍五入或尾差，但须全表一致且闭合", "预算合计≠800万、段预算与成员预算不闭合、分人未按cov占比、出现负预算或超支"],
        ["画像底表完整性", "达人粉丝画像底表保存20人×40列全量画像：性别/年龄5档/育儿阶段5档/城市4档/消费力5档/兴趣标签6类/竞品重叠3家/互动与搜索指标；各维度占比为小数6位、同行各维度合计=1，KOL-17搜索指数留空并备注", "画像底表是全部指标的唯一数据源：分布行和=1保证占比口径自洽，缺失值留空并标注而非填充，保证下游公式可独立复算", "附件03粉丝画像明细；交付物达人粉丝画像底表4:23行", "20行×40列齐全；各维度行和=1（容差±0.000001）；KOL-17 AM列为空", "画像字段可增补（如新增细分标签），但现有字段不得缺失或改义；占比精度可为6位小数", "画像缺行缺列、分布行和≠1、缺失值被填0或均值、画像字段与附件03口径不一致"],
        ["统计核验与公式实算", "统计与核验表以活公式覆盖：候选达人数=20、权重合计=1、分层人数闭合=20、画像五维行和闭合=20、cov=0.08压线格=1、W三档压线判例、粉丝量判例、搜索缺失判例、人群包组合=16、预算合计=800.00万、闭合差=0、全部闭合判定", "闭合核验是可审计底稿的硬要求：多层汇总必须逐级勾稽，判例格必须可定位复核，任何差异都说明公式或口径断裂", "交付物统计与核验表；匹配结论总览", "全部核验项判定为预期值；差异容差≤0.005；行数与组合数精确", "核验项可增补但上述闭合项必须覆盖；判例定位可用单元格引用或文字说明", "存在非零勾稽差、合计漏加区域、判例无法定位仍声称闭合、核验表为静态数字而非公式"],
        ["报告完整性与可复算性", "交付物含匹配结论总览/匹配矩阵/六维指标分层/画像底表/人群包预算/口径参数/统计核验7表，参数单一来源（口径参数表），关键数字可由附件独立复算", "完整底稿让投放团队可下钻到人群与达人：口径参数表是公式唯一数据源，结论总览只做汇总引用；附件只含输入不含结果", "交付物全部工作表；附件01-05", "7表齐全；关键合计与stats.json一致；附件不泄露匹配结果", "表结构可调整但须覆盖参数/画像/矩阵/指标/分层/人群包/核验七类信息", "缺表、结论数字无来源、参数散落多处不可溯源、附件中出现匹配结果或分层名单"],
        ["投放洞察与执行建议（加分项）", "在匹配矩阵与人群包基础上识别：S级达人对目标人群的覆盖强项与短板细分人群、C级达人不进入本轮人群包的原因、cov压线达人（KOL-05×S2）的边际风险、KOL-17数据缺失对其分层置信度的影响，并给出年货节投放节奏与达人组合建议", "优秀答案不止算数：把匹配结果转化为可执行的投放组合与风险提示——强弱互补组合、压线判例的复核建议、缺失数据达人标注观察，直接服务年货节排期", "交付物匹配结论总览关键结论区；投放人群包成员明细；统计与核验表", "洞察须由底稿数据支撑并与16个人群包组合一一对应；不虚构附件外数据", "洞察方向可不同（如按平台/类型/粉丝量分层给建议），但须有数据出处", "只给分层表无分析、建议与人群包脱节、编造附件未提供的参数或虚构达人数据"],
    ],
    "online": False,
    "difficulty": "high",
    "position": "达人受众匹配分析专家",
}
with open(os.path.join(TMP, "spec.json"), "w", encoding="utf-8") as fo:
    json.dump(spec, fo, ensure_ascii=False, indent=1)
print("spec.json written; golden_len=", len(_golden))
print("ALL DONE")
