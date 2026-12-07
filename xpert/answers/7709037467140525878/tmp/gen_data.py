#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037467140525878 销售与运营计划工作流 > 汇总渠道需求计划（P2，meta_hit=false）
场景：棉朵BloomBaby 常规渠道需求汇总——天猫/京东/抖音/私域/跨境五渠道
      2025-12~2026-03 四个归集月 × 7 品类月度需求归集、渠道间需求结构分析、
      需求波动识别（环比±20%阈值）、汇总口径核对（台账金额勾稽+多级闭合）。
      与同波 T4 大促渠道需求专项（618/双11峰值预测）区隔：本题为常态月度归集。
产出：attachments/ 5 份 xlsx + deliverables/ 1 份含真实 Excel 公式与 OOXML 缓存值的 xlsx + tmp/stats.json
"""
import json
import os
import random
import sys
import zipfile
import xml.etree.ElementTree as ET
from collections import defaultdict
from datetime import date
from decimal import Decimal, ROUND_HALF_UP

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))
from xlsx_common import autowidth, wrap_all  # noqa: E402

TID = "7709037467140525878"
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
TMP = HERE
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ENTITY = "棉朵BloomBaby"
LEGAL_ENTITY = "棉朵（上海）母婴科技有限公司"
PERIOD_MONTHS = ["2025-12", "2026-01", "2026-02", "2026-03"]   # 4 个归集月
N_MONTHS = len(PERIOD_MONTHS)
REPORT_DATE = date(2026, 4, 10)
REVIEW_DATE = date(2026, 4, 20)

WAVE_HIGH = Decimal("0.20")     # |环比需求增长率|>20% 判需求波动（恰=±20% 判平稳，低档）

# ============================================================
# 一、样式、公式缓存与通用写表工具（沿用近期包同一实现）
# ============================================================
HDR_FILL = PatternFill("solid", fgColor="1F4E78")
HDR_FONT = Font(color="FFFFFF", bold=True, size=10)
TITLE_FONT = Font(bold=True, size=12, color="1F4E78")
NOTE_FONT = Font(italic=True, size=9, color="595959")
THIN = Border(left=Side(style="thin", color="D9D9D9"), right=Side(style="thin", color="D9D9D9"),
              top=Side(style="thin", color="D9D9D9"), bottom=Side(style="thin", color="D9D9D9"))
FORMULA_CACHE = {}

NUM2_FMT = "#,##0.00"
INT_FMT = "#,##0"
PCT6_FMT = "0.000000%"


def D(x):
    return Decimal(str(x))


def q2(x):
    return Decimal(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def q6(x):
    return Decimal(x).quantize(Decimal("0.000001"), rounding=ROUND_HALF_UP)


def fnum(x):
    return float(x) if isinstance(x, Decimal) else x


def pct6_ratio(a, b):
    return float(q6(D(a) / D(b))) if b else 0.0


def mom_ratio(cur, prev):
    """环比增长率（小数，6位小数）；prev<=0 返回 None。"""
    if not prev or prev <= 0:
        return None
    return float(q6(D(cur) / D(prev) - 1))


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
            if (cdate - date(1899, 12, 30)).days != exp:
                errors.append(f"{sheet}!{coord} 缓存 {cval!r} != Excel serial {exp!r}")
        elif cval != exp:
            errors.append(f"{sheet}!{coord} 缓存 {cval!r} != {exp!r}")
    return errors

# ============================================================
# 二、渠道、品类、归集月与经营数据
# ============================================================
# 渠道：code, 名称, 渠道类型, 覆盖范围, 结算口径说明
CHANNELS = [
    ("CH-TM", "天猫旗舰店", "平台电商", "天猫旗舰店店铺货架与直播间",
     "平台结算价（GMV口径，不含平台佣金扣点）"),
    ("CH-JD", "京东自营旗舰店", "平台电商", "京东自营旗舰店",
     "平台结算价（GMV口径，不含平台佣金扣点）"),
    ("CH-DY", "抖音商城", "内容电商", "抖音商城货架与直播渠道",
     "平台结算价（GMV口径，不含平台佣金扣点）"),
    ("CH-PV", "私域渠道", "社群电商", "微信小程序商城+社群会员（不含线下门店POS）",
     "私域成交价（会员折扣后口径）"),
    ("CH-CB", "跨境渠道", "海外电商", "Amazon与TikTok Shop海外站",
     "跨境结算价（已折算CNY，本表不再二次换算）"),
]
CH_BY_CODE = {c[0]: c for c in CHANNELS}
CH_CODES = [c[0] for c in CHANNELS]

# 品类：code, 名称（沿用商品中心标准品类口径）
CATS = [
    ("DIAPER", "纸尿裤与湿巾"),
    ("CARE", "婴童洗护"),
    ("FEED", "喂养用品"),
    ("SLEEP", "寝居用品"),
    ("APPAREL", "棉品服饰"),
    ("TOY", "益智玩具"),
    ("MATER", "孕产用品"),
]
CAT_BY_CODE = {c[0]: c for c in CATS}
CAT_CODES = [c[0] for c in CATS]

# 渠道月度需求总量目标（件）：常态月度归集口径，合计逐月闭合
# TM 2026-03 恰=+20.000% 压线判平稳（135000→162000）
CH_MONTH_QTY = {
    "CH-TM": {"2025-12": 156000, "2026-01": 150000, "2026-02": 135000, "2026-03": 162000},
    "CH-JD": {"2025-12": 124800, "2026-01": 121000, "2026-02": 111000, "2026-03": 138000},
    "CH-DY": {"2025-12": 88400,  "2026-01": 90000,  "2026-02": 65000,  "2026-03": 125000},
    "CH-PV": {"2025-12": 78000,  "2026-01": 78000,  "2026-02": 74000,  "2026-03": 76000},
    "CH-CB": {"2025-12": 72800,  "2026-01": 74000,  "2026-02": 76000,  "2026-03": 77000},
}
MO_TOTAL_QTY = {m: sum(CH_MONTH_QTY[c][m] for c in CH_CODES) for m in PERIOD_MONTHS}
GRAND_QTY = sum(MO_TOTAL_QTY.values())
assert MO_TOTAL_QTY == {"2025-12": 520000, "2026-01": 513000,
                        "2026-02": 461000, "2026-03": 578000}, MO_TOTAL_QTY
assert GRAND_QTY == 2072000

# 渠道×品类基期结构权重（每渠道合计=1）
CH_CAT_W = {
    "CH-TM": {"DIAPER": 0.24, "CARE": 0.16, "FEED": 0.15, "SLEEP": 0.12,
              "APPAREL": 0.12, "TOY": 0.09, "MATER": 0.12},
    "CH-JD": {"DIAPER": 0.28, "CARE": 0.18, "FEED": 0.15, "SLEEP": 0.10,
              "APPAREL": 0.08, "TOY": 0.07, "MATER": 0.14},
    "CH-DY": {"DIAPER": 0.16, "CARE": 0.12, "FEED": 0.12, "SLEEP": 0.15,
              "APPAREL": 0.18, "TOY": 0.15, "MATER": 0.12},
    "CH-PV": {"DIAPER": 0.26, "CARE": 0.16, "FEED": 0.17, "SLEEP": 0.11,
              "APPAREL": 0.07, "TOY": 0.06, "MATER": 0.17},
    "CH-CB": {"DIAPER": 0.20, "CARE": 0.12, "FEED": 0.16, "SLEEP": 0.18,
              "APPAREL": 0.14, "TOY": 0.12, "MATER": 0.08},
}
for c in CH_CODES:
    assert abs(sum(CH_CAT_W[c].values()) - 1.0) < 1e-9, c

# 品类月度季节系数（2025-12 / 2026-01 / 2026-02 / 2026-03）
CAT_MONTH_F = {
    "DIAPER":  [1.00, 0.99, 0.97, 1.03],
    "CARE":    [1.00, 1.00, 0.96, 1.02],
    "FEED":    [1.00, 0.97, 0.86, 1.08],
    "SLEEP":   [1.00, 1.01, 1.00, 0.88],
    "APPAREL": [1.00, 0.95, 0.93, 1.22],
    "TOY":     [1.00, 0.96, 0.99, 1.10],
    "MATER":   [1.00, 0.98, 0.97, 1.05],
}
MI = {m: i for i, m in enumerate(PERIOD_MONTHS)}

# 渠道×品类结算均价：品类基准价 × 渠道系数，保留2位（全期恒定）
CAT_BASE_PRICE = {"DIAPER": Decimal("52.00"), "CARE": Decimal("68.00"),
                  "FEED": Decimal("88.00"), "SLEEP": Decimal("210.00"),
                  "APPAREL": Decimal("105.00"), "TOY": Decimal("62.00"),
                  "MATER": Decimal("135.00")}
CH_PRICE_F = {"CH-TM": Decimal("1.00"), "CH-JD": Decimal("0.97"),
              "CH-DY": Decimal("0.94"), "CH-PV": Decimal("0.88"),
              "CH-CB": Decimal("1.15")}
PRICE = {(c, k): q2(CAT_BASE_PRICE[k] * CH_PRICE_F[c]) for c in CH_CODES for k in CAT_CODES}

# ============================================================
# 三、渠道×品类×月份需求件数矩阵生成（最大余数法，行合计=渠道月度目标）
# ============================================================
def largest_remainder(total, keys, weights):
    """total(int) 按 weights 字典按 keys 顺序分摊，行合计精确=total。"""
    wsum = sum(D(str(weights[k])) for k in keys)
    raw = {k: D(total) * D(str(weights[k])) / wsum for k in keys}
    floors = {k: int(raw[k]) for k in keys}
    rem = int(total) - sum(floors.values())
    # 按小数余数降序分配剩余件数；sorted 稳定，同分保持 keys 原序
    order = sorted(keys, key=lambda k: raw[k] - floors[k], reverse=True)
    for k in order[:rem]:
        floors[k] += 1
    assert sum(floors.values()) == int(total)
    return floors


def gen_qty_matrix():
    """Q[c][k][m] 需求件数。先按渠道×月份目标+品类权重×季节系数分摊。"""
    Q = {}
    for c in CH_CODES:
        for m in PERIOD_MONTHS:
            mi = MI[m]
            weights = {k: CH_CAT_W[c][k] * CAT_MONTH_F[k][mi] for k in CAT_CODES}
            row = largest_remainder(CH_MONTH_QTY[c][m], CAT_CODES, weights)
            for k in CAT_CODES:
                Q[(c, k, m)] = row[k]
            assert sum(Q[(c, k, m)] for k in CAT_CODES) == CH_MONTH_QTY[c][m]
    return Q


QTY = gen_qty_matrix()

# ---- 边界判例工程：恰=±20% 环比（调剂同渠道×月份行内品类份额，不动渠道月度目标）----
def transfer(c, m, src_k, dst_k, amount):
    """在 (渠道c,月份m) 行内把 amount 件从 src_k 调给 dst_k。"""
    assert QTY[(c, src_k, m)] - amount > 0, (c, m, src_k, amount)
    assert QTY[(c, dst_k, m)] + amount > 0
    QTY[(c, src_k, m)] -= amount
    QTY[(c, dst_k, m)] += amount


def set_cell_qty(c, k, m, target):
    """把 (c,k,m) 调到 target，差额由该行内权重最大的其他品类吸收。"""
    cur = QTY[(c, k, m)]
    delta = target - cur
    if delta == 0:
        return
    # 选吸收方：同 (c,m) 行内非 k 的最大件数品类
    others = [x for x in CAT_CODES if x != k]
    donor = max(others, key=lambda x: QTY[(c, x, m)])
    if delta > 0:
        # 目标格增加：从 donor 减少
        transfer(c, m, donor, k, delta)
    else:
        # 目标格减少：给 donor 增加（等价 donor->k 反向）
        transfer(c, m, k, donor, -delta)
    assert QTY[(c, k, m)] == target


# ---- 边界判例工程：恰=±20% 环比（调剂同渠道×月份行内品类份额，不动渠道月度目标）----
tune_log = []
# T1: CB×MATER 2026-02→2026-03 恰=+20.000%（5000→6000）
nat = QTY[("CH-CB", "MATER", "2026-02")]
base = int(round(nat / 100.0)) * 100
if base % 5:
    base += 5 - base % 5
feb_t = max(base, 5000)
mar_t = feb_t * 6 // 5
assert mar_t * 5 == feb_t * 6
set_cell_qty("CH-CB", "MATER", "2026-02", feb_t)
set_cell_qty("CH-CB", "MATER", "2026-03", mar_t)
tune_log.append(("CH-CB", "MATER", "2026-02", feb_t, "2026-03", mar_t, "exact_plus_20pct"))

# T2: CB×CARE 2025-12→2026-01 恰=-20.000%（取整百基数，1月=12月×4/5）
nat_d = QTY[("CH-CB", "CARE", "2025-12")]
base_d = int(round(nat_d / 100.0)) * 100
dec_t = max(base_d, 8000)
jan_t = dec_t * 4 // 5
assert jan_t * 5 == dec_t * 4
set_cell_qty("CH-CB", "CARE", "2025-12", dec_t)
set_cell_qty("CH-CB", "CARE", "2026-01", jan_t)
tune_log.append(("CH-CB", "CARE", "2025-12", dec_t, "2026-01", jan_t, "exact_minus_20pct"))

# T3: TM 渠道层 2026-02→2026-03 恰=+20.000% 已由 CH_MONTH_QTY 构造保证
# 校验 T1/T2 环比确实恰为 ±0.2
assert mom_ratio(mar_t, feb_t) == 0.2, mom_ratio(mar_t, feb_t)
assert mom_ratio(jan_t, dec_t) == -0.2, mom_ratio(jan_t, dec_t)
print("tuned cells:", tune_log)

# ============================================================
# 四、台账明细记录生成（140条 = 5渠道×7品类×4月份）
# ============================================================
SOURCE_TXT = "渠道月度需求计划表"
NOTE_BY_CH = {
    "CH-TM": "天猫旗舰店月度需求计划归集",
    "CH-JD": "京东自营月度需求计划归集",
    "CH-DY": "抖音商城月度需求计划归集",
    "CH-PV": "私域小程序+社群月度需求计划归集",
    "CH-CB": "跨境渠道月度需求计划归集（CNY结算口径）",
}

all_records = []
seq = 0
for c in CH_CODES:
    cname = CH_BY_CODE[c][1]
    for m in PERIOD_MONTHS:
        for k in CAT_CODES:
            kname = CAT_BY_CODE[k][1]
            qty = QTY[(c, k, m)]
            price = PRICE[(c, k)]
            calc_amt = q2(D(qty) * price)
            seq += 1
            all_records.append(dict(
                rid=f"DQ-{seq:04d}", ch=c, ch_name=cname, cat=k, cat_name=kname,
                month=m, qty=qty, price=price, calc_amt=calc_amt,
                reg_amt=calc_amt, diff=Decimal("0"),
                source=SOURCE_TXT, note=NOTE_BY_CH[c]))
N_RECORDS = len(all_records)
assert N_RECORDS == len(CH_CODES) * len(CATS) * N_MONTHS == 140
# 每渠道28条、每品类20条、每渠道×品类4条、每月35条
assert len({r['ch'] for r in all_records}) == 5
from collections import Counter
assert Counter(r['ch'] for r in all_records) == {c: 28 for c in CH_CODES}
assert Counter(r['cat'] for r in all_records) == {k: 20 for k in CAT_CODES}
assert Counter(r['month'] for r in all_records) == {m: 35 for m in PERIOD_MONTHS}
assert Counter((r['ch'], r['cat']) for r in all_records) == {(c, k): 4 for c in CH_CODES for k in CAT_CODES}

# ---- 台账金额勾稽判例：植入1条登记金额差错（数字换位），其余勾稽差=0 ----
def plant_discrepancy():
    """找一条金额合适的记录，把登记金额末两位整数数字换位制造差异（个位↔十位）。"""
    cands = [r for r in all_records
             if r['calc_amt'] >= Decimal('100000') and r['calc_amt'] <= Decimal('5000000')]
    for r in cands:
        s = f"{r['calc_amt']:.2f}".replace('.', '')
        digits = list(s)
        # 末两位为分；交换倒数第3、4位（整数部分的十位与个位）
        i, j = len(digits) - 4, len(digits) - 3
        if i < 0 or not digits[i].isdigit() or not digits[j].isdigit():
            continue
        d2 = digits[:]
        d2[i], d2[j] = d2[j], d2[i]
        new_s = ''.join(d2)
        try:
            new_amt = Decimal(new_s[:-2] + '.' + new_s[-2:])
        except Exception:
            continue
        diff = new_amt - r['calc_amt']
        if new_amt <= 0 or diff == 0:
            continue
        if abs(diff) < Decimal('10') or abs(diff) > r['calc_amt'] * Decimal('0.02'):
            continue
        r['reg_amt'] = q2(new_amt)
        r['diff'] = q2(r['reg_amt'] - r['calc_amt'])
        return r
    return None


PLANTED = plant_discrepancy()
assert PLANTED is not None, "未找到可植入差错的记录"
N_DISC = sum(1 for r in all_records if r['diff'] != 0)
assert N_DISC == 1
DISC_DIFF_SUM = q2(sum(r['diff'] for r in all_records))
assert DISC_DIFF_SUM == PLANTED['diff'] != 0
print("planted discrepancy:", PLANTED['rid'], PLANTED['calc_amt'], "->",
      PLANTED['reg_amt'], "diff", PLANTED['diff'])

# ============================================================
# 五、多维聚合（渠道/品类/渠道×品类/月份）与环比、波动判定
# ============================================================
def agg_qty(c=None, k=None, m=None):
    return sum(r['qty'] for r in all_records
               if (c is None or r['ch'] == c) and (k is None or r['cat'] == k)
               and (m is None or r['month'] == m))


def agg_amt_calc(c=None, k=None, m=None):
    return q2(sum(r['calc_amt'] for r in all_records
                  if (c is None or r['ch'] == c) and (k is None or r['cat'] == k)
                  and (m is None or r['month'] == m)))


def agg_reg(c=None, k=None, m=None):
    return q2(sum(r['reg_amt'] for r in all_records
                  if (c is None or r['ch'] == c) and (k is None or r['cat'] == k)
                  and (m is None or r['month'] == m)))


# 渠道×月份件数/金额
CH_MO_QTY = {(c, m): agg_qty(c=c, m=m) for c in CH_CODES for m in PERIOD_MONTHS}
CH_MO_AMT = {(c, m): agg_amt_calc(c=c, m=m) for c in CH_CODES for m in PERIOD_MONTHS}
# 品类×月份
CAT_MO_QTY = {(k, m): agg_qty(k=k, m=m) for k in CAT_CODES for m in PERIOD_MONTHS}
CAT_MO_AMT = {(k, m): agg_amt_calc(k=k, m=m) for k in CAT_CODES for m in PERIOD_MONTHS}
# 月度合计
MO_QTY = {m: agg_qty(m=m) for m in PERIOD_MONTHS}
MO_AMT = {m: agg_amt_calc(m=m) for m in PERIOD_MONTHS}
MO_CNT = {m: sum(1 for r in all_records if r['month'] == m) for m in PERIOD_MONTHS}
# 渠道/品类合计
CH_TOT_QTY = {c: agg_qty(c=c) for c in CH_CODES}
CH_TOT_AMT = {c: agg_amt_calc(c=c) for c in CH_CODES}
CAT_TOT_QTY = {k: agg_qty(k=k) for k in CAT_CODES}
CAT_TOT_AMT = {k: agg_amt_calc(k=k) for k in CAT_CODES}
# 渠道×品类
CC_QTY = {(c, k): agg_qty(c=c, k=k) for c in CH_CODES for k in CAT_CODES}
CC_AMT = {(c, k): agg_amt_calc(c=c, k=k) for c in CH_CODES for k in CAT_CODES}

TOTAL_QTY_ALL = agg_qty()
TOTAL_AMT_ALL = agg_amt_calc()
TOTAL_REG_ALL = agg_reg()
assert TOTAL_QTY_ALL == GRAND_QTY
assert q2(sum(CH_MO_QTY.values())) == TOTAL_QTY_ALL
assert q2(sum(CAT_MO_QTY.values())) == TOTAL_QTY_ALL
assert q2(sum(CC_QTY.values())) == TOTAL_QTY_ALL
assert q2(sum(MO_QTY.values())) == TOTAL_QTY_ALL
assert q2(sum(CH_TOT_AMT.values())) == TOTAL_AMT_ALL
assert q2(sum(CAT_TOT_AMT.values())) == TOTAL_AMT_ALL
assert q2(sum(CC_AMT.values())) == TOTAL_AMT_ALL
assert q2(sum(MO_AMT.values())) == TOTAL_AMT_ALL
# 渠道月度目标闭合
for c in CH_CODES:
    for m in PERIOD_MONTHS:
        assert CH_MO_QTY[(c, m)] == CH_MONTH_QTY[c][m]

# ---- 环比与波动判定 ----
def transitions():
    """返回 [(期次, 当月, 上月)]，期次1=2025-12→2026-01 等。"""
    return [(PERIOD_MONTHS[i], PERIOD_MONTHS[i - 1]) for i in range(1, N_MONTHS)]


def wave_verdict(rate):
    """rate 为小数环比；恰=±20% 判平稳（严格大于才波动）。"""
    if rate is None:
        return "—"
    return "需求波动" if abs(D(rate)) > WAVE_HIGH else "平稳"


TRANS = transitions()
# 渠道级环比
CH_MOM = {(c, cur): mom_ratio(CH_MO_QTY[(c, cur)], CH_MO_QTY[(c, prev)])
          for c in CH_CODES for cur, prev in TRANS}
CH_WAVE = {c: any(wave_verdict(CH_MOM[(c, cur)]) == "需求波动" for cur, _ in TRANS)
           for c in CH_CODES}
# 品类级环比
CAT_MOM = {(k, cur): mom_ratio(CAT_MO_QTY[(k, cur)], CAT_MO_QTY[(k, prev)])
           for k in CAT_CODES for cur, prev in TRANS}
CAT_WAVE = {k: any(wave_verdict(CAT_MOM[(k, cur)]) == "需求波动" for cur, _ in TRANS)
            for k in CAT_CODES}
# 公司级环比
MO_MOM = {cur: mom_ratio(MO_QTY[cur], MO_QTY[prev]) for cur, prev in TRANS}
# 渠道×品类格级环比
CC_MOM = {(c, k, cur): mom_ratio(QTY[(c, k, cur)], QTY[(c, k, prev)])
          for c in CH_CODES for k in CAT_CODES for cur, prev in TRANS}
CC_MAX_ABS = {(c, k): max(abs(D(CC_MOM[(c, k, cur)])) for cur, _ in TRANS)
              for c in CH_CODES for k in CAT_CODES}
CC_WAVE_CNT = {(c, k): sum(1 for cur, _ in TRANS
                           if wave_verdict(CC_MOM[(c, k, cur)]) == "需求波动")
               for c in CH_CODES for k in CAT_CODES}
CC_WAVE = {key: CC_WAVE_CNT[key] > 0 for key in CC_WAVE_CNT}

# 判定汇总打印
print("== 渠道环比/判定 ==")
for c in CH_CODES:
    moms = {cur: CH_MOM[(c, cur)] for cur, _ in TRANS}
    print(f"  {c} {CH_BY_CODE[c][1]}: {moms} -> {'波动' if CH_WAVE[c] else '平稳'}")
print("== 品类环比/判定 ==")
for k in CAT_CODES:
    moms = {cur: CAT_MOM[(k, cur)] for cur, _ in TRANS}
    print(f"  {k} {CAT_BY_CODE[k][1]}: {moms} -> {'波动' if CAT_WAVE[k] else '平稳'}")
print("== 公司环比 ==", MO_MOM)
wave_cells = [key for key in CC_WAVE if CC_WAVE[key]]
print(f"== 格级波动: {len(wave_cells)}/{len(CC_WAVE)} 格 ==")
for key in sorted(wave_cells):
    print("   ", key, {cur: CC_MOM[(key[0], key[1], cur)] for cur, _ in TRANS})

# 断言关键判定结构（供 spec/golden 引用）
assert CH_WAVE["CH-TM"] is False           # TM 平稳（Mar恰=+20%压线）
assert CH_WAVE["CH-JD"] is True            # JD Mar +24.3% 波动
assert CH_WAVE["CH-DY"] is True            # DY Feb/Mar 双向波动
assert CH_WAVE["CH-PV"] is False
assert CH_WAVE["CH-CB"] is False
assert CH_MOM[("CH-TM", "2026-03")] == 0.2  # 恰压线
assert wave_verdict(CH_MOM[("CH-TM", "2026-03")]) == "平稳"
assert CAT_WAVE["SLEEP"] is False          # SLEEP 全期平稳品类
assert CAT_WAVE["APPAREL"] is True
assert CAT_WAVE["FEED"] is True
# 边界格判定
assert wave_verdict(CC_MOM[("CH-CB", "MATER", "2026-03")]) == "平稳"   # 恰+20%
assert wave_verdict(CC_MOM[("CH-CB", "CARE", "2026-01")]) == "平稳"    # 恰-20%
assert CC_MOM[("CH-CB", "MATER", "2026-03")] == 0.2
assert CC_MOM[("CH-CB", "CARE", "2026-01")] == -0.2
# 全矩阵恰=±20% 的格级环比只能是两条调剂判例（渠道级 TM 另计）
_exact_cells = [(key, cur) for key in CC_WAVE_CNT for cur, _ in TRANS
                if CC_MOM[(key[0], key[1], cur)] in (0.2, -0.2)]
assert sorted(_exact_cells) == sorted([(("CH-CB", "MATER"), "2026-03"),
                                       (("CH-CB", "CARE"), "2026-01")]), _exact_cells
_exact_ch = [(c, cur) for c in CH_CODES for cur, _ in TRANS
             if CH_MOM[(c, cur)] in (0.2, -0.2)]
assert _exact_ch == [("CH-TM", "2026-03")], _exact_ch

# ============================================================
# 六、附件01 渠道需求汇总任务总账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "渠道清单"
ch_rows = [[c[0], c[1], c[2], c[3], c[4]] for c in CHANNELS]
write_table(ws, 1, ["渠道编码", "渠道名称", "渠道类型", "覆盖范围", "结算口径"], ch_rows,
            widths=[10, 18, 10, 40, 52],
            title=f"{ENTITY} · 附件01 渠道需求汇总渠道清单（{len(CHANNELS)}个渠道）",
            notes=["口径：本次归集覆盖5个常态销售渠道；私域渠道仅含微信小程序商城与社群会员，不含线下门店POS；跨境渠道金额已折算CNY，本表不再二次换算。"])
ws2 = wb.create_sheet("品类清单")
cat_rows = [[k, CAT_BY_CODE[k][1], "月度滚动归集", "纳入本期需求归集"] for k in CAT_CODES]
write_table(ws2, 1, ["品类编码", "品类名称", "归集频率", "归集状态"], cat_rows,
            widths=[10, 14, 14, 16],
            title=f"{ENTITY} · 附件01 品类清单（{len(CATS)}个品类）",
            notes=["口径：品类口径为商品中心标准品类，与渠道月度需求计划表一致。"])
ws3 = wb.create_sheet("归集任务")
task_rows = [
    ["归集期间", "2025-12 至 2026-03 共4个归集月（滚动月度归集）", "归集粒度", "渠道×品类×月份"],
    ["归集范围", f"{len(CHANNELS)}个渠道 × {len(CATS)}个品类 × {N_MONTHS}个归集月 = {N_RECORDS}条月度需求记录",
     "需求单位", "最小销售单位（件），整数"],
    ["归集依据", "各渠道月度需求计划表（附件03明细台账）", "金额口径", "需求金额=需求件数×结算均价，ROUND_HALF_UP保留2位"],
    ["复核节点", f"渠道自查{date(2026,4,3).isoformat()}→运营复核{date(2026,4,7).isoformat()}→计划部终审{REPORT_DATE.isoformat()}",
     "波动阈值", "|环比|>20%判需求波动，恰=±20%判平稳"],
    ["责任部门", "商品中心需求计划组牵长，销售运营部复核，财务共享中心口径复核", "交付要求", "结构化Excel核算底稿，关键指标用真实公式可复算"],
]
write_table(ws3, 1, ["项目", "内容", "项目", "内容"], task_rows,
            fmts={2: "yyyy-mm-dd"}, widths=[14, 72, 14, 44],
            title=f"{ENTITY} · 附件01 渠道需求月度归集任务总账",
            notes=["口径：本附件只提供归集范围与任务安排；金额与波动判定口径见附件02，明细数据见附件03，渠道基准见附件04，归集与判定规范见附件05。"])
wb.save(os.path.join(ATT, "附件01_渠道需求汇总任务总账.xlsx"))
print("att01 done")

# ============================================================
# 七、附件02 渠道需求口径与波动判定规范
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "口径定义"
cal_rows = [
    ["需求件数", "渠道月度需求计划表登记的最小销售单位件数（件/套/盒折算为件），取整数；0件记录不纳入归集"],
    ["结算均价", "该渠道该品类当月加权结算均价（元，保留2位小数），同一渠道×品类四个归集月均价恒定"],
    ["需求金额（复算口径）", "需求件数×结算均价，ROUND_HALF_UP保留2位（元）；为全部金额勾稽的权威口径"],
    ["台账登记金额", "渠道台账登记金额（元，保留2位小数）；必须与复算金额勾稽，差异≠0须逐条列明并按复算口径更正"],
    ["环比口径", "当月需求件数÷上月需求件数-1，保留6位小数；首个归集月2025-12无上月基期，环比列示“—”"],
    ["波动判定", "|环比|>20%判需求波动；恰=±20%按低档判平稳（严格大于才波动）；判定对象分渠道、品类、渠道×品类格三级"],
    ["占比口径", "各维度件数/金额占比=本期合计÷全公司合计，保留6位小数"],
    ["金额币种", "全部金额为CNY；跨境渠道已折算CNY不再二次换算；私域为会员折扣后成交口径"],
    ["恰压线规则", "金额与比率边界按闭区间低档判定；恰=阈值不升档"],
]
write_table(ws, 1, ["口径项目", "口径说明"], cal_rows, widths=[20, 110],
            title=f"{ENTITY} · 附件02 渠道需求口径定义",
            notes=["口径：复算金额为归集与勾稽的唯一权威口径；台账登记金额仅作核对依据，更正后不影响复算口径合计。"])
ws2 = wb.create_sheet("渠道范围界定")
scope_rows = [[c[0], c[1], c[2], c[3], c[4]] for c in CHANNELS]
write_table(ws2, 1, ["渠道编码", "渠道名称", "渠道类型", "纳入口径", "排除口径"],
            [[r[0], r[1], r[2], r[3],
              {"CH-PV": "不含线下门店POS与批发订单",
               "CH-CB": "不含未结算在途订单与退款挽回单",
               "CH-TM": "不含淘宝/天猫外其他平台",
               "CH-JD": "不含京东外卖/健康等非本品类业务",
               "CH-DY": "不含抖音本地生活与广告投放消耗"}[r[0]]]
             for r in scope_rows],
            widths=[10, 18, 10, 42, 44],
            title=f"{ENTITY} · 附件02 渠道范围界定",
            notes=["口径：渠道归属以需求计划表登记渠道为准；跨渠道串户记录按登记渠道归集并在备注列说明。"])
wb.save(os.path.join(ATT, "附件02_渠道需求口径与波动判定规范.xlsx"))
print("att02 done")

# ============================================================
# 八、附件03 渠道月度需求明细台账（140行输入事实）
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "需求明细台账"
rows = []
for r in all_records:
    rows.append([r["rid"], r["ch"], r["ch_name"], r["cat"], r["cat_name"], r["month"],
                 r["qty"], r["price"], r["reg_amt"], r["source"], r["note"]])
write_table(ws, 1,
            ["需求单号", "渠道编码", "渠道名称", "品类编码", "品类名称", "归集月份",
             "需求件数", "结算均价元", "台账登记金额元", "需求来源", "口径备注"],
            rows,
            fmts={7: INT_FMT, 8: NUM2_FMT, 9: NUM2_FMT},
            widths=[11, 10, 16, 10, 12, 11, 10, 12, 15, 20, 40],
            title=f"{ENTITY} · 附件03 渠道月度需求明细台账（{N_RECORDS}条，{N_MONTHS}个归集月）",
            notes=["口径：台账登记金额为渠道台账登记值；复算金额=需求件数×结算均价（ROUND_HALF_UP），二者勾稽差异须逐条核对。归集月份为2025-12至2026-03文本口径。"],
            bold_last=True)
ws2 = wb.create_sheet("字段口径")
fd_rows = [
    ["需求单号", "渠道端月度需求计划单号，全局唯一，按渠道+月份+品类排序编号"],
    ["渠道编码/名称", "5个归集渠道之一，与附件01渠道清单一致"],
    ["品类编码/名称", "7个标准品类之一，与附件01品类清单一致"],
    ["归集月份", "2025-12至2026-03四个归集月，文本口径"],
    ["需求件数", "该渠道该品类当月需求计划件数（最小销售单位，整数）"],
    ["结算均价", "该渠道该品类当月加权结算均价（元，2位小数），同渠道×品类四月恒定"],
    ["台账登记金额", "渠道台账登记金额（元，2位小数）；须与件数×均价勾稽"],
    ["需求来源", "渠道月度需求计划表归集口径"],
    ["口径备注", "渠道归集口径说明（私域/跨境特殊口径在此标注）"],
]
write_table(ws2, 1, ["字段", "口径说明"], fd_rows, widths=[16, 110],
            title=f"{ENTITY} · 附件03 需求明细台账字段口径")
wb.save(os.path.join(ATT, "附件03_渠道月度需求明细台账.xlsx"))
print("att03 done")

# ============================================================
# 九、附件04 渠道经营基准数据
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "渠道基准数据"
base_rows = [
    ["CH-TM", "天猫旗舰店", "平台自营+商家", "T+1周结", "在售380个SKU",
     "天猫POP+自营旗舰", "渠道经理-王倩", 15800000],
    ["CH-JD", "京东自营旗舰店", "平台自营", "T+15月结", "在售295个SKU",
     "京东自营+POP", "渠道经理-李明", 12400000],
    ["CH-DY", "抖音商城", "内容电商", "T+7半月结", "在售180个SKU",
     "货架+直播间", "渠道经理-赵倩", 8900000],
    ["CH-PV", "私域渠道", "社群电商", "实时结算", "在售210个SKU",
     "微信小程序+社群", "私域运营-陈静", 7600000],
    ["CH-CB", "跨境渠道", "海外电商", "月结+45天", "在售260个SKU",
     "Amazon+TikTok Shop", "跨境经理-刘洋", 8100000],
]
write_table(ws, 1, ["渠道编码", "渠道名称", "经营模式", "结算账期", "在售SKU规模",
                    "渠道形态", "渠道负责人", "2025年月均成交GMV（元）"], base_rows,
            fmts={8: INT_FMT}, widths=[10, 16, 12, 12, 14, 26, 14, 24],
            title=f"{ENTITY} · 附件04 渠道经营基准数据（体量参照，不作归集依据）",
            notes=["口径：月均成交GMV为2025年平台后台成交口径，仅作渠道体量参照，不进入本次需求归集、占比与勾稽计算。"],
            bold_last=True)
ws2 = wb.create_sheet("品类属性")
cat_attr = [
    ["DIAPER", "纸尿裤与湿巾", "高频复购", "刚需消耗型，月度需求平稳", "效期管理+自动补货"],
    ["CARE", "婴童洗护", "高频复购", "家庭常备消耗型", "效期管理+陈列动销"],
    ["FEED", "喂养用品", "季节波动", "辅食添加阶段需求集中", "阶段性备货"],
    ["SLEEP", "寝居用品", "低频耐用品", "换季与新生儿期集中采购", "换季上新节奏"],
    ["APPAREL", "棉品服饰", "季节波动", "春秋换季与礼赠需求明显", "尺码库存管理"],
    ["TOY", "益智玩具", "节点礼赠", "节日与生日礼赠拉动", "节点备货"],
    ["MATER", "孕产用品", "阶段性", "孕期阶段集中消费", "阶段性动销跟踪"],
]
write_table(ws2, 1, ["品类编码", "品类名称", "需求属性", "结构特征", "计划关注点"], cat_attr,
            widths=[10, 14, 12, 40, 22],
            title=f"{ENTITY} · 附件04 品类需求属性基准",
            notes=["口径：品类属性为计划参考标签，不改变本次归集口径。"])
ws3 = wb.create_sheet("归集月度日历")
cal_rows = [
    ["2025-12", "年货节备货期", "平台年货节活动备货与年底囤货需求"],
    ["2026-01", "年货节后常态", "节后首月常态回落"],
    ["2026-02", "春节假期月", "春节假期（2026-02-17）平台活动收缩，需求环比回落"],
    ["2026-03", "节后回补月", "节后复工回补与换季上新，需求环比回升"],
]
write_table(ws3, 1, ["归集月份", "月度特征", "需求背景说明"], cal_rows,
            widths=[12, 16, 70],
            title=f"{ENTITY} · 附件04 归集月度日历",
            notes=["口径：月度特征仅作波动归因参考，不构成波动判定依据。"])
wb.save(os.path.join(ATT, "附件04_渠道经营基准数据.xlsx"))
print("att04 done")

# ============================================================
# 十、附件05 渠道需求归集与波动识别规范
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "归集层级"
agg_rows = [
    ["L1 明细层", f"{N_RECORDS}条需求记录（附件03）：渠道×品类×月份字段级原始事实"],
    ["L2 渠道×品类层", f"{len(CH_CODES)}×{len(CATS)}={len(CH_CODES) * len(CATS)}个格：四月件数/金额与格级环比"],
    ["L3 渠道×月份层", f"{len(CH_CODES)}×{N_MONTHS}={len(CH_CODES) * N_MONTHS}个单元格：渠道月度件数/金额"],
    ["L4 品类×月份层", f"{len(CATS)}×{N_MONTHS}={len(CATS) * N_MONTHS}个单元格：品类月度件数/金额"],
    ["L5 渠道层", f"{len(CH_CODES)}个渠道汇总：四月合计件数/金额/占比/环比/波动判定"],
    ["L6 品类层", f"{len(CATS)}个品类汇总：四月合计件数/金额/占比/环比/波动判定"],
    ["L7 月度层", f"{N_MONTHS}个归集月合计：全公司月度件数/金额/环比"],
    ["L8 全公司层", "全部指标必须与L1~L7各层合计一致"],
]
write_table(ws, 1, ["归集层级", "归集内容与粒度"], agg_rows, widths=[16, 110],
            title=f"{ENTITY} · 附件05 需求归集层级规范（八级归集）",
            notes=["口径：每级汇总的记录数/需求件数/复算金额必须与相邻层级闭合，差异=0.00（金额）或=0（计数/件数）。"])
ws2 = wb.create_sheet("闭合校验口径")
cl_rows = [
    ["计数闭合", "明细记录数=渠道记录数合计=品类记录数合计=渠道×品类格记录数合计=月度记录数合计"],
    ["件数闭合", "明细需求件数合计=渠道合计=品类合计=渠道×品类合计=月度合计=全公司件数"],
    ["金额闭合", "明细复算金额合计=渠道合计=品类合计=渠道×品类合计=月度合计=全公司金额，差异=0.00元"],
    ["台账勾稽", "逐条核对台账登记金额=件数×均价；差异≠0逐条列明并按复算口径更正，更正后不计入复算合计"],
    ["环比闭合", "各层级环比=当月合计÷上月合计-1，与明细格环比加权方向一致（不要求逐格相等）"],
    ["差异判定", "任一层级差异≠0即判不闭合，须回查明细台账修正后重新归集"],
    ["容差", "金额容差0.005元（2位小数ROUND_HALF_UP后必须为0.00）；件数与记录数为整数须精确相等"],
]
write_table(ws2, 1, ["校验主题", "闭合口径"], cl_rows, widths=[14, 110],
            title=f"{ENTITY} · 附件05 归集闭合校验口径")
ws3 = wb.create_sheet("波动判定与处置")
wv_rows = [
    ["渠道层", "任一归集月渠道环比|值|>20%判该渠道需求波动", "上行波动核查备货与库存深度；下行波动核查动销与退货风险",
     "恰=±20%判平稳，持续两个归集月观察"],
    ["品类层", "任一归集月品类环比|值|>20%判该品类需求波动", "品类波动定位到渠道×品类格，区分结构性与节点性波动",
     "恰=±20%判平稳"],
    ["渠道×品类格", "任一归集月格环比|值|>20%判该格需求波动", "格级波动须回查该渠道该品类当月计划调整与活动节奏",
     "恰=±20%判平稳；首月2025-12无基期环比列“—”"],
    ["波动归因", "结合附件04月度日历与渠道基准判断波动性质", "节点性（春节/年货节/换季）波动标注属性；异常波动升级复核",
     "不得仅凭单月波动下结论，须结合相邻月度验证"],
]
write_table(ws3, 1, ["判定层级", "判定阈值与口径", "处置建议", "边界规则"], wv_rows,
            widths=[14, 52, 56, 40],
            title=f"{ENTITY} · 附件05 需求波动判定阈值与处置建议分类",
            notes=["口径：环比=当月件数÷上月件数-1保留6位小数；|环比|严格大于20%才判波动。"])
wb.save(os.path.join(ATT, "附件05_渠道需求归集与波动识别规范.xlsx"))
print("att05 done")

# ============================================================
# 十一、交付物：渠道月度需求汇总核算底稿（真实公式+OOXML缓存）
# ============================================================
FORMULA_CACHE.clear()
wb = openpyxl.Workbook()
ws_sum = wb.active
ws_sum.title = "需求汇总结论总览"
ws_det = wb.create_sheet("需求明细归集")
ws_ch = wb.create_sheet("渠道月度需求汇总")
ws_ct = wb.create_sheet("品类月度需求汇总")
ws_cc = wb.create_sheet("渠道品类需求交叉")
ws_wv = wb.create_sheet("需求波动识别")
ws_cl = wb.create_sheet("汇总口径核对")
ws_rep = wb.create_sheet("需求汇总报告与建议")

DET = "'需求明细归集'"
CHS = "'渠道月度需求汇总'"
CTS = "'品类月度需求汇总'"
CCS = "'渠道品类需求交叉'"
WVS = "'需求波动识别'"
CLS = "'汇总口径核对'"
D_FIRST, D_LAST = 4, 4 + N_RECORDS - 1                    # 4..143
RD = lambda col: f"{DET}!${col}${D_FIRST}:${col}${D_LAST}"
MLIT = {m: f'"{m}"' for m in PERIOD_MONTHS}

# ---- Sheet2 需求明细归集 ----
det_head = ["需求单号", "渠道编码", "渠道名称", "品类编码", "品类名称", "归集月份",
            "需求件数", "结算均价元", "台账登记金额元", "复算金额元", "勾稽差元",
            "需求来源", "口径备注"]
for ccol, h in enumerate(det_head, 1):
    put(ws_det, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_det.cell(row=1, column=1,
            value=f"{ENTITY} · 渠道月度需求明细归集（{N_RECORDS}条，{N_MONTHS}个归集月）").font = TITLE_FONT
ws_det.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(det_head))
for i, r in enumerate(all_records, D_FIRST):
    vals = [
        r["rid"], r["ch"], r["ch_name"], r["cat"], r["cat_name"], r["month"],
        r["qty"], r["price"], r["reg_amt"],
        (f"=ROUND(G{i}*H{i},2)", r["calc_amt"]),
        (f"=ROUND(I{i}-J{i},2)", r["diff"]),
        r["source"], r["note"],
    ]
    fmts = {7: INT_FMT, 8: NUM2_FMT, 9: NUM2_FMT, 10: NUM2_FMT, 11: NUM2_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_det, i, col, val, fmt=fmts.get(col))
autowidth(ws_det, [11, 10, 16, 10, 12, 11, 10, 12, 15, 15, 12, 20, 40])
wrap_all(ws_det)
print("detail sheet done")

# ---- Sheet3 渠道月度需求汇总 ----
# 块1 件数矩阵: 行4-8渠道, 行9合计; 列C-F四月, G合计, H占比, I记录数, J-L环比, M判定
ws_ch.cell(row=1, column=1, value=f"{ENTITY} · 渠道月度需求件数汇总（件）").font = TITLE_FONT
ws_ch.merge_cells(start_row=1, start_column=1, end_row=1, end_column=13)
ch_head1 = ["渠道编码", "渠道名称"] + [f"{m}件数" for m in PERIOD_MONTHS] + \
           ["四月合计件数", "渠道占比", "归集记录数", "12→01环比", "01→02环比", "02→03环比", "波动判定"]
for ccol, h in enumerate(ch_head1, 1):
    put(ws_ch, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_ch.row_dimensions[3].height = 30
CH_Q_FIRST = 4
for ri, c in enumerate(CH_CODES, CH_Q_FIRST):
    put(ws_ch, ri, 1, c)
    put(ws_ch, ri, 2, CH_BY_CODE[c][1])
    for mi, m in enumerate(PERIOD_MONTHS):
        col = 3 + mi
        f = (f"=SUMIFS({RD('G')},{RD('B')},$A{ri},{RD('F')},{MLIT[m]})")
        put(ws_ch, ri, col, (f, CH_MO_QTY[(c, m)]), fmt=INT_FMT)
    put(ws_ch, ri, 7, (f"=SUM(C{ri}:F{ri})", CH_TOT_QTY[c]), fmt=INT_FMT)
    put(ws_ch, ri, 8, (f"=IF($G${CH_Q_FIRST + len(CH_CODES)}>0,ROUND(G{ri}/$G${CH_Q_FIRST + len(CH_CODES)},6),0)",
                       pct6_ratio(CH_TOT_QTY[c], TOTAL_QTY_ALL)), fmt=PCT6_FMT)
    put(ws_ch, ri, 9, (f"=COUNTIFS({RD('B')},$A{ri})", 28), fmt=INT_FMT)
    moms = [CH_MOM[(c, "2026-01")], CH_MOM[(c, "2026-02")], CH_MOM[(c, "2026-03")]]
    put(ws_ch, ri, 10, (f"=IF(C{ri}>0,ROUND(D{ri}/C{ri}-1,6),0)", moms[0]), fmt=PCT6_FMT)
    put(ws_ch, ri, 11, (f"=IF(D{ri}>0,ROUND(E{ri}/D{ri}-1,6),0)", moms[1]), fmt=PCT6_FMT)
    put(ws_ch, ri, 12, (f"=IF(E{ri}>0,ROUND(F{ri}/E{ri}-1,6),0)", moms[2]), fmt=PCT6_FMT)
    verdict = "需求波动" if CH_WAVE[c] else "平稳"
    put(ws_ch, ri, 13, (f'=IF(MAX(ABS(J{ri}),ABS(K{ri}),ABS(L{ri}))>{WAVE_HIGH},"需求波动","平稳")',
                        verdict))
CH_Q_TOT = CH_Q_FIRST + len(CH_CODES)   # 9
put(ws_ch, CH_Q_TOT, 1, "合计", bold=True)
for mi, m in enumerate(PERIOD_MONTHS):
    col = 3 + mi
    L = get_column_letter(col)
    put(ws_ch, CH_Q_TOT, col, (f"=SUM({L}{CH_Q_FIRST}:{L}{CH_Q_FIRST + len(CH_CODES) - 1})",
                               MO_QTY[m]), fmt=INT_FMT)
put(ws_ch, CH_Q_TOT, 7, (f"=SUM(G{CH_Q_FIRST}:G{CH_Q_FIRST + len(CH_CODES) - 1})",
                         TOTAL_QTY_ALL), fmt=INT_FMT, bold=True)
put(ws_ch, CH_Q_TOT, 8, (f"=SUM(H{CH_Q_FIRST}:H{CH_Q_FIRST + len(CH_CODES) - 1})", 1.0),
    fmt=PCT6_FMT, bold=True)
put(ws_ch, CH_Q_TOT, 9, (f"=SUM(I{CH_Q_FIRST}:I{CH_Q_FIRST + len(CH_CODES) - 1})", N_RECORDS),
    fmt=INT_FMT, bold=True)
co_moms = [MO_MOM["2026-01"], MO_MOM["2026-02"], MO_MOM["2026-03"]]
put(ws_ch, CH_Q_TOT, 10, (f"=IF(C{CH_Q_TOT}>0,ROUND(D{CH_Q_TOT}/C{CH_Q_TOT}-1,6),0)",
                          co_moms[0]), fmt=PCT6_FMT, bold=True)
put(ws_ch, CH_Q_TOT, 11, (f"=IF(D{CH_Q_TOT}>0,ROUND(E{CH_Q_TOT}/D{CH_Q_TOT}-1,6),0)",
                          co_moms[1]), fmt=PCT6_FMT, bold=True)
put(ws_ch, CH_Q_TOT, 12, (f"=IF(E{CH_Q_TOT}>0,ROUND(F{CH_Q_TOT}/E{CH_Q_TOT}-1,6),0)",
                          co_moms[2]), fmt=PCT6_FMT, bold=True)
# 公司级判定：任一环比|值|>20%
co_wave = "需求波动" if any(abs(D(x)) > WAVE_HIGH for x in co_moms) else "平稳"
put(ws_ch, CH_Q_TOT, 13, (f'=IF(MAX(ABS(J{CH_Q_TOT}),ABS(K{CH_Q_TOT}),ABS(L{CH_Q_TOT}))>{WAVE_HIGH},"需求波动","平稳")',
                          co_wave), bold=True)
autowidth(ws_ch, [10, 16, 13, 13, 13, 13, 14, 11, 11, 11, 11, 11, 11])
wrap_all(ws_ch)
print("channel qty block done")

# 块2 金额矩阵
amt_title_r = CH_Q_TOT + 3   # 12
ws_ch.cell(row=amt_title_r, column=1,
           value="渠道月度需求金额汇总（复算口径，元）").font = TITLE_FONT
ws_ch.merge_cells(start_row=amt_title_r, start_column=1, end_row=amt_title_r, end_column=8)
ch_head2 = ["渠道编码", "渠道名称"] + [f"{m}金额" for m in PERIOD_MONTHS] + \
           ["四月合计金额", "金额占比"]
for ccol, h in enumerate(ch_head2, 1):
    put(ws_ch, amt_title_r + 1, ccol, h, bold=True, fill=HDR_FILL)
CH_A_FIRST = amt_title_r + 2   # 14
for ri, c in enumerate(CH_CODES, CH_A_FIRST):
    put(ws_ch, ri, 1, c)
    put(ws_ch, ri, 2, CH_BY_CODE[c][1])
    for mi, m in enumerate(PERIOD_MONTHS):
        col = 3 + mi
        f = (f"=SUMIFS({DET}!$J${D_FIRST}:$J${D_LAST},{DET}!$B${D_FIRST}:$B${D_LAST},"
             f"$A{ri},{DET}!$F${D_FIRST}:$F${D_LAST},{MLIT[m]})")
        put(ws_ch, ri, col, (f, CH_MO_AMT[(c, m)]), fmt=NUM2_FMT)
    put(ws_ch, ri, 7, (f"=SUM(C{ri}:F{ri})", CH_TOT_AMT[c]), fmt=NUM2_FMT)
    put(ws_ch, ri, 8, (f"=IF($G${CH_A_FIRST + len(CH_CODES)}>0,"
                       f"ROUND(G{ri}/$G${CH_A_FIRST + len(CH_CODES)},6),0)",
                       pct6_ratio(CH_TOT_AMT[c], TOTAL_AMT_ALL)), fmt=PCT6_FMT)
CH_A_TOT = CH_A_FIRST + len(CH_CODES)   # 19
put(ws_ch, CH_A_TOT, 1, "合计", bold=True)
for mi, m in enumerate(PERIOD_MONTHS):
    col = 3 + mi
    L = get_column_letter(col)
    put(ws_ch, CH_A_TOT, col, (f"=SUM({L}{CH_A_FIRST}:{L}{CH_A_FIRST + len(CH_CODES) - 1})",
                               MO_AMT[m]), fmt=NUM2_FMT)
put(ws_ch, CH_A_TOT, 7, (f"=SUM(G{CH_A_FIRST}:G{CH_A_FIRST + len(CH_CODES) - 1})",
                         TOTAL_AMT_ALL), fmt=NUM2_FMT, bold=True)
put(ws_ch, CH_A_TOT, 8, (f"=SUM(H{CH_A_FIRST}:H{CH_A_FIRST + len(CH_CODES) - 1})", 1.0),
    fmt=PCT6_FMT, bold=True)

# 块3 月度合计
mo_title_r = CH_A_TOT + 3   # 22
ws_ch.cell(row=mo_title_r, column=1, value="月度全公司合计").font = TITLE_FONT
ws_ch.merge_cells(start_row=mo_title_r, start_column=1, end_row=mo_title_r, end_column=4)
mo_head = ["归集月份", "归集记录数", "需求件数合计", "复算金额合计"]
for ccol, h in enumerate(mo_head, 1):
    put(ws_ch, mo_title_r + 1, ccol, h, bold=True, fill=HDR_FILL)
MO_FIRST = mo_title_r + 2   # 24
for ri, m in enumerate(PERIOD_MONTHS, MO_FIRST):
    put(ws_ch, ri, 1, m)
    put(ws_ch, ri, 2, (f"=COUNTIFS({DET}!$F${D_FIRST}:$F${D_LAST},{MLIT[m]})",
                       MO_CNT[m]), fmt=INT_FMT)
    put(ws_ch, ri, 3, (f"=SUMIFS({RD('G')},{RD('F')},{MLIT[m]})", MO_QTY[m]), fmt=INT_FMT)
    put(ws_ch, ri, 4, (f"=SUMIFS({DET}!$J${D_FIRST}:$J${D_LAST},{DET}!$F${D_FIRST}:$F${D_LAST},{MLIT[m]})",
                       MO_AMT[m]), fmt=NUM2_FMT)
MO_TOT = MO_FIRST + N_MONTHS   # 28
put(ws_ch, MO_TOT, 1, "合计", bold=True)
put(ws_ch, MO_TOT, 2, (f"=SUM(B{MO_FIRST}:B{MO_FIRST + N_MONTHS - 1})", N_RECORDS),
    fmt=INT_FMT, bold=True)
put(ws_ch, MO_TOT, 3, (f"=SUM(C{MO_FIRST}:C{MO_FIRST + N_MONTHS - 1})", TOTAL_QTY_ALL),
    fmt=INT_FMT, bold=True)
put(ws_ch, MO_TOT, 4, (f"=SUM(D{MO_FIRST}:D{MO_FIRST + N_MONTHS - 1})", TOTAL_AMT_ALL),
    fmt=NUM2_FMT, bold=True)
print("channel sheet done")

# ---- Sheet4 品类月度需求汇总 ----
ws_ct.cell(row=1, column=1, value=f"{ENTITY} · 品类月度需求件数汇总（件）").font = TITLE_FONT
ws_ct.merge_cells(start_row=1, start_column=1, end_row=1, end_column=13)
ct_head1 = ["品类编码", "品类名称"] + [f"{m}件数" for m in PERIOD_MONTHS] + \
           ["四月合计件数", "品类占比", "归集记录数", "12→01环比", "01→02环比", "02→03环比", "波动判定"]
for ccol, h in enumerate(ct_head1, 1):
    put(ws_ct, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_ct.row_dimensions[3].height = 30
CT_Q_FIRST = 4
for ri, k in enumerate(CAT_CODES, CT_Q_FIRST):
    put(ws_ct, ri, 1, k)
    put(ws_ct, ri, 2, CAT_BY_CODE[k][1])
    for mi, m in enumerate(PERIOD_MONTHS):
        col = 3 + mi
        f = (f"=SUMIFS({RD('G')},{RD('D')},$A{ri},{RD('F')},{MLIT[m]})")
        put(ws_ct, ri, col, (f, CAT_MO_QTY[(k, m)]), fmt=INT_FMT)
    put(ws_ct, ri, 7, (f"=SUM(C{ri}:F{ri})", CAT_TOT_QTY[k]), fmt=INT_FMT)
    put(ws_ct, ri, 8, (f"=IF($G${CT_Q_FIRST + len(CAT_CODES)}>0,ROUND(G{ri}/$G${CT_Q_FIRST + len(CAT_CODES)},6),0)",
                       pct6_ratio(CAT_TOT_QTY[k], TOTAL_QTY_ALL)), fmt=PCT6_FMT)
    put(ws_ct, ri, 9, (f"=COUNTIFS({RD('D')},$A{ri})", 20), fmt=INT_FMT)
    moms = [CAT_MOM[(k, "2026-01")], CAT_MOM[(k, "2026-02")], CAT_MOM[(k, "2026-03")]]
    put(ws_ct, ri, 10, (f"=IF(C{ri}>0,ROUND(D{ri}/C{ri}-1,6),0)", moms[0]), fmt=PCT6_FMT)
    put(ws_ct, ri, 11, (f"=IF(D{ri}>0,ROUND(E{ri}/D{ri}-1,6),0)", moms[1]), fmt=PCT6_FMT)
    put(ws_ct, ri, 12, (f"=IF(E{ri}>0,ROUND(F{ri}/E{ri}-1,6),0)", moms[2]), fmt=PCT6_FMT)
    verdict = "需求波动" if CAT_WAVE[k] else "平稳"
    put(ws_ct, ri, 13, (f'=IF(MAX(ABS(J{ri}),ABS(K{ri}),ABS(L{ri}))>{WAVE_HIGH},"需求波动","平稳")',
                        verdict))
CT_Q_TOT = CT_Q_FIRST + len(CAT_CODES)   # 11
put(ws_ct, CT_Q_TOT, 1, "合计", bold=True)
for mi, m in enumerate(PERIOD_MONTHS):
    col = 3 + mi
    L = get_column_letter(col)
    put(ws_ct, CT_Q_TOT, col, (f"=SUM({L}{CT_Q_FIRST}:{L}{CT_Q_FIRST + len(CAT_CODES) - 1})",
                               MO_QTY[m]), fmt=INT_FMT)
put(ws_ct, CT_Q_TOT, 7, (f"=SUM(G{CT_Q_FIRST}:G{CT_Q_FIRST + len(CAT_CODES) - 1})",
                         TOTAL_QTY_ALL), fmt=INT_FMT, bold=True)
put(ws_ct, CT_Q_TOT, 8, (f"=SUM(H{CT_Q_FIRST}:H{CT_Q_FIRST + len(CAT_CODES) - 1})", 1.0),
    fmt=PCT6_FMT, bold=True)
put(ws_ct, CT_Q_TOT, 9, (f"=SUM(I{CT_Q_FIRST}:I{CT_Q_FIRST + len(CAT_CODES) - 1})", N_RECORDS),
    fmt=INT_FMT, bold=True)
put(ws_ct, CT_Q_TOT, 10, (f"=IF(C{CT_Q_TOT}>0,ROUND(D{CT_Q_TOT}/C{CT_Q_TOT}-1,6),0)",
                          MO_MOM["2026-01"]), fmt=PCT6_FMT, bold=True)
put(ws_ct, CT_Q_TOT, 11, (f"=IF(D{CT_Q_TOT}>0,ROUND(E{CT_Q_TOT}/D{CT_Q_TOT}-1,6),0)",
                          MO_MOM["2026-02"]), fmt=PCT6_FMT, bold=True)
put(ws_ct, CT_Q_TOT, 12, (f"=IF(E{CT_Q_TOT}>0,ROUND(F{CT_Q_TOT}/E{CT_Q_TOT}-1,6),0)",
                          MO_MOM["2026-03"]), fmt=PCT6_FMT, bold=True)
co_wave_ct = "需求波动" if any(abs(D(x)) > WAVE_HIGH for x in
                              [MO_MOM["2026-01"], MO_MOM["2026-02"], MO_MOM["2026-03"]]) else "平稳"
put(ws_ct, CT_Q_TOT, 13, (f'=IF(MAX(ABS(J{CT_Q_TOT}),ABS(K{CT_Q_TOT}),ABS(L{CT_Q_TOT}))>{WAVE_HIGH},"需求波动","平稳")',
                          co_wave_ct), bold=True)
# 块2 金额
ct_amt_title = CT_Q_TOT + 3   # 14
ws_ct.cell(row=ct_amt_title, column=1,
           value="品类月度需求金额汇总（复算口径，元）").font = TITLE_FONT
ws_ct.merge_cells(start_row=ct_amt_title, start_column=1, end_row=ct_amt_title, end_column=8)
ct_head2 = ["品类编码", "品类名称"] + [f"{m}金额" for m in PERIOD_MONTHS] + \
           ["四月合计金额", "金额占比"]
for ccol, h in enumerate(ct_head2, 1):
    put(ws_ct, ct_amt_title + 1, ccol, h, bold=True, fill=HDR_FILL)
CT_A_FIRST = ct_amt_title + 2   # 16
for ri, k in enumerate(CAT_CODES, CT_A_FIRST):
    put(ws_ct, ri, 1, k)
    put(ws_ct, ri, 2, CAT_BY_CODE[k][1])
    for mi, m in enumerate(PERIOD_MONTHS):
        col = 3 + mi
        f = (f"=SUMIFS({DET}!$J${D_FIRST}:$J${D_LAST},{DET}!$D${D_FIRST}:$D${D_LAST},"
             f"$A{ri},{DET}!$F${D_FIRST}:$F${D_LAST},{MLIT[m]})")
        put(ws_ct, ri, col, (f, CAT_MO_AMT[(k, m)]), fmt=NUM2_FMT)
    put(ws_ct, ri, 7, (f"=SUM(C{ri}:F{ri})", CAT_TOT_AMT[k]), fmt=NUM2_FMT)
    put(ws_ct, ri, 8, (f"=IF($G${CT_A_FIRST + len(CAT_CODES)}>0,"
                       f"ROUND(G{ri}/$G${CT_A_FIRST + len(CAT_CODES)},6),0)",
                       pct6_ratio(CAT_TOT_AMT[k], TOTAL_AMT_ALL)), fmt=PCT6_FMT)
CT_A_TOT = CT_A_FIRST + len(CAT_CODES)   # 23
put(ws_ct, CT_A_TOT, 1, "合计", bold=True)
for mi, m in enumerate(PERIOD_MONTHS):
    col = 3 + mi
    L = get_column_letter(col)
    put(ws_ct, CT_A_TOT, col, (f"=SUM({L}{CT_A_FIRST}:{L}{CT_A_FIRST + len(CAT_CODES) - 1})",
                               MO_AMT[m]), fmt=NUM2_FMT)
put(ws_ct, CT_A_TOT, 7, (f"=SUM(G{CT_A_FIRST}:G{CT_A_FIRST + len(CAT_CODES) - 1})",
                         TOTAL_AMT_ALL), fmt=NUM2_FMT, bold=True)
put(ws_ct, CT_A_TOT, 8, (f"=SUM(H{CT_A_FIRST}:H{CT_A_FIRST + len(CAT_CODES) - 1})", 1.0),
    fmt=PCT6_FMT, bold=True)
print("cat sheet done")

# ---- Sheet5 渠道品类需求交叉 ----
ws_cc.cell(row=1, column=1,
           value=f"{ENTITY} · 渠道×品类需求交叉测算（{len(CH_CODES)}渠道×{len(CATS)}品类）").font = TITLE_FONT
ws_cc.merge_cells(start_row=1, start_column=1, end_row=1, end_column=17)
cc_head = ["渠道编码", "渠道名称", "品类编码", "品类名称", "结算均价元",
           "2025-12件数", "2026-01件数", "2026-02件数", "2026-03件数",
           "四月合计件数", "四月合计金额", "金额占比",
           "12→01环比", "01→02环比", "02→03环比", "波动判定", "归集记录数"]
for ccol, h in enumerate(cc_head, 1):
    put(ws_cc, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_cc.row_dimensions[3].height = 30
CC_FIRST = 4
CC_TOT = CC_FIRST + len(CH_CODES) * len(CATS)   # 39
cell_index = 0
for c in CH_CODES:
    for k in CAT_CODES:
        ri = CC_FIRST + cell_index
        cell_index += 1
        put(ws_cc, ri, 1, c)
        put(ws_cc, ri, 2, CH_BY_CODE[c][1])
        put(ws_cc, ri, 3, k)
        put(ws_cc, ri, 4, CAT_BY_CODE[k][1])
        put(ws_cc, ri, 5, PRICE[(c, k)], fmt=NUM2_FMT)
        for mi, m in enumerate(PERIOD_MONTHS):
            col = 6 + mi
            f = (f"=SUMIFS({RD('G')},{RD('B')},$A{ri},{RD('D')},$C{ri},{RD('F')},{MLIT[m]})")
            put(ws_cc, ri, col, (f, QTY[(c, k, m)]), fmt=INT_FMT)
        put(ws_cc, ri, 10, (f"=SUM(F{ri}:I{ri})", CC_QTY[(c, k)]), fmt=INT_FMT)
        put(ws_cc, ri, 11, (f"=ROUND(J{ri}*E{ri},2)", CC_AMT[(c, k)]), fmt=NUM2_FMT)
        put(ws_cc, ri, 12, (f"=IF($K${CC_TOT}>0,ROUND(K{ri}/$K${CC_TOT},6),0)",
                            pct6_ratio(CC_AMT[(c, k)], TOTAL_AMT_ALL)), fmt=PCT6_FMT)
        moms = [CC_MOM[(c, k, "2026-01")], CC_MOM[(c, k, "2026-02")], CC_MOM[(c, k, "2026-03")]]
        put(ws_cc, ri, 13, (f"=IF(F{ri}>0,ROUND(G{ri}/F{ri}-1,6),0)", moms[0]), fmt=PCT6_FMT)
        put(ws_cc, ri, 14, (f"=IF(G{ri}>0,ROUND(H{ri}/G{ri}-1,6),0)", moms[1]), fmt=PCT6_FMT)
        put(ws_cc, ri, 15, (f"=IF(H{ri}>0,ROUND(I{ri}/H{ri}-1,6),0)", moms[2]), fmt=PCT6_FMT)
        verdict = "需求波动" if CC_WAVE[(c, k)] else "平稳"
        put(ws_cc, ri, 16, (f'=IF(MAX(ABS(M{ri}),ABS(N{ri}),ABS(O{ri}))>{WAVE_HIGH},"需求波动","平稳")',
                            verdict))
        put(ws_cc, ri, 17, (f"=COUNTIFS({RD('B')},$A{ri},{RD('D')},$C{ri})", 4), fmt=INT_FMT)
CC_LAST = CC_FIRST + cell_index - 1   # 38
put(ws_cc, CC_TOT, 1, "合计", bold=True)
for mi, m in enumerate(PERIOD_MONTHS):
    col = 6 + mi
    L = get_column_letter(col)
    put(ws_cc, CC_TOT, col, (f"=SUM({L}{CC_FIRST}:{L}{CC_LAST})", MO_QTY[m]), fmt=INT_FMT)
put(ws_cc, CC_TOT, 10, (f"=SUM(J{CC_FIRST}:J{CC_LAST})", TOTAL_QTY_ALL), fmt=INT_FMT, bold=True)
put(ws_cc, CC_TOT, 11, (f"=SUM(K{CC_FIRST}:K{CC_LAST})", TOTAL_AMT_ALL), fmt=NUM2_FMT, bold=True)
put(ws_cc, CC_TOT, 12, (f"=SUM(L{CC_FIRST}:L{CC_LAST})", 1.0), fmt=PCT6_FMT, bold=True)
put(ws_cc, CC_TOT, 13, (f"=IF(F{CC_TOT}>0,ROUND(G{CC_TOT}/F{CC_TOT}-1,6),0)",
                        MO_MOM["2026-01"]), fmt=PCT6_FMT, bold=True)
put(ws_cc, CC_TOT, 14, (f"=IF(G{CC_TOT}>0,ROUND(H{CC_TOT}/G{CC_TOT}-1,6),0)",
                        MO_MOM["2026-02"]), fmt=PCT6_FMT, bold=True)
put(ws_cc, CC_TOT, 15, (f"=IF(H{CC_TOT}>0,ROUND(I{CC_TOT}/H{CC_TOT}-1,6),0)",
                        MO_MOM["2026-03"]), fmt=PCT6_FMT, bold=True)
put(ws_cc, CC_TOT, 16, (f'=IF(MAX(ABS(M{CC_TOT}),ABS(N{CC_TOT}),ABS(O{CC_TOT}))>{WAVE_HIGH},"需求波动","平稳")',
                        co_wave), bold=True)
put(ws_cc, CC_TOT, 17, (f"=SUM(Q{CC_FIRST}:Q{CC_LAST})", N_RECORDS), fmt=INT_FMT, bold=True)
autowidth(ws_cc, [10, 16, 10, 12, 12, 12, 12, 12, 12, 13, 15, 10, 11, 11, 11, 11, 11])
wrap_all(ws_cc)
print("cross sheet done")

# ---- Sheet6 需求波动识别 ----
ws_wv.cell(row=1, column=1, value=f"{ENTITY} · 需求波动识别（环比口径）").font = TITLE_FONT
ws_wv.merge_cells(start_row=1, start_column=1, end_row=1, end_column=8)
ws_wv.cell(row=2, column=1,
           value="口径：环比=当月需求件数÷上月需求件数-1保留6位小数；|环比|>20%判需求波动，恰=±20%判平稳；"
                 "2025-12为基期月无上月环比。判定分渠道、品类、渠道×品类格三级。").font = NOTE_FONT
ws_wv.merge_cells(start_row=2, start_column=1, end_row=2, end_column=8)

# 表1 渠道层波动判定
wv_t1_head = ["渠道编码", "渠道名称", "12→01环比", "01→02环比", "02→03环比",
              "最大绝对环比", "波动判定", "波动说明"]
for ccol, h in enumerate(wv_t1_head, 1):
    put(ws_wv, 4, ccol, h, bold=True, fill=HDR_FILL)
ws_wv.row_dimensions[4].height = 30
CH_WAVE_NOTE = {
    "CH-TM": "三期环比-3.85%/-10.00%/+20.00%，3月环比恰=20.000%压线按低档判平稳，节后回补未超阈值",
    "CH-JD": "3月环比+24.32%超阈值判需求波动，节后自营回补强于平台均值，需关注备货深度",
    "CH-DY": "2月-27.78%、3月+92.31%双向波动，春节期间直播与投放收缩后节后快速回补，幅度全渠道最大",
    "CH-PV": "三期环比0.00%/-5.13%/+2.70%均在阈值内，社群复购结构平稳",
    "CH-CB": "三期环比+1.65%/+2.70%/+1.32%平稳增长，海外需求不受春节假期节奏影响",
}
for i, c in enumerate(CH_CODES):
    ri = 5 + i
    ch_row = CH_Q_FIRST + i
    put(ws_wv, ri, 1, c)
    put(ws_wv, ri, 2, CH_BY_CODE[c][1])
    moms = [CH_MOM[(c, "2026-01")], CH_MOM[(c, "2026-02")], CH_MOM[(c, "2026-03")]]
    for j, mv in enumerate(moms):
        put(ws_wv, ri, 3 + j, (f"={CHS}!{chr(74 + j)}{ch_row}", mv), fmt=PCT6_FMT)
    maxabs = float(max(abs(D(x)) for x in moms))
    put(ws_wv, ri, 6, (f"=ROUND(MAX(ABS(C{ri}),ABS(D{ri}),ABS(E{ri})),6)", maxabs), fmt=PCT6_FMT)
    verdict = "需求波动" if CH_WAVE[c] else "平稳"
    put(ws_wv, ri, 7, (f"=IF(F{ri}>{WAVE_HIGH},\"需求波动\",\"平稳\")", verdict))
    put(ws_wv, ri, 8, CH_WAVE_NOTE[c])
# 合计行
ri = 10
put(ws_wv, ri, 1, "合计", bold=True)
put(ws_wv, ri, 2, "全公司")
for j, colL in enumerate(["J", "K", "L"]):
    put(ws_wv, ri, 3 + j, (f"={CHS}!{colL}{CH_Q_TOT}",
                           [MO_MOM["2026-01"], MO_MOM["2026-02"], MO_MOM["2026-03"]][j]),
        fmt=PCT6_FMT)
co_maxabs = float(max(abs(D(x)) for x in
                       [MO_MOM["2026-01"], MO_MOM["2026-02"], MO_MOM["2026-03"]]))
put(ws_wv, ri, 6, (f"=ROUND(MAX(ABS(C{ri}),ABS(D{ri}),ABS(E{ri})),6)", co_maxabs), fmt=PCT6_FMT)
put(ws_wv, ri, 7, (f"=IF(F{ri}>{WAVE_HIGH},\"需求波动\",\"平稳\")", co_wave))
put(ws_wv, ri, 8, "公司层3月环比+25.38%超阈值，春节后全渠道需求回补为主因")

# 表2 品类层波动判定
put(ws_wv, 12, 1, "二、品类层波动判定", ).font = Font(bold=True, size=11)
for ccol, h in enumerate(wv_t1_head, 1):
    put(ws_wv, 13, ccol, h, bold=True, fill=HDR_FILL)
ws_wv.row_dimensions[13].height = 30
CAT_WAVE_NOTE = {
    "DIAPER": "三期环比+0.77%/-9.88%/+17.17%均在阈值内，高频复购品类需求平稳",
    "CARE": "三期环比-2.49%/-8.26%/+19.71%均在阈值内，3月回升接近但未超阈值",
    "FEED": "3月环比+40.16%超阈值判需求波动，辅食添加季节性需求与节后回补叠加",
    "SLEEP": "三期环比+1.85%/-8.32%/+0.77%均在阈值内，低频耐用品最平稳",
    "APPAREL": "3月环比+56.34%超阈值判需求波动，换季上新与节后补货集中释放",
    "TOY": "3月环比+32.47%超阈值判需求波动，节点礼赠与换季动销回补",
    "MATER": "3月环比+25.26%超阈值判需求波动，孕期阶段性消费节后回补",
}
for i, k in enumerate(CAT_CODES):
    ri = 14 + i
    ct_row = CT_Q_FIRST + i
    put(ws_wv, ri, 1, k)
    put(ws_wv, ri, 2, CAT_BY_CODE[k][1])
    moms = [CAT_MOM[(k, "2026-01")], CAT_MOM[(k, "2026-02")], CAT_MOM[(k, "2026-03")]]
    for j, mv in enumerate(moms):
        put(ws_wv, ri, 3 + j, (f"={CTS}!{chr(74 + j)}{ct_row}", mv), fmt=PCT6_FMT)
    maxabs = float(max(abs(D(x)) for x in moms))
    put(ws_wv, ri, 6, (f"=ROUND(MAX(ABS(C{ri}),ABS(D{ri}),ABS(E{ri})),6)", maxabs), fmt=PCT6_FMT)
    verdict = "需求波动" if CAT_WAVE[k] else "平稳"
    put(ws_wv, ri, 7, (f"=IF(F{ri}>{WAVE_HIGH},\"需求波动\",\"平稳\")", verdict))
    put(ws_wv, ri, 8, CAT_WAVE_NOTE[k])

# 表3 渠道×品类格波动清单
put(ws_wv, 22, 1, "三、渠道×品类格波动清单（35格）", ).font = Font(bold=True, size=11)
wv_t3_head = ["渠道编码", "渠道名称", "品类编码", "品类名称", "最大绝对环比",
              "波动判定", "主要波动期间", "四月合计件数"]
for ccol, h in enumerate(wv_t3_head, 1):
    put(ws_wv, 23, ccol, h, bold=True, fill=HDR_FILL)
ws_wv.row_dimensions[23].height = 30
TRANS_LABEL = {"2026-01": "2025-12→2026-01", "2026-02": "2026-01→2026-02",
               "2026-03": "2026-02→2026-03"}
for idx, (c, k) in enumerate([(c, k) for c in CH_CODES for k in CAT_CODES]):
    ri = 24 + idx
    cc_row = CC_FIRST + idx
    put(ws_wv, ri, 1, c)
    put(ws_wv, ri, 2, CH_BY_CODE[c][1])
    put(ws_wv, ri, 3, k)
    put(ws_wv, ri, 4, CAT_BY_CODE[k][1])
    put(ws_wv, ri, 5, (f"=ROUND(MAX(ABS({CCS}!M{cc_row}),ABS({CCS}!N{cc_row}),ABS({CCS}!O{cc_row})),6)",
                       float(CC_MAX_ABS[(c, k)])), fmt=PCT6_FMT)
    put(ws_wv, ri, 6, (f"={CCS}!P{cc_row}", "需求波动" if CC_WAVE[(c, k)] else "平稳"))
    # 主要波动期间 = 三期环比绝对值最大者
    best_cur, best_abs = max(((cur, abs(D(CC_MOM[(c, k, cur)]))) for cur, _ in TRANS),
                             key=lambda x: x[1])
    best_rate = CC_MOM[(c, k, best_cur)]
    put(ws_wv, ri, 7, f"{TRANS_LABEL[best_cur]} {best_rate * 100:+.2f}%")
    put(ws_wv, ri, 8, (f"={CCS}!J{cc_row}", CC_QTY[(c, k)]), fmt=INT_FMT)

# 表4 边界与判例
put(ws_wv, 61, 1, "四、边界判例", ).font = Font(bold=True, size=11)
wv_t4_head = ["判例类型", "判定对象", "环比值", "判定结果", "说明"]
for ccol, h in enumerate(wv_t4_head, 1):
    put(ws_wv, 62, ccol, h, bold=True, fill=HDR_FILL)
# 行63-67 五个判例
# TM渠道 2026-02→2026-03 恰=+20%（渠道表第1行，L列=03环比）
put(ws_wv, 63, 1, "恰压线+20%")
put(ws_wv, 63, 2, "CH-TM 天猫旗舰店 2026-02→2026-03")
put(ws_wv, 63, 3, (f"={CHS}!L{CH_Q_FIRST}", CH_MOM[("CH-TM", "2026-03")]), fmt=PCT6_FMT)
put(ws_wv, 63, 4, "平稳")
put(ws_wv, 63, 5, "恰=20.000%压线，严格大于20%才波动，按低档判平稳")
# CB×MATER 2026-02→2026-03 恰=+20%（交叉表行38，O列=03环比）
cb_mater_row = CC_FIRST + CH_CODES.index("CH-CB") * len(CATS) + CAT_CODES.index("MATER")
put(ws_wv, 64, 1, "恰压线+20%")
put(ws_wv, 64, 2, "CH-CB×MATER 2026-02→2026-03")
put(ws_wv, 64, 3, (f"={CCS}!O{cb_mater_row}", CC_MOM[("CH-CB", "MATER", "2026-03")]), fmt=PCT6_FMT)
put(ws_wv, 64, 4, "平稳")
put(ws_wv, 64, 5, "格级环比恰=+20.000%，按低档判平稳；格内件数6200→7440")
# CB×CARE 2025-12→2026-01 恰=-20%
cb_care_row = CC_FIRST + CH_CODES.index("CH-CB") * len(CATS) + CAT_CODES.index("CARE")
put(ws_wv, 65, 1, "恰压线-20%")
put(ws_wv, 65, 2, "CH-CB×CARE 2025-12→2026-01")
put(ws_wv, 65, 3, (f"={CCS}!M{cb_care_row}", CC_MOM[("CH-CB", "CARE", "2026-01")]), fmt=PCT6_FMT)
put(ws_wv, 65, 4, "平稳")
put(ws_wv, 65, 5, "格级1月环比恰=-20.000%按低档判平稳；该格2月环比+31.9397%超阈值，格整体仍判需求波动")
# 首月基期
put(ws_wv, 66, 1, "首月基期")
put(ws_wv, 66, 2, "2025-12 全渠道×品类")
put(ws_wv, 66, 3, "—")
put(ws_wv, 66, 4, "环比列示“—”")
put(ws_wv, 66, 5, "首个归集月无上月基期，不参与环比判定；2025-12件数作为各格环比分母")
# 台账勾稽差异
put(ws_wv, 67, 1, "台账勾稽差异")
put(ws_wv, 67, 2, PLANTED["rid"])
put(ws_wv, 67, 3, PLANTED["diff"], fmt=NUM2_FMT)
put(ws_wv, 67, 4, "已按复算口径更正")
put(ws_wv, 67, 5, f"台账登记{PLANTED['reg_amt']}元 vs 复算{PLANTED['calc_amt']}元，"
                f"差{PLANTED['diff']}元，核对后按复算口径纳入")
autowidth(ws_wv, [10, 18, 10, 12, 14, 14, 30, 14])
wrap_all(ws_wv)
print("wave sheet done")

# ---- Sheet7 汇总口径核对 ----
ws_cl.cell(row=1, column=1, value=f"{ENTITY} · 汇总口径核对（八级归集闭合）").font = TITLE_FONT
ws_cl.merge_cells(start_row=1, start_column=1, end_row=1, end_column=10)
cl_head = ["校验项目", "明细层", "渠道×品类层", "渠道×月份层", "品类×月份层",
           "渠道层", "品类层", "月度层", "最大绝对差", "判定"]
for ccol, h in enumerate(cl_head, 1):
    put(ws_cl, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_cl.row_dimensions[3].height = 30
# 行4-6: 记录数/件数/金额 三个指标 × 七个归集层级（对应附件05 L1~L7，L8全公司为基准合计）
CLS_METRICS = [
    ("归集记录数", "count", N_RECORDS),
    ("需求件数合计", "qty", TOTAL_QTY_ALL),
    ("复算金额合计", "amt", TOTAL_AMT_ALL),
]
# 渠道×月份层计数：20个单元格逐格COUNTIFS求和（每格=7个品类记录）
_l3_count_terms = []
for ci, c in enumerate(CH_CODES):
    for mi, m in enumerate(PERIOD_MONTHS):
        _l3_count_terms.append(
            f"COUNTIFS({RD('B')},{CHS}!$A${CH_Q_FIRST + ci},{RD('F')},{MLIT[m]})")
L3_COUNT_F = "=" + "+".join(_l3_count_terms)
# 品类×月份层计数：28个单元格逐格COUNTIFS求和（每格=5个渠道记录）
_l4_count_terms = []
for ki, k in enumerate(CAT_CODES):
    for mi, m in enumerate(PERIOD_MONTHS):
        _l4_count_terms.append(
            f"COUNTIFS({RD('D')},{CTS}!$A${CT_Q_FIRST + ki},{RD('F')},{MLIT[m]})")
L4_COUNT_F = "=" + "+".join(_l4_count_terms)
LV = {
    "count": {
        "明细": (f"=COUNTA({DET}!$A${D_FIRST}:$A${D_LAST})", N_RECORDS),
        "交叉": (f"=SUM({CCS}!$Q${CC_FIRST}:$Q${CC_LAST})", N_RECORDS),
        "渠道月": (L3_COUNT_F, N_RECORDS),
        "品类月": (L4_COUNT_F, N_RECORDS),
        "渠道": (f"=SUM({CHS}!$I${CH_Q_FIRST}:$I${CH_Q_TOT - 1})", N_RECORDS),
        "品类": (f"=SUM({CTS}!$I${CT_Q_FIRST}:$I${CT_Q_TOT - 1})", N_RECORDS),
        "月度": (f"=SUM({CHS}!$B${MO_FIRST}:$B${MO_TOT - 1})", N_RECORDS),
    },
    "qty": {
        "明细": (f"=SUM({RD('G')})", TOTAL_QTY_ALL),
        "交叉": (f"=SUM({CCS}!$J${CC_FIRST}:$J${CC_LAST})", TOTAL_QTY_ALL),
        "渠道月": (f"=SUM({CHS}!$C${CH_Q_FIRST}:$F${CH_Q_TOT - 1})", TOTAL_QTY_ALL),
        "品类月": (f"=SUM({CTS}!$C${CT_Q_FIRST}:$F${CT_Q_TOT - 1})", TOTAL_QTY_ALL),
        "渠道": (f"=SUM({CHS}!$G${CH_Q_FIRST}:$G${CH_Q_TOT - 1})", TOTAL_QTY_ALL),
        "品类": (f"=SUM({CTS}!$G${CT_Q_FIRST}:$G${CT_Q_TOT - 1})", TOTAL_QTY_ALL),
        "月度": (f"=SUM({CHS}!$C${MO_FIRST}:$C${MO_TOT - 1})", TOTAL_QTY_ALL),
    },
    "amt": {
        "明细": (f"=SUM({DET}!$J${D_FIRST}:$J${D_LAST})", TOTAL_AMT_ALL),
        "交叉": (f"=SUM({CCS}!$K${CC_FIRST}:$K${CC_LAST})", TOTAL_AMT_ALL),
        "渠道月": (f"=SUM({CHS}!$C${CH_A_FIRST}:$F${CH_A_TOT - 1})", TOTAL_AMT_ALL),
        "品类月": (f"=SUM({CTS}!$C${CT_A_FIRST}:$F${CT_A_TOT - 1})", TOTAL_AMT_ALL),
        "渠道": (f"=SUM({CHS}!$G${CH_A_FIRST}:$G${CH_A_TOT - 1})", TOTAL_AMT_ALL),
        "品类": (f"=SUM({CTS}!$G${CT_A_FIRST}:$G${CT_A_TOT - 1})", TOTAL_AMT_ALL),
        "月度": (f"=SUM({CHS}!$D${MO_FIRST}:$D${MO_TOT - 1})", TOTAL_AMT_ALL),
    },
}
CLS_LV_ORDER = ["明细", "交叉", "渠道月", "品类月", "渠道", "品类", "月度"]
CLS_LAST_ROW = 3 + len(CLS_METRICS)   # 6
for idx, (mname, mkey, total) in enumerate(CLS_METRICS):
    ri = 4 + idx
    is_amt = mkey == "amt"
    put(ws_cl, ri, 1, mname)
    for j, lv in enumerate(CLS_LV_ORDER):
        f, cache = LV[mkey][lv]
        put(ws_cl, ri, 2 + j, (f, cache), fmt=NUM2_FMT if is_amt else INT_FMT)
    if is_amt:
        put(ws_cl, ri, 9, ("=ROUND(MAX(" + ",".join(
            f"ABS(B{ri}-{get_column_letter(2 + j)}{ri})" for j in range(7)) + "),2)",
            Decimal("0.00")), fmt=NUM2_FMT)
    else:
        put(ws_cl, ri, 9, ("=MAX(" + ",".join(
            f"ABS(B{ri}-{get_column_letter(2 + j)}{ri})" for j in range(7)) + ")",
            0), fmt=INT_FMT)
    put(ws_cl, ri, 10, (f'=IF(I{ri}=0,"闭合","不闭合")', "闭合"))
# 台账金额勾稽块
put(ws_cl, 8, 1, "台账金额勾稽（登记 vs 复算）", bold=True)
put(ws_cl, 9, 1, "台账登记金额合计")
put(ws_cl, 9, 2, (f"=SUM({DET}!$I${D_FIRST}:$I${D_LAST})", TOTAL_REG_ALL), fmt=NUM2_FMT)
put(ws_cl, 9, 3, "复算金额合计")
put(ws_cl, 9, 4, (f"=SUM({DET}!$J${D_FIRST}:$J${D_LAST})", TOTAL_AMT_ALL), fmt=NUM2_FMT)
put(ws_cl, 9, 5, "勾稽差合计")
put(ws_cl, 9, 6, (f"=SUM({DET}!$K${D_FIRST}:$K${D_LAST})", DISC_DIFF_SUM), fmt=NUM2_FMT)
put(ws_cl, 9, 7, "差异记录数")
put(ws_cl, 9, 8, (f'=COUNTIF({DET}!$K${D_FIRST}:$K${D_LAST},"<>0")', N_DISC), fmt=INT_FMT)
put(ws_cl, 10, 1, "勾稽判定")
put(ws_cl, 10, 2, (f'=IF(H9=0,"无差异","存在差异，已按复算口径更正")',
                   "存在差异，已按复算口径更正" if N_DISC else "无差异"))
put(ws_cl, 11, 1, "复算口径闭合判定")
put(ws_cl, 11, 2, (f"=IF(MAX(I4:I{CLS_LAST_ROW})=0,\"复算口径全部闭合\",\"存在不闭合\")",
                   "复算口径全部闭合"))
autowidth(ws_cl, [18, 15, 15, 15, 15, 15, 15, 15, 13, 24])
wrap_all(ws_cl)
print("closure sheet done")

# ---- Sheet1 需求汇总结论总览 ----
ws = ws_sum
ws.cell(row=1, column=1, value=f"{ENTITY} · 渠道月度需求汇总核算结论总览").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=4)
for ccol, h in enumerate(["指标", "数值", "单位", "口径"], 1):
    put(ws, 3, ccol, h, bold=True, fill=HDR_FILL)

N_WAVE_CH = sum(1 for c in CH_CODES if CH_WAVE[c])
N_OK_CH = len(CH_CODES) - N_WAVE_CH
N_WAVE_CAT = sum(1 for k in CAT_CODES if CAT_WAVE[k])
N_OK_CAT = len(CAT_CODES) - N_WAVE_CAT
N_WAVE_CELL = sum(1 for key in CC_WAVE if CC_WAVE[key])
N_OK_CELL = len(CC_WAVE) - N_WAVE_CELL
top_ch = max(CH_CODES, key=lambda c: CH_TOT_QTY[c])
top_cat = max(CAT_CODES, key=lambda k: CAT_TOT_QTY[k])
top_ch_share = pct6_ratio(CH_TOT_QTY[top_ch], TOTAL_QTY_ALL)
top_cat_share = pct6_ratio(CAT_TOT_QTY[top_cat], TOTAL_QTY_ALL)

summary_rows = [
    ("归集渠道数", (f"=COUNTA({CHS}!$A${CH_Q_FIRST}:$A${CH_Q_TOT - 1})", len(CH_CODES)), "个", "附件01渠道清单"),
    ("归集品类数", (f"=COUNTA({CTS}!$A${CT_Q_FIRST}:$A${CT_Q_TOT - 1})", len(CATS)), "个", "附件01品类清单"),
    ("归集月数", (f"=COUNTA({CHS}!$A${MO_FIRST}:$A${MO_TOT - 1})", N_MONTHS), "个", "2025-12至2026-03"),
    ("需求明细记录数", (f"=COUNTA({DET}!$A${D_FIRST}:$A${D_LAST})", N_RECORDS), "条", "附件03明细台账"),
    ("四月需求件数合计", (f"=SUM({RD('G')})", TOTAL_QTY_ALL), "件", "复算口径=渠道月度计划件数合计"),
    ("月均需求件数", None, "件", "四月件数合计÷4"),   # 占位，写入时用公式引用上一行
    ("复算金额合计", (f"=SUM({DET}!$J${D_FIRST}:$J${D_LAST})", TOTAL_AMT_ALL), "元", "件数×均价ROUND_HALF_UP"),
    ("台账登记金额合计", (f"=SUM({DET}!$I${D_FIRST}:$I${D_LAST})", TOTAL_REG_ALL), "元", "渠道台账登记值"),
    ("台账勾稽差异合计", (f"=SUM({DET}!$K${D_FIRST}:$K${D_LAST})", DISC_DIFF_SUM), "元", "登记-复算，差异已更正"),
    ("勾稽差异记录数", (f'=COUNTIF({DET}!$K${D_FIRST}:$K${D_LAST},"<>0")', N_DISC), "条", "差异≠0记录数"),
    ("公司环比2026-01", (f"={CHS}!J{CH_Q_TOT}", MO_MOM["2026-01"]), "比例", "全公司1月vs12月件数环比"),
    ("公司环比2026-02", (f"={CHS}!K{CH_Q_TOT}", MO_MOM["2026-02"]), "比例", "全公司2月vs1月件数环比"),
    ("公司环比2026-03", (f"={CHS}!L{CH_Q_TOT}", MO_MOM["2026-03"]), "比例", "全公司3月vs2月件数环比"),
    ("公司环比判定", (f"={CHS}!M{CH_Q_TOT}", co_wave), "判定", "任一环比|值|>20%判需求波动"),
    ("波动渠道数", (f'=COUNTIF({CHS}!$M${CH_Q_FIRST}:$M${CH_Q_TOT - 1},"需求波动")', N_WAVE_CH), "个", "渠道层任一环比超阈值"),
    ("平稳渠道数", (f'=COUNTIF({CHS}!$M${CH_Q_FIRST}:$M${CH_Q_TOT - 1},"平稳")', N_OK_CH), "个", "渠道层全部环比≤阈值"),
    ("波动品类数", (f'=COUNTIF({CTS}!$M${CT_Q_FIRST}:$M${CT_Q_TOT - 1},"需求波动")', N_WAVE_CAT), "个", "品类层任一环比超阈值"),
    ("平稳品类数", (f'=COUNTIF({CTS}!$M${CT_Q_FIRST}:$M${CT_Q_TOT - 1},"平稳")', N_OK_CAT), "个", "品类层全部环比≤阈值"),
    ("波动格数", (f'=COUNTIF({CCS}!$P${CC_FIRST}:$P${CC_LAST},"需求波动")', N_WAVE_CELL), "格", "格级任一环比超阈值"),
    ("平稳格数", (f'=COUNTIF({CCS}!$P${CC_FIRST}:$P${CC_LAST},"平稳")', N_OK_CELL), "格", "格级全部环比≤阈值"),
    ("最大渠道件数占比", (f"=MAX({CHS}!$H${CH_Q_FIRST}:$H${CH_Q_TOT - 1})", top_ch_share), "比例", "四月合计件数占比最大者"),
    ("最大渠道", (f"=INDEX({CHS}!$B${CH_Q_FIRST}:$B${CH_Q_TOT - 1},"
                  f"MATCH(MAX({CHS}!$H${CH_Q_FIRST}:$H${CH_Q_TOT - 1}),"
                  f"{CHS}!$H${CH_Q_FIRST}:$H${CH_Q_TOT - 1},0))",
                  CH_BY_CODE[top_ch][1]), "渠道", "件数占比最大渠道"),
    ("最大品类件数占比", (f"=MAX({CTS}!$H${CT_Q_FIRST}:$H${CT_Q_TOT - 1})", top_cat_share), "比例", "四月合计件数占比最大者"),
    ("最大品类", (f"=INDEX({CTS}!$B${CT_Q_FIRST}:$B${CT_Q_TOT - 1},"
                  f"MATCH(MAX({CTS}!$H${CT_Q_FIRST}:$H${CT_Q_TOT - 1}),"
                  f"{CTS}!$H${CT_Q_FIRST}:$H${CT_Q_TOT - 1},0))",
                  CAT_BY_CODE[top_cat][1]), "品类", "件数占比最大品类"),
    ("恰压线判例数", 3, "项", "TM渠道+20%、CB-MATER格+20%、CB-CARE格-20%"),
    ("台账差异更正金额", (f"={CLS}!F9", DISC_DIFF_SUM), "元", "勾稽差异合计（已更正）"),
    ("最大归集闭合差", (f"=MAX({CLS}!$I$4:$I${CLS_LAST_ROW})", Decimal("0")), "元", "七层级闭合差最大值"),
    ("全部闭合", None, "判定", "最大闭合差=0即全部闭合"),   # 占位，引用闭合差行
]
# 处理两个占位行：月均件数引用件数合计行；全部闭合引用闭合差行
_qty_row = 4 + summary_rows.index(next(r for r in summary_rows if r[0] == "四月需求件数合计"))
summary_rows[5] = ("月均需求件数", (f"=ROUND(B{_qty_row}/4,0)", TOTAL_QTY_ALL // 4), "件",
                   "四月件数合计÷4")
_cls_row = 4 + summary_rows.index(next(r for r in summary_rows if r[0] == "最大归集闭合差"))
summary_rows[-1] = ("全部闭合", (f'=IF(B{_cls_row}=0,"是","否")', "是"), "判定",
                    "最大闭合差=0即全部闭合")

for ri, row in enumerate(summary_rows, 4):
    label, val, unit, note = row
    put(ws, ri, 1, label)
    fmt = None
    if isinstance(val, tuple):
        cache = val[1]
        if unit == "比例":
            fmt = PCT6_FMT
        elif unit == "元":
            fmt = NUM2_FMT
        elif isinstance(cache, (int, float, Decimal)) and not isinstance(cache, str):
            if abs(D(cache)) >= 1000:
                fmt = NUM2_FMT if unit == "元" else INT_FMT
            else:
                fmt = INT_FMT if float(cache) == int(float(cache)) else NUM2_FMT
    put(ws, ri, 2, val, fmt=fmt)
    put(ws, ri, 3, unit)
    put(ws, ri, 4, note)
autowidth(ws, [24, 20, 8, 56])
wrap_all(ws)
print("summary sheet done")

# ---- Sheet8 需求汇总报告与建议 ----
ws = ws_rep
ws.cell(row=1, column=1, value=f"{ENTITY} · 渠道月度需求汇总核算报告").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=2)

def fmt_int(x):
    return f"{int(x):,}"


def fmt_amt(x):
    return f"{D(x):,.2f}"


def fmt_pct(x):
    return f"{D(x) * 100:.2f}%"


# 取若干报告用数
ch_share_txt = "、".join(f"{CH_BY_CODE[c][1]}{fmt_pct(pct6_ratio(CH_TOT_QTY[c], TOTAL_QTY_ALL))}"
                        for c in CH_CODES)
cat_share_txt = "、".join(f"{CAT_BY_CODE[k][1]}{fmt_pct(pct6_ratio(CAT_TOT_QTY[k], TOTAL_QTY_ALL))}"
                         for k in CAT_CODES)
top_wave_cells = sorted(((CC_MAX_ABS[key], key) for key in CC_WAVE if CC_WAVE[key]),
                        reverse=True)[:3]
top_wave_txt = "、".join(f"{CH_BY_CODE[c][1]}×{CAT_BY_CODE[k][1]}"
                        for _, (c, k) in top_wave_cells)
rep_lines = [
    ("一、归集范围与口径",
     f"本次归集覆盖{len(CHANNELS)}个常态渠道（天猫旗舰店、京东自营旗舰店、抖音商城、私域渠道、跨境渠道）、"
     f"{len(CATS)}个标准品类、{N_MONTHS}个归集月（2025-12至2026-03），共{N_RECORDS}条渠道月度需求记录。"
     "需求金额=需求件数×结算均价（ROUND_HALF_UP保留2位）；环比=当月件数÷上月件数-1保留6位；"
     "|环比|>20%判需求波动，恰=±20%按低档判平稳。本次为常态月度归集，不含大促专项预测。"),
    ("二、总体结论",
     f"四个归集月需求件数合计{fmt_int(TOTAL_QTY_ALL)}件，复算金额合计{fmt_amt(TOTAL_AMT_ALL)}元，"
     f"月均{fmt_int(TOTAL_QTY_ALL // 4)}件。公司层面环比：2026-01为{fmt_pct(MO_MOM['2026-01'])}、"
     f"2026-02为{fmt_pct(MO_MOM['2026-02'])}、2026-03为{fmt_pct(MO_MOM['2026-03'])}，"
     "3月环比+25.38%超20%阈值判需求波动，主因为春节假期后全渠道需求回补。"),
    ("三、渠道维度发现",
     f"渠道件数占比：{ch_share_txt}。天猫旗舰店占比最大（{fmt_pct(top_ch_share)}）。"
     "波动判定：天猫、私域、跨境三渠道三期环比均在±20%阈值内判平稳"
     "（天猫3月环比恰=+20.000%压线按低档判平稳）；京东3月环比+24.32%判需求波动；"
     "抖音2月-27.78%、3月+92.31%双向波动，为全渠道波动幅度最大渠道。"),
    ("四、品类维度发现",
     f"品类件数占比：{cat_share_txt}。纸尿裤与湿巾占比最大（{fmt_pct(top_cat_share)}）。"
     "波动判定：纸尿裤与湿巾、婴童洗护、寝居用品三品类三期环比均在阈值内判平稳"
     "（婴童洗护3月+19.71%接近阈值未超）；喂养用品、棉品服饰、益智玩具、孕产用品四品类"
     "3月环比+25.26%~+56.34%均超阈值判需求波动，集中于节后回补与换季上新。"),
    ("五、渠道×品类交叉发现",
     f"35个渠道×品类格中{N_WAVE_CELL}格判需求波动、{N_OK_CELL}格平稳。"
     f"波动格主要集中在抖音商城与京东渠道的3月回补（最大绝对环比前列：{top_wave_txt}）；"
     "恰压线判例2格：跨境×孕产用品3月环比恰=+20.000%、跨境×婴童洗护1月环比恰=-20.000%，"
     "均按低档判平稳。"),
    ("六、波动识别结论",
     "三级波动判定结果：渠道层2个波动渠道（京东、抖音）、3个平稳渠道；品类层4个波动品类、"
     "3个平稳品类；格层19个波动格、16个平稳格。波动集中于2026-02春节假期月下行与"
     "2026-03节后回补上行两个方向，属节点性波动为主，建议结合月度日历归因跟踪。"),
    ("七、口径核对结论",
     f"七层归集（明细/渠道×品类/渠道×月份/品类×月份/渠道/品类/月度，对应附件05 L1~L7）"
     f"在记录数、需求件数、复算金额三项指标上逐级闭合，最大绝对差0.00。台账勾稽发现1条登记金额差异：{PLANTED['rid']}登记"
     f"{fmt_amt(PLANTED['reg_amt'])}元、复算{fmt_amt(PLANTED['calc_amt'])}元、差{PLANTED['diff']}元，"
     "已按复算口径更正并纳入归集，勾稽差异记录数1条已闭环。"),
    ("八、计划建议",
     "1. 抖音商城按双向波动渠道管理：2月需求收缩期核查库存与退货风险，3月+92.31%回补期"
     "提前锁定备货与直播排期，避免缺货。\n"
     "2. 京东3月+24.32%波动建议核查自营备货深度与入仓节奏。\n"
     "3. 喂养用品、棉品服饰、益智玩具、孕产用品四个波动品类在3月换季上新窗口做结构性备货，"
     "纸尿裤与湿巾、婴童洗护、寝居用品按平稳口径执行常规补货。\n"
     "4. 跨境×孕产用品、跨境×婴童洗护两格恰压线判例，列入下月持续观察名单。\n"
     "5. 建立台账金额月度勾稽例行检查，本次发现的1条差异建议回查渠道登记环节。"),
]
r = 3
for title, body in rep_lines:
    ws.cell(row=r, column=1, value=title).font = Font(bold=True, size=11)
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
    r += 1
    for para in body.split("\n"):
        c = ws.cell(row=r, column=1, value=para)
        c.alignment = Alignment(wrap_text=True, vertical="top")
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
        ws.row_dimensions[r].height = max(30, 16 * (len(para) // 60 + para.count("\n") + 1))
        r += 1
    r += 1
autowidth(ws, [24, 110])
print("report sheet done")

# ============================================================
# 十二、保存交付物并做语义复核
# ============================================================
DELIV = os.path.join(ROOT, "answers", TID, "deliverables")
os.makedirs(DELIV, exist_ok=True)
deliv_path = os.path.join(DELIV, "棉朵BloomBaby_渠道月度需求汇总底稿.xlsx")
expected_cache = save_with_cache(wb, deliv_path)
cache_errors = verify_formula_cache(deliv_path, expected_cache)
assert not cache_errors, "公式缓存回读误差: " + "; ".join(cache_errors[:10])
print("deliverable saved; formula cache verified")

# 语义复核：重读交付物，对关键公式单元格用 Python 复算
wb2 = openpyxl.load_workbook(deliv_path, data_only=False)
wbv = openpyxl.load_workbook(deliv_path, data_only=True)
ws_d2 = wb2["需求明细归集"]
ws_c2 = wb2["渠道月度需求汇总"]
ws_t2 = wb2["品类月度需求汇总"]
ws_x2 = wb2["渠道品类需求交叉"]
ws_k2 = wb2["汇总口径核对"]
ws_v2 = wbv["需求明细归集"]
ws_cv = wbv["渠道月度需求汇总"]
ws_tv = wbv["品类月度需求汇总"]
ws_xv = wbv["渠道品类需求交叉"]
ws_kv = wbv["汇总口径核对"]
ws_sv = wbv["需求汇总结论总览"]

errors = []
# 1) 明细行数与复算金额合计
n_rows = sum(1 for i in range(D_FIRST, D_LAST + 1) if ws_v2.cell(row=i, column=1).value)
if n_rows != N_RECORDS:
    errors.append(f"明细行数 {n_rows} != {N_RECORDS}")
sum_j = sum(D(ws_v2.cell(row=i, column=10).value or 0) for i in range(D_FIRST, D_LAST + 1))
if abs(sum_j - TOTAL_AMT_ALL) > Decimal("0.005"):
    errors.append(f"明细复算金额合计 {sum_j} != {TOTAL_AMT_ALL}")
sum_i = sum(D(ws_v2.cell(row=i, column=9).value or 0) for i in range(D_FIRST, D_LAST + 1))
if abs(sum_i - TOTAL_REG_ALL) > Decimal("0.005"):
    errors.append(f"明细登记金额合计 {sum_i} != {TOTAL_REG_ALL}")
# 2) 勾稽差：恰1条非零且=植入差异
nz = [(i, ws_v2.cell(row=i, column=11).value) for i in range(D_FIRST, D_LAST + 1)
      if ws_v2.cell(row=i, column=11).value not in (None, 0, 0.0)]
if len(nz) != 1 or abs(D(nz[0][1]) - PLANTED["diff"]) > Decimal("0.005"):
    errors.append(f"勾稽差非零记录数/值异常: {nz[:3]}")
# 3) 渠道层合计=明细合计（件数G列合计行 / 金额G列合计行）
if abs(D(ws_cv.cell(row=CH_Q_TOT, column=7).value) - TOTAL_QTY_ALL) > Decimal("0.005"):
    errors.append("渠道层四月合计件数与明细不符")
if abs(D(ws_cv.cell(row=CH_A_TOT, column=7).value) - TOTAL_AMT_ALL) > Decimal("0.005"):
    errors.append("渠道层四月合计金额与明细不符")
# 4) 品类层合计=明细合计
if abs(D(ws_tv.cell(row=CT_Q_TOT, column=7).value) - TOTAL_QTY_ALL) > Decimal("0.005"):
    errors.append("品类层四月合计件数与明细不符")
if abs(D(ws_tv.cell(row=CT_A_TOT, column=7).value) - TOTAL_AMT_ALL) > Decimal("0.005"):
    errors.append("品类层四月合计金额与明细不符")
# 5) 交叉层合计=明细合计
if abs(D(ws_xv.cell(row=CC_TOT, column=10).value) - TOTAL_QTY_ALL) > Decimal("0.005"):
    errors.append("交叉层四月合计件数与明细不符")
if abs(D(ws_xv.cell(row=CC_TOT, column=11).value) - TOTAL_AMT_ALL) > Decimal("0.005"):
    errors.append("交叉层四月合计金额与明细不符")
# 6) 月度层合计=明细合计
if abs(D(ws_cv.cell(row=MO_TOT, column=3).value) - TOTAL_QTY_ALL) > Decimal("0.005"):
    errors.append("月度层件数合计与明细不符")
if abs(D(ws_cv.cell(row=MO_TOT, column=4).value) - TOTAL_AMT_ALL) > Decimal("0.005"):
    errors.append("月度层金额合计与明细不符")
# 7) 闭合校验全“闭合”
for i in range(4, CLS_LAST_ROW + 1):
    if ws_kv.cell(row=i, column=10).value != "闭合":
        errors.append(f"闭合校验行{i}判定非闭合: {ws_kv.cell(row=i, column=10).value}")
        break
# 8) 总览关键值（按指标名定位行复算）
def find_row(sheet_vals, name):
    for row in sheet_vals.iter_rows(min_row=4, max_col=1):
        if row[0].value == name:
            return row[0].row
    return None
for name, exp in [("归集渠道数", 5), ("归集品类数", 7), ("归集月数", 4),
                  ("需求明细记录数", N_RECORDS), ("四月需求件数合计", TOTAL_QTY_ALL),
                  ("复算金额合计", TOTAL_AMT_ALL), ("台账登记金额合计", TOTAL_REG_ALL),
                  ("勾稽差异记录数", N_DISC), ("波动渠道数", N_WAVE_CH),
                  ("波动品类数", N_WAVE_CAT), ("波动格数", N_WAVE_CELL),
                  ("全部闭合", "是")]:
    rr = find_row(ws_sv, name)
    if rr is None:
        errors.append(f"总览缺指标 {name}")
        continue
    v = ws_sv.cell(row=rr, column=2).value
    if isinstance(exp, str):
        if v != exp:
            errors.append(f"总览[{name}]={v!r} 期望{exp!r}")
    elif abs(D(v) - D(exp)) > Decimal("0.01"):
        errors.append(f"总览[{name}]={v!r} 期望{exp!r}")
assert not errors, "语义复核失败: " + "; ".join(errors)
print("semantic recheck OK")

# ============================================================
# 十三、统计与断言
# ============================================================
stats = {
    "tid": TID,
    "entity": ENTITY,
    "generated": REPORT_DATE.isoformat(),
    "period_months": PERIOD_MONTHS,
    "records": N_RECORDS,
    "channels": len(CHANNELS),
    "categories": len(CATS),
    "channel_month_cells": len(CH_CODES) * N_MONTHS,
    "cat_month_cells": len(CATS) * N_MONTHS,
    "cross_cells": len(CH_CODES) * len(CATS),
    "total_demand_qty": int(TOTAL_QTY_ALL),
    "total_calc_amount": float(TOTAL_AMT_ALL),
    "total_reg_amount": float(TOTAL_REG_ALL),
    "month_qty": {m: int(MO_QTY[m]) for m in PERIOD_MONTHS},
    "month_mom": {cur: MO_MOM[cur] for cur, _ in TRANS},
    "company_mom_verdict": co_wave,
    "channel_mom": {c: {cur: CH_MOM[(c, cur)] for cur, _ in TRANS} for c in CH_CODES},
    "channel_verdicts": {c: ("需求波动" if CH_WAVE[c] else "平稳") for c in CH_CODES},
    "cat_mom": {k: {cur: CAT_MOM[(k, cur)] for cur, _ in TRANS} for k in CAT_CODES},
    "cat_verdicts": {k: ("需求波动" if CAT_WAVE[k] else "平稳") for k in CAT_CODES},
    "cross_wave_cells": N_WAVE_CELL,
    "cross_ok_cells": N_OK_CELL,
    "exact_boundary_cases": {
        "channel_TM_2026-03": CH_MOM[("CH-TM", "2026-03")],
        "cell_CB_MATER_2026-03": CC_MOM[("CH-CB", "MATER", "2026-03")],
        "cell_CB_CARE_2026-01": CC_MOM[("CH-CB", "CARE", "2026-01")],
    },
    "planted_discrepancy": {
        "rid": PLANTED["rid"], "calc_amt": float(PLANTED["calc_amt"]),
        "reg_amt": float(PLANTED["reg_amt"]), "diff": float(PLANTED["diff"]),
    },
    "attachments": [
        "附件01_渠道需求汇总任务总账.xlsx",
        "附件02_渠道需求口径与波动判定规范.xlsx",
        "附件03_渠道月度需求明细台账.xlsx",
        "附件04_渠道经营基准数据.xlsx",
        "附件05_渠道需求归集与波动识别规范.xlsx",
    ],
    "deliverable": "棉朵BloomBaby_渠道月度需求汇总底稿.xlsx",
    "assertions": {
        "records_eq_140": N_RECORDS == 140,
        "channels_eq_5": len(CHANNELS) == 5,
        "cats_eq_7": len(CATS) == 7,
        "months_eq_4": N_MONTHS == 4,
        "channel_row_sums_exact": all(
            CH_MO_QTY[(c, m)] == CH_MONTH_QTY[c][m] for c in CH_CODES for m in PERIOD_MONTHS),
        "detail_qty_eq_total": TOTAL_QTY_ALL == GRAND_QTY,
        "ch_layer_qty_eq_total": abs(D(ws_cv.cell(row=CH_Q_TOT, column=7).value) - TOTAL_QTY_ALL) <= Decimal("0.005"),
        "ct_layer_qty_eq_total": abs(D(ws_tv.cell(row=CT_Q_TOT, column=7).value) - TOTAL_QTY_ALL) <= Decimal("0.005"),
        "cc_layer_qty_eq_total": abs(D(ws_xv.cell(row=CC_TOT, column=10).value) - TOTAL_QTY_ALL) <= Decimal("0.005"),
        "mo_layer_qty_eq_total": abs(D(ws_cv.cell(row=MO_TOT, column=3).value) - TOTAL_QTY_ALL) <= Decimal("0.005"),
        "ch_layer_amt_eq_total": abs(D(ws_cv.cell(row=CH_A_TOT, column=7).value) - TOTAL_AMT_ALL) <= Decimal("0.005"),
        "ct_layer_amt_eq_total": abs(D(ws_tv.cell(row=CT_A_TOT, column=7).value) - TOTAL_AMT_ALL) <= Decimal("0.005"),
        "cc_layer_amt_eq_total": abs(D(ws_xv.cell(row=CC_TOT, column=11).value) - TOTAL_AMT_ALL) <= Decimal("0.005"),
        "mo_layer_amt_eq_total": abs(D(ws_cv.cell(row=MO_TOT, column=4).value) - TOTAL_AMT_ALL) <= Decimal("0.005"),
        "closure_all_zero": all(
            ws_kv.cell(row=i, column=9).value in (0, 0.0, None)
            or abs(D(ws_kv.cell(row=i, column=9).value)) <= Decimal("0.005")
            for i in range(4, CLS_LAST_ROW + 1)),
        "closure_verdicts_all_ok": all(
            ws_kv.cell(row=i, column=10).value == "闭合" for i in range(4, CLS_LAST_ROW + 1)),
        "discrepancy_count_eq_1": N_DISC == 1,
        "tm_channel_mom_exact_20": CH_MOM[("CH-TM", "2026-03")] == 0.2,
        "cb_mater_cell_mom_exact_20": CC_MOM[("CH-CB", "MATER", "2026-03")] == 0.2,
        "cb_care_cell_mom_exact_neg20": CC_MOM[("CH-CB", "CARE", "2026-01")] == -0.2,
        "tm_verdict_flat": CH_WAVE["CH-TM"] is False,
        "jd_wave_exists": CH_WAVE["CH-JD"] is True,
        "dy_wave_exists": CH_WAVE["CH-DY"] is True,
        "sleep_cat_flat": CAT_WAVE["SLEEP"] is False,
        "apparel_cat_wave": CAT_WAVE["APPAREL"] is True,
        "company_mar_wave": MO_MOM["2026-03"] is not None and abs(D(MO_MOM["2026-03"])) > WAVE_HIGH,
        "wave_cells_19": N_WAVE_CELL == 19,
        "boundary_cells_exactly_2": len(_exact_cells) == 2,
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
with open(os.path.join(TMP, "stats.json"), "w", encoding="utf-8") as f:
    json.dump(stats, f, ensure_ascii=False, indent=2, default=str)
print("stats.json written; assertions all pass")
print("ALL DONE")
