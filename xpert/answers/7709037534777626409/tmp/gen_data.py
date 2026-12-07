#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037534777626409 国际履约工作流 > 监控跨境物流节点（P2，meta_hit=false）
场景：棉朵BloomBaby 出口/进口清关节点专项监控——48票跨境批次×出口/进口2个清关节点
      =96条节点事件，深度核验单证齐备性、查验滞留、HS编码归类复核与节点时效，
      输出9表结构化Excel清关监控底稿（真实公式+OOXML缓存）。
      与同波 T3 全链路节点监控区隔：本题只覆盖出口/进口清关两个关务节点，
      不含揽收/干线/派送等全链路节点。
产出：attachments/ 5份 xlsx + deliverables/ 1份 xlsx + tmp/stats.json
"""
import json
import os
import random
import sys
import zipfile
import xml.etree.ElementTree as ET
from collections import defaultdict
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

TID = "7709037534777626409"
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
for d in (ATT, DEL, HERE):
    os.makedirs(d, exist_ok=True)

ENTITY = "棉朵BloomBaby"
LEGAL_ENTITY = "棉朵（上海）母婴科技有限公司"
PERIOD_START = date(2026, 2, 1)
PERIOD_END = date(2026, 4, 15)
PERIOD_DAYS = (PERIOD_END - PERIOD_START).days + 1          # 74
REPORT_DATE = date(2026, 4, 22)

NODE_EX = "出口清关"
NODE_IM = "进口清关"
NODES = [NODE_EX, NODE_IM]

# ============================================================
# 一、样式、公式缓存与通用写表工具（与同波 P2 包同构）
# ============================================================
HDR_FILL = PatternFill("solid", fgColor="1F4E78")
HDR_FONT = Font(color="FFFFFF", bold=True, size=10)
TITLE_FONT = Font(bold=True, size=12, color="1F4E78")
NOTE_FONT = Font(italic=True, size=9, color="595959")
THIN = Border(left=Side(style="thin", color="D9D9D9"), right=Side(style="thin", color="D9D9D9"),
              top=Side(style="thin", color="D9D9D9"), bottom=Side(style="thin", color="D9D9D9"))
FORMULA_CACHE = {}

DATE_FMT = "yyyy-mm-dd"
DT_FMT = "yyyy-mm-dd hh:mm"
INT_FMT = "#,##0"
NUM2_FMT = "#,##0.00"
H1_FMT = "0.0"
RATIO6_FMT = "0.000000"
PCT6_FMT = "0.000000%"


def D(x):
    return Decimal(str(x))


def q2(x):
    return Decimal(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def q1(x):
    return Decimal(x).quantize(Decimal("0.1"), rounding=ROUND_HALF_UP)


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


def hours_between(t1, t2):
    return q1(Decimal(str((t2 - t1).total_seconds())) / Decimal(3600))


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
# 二、走廊、判定阈值与单证规范（输入事实，附件02同口径）
# ============================================================
# (编码, 名称, 目的国, 运输方式, 口岸)
CORRIDORS = [
    ("CR-SHA-LAX", "上海→美国洛杉矶", "美国", "海运", "上海外高桥海关→洛杉矶港"),
    ("CR-SHA-JFK", "上海→美国纽约", "美国", "空运", "上海浦东机场→纽约肯尼迪机场"),
    ("CR-NGB-HAM", "宁波→德国汉堡", "德国", "海运", "宁波海关→汉堡港"),
    ("CR-SHA-FEL", "上海→英国费利克斯托", "英国", "海运", "上海外高桥海关→费利克斯托港"),
    ("CR-NGB-SYD", "宁波→澳大利亚悉尼", "澳大利亚", "海运", "宁波海关→悉尼港"),
    ("CR-SHA-NRT", "上海→日本东京", "日本", "空运", "上海浦东机场→成田机场"),
]
COR_BY_CODE = {c[0]: c for c in CORRIDORS}
COR_BY_IDX = {i: c for i, c in enumerate(CORRIDORS)}
N_COR = len(CORRIDORS)
SHIP_PER_COR = 8
N_SHIP = N_COR * SHIP_PER_COR                     # 48
N_NODES = N_SHIP * 2                              # 96

# 节点处理时长 SLA（小时）：节点类型×运输方式
SLA_H = {
    (NODE_EX, "海运"): 48,
    (NODE_EX, "空运"): 24,
    (NODE_IM, "海运"): 120,
    (NODE_IM, "空运"): 72,
}
# 查验滞留阈值（小时）：按目的国
DWELL_H = {"美国": 72, "德国": 96, "英国": 96, "澳大利亚": 120, "日本": 48}
# 单证齐备率判定档：=1 齐备；>=0.8 基本齐备；<0.8 缺失
DOC_FULL = Decimal("1")
DOC_MOST = Decimal("0.8")

# 各走廊出口/进口清关必备单证清单（附件04同口径）
DOC_REQ = {
    0: {
        NODE_EX: ["出口货物报关单", "商业发票", "装箱单", "销售合同/订单确认书",
                  "代理报关委托书", "原产地证（享惠申报用）", "熏蒸证书/材质合规证明（适用时）"],
        NODE_IM: ["进口货物报关单（目的国）", "提单/空运单", "商业发票", "装箱单",
                  "原产地证/FTA优惠证书", "ISF提前申报与海关单证（美国）",
                  "目的国进口许可/合规声明（适用品类）"],
    },
    1: {
        NODE_EX: ["出口货物报关单", "商业发票", "装箱单", "销售合同/订单确认书",
                  "代理报关委托书", "原产地证（享惠申报用）"],
        NODE_IM: ["进口货物报关单（目的国）", "提单/空运单", "商业发票", "装箱单",
                  "原产地证/FTA优惠证书", "ISF提前申报与海关单证（美国）",
                  "目的国进口许可/合规声明（适用品类）"],
    },
    2: {
        NODE_EX: ["出口货物报关单", "商业发票", "装箱单", "销售合同/订单确认书",
                  "代理报关委托书", "原产地证（享惠申报用）", "熏蒸证书/材质合规证明（适用时）"],
        NODE_IM: ["进口货物报关单（目的国）", "提单/空运单", "商业发票", "装箱单",
                  "原产地证/FTA优惠证书", "EORI编号与欧盟合规声明",
                  "MSDS/成分安全声明（适用品类）"],
    },
    3: {
        NODE_EX: ["出口货物报关单", "商业发票", "装箱单", "销售合同/订单确认书",
                  "代理报关委托书", "原产地证（享惠申报用）", "熏蒸证书/材质合规证明（适用时）"],
        NODE_IM: ["进口货物报关单（目的国）", "提单/空运单", "商业发票", "装箱单",
                  "原产地证/FTA优惠证书", "UKCA合规声明",
                  "MSDS/成分安全声明（适用品类）"],
    },
    4: {
        NODE_EX: ["出口货物报关单", "商业发票", "装箱单", "销售合同/订单确认书",
                  "代理报关委托书", "原产地证（享惠申报用）", "熏蒸证书/材质合规证明（适用时）"],
        NODE_IM: ["进口货物报关单（目的国）", "提单/空运单", "商业发票", "装箱单",
                  "原产地证/FTA优惠证书", "澳洲biosecurity进口条件声明",
                  "MSDS/成分安全声明（适用品类）"],
    },
    5: {
        NODE_EX: ["出口货物报关单", "商业发票", "装箱单", "销售合同/订单确认书",
                  "原产地证（中日EPA享惠用）"],
        NODE_IM: ["进口货物报关单（目的国）", "提单/空运单", "商业发票", "装箱单",
                  "原产地证/FTA优惠证书", "日本进口许可/合规声明（适用品类）"],
    },
}
# 单证缺失注入计划：g -> (节点类型, 缺失单证名列表)
DOC_MISSING_PLAN = {
    17: (NODE_IM, ["EORI编号与欧盟合规声明", "MSDS/成分安全声明（适用品类）"]),
    38: (NODE_IM, ["澳洲biosecurity进口条件声明", "MSDS/成分安全声明（适用品类）"]),
    3: (NODE_IM, ["ISF提前申报与海关单证（美国）"]),
    11: (NODE_EX, ["代理报关委托书"]),
    23: (NODE_EX, ["熏蒸证书/材质合规证明（适用时）"]),
    29: (NODE_IM, ["UKCA合规声明"]),
    44: (NODE_EX, ["销售合同/订单确认书"]),
}

# ============================================================
# 三、商品品类与HS归类复核样本
# ============================================================
# (品类编码, 品类名称)
CATS = [
    ("DIAPER", "纸尿裤与湿巾"),
    ("FEED", "喂养用品"),
    ("SLEEP", "寝居用品"),
    ("CARE", "婴童洗护"),
    ("APPAREL", "棉品服饰"),
    ("TOY", "益智玩具"),
    ("MATER", "孕产用品"),
]
CAT_BY_CODE = {c[0]: c for c in CATS}
CAT_WEIGHTS = {"DIAPER": 0.22, "FEED": 0.16, "SLEEP": 0.14, "CARE": 0.13,
               "APPAREL": 0.12, "TOY": 0.11, "MATER": 0.12}
assert abs(sum(CAT_WEIGHTS.values()) - 1) < 1e-9

# 商品行：(品类编码, 商品描述, 核定HS编码, 数量区间, 单价USD区间,
#         误报HS编码, 差异类型, 复核说明)；误报HS=None 表示无归类差异判例
PRODUCTS = [
    ("DIAPER", "一次性婴儿纸尿裤", "96190010", (80, 900), (1.8, 6.5),
     "96190090", "子目归类差异", "纸尿裤与卫生巾用品子目归类差异，建议按核定编码申报"),
    ("DIAPER", "婴儿纯水湿巾", "34011900", (30, 300), (2.2, 8.0),
     "34013000", "子目归类差异", "湿巾按清洁制剂子目归类差异，建议按核定编码申报"),
    ("DIAPER", "婴儿纱布口水巾", "63029300", (40, 400), (1.5, 5.0), None, None, None),
    ("FEED", "PPSU婴儿奶瓶", "39241000", (50, 500), (3.5, 15.0),
     "40151900", "材质归类差异", "塑料奶瓶误按橡胶制品归类，建议按核定编码申报"),
    ("FEED", "食品级硅胶奶嘴", "40151900", (60, 600), (0.8, 3.5),
     "39241000", "材质归类差异", "硅胶奶嘴误按塑料制品归类，建议按核定编码申报"),
    ("FEED", "玻璃辅食碗", "70134900", (30, 300), (2.0, 9.0),
     "39241000", "材质归类差异", "玻璃辅食碗误按塑料制品归类，建议按核定编码申报"),
    ("SLEEP", "婴儿纯棉连体睡衣", "61112000", (40, 400), (4.0, 18.0),
     "62092000", "成分归类差异", "棉制针织睡衣误按梭织制品归类，建议按核定编码申报"),
    ("SLEEP", "婴儿防惊睡袋", "62099000", (30, 300), (8.0, 35.0),
     "62093000", "子目归类差异", "睡袋纤维成分子目归类差异，建议按核定编码申报"),
    ("CARE", "婴儿温和洗发沐浴露", "34013000", (24, 240), (2.5, 11.0),
     "33051000", "品目归类差异", "洗护品误按洗发剂品目归类，建议按核定编码申报"),
    ("CARE", "婴童滋润乳", "33049900", (20, 200), (3.0, 14.0),
     "33059000", "子目归类差异", "护肤品子目归类差异，建议按核定编码申报"),
    ("APPAREL", "婴儿针织爬服套装", "61112000", (30, 300), (5.0, 22.0),
     "61113000", "子目归类差异", "针织婴儿服装子目归类差异，建议按核定编码申报"),
    ("APPAREL", "婴幼儿涤纶外套", "62093000", (20, 200), (6.0, 28.0),
     "62092000", "成分归类差异", "涤纶外套误按棉制品归类，建议按核定编码申报"),
    ("TOY", "塑料积木益智玩具", "95030000", (30, 300), (3.0, 16.0),
     "95030090", "子目归类差异", "玩具子目归类差异，建议按核定编码申报"),
    ("TOY", "婴儿手推学步车", "87150000", (10, 100), (15.0, 60.0),
     "95030000", "品目归类差异", "学步车属车辆类品目误按玩具归类，建议按核定编码申报"),
    ("TOY", "婴儿安抚布书", "95030000", (20, 200), (1.5, 7.0),
     "49030000", "品目归类差异", "布书误按印刷品归类，建议按核定编码申报"),
    ("MATER", "孕妇托腹带", "62129000", (20, 200), (4.0, 20.0),
     "63079000", "品目归类差异", "托腹带误按其他纺织成品归类，建议按核定编码申报"),
    ("MATER", "待产包", "63079000", (15, 150), (12.0, 45.0),
     "42029200", "品目归类差异", "待产包误按旅行用品归类，建议按核定编码申报"),
]
PROD_BY_CAT = defaultdict(list)
for p in PRODUCTS:
    PROD_BY_CAT[p[0]].append(p)

# ============================================================
# 四、批次与HS商品行生成
# ============================================================
def rand_dt(rng, d0, d1, hour_lo=8, hour_hi=18):
    """期间内随机日期+半点时间。"""
    span = (d1 - d0).days
    d = d0 + timedelta(days=rng.randrange(span + 1))
    hh = rng.randrange(hour_lo, hour_hi + 1)
    mm = rng.choice([0, 30])
    return datetime(d.year, d.month, d.day, hh, mm)


def hstep(rng, lo, hi):
    """0.5h 步进随机小时数（Decimal）。"""
    n = rng.randrange(int((hi - lo) * 2) + 1)
    return D(lo) + D(n) * D("0.5")


# ---- 批次主档：48票，6走廊×8票 ----
SHIPMENTS = []
for ci, c in enumerate(CORRIDORS):
    for si in range(SHIP_PER_COR):
        g = ci * SHIP_PER_COR + si
        SHIPMENTS.append(dict(
            g=g, code=f"CG26-{g + 1:04d}", corridor=c[0], cname=c[1],
            country=c[2], mode=c[3], port=c[4], ci=ci, si=si,
        ))
SHIP_BY_G = {s["g"]: s for s in SHIPMENTS}

# ---- HS商品行：每票1-3行 ----
def gen_hs_lines(ship):
    rng = random.Random(7709037000 + ship["g"] * 131)
    n = rng.choices([1, 2, 3], weights=[15, 55, 30])[0]
    lines = []
    for k in range(n):
        cat = rng.choices(list(CAT_WEIGHTS), weights=list(CAT_WEIGHTS.values()))[0]
        prod = rng.choice(PROD_BY_CAT[cat])
        qty = rng.randint(prod[3][0], prod[3][1])
        price = q2(D(str(round(rng.uniform(prod[4][0], prod[4][1]), 2))))
        val = q2(D(qty) * price)
        lines.append(dict(
            ship_g=ship["g"], cat=cat, desc=prod[1], qty=qty, price=price, val=val,
            hs_ok=prod[2], hs_wrong=prod[5], diff_type=prod[6], note_ok="申报与核定一致",
            note_mm=prod[7] or "",
        ))
    return lines


ALL_HS_LINES = []
for s in SHIPMENTS:
    ALL_HS_LINES.extend(gen_hs_lines(s))
ALL_HS_LINES.sort(key=lambda l: (l["ship_g"],))
for i, l in enumerate(ALL_HS_LINES, 1):
    l["lid"] = i
N_HS = len(ALL_HS_LINES)

# 批次申报货值 = 其商品行货值合计
SHIP_VALUE = {}
for s in SHIPMENTS:
    SHIP_VALUE[s["g"]] = q2(sum(l["val"] for l in ALL_HS_LINES if l["ship_g"] == s["g"]))
TOTAL_VALUE = q2(sum(SHIP_VALUE.values()))

# ---- HS归类不一致注入：8行，商品行须有误报变体 ----
_mm_candidates = [l for l in ALL_HS_LINES if l["hs_wrong"]]
assert len(_mm_candidates) >= 8
# 均匀抽取8行，尽量分散走廊与批次
_idx = [round(i * (len(_mm_candidates) - 1) / 7) for i in range(8)]
_idx = sorted(set(_idx))
while len(_idx) < 8:
    for i in range(len(_mm_candidates)):
        if i not in _idx:
            _idx.append(i)
            break
    _idx.sort()
MM_LINES = set()
for i in _idx[:8]:
    l = _mm_candidates[i]
    MM_LINES.add(l["lid"])
for l in ALL_HS_LINES:
    if l["lid"] in MM_LINES:
        l["declared_hs"] = l["hs_wrong"]
        l["verified_hs"] = l["hs_ok"]
        l["is_mm"] = True
        l["diff_type_out"] = l["diff_type"]
        l["note_out"] = l["note_mm"]
    else:
        l["declared_hs"] = l["hs_ok"]
        l["verified_hs"] = l["hs_ok"]
        l["is_mm"] = False
        l["diff_type_out"] = "—"
        l["note_out"] = l["note_ok"]
N_MM = len(MM_LINES)
assert N_MM == 8
MM_SHIP_GS = sorted({l["ship_g"] for l in ALL_HS_LINES if l["is_mm"]})

# ============================================================
# 五、清关节点事件生成（含恰压线/边界/零值判例）
# ============================================================
# 注入计划（g 为批次序号 0-47；节点类型 EX/IM）
INSPECT_NODES = {(1, NODE_EX), (2, NODE_IM), (5, NODE_EX), (8, NODE_IM),
                 (9, NODE_EX), (19, NODE_EX), (20, NODE_IM), (21, NODE_IM),
                 (26, NODE_EX), (34, NODE_IM), (45, NODE_EX), (47, NODE_IM)}
DWELL_OVER = {  # (g,node)->(阈值h, 滞留时长h)
    (5, NODE_EX): (72, 84),     # c0 US海运 thr72
    (21, NODE_IM): (96, 104),   # c2 DE海运 thr96
    (34, NODE_IM): (120, 132),  # c4 AU海运 thr120
    (45, NODE_EX): (48, 58),    # c5 JP空运 thr48
}
DWELL_BOUNDARY = {(20, NODE_IM): (96, 96)}   # c2 DE海运 thr96 恰压线
SLA_OVER = {    # (g,node)->处理时长h（>SLA）
    (6, NODE_EX): 52,    # c0 US海运 SLA48
    (13, NODE_EX): 30,   # c1 US空运 SLA24
    (18, NODE_IM): 128,  # c2 DE海运 SLA120
    (25, NODE_IM): 126,  # c3 GB海运 SLA120
    (32, NODE_EX): 55,   # c4 AU海运 SLA48
    (43, NODE_IM): 80,   # c5 JP空运 SLA72
}
SLA_BOUNDARY = {(22, NODE_EX): 48.0}        # c2 DE海运 SLA48 恰压线→时效正常
WATCH_BOUNDARY = {(24, NODE_IM): 96.0}      # c3 GB海运 0.8*SLA=96 恰压线→节点正常
# 查验节点的处理时长显式值（须 > dwell，常规 J 区间容纳不下长查验）
J_OVERRIDE = {
    (5, NODE_EX): 95,     # c0 US海运 dwell84 → J95（兼时效超时）
    (21, NODE_IM): 115,   # c2 DE海运 dwell104 → J115（时效正常）
    (34, NODE_IM): 140,   # c4 AU海运 dwell132 → J140（兼时效超时）
    (45, NODE_EX): 64,    # c5 JP空运 dwell58 → J64（兼时效超时）
    (20, NODE_IM): 110,   # c2 DE海运 dwell=96恰压线 → J110
}
EX_DECLARE_OVERRIDE = {0: datetime(2026, 2, 1, 8, 0)}     # 期间首日
IM_BOUNDARY_NODE = (30, NODE_IM)                          # 期间末日放行判例

J_RANGE = {  # 常规处理时长区间（h），上限均≤0.8×SLA
    (NODE_EX, "海运"): (8, 36),
    (NODE_EX, "空运"): (6, 18),
    (NODE_IM, "海运"): (30, 90),
    (NODE_IM, "空运"): (12, 55),
}
TRANSIT = {"海运": (12, 15), "空运": (2, 4)}   # 干线+等待天数区间


def node_params(rng, ship, node):
    """返回 (处理时长h Decimal, 查验时长h Decimal)；先定查验再定处理，保证 J>=dwell+8。"""
    g = ship["g"]
    key = (g, node)
    mode = ship["mode"]
    jlo, jmax = J_RANGE[(node, mode)]
    thr = DWELL_H[ship["country"]]
    inspected = key in INSPECT_NODES
    # ---- 查验时长 ----
    if not inspected:
        dwell = D("0")
    elif key in DWELL_OVER:
        dwell = D(DWELL_OVER[key][1])
    elif key in DWELL_BOUNDARY:
        dwell = D(DWELL_BOUNDARY[key][1])
    else:
        dmax = min(thr - 8, jmax - 8, 40)      # 空运查验一般不超40h
        dwell = D(rng.randrange(16, int(dmax * 2) + 1)) / D(2)
    # ---- 处理时长 ----
    if key in SLA_OVER:
        j_hours = D(SLA_OVER[key])
    elif key in SLA_BOUNDARY:
        j_hours = D(SLA_BOUNDARY[key])
    elif key in WATCH_BOUNDARY:
        j_hours = D(WATCH_BOUNDARY[key])
    elif key in J_OVERRIDE:
        j_hours = D(J_OVERRIDE[key])
    elif inspected:
        lo = max(jlo, float(dwell) + 8)
        j_hours = hstep(rng, lo, jmax)
        assert j_hours >= dwell + D("8"), (g, node, j_hours, dwell)
    else:
        j_hours = hstep(rng, jlo, jmax)
    if inspected:
        assert j_hours >= dwell + D("2"), (g, node, j_hours, dwell)
    return j_hours, dwell


def gen_nodes():
    """生成96条节点事件；返回 { (g,node): dict }。"""
    nodes = {}
    ex_release = {}
    for s in SHIPMENTS:
        g = s["g"]
        rng = random.Random(7709037100 + g * 977)
        mode = s["mode"]
        # ---- 出口清关节点 ----
        if g in EX_DECLARE_OVERRIDE:
            declare = EX_DECLARE_OVERRIDE[g]
        else:
            declare = rand_dt(rng, date(2026, 2, 1), date(2026, 3, 18))
        j_ex, dwell_ex = node_params(rng, s, NODE_EX)
        release_ex = declare + timedelta(hours=float(j_ex))
        nodes[(g, NODE_EX)] = dict(
            g=g, node=NODE_EX, declare=declare, release=release_ex,
            j_hours=j_ex, dwell=dwell_ex,
        )
        ex_release[g] = release_ex
        # ---- 进口清关节点 ----
        tr_lo, tr_hi = TRANSIT[mode]
        wait_h = rng.randrange(0, 25 if mode == "海运" else 13)
        tr_days = rng.randrange(tr_lo, tr_hi + 1)
        declare_im = ex_release[g] + timedelta(days=tr_days, hours=wait_h)
        # 期间末日判例：g30 进口节点放行=2026-04-15 15:00（J=90h 正常档）
        if (g, NODE_IM) == IM_BOUNDARY_NODE:
            declare_im = datetime(2026, 4, 11, 21, 0)
            j_im, dwell_im = D("90"), D("0")
        else:
            j_im, dwell_im = node_params(rng, s, NODE_IM)
        release_im = declare_im + timedelta(hours=float(j_im))
        nodes[(g, NODE_IM)] = dict(
            g=g, node=NODE_IM, declare=declare_im, release=release_im,
            j_hours=j_im, dwell=dwell_im,
        )
    return nodes


NODES_MAP = gen_nodes()
N_NODE_EVENTS = len(NODES_MAP)
assert N_NODE_EVENTS == N_NODES
# 边界与范围断言
for (g, nt), nd in NODES_MAP.items():
    assert PERIOD_START <= nd["declare"].date() <= PERIOD_END, (g, nt, nd["declare"])
    assert PERIOD_START <= nd["release"].date() <= PERIOD_END, (g, nt, nd["release"])
    assert nd["release"] > nd["declare"]
_b30 = NODES_MAP[(30, NODE_IM)]
assert _b30["release"].date() == PERIOD_END, _b30["release"]
assert NODES_MAP[(0, NODE_EX)]["declare"].date() == PERIOD_START

# 查验时间窗：declare+2h 起，保证 M<=release
for (g, nt), nd in NODES_MAP.items():
    if nd["dwell"] > 0:
        s = SHIP_BY_G[g]
        rng = random.Random(7709037200 + g * 331 + (0 if nt == NODE_EX else 7))
        max_off = float(nd["j_hours"]) - float(nd["dwell"]) - 2
        assert max_off >= 2, (g, nt, nd["j_hours"], nd["dwell"])
        off = rng.randrange(2, int(max_off * 2) + 1) / 2
        l_start = nd["declare"] + timedelta(hours=off)
        m_end = l_start + timedelta(hours=float(nd["dwell"]))
        assert m_end <= nd["release"], (g, nt)
        nd["inspect_start"] = l_start
        nd["inspect_end"] = m_end
    else:
        nd["inspect_start"] = None
        nd["inspect_end"] = None
# ============================================================
# 六、节点事件明细装配与派生判定（python侧镜像，xlsx用真实公式）
# ============================================================
def node_doc(ship, node):
    """返回 (必备数, 齐备数, 缺失清单)；缺失清单元素必须属于该走廊必备单证。"""
    required = DOC_REQ[ship["ci"]][node]
    n_req = len(required)
    plan = DOC_MISSING_PLAN.get(ship["g"])
    miss = list(plan[1]) if plan and plan[0] == node else []
    for m in miss:
        assert m in required, (ship["g"], node, m, required)
    assert len(miss) <= n_req - 1
    return n_req, n_req - len(miss), miss, required


def doc_rate_verdict(rate):
    if rate >= 1:
        return "单证齐备"
    if rate >= DOC_MOST:
        return "单证基本齐备"
    return "单证缺失"


EVENTS = []   # 96条，按 批次→出口→进口 排序
for g in range(N_SHIP):
    s = SHIP_BY_G[g]
    for nt in NODES:
        nd = NODES_MAP[(g, nt)]
        n_req, n_have, miss, required = node_doc(s, nt)
        sla = SLA_H[(nt, s["mode"])]
        thr = DWELL_H[s["country"]]
        j_h = hours_between(nd["declare"], nd["release"])
        dw_h = (hours_between(nd["inspect_start"], nd["inspect_end"])
                if nd["inspect_start"] else D("0"))
        # 与生成值一致性校验
        assert j_h == nd["j_hours"], (g, nt, j_h, nd["j_hours"])
        if nd["dwell"] > 0:
            assert dw_h == nd["dwell"], (g, nt, dw_h, nd["dwell"])
        rate = q6(D(n_have) / D(n_req))
        s_v = doc_rate_verdict(rate)
        v_v = "时效正常" if j_h <= D(sla) else "时效超时"
        w_v = "滞留超时" if dw_h > D(thr) else ("查验正常" if dw_h > 0 else "无查验")
        x_v = ("异常" if (s_v == "单证缺失" or v_v == "时效超时" or w_v == "滞留超时")
               else ("关注" if (dw_h > 0 or j_h > D(sla) * D("0.8") or s_v == "单证基本齐备")
                     else "正常"))
        EVENTS.append(dict(
            seq=len(EVENTS) + 1, rid=f"ND-{len(EVENTS) + 1:04d}", g=g, ship=s, node=nt,
            declare=nd["declare"], release=nd["release"], j_h=j_h, dwell=dw_h,
            inspect=(nd["inspect_start"], nd["inspect_end"]) if nd["inspect_start"] else None,
            sla=sla, thr=thr, n_req=n_req, n_have=n_have, miss=miss,
            required=required, rate=rate, s_v=s_v, v_v=v_v, w_v=w_v, x_v=x_v,
            value=SHIP_VALUE[g] if nt == NODE_EX else D("0"),
        ))
assert len(EVENTS) == N_NODES

# ---- 批次层聚合 ----
def agg_events(evs):
    return dict(
        n=len(evs),
        j=q1(sum(e["j_h"] for e in evs)),
        dwell=q1(sum(e["dwell"] for e in evs)),
        insp=sum(1 for e in evs if e["dwell"] > 0),
        over_dwell=sum(1 for e in evs if e["w_v"] == "滞留超时"),
        over_sla=sum(1 for e in evs if e["v_v"] == "时效超时"),
        miss_docs=sum(e["n_req"] - e["n_have"] for e in evs),
        value=q2(sum(e["value"] for e in evs)),
        req=sum(e["n_req"] for e in evs),
        have=sum(e["n_have"] for e in evs),
    )


BY_COR = {c[0]: agg_events([e for e in EVENTS if e["ship"]["corridor"] == c[0]])
          for c in CORRIDORS}
BY_COUNTRY = {c[2]: agg_events([e for e in EVENTS if e["ship"]["country"] == c[2]])
              for c in CORRIDORS}
# 目的国去重
COUNTRIES = []
for c in CORRIDORS:
    if c[2] not in COUNTRIES:
        COUNTRIES.append(c[2])
BY_NT = {nt: agg_events([e for e in EVENTS if e["node"] == nt]) for nt in NODES}
BY_MODE = {m: agg_events([e for e in EVENTS if e["ship"]["mode"] == m])
           for m in ("海运", "空运")}
BY_SHIP = {}
for s in SHIPMENTS:
    evs = [e for e in EVENTS if e["g"] == s["g"]]
    BY_SHIP[s["g"]] = dict(
        ship=s, agg=agg_events(evs),
        ex_v=next(e["x_v"] for e in evs if e["node"] == NODE_EX),
        im_v=next(e["x_v"] for e in evs if e["node"] == NODE_IM),
        hs_lines=[l for l in ALL_HS_LINES if l["ship_g"] == s["g"]],
    )

# ---- HS层聚合 ----
def agg_hs(lines):
    return dict(
        n=len(lines), qty=sum(l["qty"] for l in lines),
        val=q2(sum(l["val"] for l in lines)),
        mm=sum(1 for l in lines if l["is_mm"]),
        ok=sum(1 for l in lines if not l["is_mm"]),
    )


BY_COR_HS = {c[0]: agg_hs([l for l in ALL_HS_LINES
                           if SHIP_BY_G[l["ship_g"]]["corridor"] == c[0]])
             for c in CORRIDORS}
BY_COUNTRY_HS = {c[2]: agg_hs([l for l in ALL_HS_LINES
                              if SHIP_BY_G[l["ship_g"]]["country"] == c[2]])
                 for c in CORRIDORS}
BY_CAT_HS = {c[0]: agg_hs([l for l in ALL_HS_LINES if l["cat"] == c[0]]) for c in CATS}
for g, b in BY_SHIP.items():
    b["hs_agg"] = agg_hs(b["hs_lines"])
    # 批次综合判定（附件05口径）
    reasons = []
    if b["ex_v"] == "异常":
        reasons.append("出口清关节点异常")
    if b["im_v"] == "异常":
        reasons.append("进口清关节点异常")
    if b["hs_agg"]["mm"] > 0:
        reasons.append(f"HS归类不一致{b['hs_agg']['mm']}行")
    if b["ex_v"] == "异常" or b["im_v"] == "异常" or b["hs_agg"]["mm"] > 0:
        b["ship_v"] = "异常"
    elif b["ex_v"] == "关注" or b["im_v"] == "关注":
        b["ship_v"] = "关注"
        if not reasons:
            reasons.append("节点存在查验或时效接近SLA")
    else:
        b["ship_v"] = "正常"
        reasons = ["—"]
    b["reason"] = "；".join(reasons)

# ---- 全局合计 ----
TOTAL = agg_events(EVENTS)
assert TOTAL["n"] == N_NODES
assert TOTAL["value"] == TOTAL_VALUE, (TOTAL["value"], TOTAL_VALUE)
# 分层闭合（python侧预验）
for dim, table in (("走廊", BY_COR), ("目的国", {k: BY_COUNTRY[k] for k in COUNTRIES}),
                   ("节点类型", BY_NT), ("运输方式", BY_MODE)):
    for k in ("n", "j", "dwell", "insp", "over_dwell", "over_sla", "miss_docs", "value"):
        s = sum(D(str(table[x][k])) for x in table)
        assert abs(s - D(str(TOTAL[k]))) < D("0.01"), (dim, k, s, TOTAL[k])

SHIP_VERD = {v: sum(1 for b in BY_SHIP.values() if b["ship_v"] == v)
             for v in ("异常", "关注", "正常")}
N_DOC_MISS_NODES = sum(1 for e in EVENTS if e["s_v"] == "单证缺失")
N_DOC_MOST_NODES = sum(1 for e in EVENTS if e["s_v"] == "单证基本齐备")
N_INSPECT = TOTAL["insp"]
N_OVER_DWELL = TOTAL["over_dwell"]
N_OVER_SLA = TOTAL["over_sla"]
N_ABN_NODES = sum(1 for e in EVENTS if e["x_v"] == "异常")
N_WATCH_NODES = sum(1 for e in EVENTS if e["x_v"] == "关注")

print("nodes:", N_NODE_EVENTS, "| hs lines:", N_HS, "| mm lines:", N_MM,
      "| value USD:", TOTAL_VALUE)
print("doc: 缺失节点", N_DOC_MISS_NODES, "基本齐备节点", N_DOC_MOST_NODES,
      "| inspect", N_INSPECT, "滞留超时", N_OVER_DWELL, "时效超时", N_OVER_SLA)
print("node verdict: 异常", N_ABN_NODES, "关注", N_WATCH_NODES,
      "正常", N_NODES - N_ABN_NODES - N_WATCH_NODES)
print("ship verdict:", SHIP_VERD)

# ============================================================
# 七、附件01 清关监控任务总账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "走廊清单"
cor_rows = []
for c in CORRIDORS:
    cor_rows.append([c[0], c[1], c[2], c[3], c[4], SHIP_PER_COR, N_NODES // N_COR,
                     "纳入本期清关专项监控"])
write_table(ws, 1, ["走廊编码", "走廊名称", "目的国", "运输方式", "口岸",
                    "监控批次数", "节点事件数", "监控状态"], cor_rows,
            fmts={6: INT_FMT, 7: INT_FMT}, widths=[13, 24, 8, 8, 34, 10, 11, 18],
            title=f"{ENTITY} · 附件01 清关监控走廊清单（{N_COR}条走廊，{N_SHIP}票批次）",
            notes=[f"口径：监控期间{PERIOD_START.isoformat()}至{PERIOD_END.isoformat()}共{PERIOD_DAYS}天（含首尾）；"
                   "每票批次覆盖出口清关、进口清关2个关务节点。"])
ws2 = wb.create_sheet("监控任务")
task_rows = [
    ["监控期间", f"{PERIOD_START.isoformat()} 至 {PERIOD_END.isoformat()}（共{PERIOD_DAYS}天）",
     "监控维度", "单证齐备性、查验滞留、HS编码归类复核、节点处理时效"],
    ["监控范围", f"{N_SHIP}票跨境批次 × {len(NODES)}个清关节点 = {N_NODES}条节点事件；"
     f"HS归类复核商品行{N_HS}行", "判定口径", "单证齐备率/查验滞留阈值/时效SLA/HS一致判定见附件02"],
    ["数据截止", REPORT_DATE.isoformat(), "归集要求", "节点事件→批次→走廊→目的国四级闭合，"
     "HS行→批次→走廊→目的国→品类闭合，差异必须为0"],
    ["复核节点", f"口岸数据归集{date(2026,4,1).isoformat()}→关务组复核{date(2026,4,8).isoformat()}"
     f"→物流监控中心终审{REPORT_DATE.isoformat()}", "金额口径", "申报货值USD，出口清关节点计列"],
    ["责任部门", "国际物流部清关组牵头，关务合规组复核HS归类", "边界口径",
     "恰压线按低档判定（严格大于才升档）；期间首末日事件纳入本期"],
]
write_table(ws2, 1, ["项目", "内容", "项目", "内容"], task_rows,
            fmts={2: DT_FMT}, widths=[12, 78, 12, 52],
            title=f"{ENTITY} · 附件01 清关节点专项监控任务总账",
            notes=["口径：本附件只提供监控范围与任务安排；判定阈值与归类复核规则见附件02，"
                   "节点事件明细见附件03，单证与HS核验台账见附件04，归集与分级规范见附件05。"])
wb.save(os.path.join(ATT, "附件01_清关监控任务总账.xlsx"))
print("att01 done")

# ============================================================
# 八、附件02 清关节点判定与HS归类复核规范
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "判定口径"
rule_rows = [
    ["单证齐备率", "单证齐备率=齐备单证数÷必备单证数，保留6位小数；必备单证清单按走廊×节点类型执行"],
    ["单证判定", "齐备率=100%判「单证齐备」；≥80%且<100%判「单证基本齐备」；<80%判「单证缺失」（恰压线按低档）"],
    ["查验滞留判定", "查验时长>目的国阈值判「滞留超时」；>0且≤阈值判「查验正常」；无查验判「无查验」（恰=阈值判正常）"],
    ["节点时效判定", "处理时长=放行时间-申报时间（小时）；≤适用SLA判「时效正常」，>SLA判「时效超时」（恰=SLA判正常）"],
    ["节点综合判定", "单证缺失/时效超时/滞留超时任一成立判「异常」；查验存在未超时、处理时长>80%SLA、"
     "单证基本齐备任一成立判「关注」；其余判「正常」"],
    ["批次综合判定", "任一节点异常或HS归类不一致行数>0判「异常」；任一节点关注判「关注」；其余判「正常」"],
    ["走廊/目的国判定", "存在异常批次判「清关异常走廊/目的国」；无异常但有关注批次判「清关关注走廊/目的国」；其余判「清关正常」"],
    ["HS归类判定", "申报HS编码=核定HS编码判「一致」；不一致判「不一致」；批次/走廊/目的国/品类一致率=一致行数÷复核行数"],
    ["恰压线口径", "所有阈值判定均按闭区间低档：恰=阈值判低一档（齐备率=80%判基本齐备、"
     "查验时长=阈值判正常、处理时长=SLA判正常、处理时长=80%SLA不触发关注）"],
]
write_table(ws, 1, ["判定项目", "判定口径与阈值规则"], rule_rows, widths=[16, 120],
            title=f"{ENTITY} · 附件02 清关节点判定口径总表",
            notes=["口径：本表为全部判定的唯一规则来源；查验滞留阈值、时效SLA、单证清单与HS复核规则分表细化。"])
ws2 = wb.create_sheet("查验滞留阈值")
dwell_rows = [[c[2], DWELL_H[c[2]], "查验时长>阈值判滞留超时；恰=阈值判查验正常"]
              for c in CORRIDORS]
# 目的国去重
seen = set()
dwell_rows = []
for c in CORRIDORS:
    if c[2] not in seen:
        seen.add(c[2])
        dwell_rows.append([c[2], DWELL_H[c[2]],
                           "查验时长（小时）超过该值判「滞留超时」，恰=阈值按低档判「查验正常」"])
write_table(ws2, 1, ["目的国", "查验滞留阈值h", "判定口径"], dwell_rows,
            fmts={2: H1_FMT}, widths=[12, 18, 80],
            title=f"{ENTITY} · 附件02 查验滞留阈值表（按目的国）",
            notes=["口径：阈值按目的国海关查验常态时长设定；查验时长=查验结束时间-查验开始时间。"])
ws3 = wb.create_sheet("时效SLA")
sla_rows = []
for nt in NODES:
    for m in ("海运", "空运"):
        sla_rows.append([nt, m, SLA_H[(nt, m)],
                         "处理时长≤SLA判时效正常，>SLA判时效超时；恰=SLA判正常"])
write_table(ws3, 1, ["节点类型", "运输方式", "处理时长SLA(h)", "判定口径"], sla_rows,
            fmts={3: INT_FMT}, widths=[12, 10, 18, 80],
            title=f"{ENTITY} · 附件02 节点处理时长SLA表（节点类型×运输方式）",
            notes=["口径：处理时长=放行时间-申报时间；空运节点SLA短于海运，进口清关长于出口清关。"])
ws4 = wb.create_sheet("HS归类复核规则")
hs_rows = [
    ["复核对象", "每票批次下全部商品行的申报HS编码与关务核定HS编码逐行比对"],
    ["一致判定", "申报HS编码与核定HS编码完全一致判「一致」；任一位不一致判「不一致」"],
    ["差异类型", "品目归类差异（四位税号不同）、子目归类差异（六位以下不同）、"
     "材质归类差异（材质认定错误）、成分归类差异（纤维成分认定错误）"],
    ["复核结论", "存在不一致行的批次/走廊/目的国/品类判「归类存疑」，须退单补正或申请预裁定"],
    ["处置建议", "品目/材质差异优先启动归类复核与预裁定；子目差异由报关行复核修订后重新申报"],
]
write_table(ws4, 1, ["项目", "规则内容"], hs_rows, widths=[14, 110],
            title=f"{ENTITY} · 附件02 HS编码归类复核规则",
            notes=["口径：核定HS编码以关务复核结果为准；申报编码与核定编码不一致即判不一致行。"])
wb.save(os.path.join(ATT, "附件02_清关节点判定与HS归类复核规范.xlsx"))
print("att02 done")

# ============================================================
# 九、附件03 清关节点事件台账（96行输入事实）
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "节点事件台账"
rows = []
for e in EVENTS:
    s = e["ship"]
    inspected = e["dwell"] > 0
    release_result = "查验后放行" if inspected else "正常放行"
    # 附件只给事实与中性操作备注，不泄漏滞留/时效/单证判定结论
    note = "查验期间与口岸保持每日进度沟通" if inspected else "—"
    rows.append([e["rid"], s["code"], s["corridor"], s["cname"], s["country"],
                 s["mode"], e["node"], e["declare"], e["release"],
                 "是" if inspected else "否",
                 e["inspect"][0] if inspected else None,
                 e["inspect"][1] if inspected else None,
                 release_result, note])
write_table(ws, 1,
            ["节点单号", "批次号", "走廊编码", "走廊名称", "目的国", "运输方式", "节点类型",
             "申报时间", "放行时间", "查验标志", "查验开始时间", "查验结束时间",
             "放行结果", "备注"], rows,
            fmts={8: DT_FMT, 9: DT_FMT, 11: DT_FMT, 12: DT_FMT},
            widths=[10, 11, 12, 22, 8, 8, 10, 18, 18, 8, 18, 18, 12, 40],
            title=f"{ENTITY} · 附件03 清关节点事件台账（{N_NODES}条，{PERIOD_DAYS}天）",
            notes=["口径：本表为清关节点原始事件事实；处理时长、查验时长、单证齐备率与各项判定"
                   "由监控底稿按附件02口径复算，本表不直接给出结论。"])
ws2 = wb.create_sheet("字段口径")
fd_rows = [
    ["节点单号", "节点事件流水号，全局唯一，按批次+节点类型排序"],
    ["批次号", "跨境批次编号，一票批次对应出口、进口2条节点事件"],
    ["节点类型", "出口清关（中国海关）/进口清关（目的国海关），本专项只覆盖两类关务节点"],
    ["申报时间", "向海关提交报关单证的时间"],
    ["放行时间", "海关放行的时间；处理时长=放行时间-申报时间"],
    ["查验标志", "是否被海关查验；查验时长=查验结束时间-查验开始时间，无查验为0"],
    ["放行结果", "正常放行/查验后放行；滞留超时节点仍属查验后放行并在备注说明"],
    ["申报货值", "批次申报货值USD在附件04商品行汇总，出口清关节点计列（本表不重复列示）"],
]
write_table(ws2, 1, ["字段", "口径说明"], fd_rows, widths=[12, 110],
            title=f"{ENTITY} · 附件03 节点事件台账字段口径")
wb.save(os.path.join(ATT, "附件03_清关节点事件台账.xlsx"))
print("att03 done")
# ============================================================
# 十、附件04 清关单证与HS归类核验台账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "单证齐备核验"
doc_rows = []
for e in EVENTS:
    s = e["ship"]
    miss_txt = "、".join(e["miss"]) if e["miss"] else "—"
    doc_rows.append([s["code"], s["corridor"], s["cname"], s["country"], e["node"],
                     e["n_req"], e["n_have"], e["n_req"] - e["n_have"], miss_txt,
                     "单证齐备" if e["s_v"] == "单证齐备" else "存在缺失，详见清单"])
write_table(ws, 1,
            ["批次号", "走廊编码", "走廊名称", "目的国", "节点类型", "必备单证数",
             "齐备单证数", "缺失单证数", "缺失单证清单", "核验备注"], doc_rows,
            fmts={6: INT_FMT, 7: INT_FMT, 8: INT_FMT},
            widths=[11, 12, 22, 8, 10, 11, 11, 11, 60, 22],
            title=f"{ENTITY} · 附件04 清关单证齐备核验台账（{N_NODES}个节点事件）",
            notes=["口径：必备单证清单按走廊×节点类型执行（见各走廊规范）；"
                   "齐备率=齐备数÷必备数由监控底稿复算，本表只给单证事实。"])
ws2 = wb.create_sheet("HS归类复核明细")
hs_rows = []
for l in ALL_HS_LINES:
    s = SHIP_BY_G[l["ship_g"]]
    cat = CAT_BY_CODE[l["cat"]]
    hs_rows.append([s["code"], s["corridor"], s["cname"], s["country"],
                    l["cat"], cat[1], l["desc"], l["qty"], l["price"], l["val"],
                    l["declared_hs"], l["verified_hs"], l["diff_type_out"], l["note_out"]])
write_table(ws2, 1,
            ["批次号", "走廊编码", "走廊名称", "目的国", "品类编码", "品类名称",
             "商品描述", "数量", "单价USD", "申报货值USD", "申报HS编码", "核定HS编码",
             "差异类型", "复核说明"], hs_rows,
            fmts={8: INT_FMT, 9: NUM2_FMT, 10: NUM2_FMT},
            widths=[11, 12, 22, 8, 10, 12, 20, 8, 10, 13, 12, 12, 12, 44],
            title=f"{ENTITY} · 附件04 HS编码归类复核明细（{N_HS}行商品行）",
            notes=["口径：核定HS编码以关务复核结果为准；申报货值=数量×单价（USD，2位小数）；"
                   "差异类型与复核说明由关务组出具，一致行差异类型记「—」。"])
ws3 = wb.create_sheet("字段口径")
fd_rows = [
    ["必备单证数", "该走廊×节点类型清单要求的必备单证数量"],
    ["齐备单证数", "实际齐备并通过核验的单证数量"],
    ["缺失单证清单", "未按期提交或核验不通过的单证名称，顿号分隔"],
    ["申报HS编码", "报关单申报使用的HS编码"],
    ["核定HS编码", "关务复核核定的正确HS编码"],
    ["差异类型", "品目/子目/材质/成分归类差异；一致行为「—」"],
    ["申报货值USD", "该商品行报关申报货值，批次货值为各行合计"],
]
write_table(ws3, 1, ["字段", "口径说明"], fd_rows, widths=[14, 110],
            title=f"{ENTITY} · 附件04 单证与HS核验台账字段口径")
wb.save(os.path.join(ATT, "附件04_清关单证与HS归类核验台账.xlsx"))
print("att04 done")

# ============================================================
# 十一、附件05 清关归集与异常分级规范
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "归集层级"
agg_rows = [
    ["L1 节点事件层", f"{N_NODES}条清关节点事件（附件03），字段级原始事实："
     "处理时长/查验时长/单证齐备/货值/判定"],
    ["L2 批次层", f"{N_SHIP}票批次汇总：本票2个节点事件的处理时长合计、查验时长合计、"
     "查验数、滞留超时数、时效超时数、单证缺失数、申报货值，及HS复核行数/一致数/不一致数/数量/货值"],
    ["L3 走廊层", f"{N_COR}条走廊汇总：同上节点指标+批次数+综合异常/关注批次数"],
    ["L4 目的国层", f"{len(COUNTRIES)}个目的国汇总：同走廊层指标"],
    ["L5 维度层", "节点类型（出口/进口清关2类）与运输方式（海运/空运2类）汇总：节点级指标"],
    ["L6 HS明细层", f"{N_HS}行HS复核商品行（附件04），字段级原始事实"],
    ["L7 HS归集层", "HS行→批次→走廊→目的国→品类汇总：行数/数量/货值/一致数/不一致数"],
]
write_table(ws, 1, ["归集层级", "归集内容与指标"], agg_rows, widths=[16, 110],
            title=f"{ENTITY} · 附件05 清关监控归集层级规范",
            notes=["口径：节点指标在L1~L5逐级闭合，HS指标在L6~L7逐级闭合；"
                   "任一层级差异≠0即判不闭合，须回查明细修正后重新归集。"])
ws2 = wb.create_sheet("闭合校验口径")
cl_rows = [
    ["计数闭合", "节点事件数：明细=批次合计=走廊合计=目的国合计=节点类型合计=运输方式合计"],
    ["时长闭合", "处理时长合计、查验时长合计（小时）在各层级一致，差异=0.0h"],
    ["事件闭合", "查验事件数、滞留超时事件数、时效超时事件数在各层级一致"],
    ["单证闭合", "单证缺失单证数合计在各层级一致（缺失单证=必备数-齐备数逐节点加总）"],
    ["金额闭合", "申报货值USD合计在各层级一致（出口清关节点计列，差异=0.00美元）"],
    ["HS闭合", "HS复核行数、商品数量合计、申报货值合计、不一致行数在明细/批次/走廊/目的国/品类层一致"],
    ["差异判定", "任一层级差异≠0即判不闭合，须回查附件03/04明细修正后重新归集"],
    ["容差", "金额容差0.005美元（2位小数ROUND_HALF_UP后必须为0.00）；时长容差0.05h"],
]
write_table(ws2, 1, ["校验主题", "闭合口径"], cl_rows, widths=[14, 110],
            title=f"{ENTITY} · 附件05 归集闭合校验口径")
ws3 = wb.create_sheet("异常分级与处置")
ex_rows = [
    ["单证齐备率", "=100%齐备；≥80%且<100%基本齐备；<80%缺失（恰压线按低档）",
     "缺失节点暂停放行跟进补传；基本齐备节点列入单证整改清单"],
    ["查验滞留", "查验时长>目的国阈值判滞留超时（恰=阈值判正常）",
     "滞留超时节点升级口岸协调，超阈值2倍启动承运商索赔评估"],
    ["节点时效", "处理时长>SLA判时效超时（恰=SLA判正常）",
     "时效超时节点核查申报资料与查验排队原因，纳入时效考核"],
    ["HS归类", "申报≠核定判不一致行；批次有不一致行判归类存疑",
     "品目/材质差异启动归类复核与预裁定；子目差异报关行修订重报"],
    ["批次综合", "任一节点异常或HS不一致行>0判异常；任一节点关注判关注；其余正常",
     "异常批次48h内完成归因与处置闭环；关注批次纳入下周复查"],
    ["走廊/目的国", "存在异常批次判清关异常走廊/目的国；有关注批次判清关关注",
     "异常走廊专项排查单证模板与口岸资源；关注走廊增加监控频次"],
]
write_table(ws3, 1, ["判定维度", "判定阈值与口径", "处置建议"], ex_rows,
            widths=[14, 70, 60],
            title=f"{ENTITY} · 附件05 清关异常分级判定与处置建议分类",
            notes=["口径：阈值与判定规则以附件02为唯一来源；恰压线按低档判定。"])
wb.save(os.path.join(ATT, "附件05_清关归集与异常分级规范.xlsx"))
print("att05 done")
# ============================================================
# 十二、交付物：清关节点专项监控底稿（真实公式+缓存）
# ============================================================
FORMULA_CACHE.clear()
wb = openpyxl.Workbook()
ws_sum = wb.active
ws_sum.title = "清关监控结论总览"
ws_det = wb.create_sheet("清关节点事件明细")
ws_doc = wb.create_sheet("清关单证齐备分析")
ws_insp = wb.create_sheet("查验滞留与时效分析")
ws_hs = wb.create_sheet("HS归类复核分析")
ws_lyr = wb.create_sheet("清关节点分层监控")
ws_shp = wb.create_sheet("批次清关综合判定")
ws_cls = wb.create_sheet("归集闭合校验")
ws_rep = wb.create_sheet("清关监控报告与建议")

# 走廊×节点类型聚合（附件分析表缓存用）
AGG_CN = {}
for c in CORRIDORS:
    for nt in NODES:
        evs = [e for e in EVENTS if e["ship"]["corridor"] == c[0] and e["node"] == nt]
        AGG_CN[(c[0], nt)] = agg_events(evs)

DET = "'清关节点事件明细'"
HST = "'HS归类复核分析'"
SHP = "'批次清关综合判定'"
LYR = "'清关节点分层监控'"
D_FIRST, D_LAST = 4, 4 + N_NODES - 1                     # 4..99
H_FIRST, H_LAST = 4, 4 + N_HS - 1                        # 4..4+N_HS-1
S_FIRST, S_LAST = 4, 4 + N_SHIP - 1                      # 4..51
R = lambda col: f"{DET}!${col}${D_FIRST}:${col}${D_LAST}"
RH = lambda col: f"{HST}!${col}${H_FIRST}:${col}${H_LAST}"
RS = lambda col: f"{SHP}!${col}${S_FIRST}:${S_LAST}"
RL = lambda col: f"{LYR}!${col}${S_FIRST}:${S_LAST}"     # 占位不用

# ---- Sheet2 清关节点事件明细 ----
det_head = ["节点单号", "批次号", "走廊编码", "走廊名称", "目的国", "运输方式", "节点类型",
            "申报时间", "放行时间", "处理时长h", "查验标志", "查验开始时间", "查验结束时间",
            "查验时长h", "必备单证数", "齐备单证数", "缺失单证数", "单证齐备率", "单证判定",
            "适用时效SLA_h", "适用查验阈值_h", "时效判定", "滞留判定", "节点综合判定",
            "申报货值USD", "节点备注"]
for ccol, h in enumerate(det_head, 1):
    put(ws_det, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_det.cell(row=1, column=1,
            value=f"{ENTITY} · 清关节点事件明细归集（{N_NODES}条，{PERIOD_DAYS}天）").font = TITLE_FONT
ws_det.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(det_head))
for e in EVENTS:
    i = D_FIRST + e["seq"] - 1
    s = e["ship"]
    inspected = e["dwell"] > 0
    note = ""
    if e["w_v"] == "滞留超时":
        note = "查验滞留超时，已协调口岸加急处理"
    elif e["v_v"] == "时效超时":
        note = "节点处理超时，原因待关务组核查"
    elif e["s_v"] != "单证齐备":
        note = "单证齐备性存疑，详见附件04"
    elif e["g"] == 0 and e["node"] == NODE_EX:
        note = "期间首日申报节点"
    elif e["g"] == 30 and e["node"] == NODE_IM:
        note = "期间末日放行节点"
    vals = [
        e["rid"], s["code"], s["corridor"], s["cname"], s["country"], s["mode"], e["node"],
        e["declare"], e["release"],
        (f"=ROUND((I{i}-H{i})*24,1)", e["j_h"]),
        "是" if inspected else "否",
        e["inspect"][0] if inspected else None,
        e["inspect"][1] if inspected else None,
        (f'=IF(K{i}="是",ROUND((M{i}-L{i})*24,1),0)', e["dwell"]),
        e["n_req"], e["n_have"],
        (f"=O{i}-P{i}", e["n_req"] - e["n_have"]),
        (f"=IF(O{i}>0,ROUND(P{i}/O{i},6),0)", e["rate"]),
        (f'=IF(R{i}>=1,"单证齐备",IF(R{i}>=0.8,"单证基本齐备","单证缺失"))', e["s_v"]),
        e["sla"], e["thr"],
        (f'=IF(J{i}<=T{i},"时效正常","时效超时")', e["v_v"]),
        (f'=IF(N{i}>U{i},"滞留超时",IF(N{i}>0,"查验正常","无查验"))', e["w_v"]),
        (f'=IF(OR(S{i}="单证缺失",V{i}="时效超时",W{i}="滞留超时"),"异常",'
         f'IF(OR(N{i}>0,J{i}>0.8*T{i},S{i}="单证基本齐备"),"关注","正常"))', e["x_v"]),
        (f'=IF(G{i}="出口清关",SUMIFS({RH("J")},{RH("A")},B{i}),0)', e["value"]),
        note,
    ]
    fmts = {8: DT_FMT, 9: DT_FMT, 10: H1_FMT, 11: DT_FMT, 12: DT_FMT, 13: H1_FMT,
            15: INT_FMT, 16: INT_FMT, 17: INT_FMT, 18: RATIO6_FMT,
            20: H1_FMT, 21: H1_FMT, 25: NUM2_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_det, i, col, val, fmt=fmts.get(col))
autowidth(ws_det, [10, 11, 12, 22, 8, 8, 10, 18, 18, 10, 8, 18, 18, 10,
                    11, 11, 10, 11, 11, 12, 13, 10, 10, 12, 13, 30])
wrap_all(ws_det)
print("detail sheet done")

# ---- Sheet3 清关单证齐备分析 ----
ws = ws_doc
ws.cell(row=1, column=1, value=f"{ENTITY} · 清关单证齐备分析").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=9)
# T1 走廊×节点类型（12行）
put(ws, 3, 1, "T1 走廊×节点类型单证齐备", bold=True)
hd = ["走廊编码", "走廊名称", "节点类型", "节点数", "必备单证总数", "齐备单证总数",
      "缺失单证数", "单证齐备率", "判定"]
for c, h in enumerate(hd, 1):
    put(ws, 4, c, h, bold=True, fill=HDR_FILL)
ri = 5
for c in CORRIDORS:
    for nt in NODES:
        a = AGG_CN[(c[0], nt)]
        vals = [
            c[0], c[1], nt,
            (f"=COUNTIFS({R('C')},$A{ri},{R('G')},$C{ri})", a["n"]),
            (f"=SUMIFS({R('O')},{R('C')},$A{ri},{R('G')},$C{ri})", a["req"]),
            (f"=SUMIFS({R('P')},{R('C')},$A{ri},{R('G')},$C{ri})", a["have"]),
            (f"=SUMIFS({R('Q')},{R('C')},$A{ri},{R('G')},$C{ri})", a["miss_docs"]),
            (f"=IF(E{ri}>0,ROUND(F{ri}/E{ri},6),0)",
             q6(D(a["have"]) / D(a["req"])) if a["req"] else 0.0),
            (f'=IF(H{ri}>=1,"单证齐备",IF(H{ri}>=0.8,"单证基本齐备","单证缺失"))',
             doc_rate_verdict(q6(D(a["have"]) / D(a["req"])) if a["req"] else D("1"))),
        ]
        fmts = {4: INT_FMT, 5: INT_FMT, 6: INT_FMT, 7: INT_FMT, 8: RATIO6_FMT}
        for col, v in enumerate(vals, 1):
            put(ws, ri, col, v, fmt=fmts.get(col))
        ri += 1
T1_LAST = ri - 1                                     # 16
# T2 节点类型（2行）
t2r = T1_LAST + 2
put(ws, t2r, 1, "T2 节点类型单证齐备", bold=True)
hd2 = ["节点类型", "节点数", "必备单证总数", "齐备单证总数", "缺失单证数",
       "单证齐备率", "判定"]
for c, h in enumerate(hd2, 1):
    put(ws, t2r + 1, c, h, bold=True, fill=HDR_FILL)
ri = t2r + 2
for nt in NODES:
    a = BY_NT[nt]
    rate = q6(D(a["have"]) / D(a["req"])) if a["req"] else D("1")
    vals = [
        nt,
        (f"=COUNTIFS({R('G')},$A{ri})", a["n"]),
        (f"=SUMIFS({R('O')},{R('G')},$A{ri})", a["req"]),
        (f"=SUMIFS({R('P')},{R('G')},$A{ri})", a["have"]),
        (f"=SUMIFS({R('Q')},{R('G')},$A{ri})", a["miss_docs"]),
        (f"=IF(C{ri}>0,ROUND(D{ri}/C{ri},6),0)", rate),
        (f'=IF(F{ri}>=1,"单证齐备",IF(F{ri}>=0.8,"单证基本齐备","单证缺失"))',
         doc_rate_verdict(rate)),
    ]
    fmts = {2: INT_FMT, 3: INT_FMT, 4: INT_FMT, 5: INT_FMT, 6: RATIO6_FMT}
    for col, v in enumerate(vals, 1):
        put(ws, ri, col, v, fmt=fmts.get(col))
    ri += 1
T2_LAST = ri - 1
# T3 缺失/基本齐备单证明细（静态事实+行内公式）
t3r = T2_LAST + 2
put(ws, t3r, 1, "T3 单证缺失与基本齐备节点明细", bold=True)
hd3 = ["批次号", "走廊编码", "走廊名称", "节点类型", "必备单证数", "齐备单证数",
       "单证齐备率", "判定", "缺失单证清单"]
for c, h in enumerate(hd3, 1):
    put(ws, t3r + 1, c, h, bold=True, fill=HDR_FILL)
ri = t3r + 2
miss_events = [e for e in EVENTS if e["s_v"] != "单证齐备"]
for e in miss_events:
    s = e["ship"]
    rate = e["rate"]
    vals = [
        s["code"], s["corridor"], s["cname"], e["node"], e["n_req"], e["n_have"],
        (f"=IF(E{ri}>0,ROUND(F{ri}/E{ri},6),0)", rate),
        (f'=IF(G{ri}>=1,"单证齐备",IF(G{ri}>=0.8,"单证基本齐备","单证缺失"))', e["s_v"]),
        "、".join(e["miss"]),
    ]
    fmts = {5: INT_FMT, 6: INT_FMT, 7: RATIO6_FMT}
    for col, v in enumerate(vals, 1):
        put(ws, ri, col, v, fmt=fmts.get(col))
    ri += 1
T3_LAST = ri - 1
print("doc sheet done")

# ---- Sheet4 查验滞留与时效分析 ----
ws = ws_insp
ws.cell(row=1, column=1, value=f"{ENTITY} · 查验滞留与节点时效分析").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=10)
hd = ["走廊编码", "走廊名称", "节点类型", "节点数", "查验数", "滞留超时数",
      "查验时长合计h", "平均查验时长h", "时效超时数", "处理时长合计h"]
put(ws, 3, 1, "T1 走廊×节点类型滞留与时效", bold=True)
for c, h in enumerate(hd, 1):
    put(ws, 4, c, h, bold=True, fill=HDR_FILL)
ri = 5
for c in CORRIDORS:
    for nt in NODES:
        a = AGG_CN[(c[0], nt)]
        avg = q1(D(a["dwell"]) / D(a["insp"])) if a["insp"] else D("0")
        vals = [
            c[0], c[1], nt,
            (f"=COUNTIFS({R('C')},$A{ri},{R('G')},$C{ri})", a["n"]),
            (f"=COUNTIFS({R('K')},\"是\",{R('C')},$A{ri},{R('G')},$C{ri})", a["insp"]),
            (f"=COUNTIFS({R('W')},\"滞留超时\",{R('C')},$A{ri},{R('G')},$C{ri})",
             a["over_dwell"]),
            (f"=SUMIFS({R('N')},{R('C')},$A{ri},{R('G')},$C{ri})", a["dwell"]),
            (f"=IF(E{ri}>0,ROUND(G{ri}/E{ri},1),0)", avg),
            (f"=COUNTIFS({R('V')},\"时效超时\",{R('C')},$A{ri},{R('G')},$C{ri})",
             a["over_sla"]),
            (f"=SUMIFS({R('J')},{R('C')},$A{ri},{R('G')},$C{ri})", a["j"]),
        ]
        fmts = {4: INT_FMT, 5: INT_FMT, 6: INT_FMT, 7: H1_FMT, 8: H1_FMT,
                9: INT_FMT, 10: H1_FMT}
        for col, v in enumerate(vals, 1):
            put(ws, ri, col, v, fmt=fmts.get(col))
        ri += 1
TI1_LAST = ri - 1
# T2 节点类型
t2r = TI1_LAST + 2
put(ws, t2r, 1, "T2 节点类型滞留与时效", bold=True)
for c, h in enumerate(hd, 1):
    put(ws, t2r + 1, c, h, bold=True, fill=HDR_FILL)
ri = t2r + 2
for nt in NODES:
    a = BY_NT[nt]
    avg = q1(D(a["dwell"]) / D(a["insp"])) if a["insp"] else D("0")
    vals = [
        nt, "—",
        (f"=COUNTIFS({R('G')},$A{ri})", a["n"]),
        (f"=COUNTIFS({R('K')},\"是\",{R('G')},$A{ri})", a["insp"]),
        (f"=COUNTIFS({R('W')},\"滞留超时\",{R('G')},$A{ri})", a["over_dwell"]),
        (f"=SUMIFS({R('N')},{R('G')},$A{ri})", a["dwell"]),
        (f"=IF(D{ri}>0,ROUND(G{ri}/D{ri},1),0)", avg),
        (f"=COUNTIFS({R('V')},\"时效超时\",{R('G')},$A{ri})", a["over_sla"]),
        (f"=SUMIFS({R('J')},{R('G')},$A{ri})", a["j"]),
    ]
    fmts = {3: INT_FMT, 4: INT_FMT, 5: INT_FMT, 6: H1_FMT, 7: H1_FMT,
            8: INT_FMT, 9: H1_FMT}
    for col, v in enumerate(vals, 1):
        put(ws, ri, col, v, fmt=fmts.get(col))
    ri += 1
TI2_LAST = ri - 1
# T3 滞留超时事件明细
t3r = TI2_LAST + 2
put(ws, t3r, 1, "T3 查验滞留超时事件明细", bold=True)
hd3 = ["批次号", "走廊编码", "走廊名称", "节点类型", "目的国", "查验时长h",
       "滞留阈值h", "超时幅度h", "放行时间", "处置备注"]
for c, h in enumerate(hd3, 1):
    put(ws, t3r + 1, c, h, bold=True, fill=HDR_FILL)
ri = t3r + 2
over_events = [e for e in EVENTS if e["w_v"] == "滞留超时"]
for e in over_events:
    s = e["ship"]
    vals = [
        s["code"], s["corridor"], s["cname"], e["node"], s["country"], e["dwell"], e["thr"],
        (f"=F{ri}-G{ri}", q1(e["dwell"] - D(e["thr"]))),
        e["release"], "已协调口岸加急，跟踪至放行",
    ]
    fmts = {6: H1_FMT, 7: H1_FMT, 8: H1_FMT, 9: DT_FMT}
    for col, v in enumerate(vals, 1):
        put(ws, ri, col, v, fmt=fmts.get(col))
    ri += 1
TI3_LAST = ri - 1
print("insp sheet done")

# ---- Sheet5 HS归类复核分析 ----
ws = ws_hs
ws.cell(row=1, column=1, value=f"{ENTITY} · HS编码归类复核分析（{N_HS}行商品行）").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=15)
hs_head = ["批次号", "走廊编码", "走廊名称", "目的国", "品类编码", "品类名称", "商品描述",
           "数量", "单价USD", "申报货值USD", "申报HS编码", "核定HS编码", "一致判定",
           "差异类型", "复核说明"]
for ccol, h in enumerate(hs_head, 1):
    put(ws, 3, ccol, h, bold=True, fill=HDR_FILL)
for l in ALL_HS_LINES:
    i = H_FIRST + l["lid"] - 1
    s = SHIP_BY_G[l["ship_g"]]
    cat = CAT_BY_CODE[l["cat"]]
    vals = [
        s["code"], s["corridor"], s["cname"], s["country"], l["cat"], cat[1], l["desc"],
        l["qty"], l["price"],
        (f"=ROUND(H{i}*I{i},2)", l["val"]),
        l["declared_hs"], l["verified_hs"],
        (f'=IF(K{i}=L{i},"一致","不一致")', "一致" if not l["is_mm"] else "不一致"),
        l["diff_type_out"], l["note_out"],
    ]
    fmts = {8: INT_FMT, 9: NUM2_FMT, 10: NUM2_FMT}
    for col, v in enumerate(vals, 1):
        put(ws, i, col, v, fmt=fmts.get(col))
autowidth(ws_hs, [11, 12, 22, 8, 10, 12, 20, 8, 10, 13, 12, 12, 10, 12, 44])
wrap_all(ws_hs)
print("hs detail done")
# ---- Sheet5 HS 走廊/目的国/品类汇总 + 不一致明细 ----
def hs_agg_block(ws, start_r, title, dim_label, items, crit_col, name_col=None):
    """写一张HS汇总表，返回合计行行号。crit_col 为HS明细中的判定列字母。"""
    put(ws, start_r, 1, title, bold=True)
    hd = [dim_label, "维度名称", "HS复核行数", "商品数量合计", "申报货值USD",
          "一致行数", "不一致行数", "一致率", "判定"]
    hr = start_r + 1
    for c, h in enumerate(hd, 1):
        put(ws, hr, c, h, bold=True, fill=HDR_FILL)
    ri = hr + 1
    crit_rng = f"{RH(crit_col)}"
    for it in items:
        code, name = it
        a = HS_AGG_LOOKUP[(crit_col, code)]
        vals = [
            code, name,
            (f"=COUNTIFS({crit_rng},$A{ri})", a["n"]),
            (f"=SUMIFS({RH('H')},{crit_rng},$A{ri})", a["qty"]),
            (f"=SUMIFS({RH('J')},{crit_rng},$A{ri})", a["val"]),
            (f"=COUNTIFS({crit_rng},$A{ri},{RH('M')},\"一致\")", a["ok"]),
            (f"=COUNTIFS({crit_rng},$A{ri},{RH('M')},\"不一致\")", a["mm"]),
            (f"=IF(C{ri}>0,ROUND(F{ri}/C{ri},6),0)",
             pct6_ratio(a["ok"], a["n"])),
            (f'=IF(G{ri}=0,"归类一致","归类存疑")',
             "归类一致" if a["mm"] == 0 else "归类存疑"),
        ]
        fmts = {3: INT_FMT, 4: INT_FMT, 5: NUM2_FMT, 6: INT_FMT, 7: INT_FMT,
                8: RATIO6_FMT}
        for col, v in enumerate(vals, 1):
            put(ws, ri, col, v, fmt=fmts.get(col))
        ri += 1
    tr = ri
    vals = [
        "合计", "—",
        (f"=SUM(C{hr + 1}:C{ri - 1})", N_HS),
        (f"=SUM(D{hr + 1}:D{ri - 1})", HS_TOTAL_QTY),
        (f"=SUM(E{hr + 1}:E{ri - 1})", HS_TOTAL_VAL),
        (f"=SUM(F{hr + 1}:F{ri - 1})", N_HS - N_MM),
        (f"=SUM(G{hr + 1}:G{ri - 1})", N_MM),
        (f"=IF(C{tr}>0,ROUND(F{tr}/C{tr},6),0)", pct6_ratio(N_HS - N_MM, N_HS)),
        "—",
    ]
    for col, v in enumerate(vals, 1):
        put(ws, tr, col, v, fmt={3: INT_FMT, 4: INT_FMT, 5: NUM2_FMT,
                                 6: INT_FMT, 7: INT_FMT, 8: RATIO6_FMT}.get(col),
            bold=True)
    return tr


# HS聚合缓存：(判定列, 维度值) -> agg
HS_AGG_LOOKUP = {}
for code in [c[0] for c in CORRIDORS]:
    HS_AGG_LOOKUP[("B", code)] = BY_COR_HS[code]
for cty in COUNTRIES:
    HS_AGG_LOOKUP[("D", cty)] = BY_COUNTRY_HS[cty]
for cc in [c[0] for c in CATS]:
    HS_AGG_LOOKUP[("E", cc)] = BY_CAT_HS[cc]
HS_TOTAL_QTY = sum(l["qty"] for l in ALL_HS_LINES)
HS_TOTAL_VAL = q2(sum(l["val"] for l in ALL_HS_LINES))

r = H_LAST + 2
LYR = "'清关节点分层监控'"
HS_COR_TOT = hs_agg_block(ws_hs, r, "T1 走廊维度HS归类复核",
                          "走廊编码",
                          [(c[0], c[1]) for c in CORRIDORS], "B")
r = HS_COR_TOT + 2
HS_CTY_TOT = hs_agg_block(ws_hs, r, "T2 目的国维度HS归类复核",
                          "目的国",
                          [(cty, cty) for cty in COUNTRIES], "D")
r = HS_CTY_TOT + 2
HS_CAT_TOT = hs_agg_block(ws_hs, r, "T3 品类维度HS归类复核",
                          "品类编码",
                          [(c[0], c[1]) for c in CATS], "E")
# 不一致明细
r = HS_CAT_TOT + 2
put(ws_hs, r, 1, "T4 HS归类不一致明细", bold=True)
hd4 = ["批次号", "走廊编码", "走廊名称", "目的国", "品类", "商品描述",
       "申报HS编码", "核定HS编码", "差异类型", "复核说明"]
for c, h in enumerate(hd4, 1):
    put(ws_hs, r + 1, c, h, bold=True, fill=HDR_FILL)
ri = r + 2
for l in [x for x in ALL_HS_LINES if x["is_mm"]]:
    s = SHIP_BY_G[l["ship_g"]]
    cat = CAT_BY_CODE[l["cat"]]
    vals = [s["code"], s["corridor"], s["cname"], s["country"], l["cat"],
            l["desc"], l["declared_hs"], l["verified_hs"],
            l["diff_type_out"], l["note_out"]]
    for col, v in enumerate(vals, 1):
        put(ws_hs, ri, col, v)
    ri += 1
HS_MM_LAST = ri - 1
print("hs agg done")

# ---- Sheet6 清关节点分层监控（4张汇总表+合计行）----
ws = ws_lyr
ws.cell(row=1, column=1,
        value=f"{ENTITY} · 清关节点分层监控总表（节点事件{N_NODES}条）").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=15)
# 统一列：A维度值 B维度名称 C批次数 D节点事件数 E处理时长h F查验时长h G查验数
#         H滞留超时数 I时效超时数 J单证缺失数 K申报货值USD L单证齐备率 M异常批次数 N关注批次数 O判定
LYR_HEAD = ["维度值", "维度名称", "批次数", "节点事件数", "处理时长合计h", "查验时长合计h",
            "查验事件数", "滞留超时事件数", "时效超时事件数", "单证缺失单证数",
            "申报货值USD", "单证齐备率", "异常批次数", "关注批次数", "判定"]
# 闭合指标列：D,E,F,G,H,J,K
LYR_METRICS = [("D", "节点事件数"), ("E", "处理时长合计h"), ("F", "查验时长合计h"),
               ("G", "查验事件数"), ("H", "滞留超时事件数"), ("J", "单证缺失单证数"),
               ("K", "申报货值USD")]


def lyr_table(ws, start_r, title, rows_def, crit_col, ship_crit=None, verdict_map=None):
    """rows_def: [(dim_val, dim_name, agg_dict, ship_count_cache, abn_cache, watch_cache, verdict_cache)]
    crit_col: DET中判定列；ship_crit: SHP中批次维度列（走廊B/目的国D），None则C/M/N/O列写—"""
    put(ws, start_r, 1, title, bold=True)
    hr = start_r + 1
    for c, h in enumerate(LYR_HEAD, 1):
        put(ws, hr, c, h, bold=True, fill=HDR_FILL)
    ri = hr + 1
    first = ri
    for dim_val, dim_name, a, extra in rows_def:
        # extra = (批次数cache或None, 异常批次cache或None, 关注批次cache或None, 判定cache或None)
        ship_n, abn_n, watch_n, verd = extra
        crit_rng = f"{R(crit_col)}"
        vals = [
            dim_val, dim_name,
            (f"=COUNTIFS({SHP}!$B${S_FIRST}:$B${S_LAST},$A{ri})", ship_n)
            if ship_crit == "B" else
            ((f"=COUNTIFS({SHP}!$D${S_FIRST}:$D${S_LAST},$A{ri})", ship_n)
             if ship_crit == "D" else "—"),
            (f"=COUNTIFS({crit_rng},$A{ri})", a["n"]),
            (f"=SUMIFS({R('J')},{crit_rng},$A{ri})", a["j"]),
            (f"=SUMIFS({R('N')},{crit_rng},$A{ri})", a["dwell"]),
            (f"=COUNTIFS({R('K')},\"是\",{crit_rng},$A{ri})", a["insp"]),
            (f"=COUNTIFS({R('W')},\"滞留超时\",{crit_rng},$A{ri})", a["over_dwell"]),
            (f"=COUNTIFS({R('V')},\"时效超时\",{crit_rng},$A{ri})", a["over_sla"]),
            (f"=SUMIFS({R('Q')},{crit_rng},$A{ri})", a["miss_docs"]),
            (f"=SUMIFS({R('Y')},{crit_rng},$A{ri})", a["value"]),
            (f"=IF(SUMIFS({R('O')},{crit_rng},$A{ri})>0,"
             f"ROUND(SUMIFS({R('P')},{crit_rng},$A{ri})/SUMIFS({R('O')},{crit_rng},$A{ri}),6),0)",
             q6(D(a["have"]) / D(a["req"])) if a["req"] else 0.0),
            (f"=COUNTIFS({SHP}!$B${S_FIRST}:$B${S_LAST},$A{ri},{SHP}!$V${S_FIRST}:$V${S_LAST},\"异常\")", abn_n)
            if ship_crit == "B" else
            ((f"=COUNTIFS({SHP}!$D${S_FIRST}:$D${S_LAST},$A{ri},{SHP}!$V${S_FIRST}:$V${S_LAST},\"异常\")", abn_n)
             if ship_crit == "D" else "—"),
            (f"=COUNTIFS({SHP}!$B${S_FIRST}:$B${S_LAST},$A{ri},{SHP}!$V${S_FIRST}:$V${S_LAST},\"关注\")", watch_n)
            if ship_crit == "B" else
            ((f"=COUNTIFS({SHP}!$D${S_FIRST}:$D${S_LAST},$A{ri},{SHP}!$V${S_FIRST}:$V${S_LAST},\"关注\")", watch_n)
             if ship_crit == "D" else "—"),
            (f'=IF(M{ri}>0,"清关异常{dim_name if False else ""}","x")', verd) if False else
            ((f'=IF(M{ri}>0,"清关异常走廊",IF(N{ri}>0,"清关关注走廊","清关正常"))', verd)
             if ship_crit == "B" and verdict_map == "走廊" else
             ((f'=IF(M{ri}>0,"清关异常目的国",IF(N{ri}>0,"清关关注目的国","清关正常"))', verd)
              if ship_crit == "D" and verdict_map == "目的国" else "—")),
        ]
        fmts = {3: INT_FMT, 4: INT_FMT, 5: H1_FMT, 6: H1_FMT, 7: INT_FMT, 8: INT_FMT,
                9: INT_FMT, 10: INT_FMT, 11: NUM2_FMT, 12: RATIO6_FMT,
                13: INT_FMT, 14: INT_FMT}
        for col, v in enumerate(vals, 1):
            if isinstance(v, tuple):
                put(ws, ri, col, v, fmt=fmts.get(col))
            elif v is None:
                put(ws, ri, col, "—")
            else:
                put(ws, ri, col, v, fmt=fmts.get(col))
        ri += 1
    last = ri - 1
    # 合计行：指标列 D,E,F,G,H,I,J,K 与明细行同位
    tr = ri
    tot_cache = {
        "D": sum(a["n"] for _, _, a, _ in rows_def),
        "E": q1(sum(a["j"] for _, _, a, _ in rows_def)),
        "F": q1(sum(a["dwell"] for _, _, a, _ in rows_def)),
        "G": sum(a["insp"] for _, _, a, _ in rows_def),
        "H": sum(a["over_dwell"] for _, _, a, _ in rows_def),
        "I": sum(a["over_sla"] for _, _, a, _ in rows_def),
        "J": sum(a["miss_docs"] for _, _, a, _ in rows_def),
        "K": q2(sum(a["value"] for _, _, a, _ in rows_def)),
    }
    put(ws, tr, 1, "合计", bold=True)
    put(ws, tr, 2, "—", bold=True)
    if ship_crit:
        ship_tot = sum(x[3][0] for x in rows_def)
        put(ws, tr, 3, (f"=SUM(C{first}:C{last})", ship_tot), fmt=INT_FMT, bold=True)
    else:
        put(ws, tr, 3, "—", bold=True)
    for mc, col in (("D", 4), ("E", 5), ("F", 6), ("G", 7), ("H", 8),
                    ("I", 9), ("J", 10), ("K", 11)):
        fmt = {4: INT_FMT, 5: H1_FMT, 6: H1_FMT, 7: INT_FMT, 8: INT_FMT,
               9: INT_FMT, 10: INT_FMT, 11: NUM2_FMT}[col]
        put(ws, tr, col, (f"=SUM({mc}{first}:{mc}{last})", tot_cache[mc]),
            fmt=fmt, bold=True)
    for col in (12, 13, 14, 15):
        put(ws, tr, col, "—", bold=True)
    return tr


# T1 走廊
cor_ship_cnt = {c[0]: sum(1 for b in BY_SHIP.values() if b["ship"]["corridor"] == c[0])
                for c in CORRIDORS}
cor_abn = {c[0]: sum(1 for b in BY_SHIP.values()
                    if b["ship"]["corridor"] == c[0] and b["ship_v"] == "异常")
           for c in CORRIDORS}
cor_wtc = {c[0]: sum(1 for b in BY_SHIP.values()
                    if b["ship"]["corridor"] == c[0] and b["ship_v"] == "关注")
           for c in CORRIDORS}
cor_verd = {c[0]: ("清关异常走廊" if cor_abn[c[0]] > 0 else
                   ("清关关注走廊" if cor_wtc[c[0]] > 0 else "清关正常"))
            for c in CORRIDORS}
LYR_COR_TOT = lyr_table(
    ws, 3, "T1 走廊维度清关节点监控",
    [(c[0], c[1], BY_COR[c[0]], (cor_ship_cnt[c[0]], cor_abn[c[0]], cor_wtc[c[0]],
                               cor_verd[c[0]])) for c in CORRIDORS],
    "C", ship_crit="B", verdict_map="走廊")
# T2 目的国
cty_ship_cnt = {cty: sum(1 for b in BY_SHIP.values() if b["ship"]["country"] == cty)
                for cty in COUNTRIES}
cty_abn = {cty: sum(1 for b in BY_SHIP.values()
                   if b["ship"]["country"] == cty and b["ship_v"] == "异常")
           for cty in COUNTRIES}
cty_wtc = {cty: sum(1 for b in BY_SHIP.values()
                   if b["ship"]["country"] == cty and b["ship_v"] == "关注")
           for cty in COUNTRIES}
cty_verd = {cty: ("清关异常目的国" if cty_abn[cty] > 0 else
                  ("清关关注目的国" if cty_wtc[cty] > 0 else "清关正常"))
            for cty in COUNTRIES}
LYR_CTY_TOT = lyr_table(
    ws, LYR_COR_TOT + 2, "T2 目的国维度清关节点监控",
    [(cty, cty, BY_COUNTRY[cty], (cty_ship_cnt[cty], cty_abn[cty], cty_wtc[cty],
                                 cty_verd[cty])) for cty in COUNTRIES],
    "E", ship_crit="D", verdict_map="目的国")
# T3 节点类型 / T4 运输方式（无批次/判定列）
LYR_NT_TOT = lyr_table(
    ws, LYR_CTY_TOT + 2, "T3 节点类型维度清关节点监控",
    [(nt, nt, BY_NT[nt], (None, None, None, None)) for nt in NODES],
    "G", ship_crit=None)
LYR_MD_TOT = lyr_table(
    ws, LYR_NT_TOT + 2, "T4 运输方式维度清关节点监控",
    [(m, m, BY_MODE[m], (None, None, None, None)) for m in ("海运", "空运")],
    "F", ship_crit=None)
print("layer sheet done")

# ---- Sheet7 批次清关综合判定 ----
ws = ws_shp
ws.cell(row=1, column=1,
        value=f"{ENTITY} · 批次清关综合判定（{N_SHIP}票）").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=23)
shp_head = ["批次号", "走廊编码", "走廊名称", "目的国", "运输方式", "申报货值USD",
            "节点事件数", "处理时长合计h", "查验时长合计h", "查验事件数",
            "滞留超时数", "时效超时数", "单证缺失单证数", "单证齐备率",
            "HS复核行数", "HS一致行数", "HS不一致行数", "HS数量合计", "HS货值USD",
            "出口节点判定", "进口节点判定", "综合判定", "异常原因"]
for ccol, h in enumerate(shp_head, 1):
    put(ws, 3, ccol, h, bold=True, fill=HDR_FILL)
for g in range(N_SHIP):
    i = S_FIRST + g
    s = SHIP_BY_G[g]
    b = BY_SHIP[g]
    a = b["agg"]
    hs = b["hs_agg"]
    vals = [
        s["code"], s["corridor"], s["cname"], s["country"], s["mode"],
        (f"=SUMIFS({RH('J')},{RH('A')},$A{i})", SHIP_VALUE[g]),
        (f"=COUNTIFS({R('B')},$A{i})", a["n"]),
        (f"=SUMIFS({R('J')},{R('B')},$A{i})", a["j"]),
        (f"=SUMIFS({R('N')},{R('B')},$A{i})", a["dwell"]),
        (f"=COUNTIFS({R('K')},\"是\",{R('B')},$A{i})", a["insp"]),
        (f"=COUNTIFS({R('W')},\"滞留超时\",{R('B')},$A{i})", a["over_dwell"]),
        (f"=COUNTIFS({R('V')},\"时效超时\",{R('B')},$A{i})", a["over_sla"]),
        (f"=SUMIFS({R('O')},{R('B')},$A{i})-SUMIFS({R('P')},{R('B')},$A{i})", a["miss_docs"]),
        (f"=IF(SUMIFS({R('O')},{R('B')},$A{i})>0,"
         f"ROUND(SUMIFS({R('P')},{R('B')},$A{i})/SUMIFS({R('O')},{R('B')},$A{i}),6),0)",
         q6(D(a["have"]) / D(a["req"])) if a["req"] else 0.0),
        (f"=COUNTIFS({RH('A')},$A{i})", hs["n"]),
        (f"=COUNTIFS({RH('A')},$A{i},{RH('M')},\"一致\")", hs["ok"]),
        (f"=COUNTIFS({RH('A')},$A{i},{RH('M')},\"不一致\")", hs["mm"]),
        (f"=SUMIFS({RH('H')},{RH('A')},$A{i})", hs["qty"]),
        (f"=SUMIFS({RH('J')},{RH('A')},$A{i})", hs["val"]),
        (f"=IF(COUNTIFS({R('B')},$A{i},{R('G')},\"出口清关\",{R('X')},\"异常\")>0,\"异常\","
         f"IF(COUNTIFS({R('B')},$A{i},{R('G')},\"出口清关\",{R('X')},\"关注\")>0,\"关注\",\"正常\"))",
         b["ex_v"]),
        (f"=IF(COUNTIFS({R('B')},$A{i},{R('G')},\"进口清关\",{R('X')},\"异常\")>0,\"异常\","
         f"IF(COUNTIFS({R('B')},$A{i},{R('G')},\"进口清关\",{R('X')},\"关注\")>0,\"关注\",\"正常\"))",
         b["im_v"]),
        (f'=IF(OR(T{i}="异常",U{i}="异常",Q{i}>0),"异常",'
         f'IF(OR(T{i}="关注",U{i}="关注"),"关注","正常"))', b["ship_v"]),
        b["reason"],
    ]
    fmts = {6: NUM2_FMT, 7: INT_FMT, 8: H1_FMT, 9: H1_FMT, 10: INT_FMT, 11: INT_FMT,
            12: INT_FMT, 13: INT_FMT, 14: RATIO6_FMT, 15: INT_FMT, 16: INT_FMT,
            17: INT_FMT, 18: INT_FMT, 19: NUM2_FMT}
    for col, v in enumerate(vals, 1):
        put(ws, i, col, v, fmt=fmts.get(col))
S_TOT = S_LAST + 1                                    # 52
put(ws, S_TOT, 1, "合计", bold=True)
for col in range(2, 24):
    put(ws, S_TOT, col, "—", bold=True)
# 逐列写合计公式
sum_cols = {
    6: (f"=SUM(F{S_FIRST}:F{S_LAST})", TOTAL_VALUE, NUM2_FMT),
    7: (f"=SUM(G{S_FIRST}:G{S_LAST})", N_NODES, INT_FMT),
    8: (f"=SUM(H{S_FIRST}:H{S_LAST})", q1(sum(BY_SHIP[g]["agg"]["j"] for g in range(N_SHIP))), H1_FMT),
    9: (f"=SUM(I{S_FIRST}:I{S_LAST})", q1(sum(BY_SHIP[g]["agg"]["dwell"] for g in range(N_SHIP))), H1_FMT),
    10: (f"=SUM(J{S_FIRST}:J{S_LAST})", TOTAL["insp"], INT_FMT),
    11: (f"=SUM(K{S_FIRST}:K{S_LAST})", TOTAL["over_dwell"], INT_FMT),
    12: (f"=SUM(L{S_FIRST}:L{S_LAST})", TOTAL["over_sla"], INT_FMT),
    13: (f"=SUM(M{S_FIRST}:M{S_LAST})", TOTAL["miss_docs"], INT_FMT),
    14: (f"=IF(SUM({R('O')})>0,ROUND(SUM({R('P')})/SUM({R('O')}),6),0)",
         q6(D(TOTAL["have"]) / D(TOTAL["req"])), RATIO6_FMT),
    15: (f"=SUM(O{S_FIRST}:O{S_LAST})", N_HS, INT_FMT),
    16: (f"=SUM(P{S_FIRST}:P{S_LAST})", N_HS - N_MM, INT_FMT),
    17: (f"=SUM(Q{S_FIRST}:Q{S_LAST})", N_MM, INT_FMT),
    18: (f"=SUM(R{S_FIRST}:R{S_LAST})", HS_TOTAL_QTY, INT_FMT),
    19: (f"=SUM(S{S_FIRST}:S{S_LAST})", HS_TOTAL_VAL, NUM2_FMT),
}
for col, (f, cache, fmt) in sum_cols.items():
    put(ws, S_TOT, col, (f, cache), fmt=fmt, bold=True)
autowidth(ws_shp, [11, 12, 22, 8, 8, 14, 10, 12, 12, 10, 10, 10, 12, 11,
                    10, 10, 10, 11, 13, 11, 11, 10, 40])
wrap_all(ws_shp)
print("ship sheet done")
# ---- Sheet1 清关监控结论总览 ----
ws = ws_sum
ws.cell(row=1, column=1,
        value=f"{ENTITY} · 清关节点专项监控结论总览").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=6)
put(ws, 3, 1, "监控期间", bold=True)
put(ws, 3, 2, f"{PERIOD_START.isoformat()} 至 {PERIOD_END.isoformat()}（共{PERIOD_DAYS}天）")
put(ws, 4, 1, "监控批次", bold=True)
put(ws, 4, 2, f"{N_SHIP}票跨境批次（{N_COR}条走廊×{SHIP_PER_COR}票/走廊）")
put(ws, 5, 1, "节点事件", bold=True)
put(ws, 5, 2, f"{N_NODES}条（出口清关{N_SHIP}条+进口清关{N_SHIP}条）")
put(ws, 6, 1, "HS复核行", bold=True)
put(ws, 6, 2, f"{N_HS}行商品行（申报货值合计USD {TOTAL_VALUE}）")
put(ws, 7, 1, "数据截止", bold=True)
put(ws, 7, 2, REPORT_DATE.isoformat())
# 关键指标（公式引用明细/判定表）
put(ws, 9, 1, "关键监控指标", bold=True, fill=HDR_FILL)
put(ws, 9, 2, "数值", bold=True, fill=HDR_FILL)
put(ws, 9, 3, "口径", bold=True, fill=HDR_FILL)
ov_rows = [
    ("申报货值合计USD", f"={SHP}!F{S_TOT}", TOTAL_VALUE, "出口清关节点计列，SUMIFS自HS明细"),
    ("查验事件数", f"=COUNTIFS({R('K')},\"是\")", TOTAL["insp"], "查验标志=是的节点事件"),
    ("查验滞留超时数", f"=COUNTIFS({R('W')},\"滞留超时\")", N_OVER_DWELL,
     "查验时长>目的国阈值（恰=阈值判正常）"),
    ("节点时效超时数", f"=COUNTIFS({R('V')},\"时效超时\")", N_OVER_SLA,
     "处理时长>适用SLA（恰=SLA判正常）"),
    ("单证缺失节点数", f"=COUNTIFS({R('S')},\"单证缺失\")", N_DOC_MISS_NODES,
     "单证齐备率<80%"),
    ("单证基本齐备节点数", f"=COUNTIFS({R('S')},\"单证基本齐备\")", N_DOC_MOST_NODES,
     "齐备率≥80%且<100%"),
    ("HS归类不一致行数", f"=COUNTIFS({RH('M')},\"不一致\")", N_MM,
     "申报HS编码≠核定HS编码"),
    ("节点异常事件数", f"=COUNTIFS({R('X')},\"异常\")", N_ABN_NODES,
     "单证缺失/时效超时/滞留超时任一成立"),
    ("节点关注事件数", f"=COUNTIFS({R('X')},\"关注\")", N_WATCH_NODES,
     "查验存在未超时/处理时长>80%SLA/单证基本齐备"),
    ("批次异常数", f"=COUNTIFS({SHP}!$V${S_FIRST}:$V${S_LAST},\"异常\")", SHIP_VERD["异常"],
     "任一节点异常或HS不一致行>0"),
    ("批次关注数", f"=COUNTIFS({SHP}!$V${S_FIRST}:$V${S_LAST},\"关注\")", SHIP_VERD["关注"],
     "任一节点关注"),
    ("批次正常数", f"=COUNTIFS({SHP}!$V${S_FIRST}:$V${S_LAST},\"正常\")", SHIP_VERD["正常"], "其余"),
]
for i, (name, f, cache, note) in enumerate(ov_rows):
    rr = 10 + i
    put(ws, rr, 1, name)
    fmt = NUM2_FMT if "USD" in name else INT_FMT
    put(ws, rr, 2, (f, cache), fmt=fmt)
    put(ws, rr, 3, note)
# 走廊判定
vr = 10 + len(ov_rows) + 2
put(ws, vr, 1, "走廊清关判定", bold=True, fill=HDR_FILL)
for c, h in enumerate(["走廊编码", "走廊名称", "目的国", "异常批次数", "关注批次数", "判定"], 1):
    put(ws, vr + 1, c, h, bold=True, fill=HDR_FILL)
for i, c in enumerate(CORRIDORS):
    rr = vr + 2 + i
    put(ws, rr, 1, c[0])
    put(ws, rr, 2, c[1])
    put(ws, rr, 3, c[2])
    put(ws, rr, 4, (f"=COUNTIFS({SHP}!$B${S_FIRST}:$B${S_LAST},$A{rr},{SHP}!$V${S_FIRST}:$V${S_LAST},\"异常\")",
                    cor_abn[c[0]]), fmt=INT_FMT)
    put(ws, rr, 5, (f"=COUNTIFS({SHP}!$B${S_FIRST}:$B${S_LAST},$A{rr},{SHP}!$V${S_FIRST}:$V${S_LAST},\"关注\")",
                    cor_wtc[c[0]]), fmt=INT_FMT)
    put(ws, rr, 6, cor_verd[c[0]])
# 结论文字
cr = vr + 2 + N_COR + 2
concl = (f"本期清关专项监控覆盖{N_SHIP}票跨境批次、{N_NODES}个清关节点事件与{N_HS}行HS归类复核商品行。"
         f"节点层面：查验事件{TOTAL['insp']}次，其中滞留超时{N_OVER_DWELL}次；"
         f"处理时长超SLA{N_OVER_SLA}次；单证缺失节点{N_DOC_MISS_NODES}个、基本齐备节点{N_DOC_MOST_NODES}个；"
         f"节点综合判定异常{N_ABN_NODES}条、关注{N_WATCH_NODES}条。"
         f"HS归类复核发现不一致行{N_MM}行。"
         f"批次综合判定：异常{SHIP_VERD['异常']}票、关注{SHIP_VERD['关注']}票、正常{SHIP_VERD['正常']}票；"
         f"异常走廊{sum(1 for v in cor_verd.values() if v == '清关异常走廊')}条、"
         f"关注走廊{sum(1 for v in cor_verd.values() if v == '清关关注走廊')}条。"
         f"归集闭合校验详见「归集闭合校验」表，分级处置建议详见「清关监控报告与建议」表。")
put(ws, cr, 1, "监控结论", bold=True)
ws.merge_cells(start_row=cr + 1, start_column=1, end_row=cr + 1, end_column=6)
ws.cell(row=cr + 1, column=1, value=concl).alignment = Alignment(wrap_text=True, vertical="top")
ws.row_dimensions[cr + 1].height = 60
autowidth(ws_sum, [22, 60, 60, 12, 12, 14])
print("summary sheet done")

# ---- Sheet8 归集闭合校验 ----
ws = ws_cls
ws.cell(row=1, column=1, value=f"{ENTITY} · 清关监控归集闭合校验").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=9)
CLS_DET_COLS = {"A": "A", "B": "B", "C": "C", "D": "D", "E": "E", "F": "F", "G": "G"}
# T1 节点指标闭合
put(ws, 3, 1, "T1 节点指标层级闭合校验（节点事件→批次→走廊→目的国→节点类型→运输方式）", bold=True)
hd = ["监控指标", "明细层（96节点）", "批次层（48票）", "走廊层（6条）",
      "目的国层（5个）", "节点类型层（2类）", "运输方式层（2类）", "最大绝对差", "闭合判定"]
for c, h in enumerate(hd, 1):
    put(ws, 4, c, h, bold=True, fill=HDR_FILL)
# (指标名, 明细公式, 明细缓存, 批次层列字母, 分层表指标列字母)
node_metrics = [
    ("节点事件数", f"=COUNTA({R('A')})", N_NODES, "G", "D"),
    ("处理时长合计h", f"=SUM({R('J')})", TOTAL["j"], "H", "E"),
    ("查验时长合计h", f"=SUM({R('N')})", TOTAL["dwell"], "I", "F"),
    ("查验事件数", f"=COUNTIFS({R('K')},\"是\")", TOTAL["insp"], "J", "G"),
    ("滞留超时事件数", f"=COUNTIFS({R('W')},\"滞留超时\")", N_OVER_DWELL, "K", "H"),
    ("时效超时事件数", f"=COUNTIFS({R('V')},\"时效超时\")", N_OVER_SLA, "L", "I"),
    ("单证缺失单证数", f"=SUM({R('Q')})", TOTAL["miss_docs"], "M", "J"),
    ("申报货值合计USD", f"=SUM({R('Y')})", TOTAL_VALUE, "F", "K"),
]
lyr_tot_rows = {"走廊": LYR_COR_TOT, "目的国": LYR_CTY_TOT, "节点类型": LYR_NT_TOT,
                "运输方式": LYR_MD_TOT}
lyr_tot_names = ["走廊", "目的国", "节点类型", "运输方式"]
for i, (name, fdet, cdet, shp_col, lyr_col) in enumerate(node_metrics):
    rr = 5 + i
    put(ws, rr, 1, name)
    put(ws, rr, 2, (fdet, cdet))
    put(ws, rr, 3, (f"={SHP}!${shp_col}${S_TOT}", cdet))
    for j, lname in enumerate(lyr_tot_names):
        put(ws, rr, 4 + j,
            (f"={LYR}!${lyr_col}${lyr_tot_rows[lname]}", cdet))
    put(ws, rr, 8, (f"=MAX(B{rr}:G{rr})-MIN(B{rr}:G{rr})", 0.0), fmt=H1_FMT)
    put(ws, rr, 9, (f'=IF(H{rr}<=0.05,"闭合","不闭合")', "闭合"))
CLS_T1_LAST = 5 + len(node_metrics) - 1
# T2 HS指标闭合
r2 = CLS_T1_LAST + 3
put(ws, r2, 1, "T2 HS指标层级闭合校验（明细→批次→走廊→目的国→品类）", bold=True)
hd2 = ["监控指标", "明细层（HS行）", "批次层", "走廊层", "目的国层", "品类层",
       "最大绝对差", "闭合判定"]
for c, h in enumerate(hd2, 1):
    put(ws, r2 + 1, c, h, bold=True, fill=HDR_FILL)
hs_metrics = [
    ("HS复核行数", f"=COUNTA({RH('A')})", N_HS, "C", INT_FMT),
    ("商品数量合计", f"=SUM({RH('H')})", HS_TOTAL_QTY, "D", INT_FMT),
    ("申报货值USD合计", f"=SUM({RH('J')})", HS_TOTAL_VAL, "E", NUM2_FMT),
    ("HS不一致行数", f"=COUNTIFS({RH('M')},\"不一致\")", N_MM, "G", INT_FMT),
]
hs_tot_rows = {"走廊": HS_COR_TOT, "目的国": HS_CTY_TOT, "品类": HS_CAT_TOT}
hs_tot_names = ["走廊", "目的国", "品类"]
for i, (name, fdet, cdet, agg_col, fmt) in enumerate(hs_metrics):
    rr = r2 + 2 + i
    put(ws, rr, 1, name)
    put(ws, rr, 2, (fdet, cdet))
    put(ws, rr, 3, (f"={SHP}!${ {'C':'O','D':'R','E':'S','G':'Q'}[agg_col] }${S_TOT}", cdet))
    for j, lname in enumerate(hs_tot_names):
        put(ws, rr, 4 + j,
            (f"={HST}!${agg_col}${hs_tot_rows[lname]}", cdet))
    put(ws, rr, 7, (f"=MAX(B{rr}:F{rr})-MIN(B{rr}:F{rr})", 0.0), fmt=H1_FMT)
    put(ws, rr, 8, (f'=IF(G{rr}<=0.05,"闭合","不闭合")', "闭合"))
CLS_LAST = r2 + 2 + len(hs_metrics) - 1
put(ws, CLS_LAST + 2, 1,
    "口径：节点指标在明细/批次/走廊/目的国/节点类型/运输方式六层闭合；"
    "HS指标在明细/批次/走廊/目的国/品类五层闭合；最大绝对差≤0.05判闭合"
    "（金额2位小数、时长0.1h精度内必须为0）。", )
ws.cell(row=CLS_LAST + 2, column=1).font = NOTE_FONT
ws.merge_cells(start_row=CLS_LAST + 2, start_column=1,
              end_row=CLS_LAST + 2, end_column=9)
autowidth(ws_cls, [18, 16, 16, 16, 16, 16, 16, 12, 10])
print("closure sheet done")

# ---- Sheet9 清关监控报告与建议 ----
ws = ws_rep
ws.cell(row=1, column=1,
        value=f"{ENTITY} · 清关节点专项监控报告与建议").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=2)
rep_rows = [
    ("一、监控范围与方法", "本期对48票跨境批次的96个出口/进口清关节点事件开展专项监控，"
     "逐节点核验单证齐备性、查验滞留时长、处理时长SLA，并对全部商品行开展HS编码归类复核。"
     "判定口径见附件02，归集闭合要求见附件05。"),
    ("二、总体结论", concl),
    ("三、主要发现",
     f"1）单证：缺失节点{N_DOC_MISS_NODES}个（齐备率<80%）、基本齐备节点{N_DOC_MOST_NODES}个，"
     "缺失集中在代理报关委托书、熏蒸证书、ISF/UKCA/biosecurity等目的国特有单证；"
     "2）查验滞留：滞留超时{N_OVER_DWELL}次，超时幅度最大为{max((e['dwell']-D(e['thr']) for e in EVENTS if e['w_v']=='滞留超时'), default=D('0'))}h；"
     "3）时效：处理时长超SLA{N_OVER_SLA}次，集中于出口清关空运与进口清关海运长尾；"
     "4）HS归类：不一致行{N_MM}行，差异类型覆盖品目/子目/材质/成分四类，"
     "品目级差异（学步车、布书、托腹带、待产包）误差影响最大。"),
    ("四、分级处置建议",
     "异常批次：{abn}票，须48h内完成归因与处置闭环，单证缺失节点暂停放行跟进补传，"
     "滞留超时节点升级口岸协调，HS不一致行退单补正或申请预裁定。".format(abn=SHIP_VERD["异常"])),
    ("五、关注批次跟进",
     "关注批次{wtc}票纳入下周复查清单，重点复核查验时长接近阈值与处理时长处于80%SLA以上的节点。".format(wtc=SHIP_VERD["关注"])),
    ("六、机制建议",
     "1）按走廊×节点类型固化必备单证清单前置校验，单证齐备率纳入报关行月度考核；"
     "2）对美/德/英/澳/日五国设定查验滞留阈值预警，超时2倍启动承运商索赔评估；"
     "3）HS归类差异建立品类级复核池，高频品目差异申请海关预裁定固化口径；"
     "4）清关节点时效纳入承运商与报关行SLA考核，时效超时自动触发归因。"),
]
rr = 3
for title, body in rep_rows:
    put(ws, rr, 1, title, bold=True)
    ws.merge_cells(start_row=rr, start_column=1, end_row=rr, end_column=2)
    rr += 1
    put(ws, rr, 1, body)
    ws.merge_cells(start_row=rr, start_column=1, end_row=rr, end_column=2)
    ws.row_dimensions[rr].height = 15 * (len(body) // 55 + 1) + 6
    ws.cell(row=rr, column=1).alignment = Alignment(wrap_text=True, vertical="top")
    rr += 2
autowidth(ws_rep, [22, 130])
print("report sheet done")

# ---- 保存交付物（公式+OOXML缓存）----
del_path = os.path.join(DEL, "棉朵BloomBaby_清关节点专项监控底稿.xlsx")
expected_cache = save_with_cache(wb, del_path)
cache_errors = verify_formula_cache(del_path, expected_cache)
print("deliverable saved:", del_path, "| formula cells:", len(expected_cache),
      "| cache errors:", len(cache_errors))
for e in cache_errors[:20]:
    print("  CACHE-ERR:", e)
assert not cache_errors, cache_errors[:10]

# ============================================================
# 十三、语义复算校验（data_only 回读重算关键公式）
# ============================================================
wbv = openpyxl.load_workbook(del_path, data_only=True)
sem_errors = []
wsd = wbv["清关节点事件明细"]
for i in range(D_FIRST, D_LAST + 1):
    g = i - D_FIRST
    ev = EVENTS[g]
    exp = {
        "J": float(ev["j_h"]), "N": float(ev["dwell"]),
        "Q": ev["n_req"] - ev["n_have"], "R": float(ev["rate"]),
        "S": ev["s_v"], "V": ev["v_v"], "W": ev["w_v"], "X": ev["x_v"],
        "Y": float(ev["value"]),
    }
    got = {c: wsd[f"{c}{i}"].value for c in exp}
    for c, evv in exp.items():
        gv = got[c]
        if isinstance(evv, str):
            if gv != evv:
                sem_errors.append(f"明细!{c}{i}: {gv!r}!={evv!r}")
        elif gv is None or abs(float(gv) - float(evv)) > 1e-6:
            sem_errors.append(f"明细!{c}{i}: {gv!r}!={evv!r}")
# 批次判定复算
wss = wbv["批次清关综合判定"]
for g in range(N_SHIP):
    i = S_FIRST + g
    b = BY_SHIP[g]
    for col, evv in (("T", b["ex_v"]), ("U", b["im_v"]), ("V", b["ship_v"])):
        gv = wss[f"{col}{i}"].value
        if gv != evv:
            sem_errors.append(f"批次!{col}{i}: {gv!r}!={evv!r}")
    gv = wss[f"F{i}"].value
    if gv is None or abs(float(gv) - float(SHIP_VALUE[g])) > 0.005:
        sem_errors.append(f"批次!F{i}: {gv!r}!={SHIP_VALUE[g]!r}")
# HS一致判定复算
wsh = wbv["HS归类复核分析"]
for l in ALL_HS_LINES:
    i = H_FIRST + l["lid"] - 1
    gv = wsh[f"M{i}"].value
    evv = "一致" if not l["is_mm"] else "不一致"
    if gv != evv:
        sem_errors.append(f"HS!M{i}: {gv!r}!={evv!r}")
    gv = wsh[f"J{i}"].value
    if gv is None or abs(float(gv) - float(l["val"])) > 0.005:
        sem_errors.append(f"HS!J{i}: {gv!r}!={l['val']!r}")
# 闭合校验全闭合
wsc = wbv["归集闭合校验"]
for rr in range(5, CLS_T1_LAST + 1):
    if wsc[f"I{rr}"].value != "闭合":
        sem_errors.append(f"闭合T1!I{rr}: {wsc[f'I{rr}'].value!r}")
for rr in range(r2 + 2, CLS_LAST + 1):
    if wsc[f"H{rr}"].value != "闭合":
        sem_errors.append(f"闭合T2!H{rr}: {wsc[f'H{rr}'].value!r}")
print("semantic recheck errors:", len(sem_errors))
for e in sem_errors[:20]:
    print("  SEM-ERR:", e)
assert not sem_errors, sem_errors[:10]

# 公式节点=缓存节点核对（与参考 P2 同构）
formula_nodes = 0
cached_formula_nodes = 0
for wsx in wb.worksheets:
    wsv = wbv[wsx.title]
    for row in wsx.iter_rows():
        for cell in row:
            if isinstance(cell.value, str) and cell.value.startswith("="):
                formula_nodes += 1
                if wsv.cell(row=cell.row, column=cell.column).value is not None:
                    cached_formula_nodes += 1
print("formula nodes:", formula_nodes, "| cached:", cached_formula_nodes)
assert formula_nodes == cached_formula_nodes, (
    f"公式缓存缺失 {formula_nodes - cached_formula_nodes}")

# ============================================================
# 十四、禁词扫描（xlsx 内部 XML 全量）+ stats.json
# ============================================================
BANNED = ["朵芽", "Dooya", "dooya", "乐购优品"]
banned_hits = []
_xlsx_files = [os.path.join(ATT, f) for f in os.listdir(ATT) if f.endswith(".xlsx")] + [del_path]
for _fp in _xlsx_files:
    with zipfile.ZipFile(_fp) as _z:
        for _n in _z.namelist():
            if _n.endswith(".xml") or _n.endswith(".rels"):
                _d = _z.read(_n).decode("utf-8", errors="ignore")
                for _b in BANNED:
                    if _b in _d:
                        banned_hits.append((_fp, _n, _b))
print("banned-token hits:", len(banned_hits))
for h in banned_hits[:10]:
    print("  BANNED:", h)
assert not banned_hits

stats = {
    "tid": TID,
    "scenario": "出口/进口清关节点专项监控（单证齐备性/查验滞留/HS归类复核）",
    "period": f"{PERIOD_START.isoformat()}~{PERIOD_END.isoformat()}",
    "corridors": N_COR, "shipments": N_SHIP, "node_events": N_NODES,
    "hs_lines": N_HS, "hs_mismatch": N_MM,
    "total_value_usd": str(TOTAL_VALUE),
    "inspect_events": int(TOTAL["insp"]),
    "dwell_over": N_OVER_DWELL, "sla_over": N_OVER_SLA,
    "doc_missing_nodes": N_DOC_MISS_NODES, "doc_most_nodes": N_DOC_MOST_NODES,
    "node_verdict": {"异常": N_ABN_NODES, "关注": N_WATCH_NODES,
                     "正常": N_NODES - N_ABN_NODES - N_WATCH_NODES},
    "ship_verdict": SHIP_VERD,
    "corridor_verdict": cor_verd,
    "formula_cells": len(expected_cache),
    "formula_nodes": formula_nodes,
    "cached_formula_nodes": cached_formula_nodes,
    "cache_errors": len(cache_errors),
    "semantic_errors": len(sem_errors),
    "banned_hits": len(banned_hits),
    "assertions": {
        "nodes_eq_96": N_NODES == 96,
        "hs_mm_eq_8": N_MM == 8,
        "value_closure": TOTAL["value"] == TOTAL_VALUE,
        "boundary_ex_first_day": NODES_MAP[(0, NODE_EX)]["declare"].date() == PERIOD_START,
        "boundary_im_last_day": _b30["release"].date() == PERIOD_END,
        "sla_boundary_normal": EVENTS[22 * 2]["v_v"] == "时效正常",
        "watch_boundary_normal": EVENTS[24 * 2 + 1]["x_v"] == "正常",
        "dwell_boundary_normal": EVENTS[20 * 2 + 1]["w_v"] == "查验正常",
        "doc_boundary_most": any(e["s_v"] == "单证基本齐备" for e in EVENTS),
        "cache_zero_errors": not cache_errors,
        "semantic_zero_errors": not sem_errors,
        "banned_zero_hits": not banned_hits,
    },
}
# EVENTS 顺序：g*2+0=EX, g*2+1=IM（seq从1起但列表按g循环EX→IM）
# 校验边界断言的事件索引
_g22ex = next(e for e in EVENTS if e["g"] == 22 and e["node"] == NODE_EX)
_g24im = next(e for e in EVENTS if e["g"] == 24 and e["node"] == NODE_IM)
_g20im = next(e for e in EVENTS if e["g"] == 20 and e["node"] == NODE_IM)
stats["assertions"]["sla_boundary_normal"] = _g22ex["v_v"] == "时效正常"
stats["assertions"]["watch_boundary_normal"] = _g24im["x_v"] == "正常"
stats["assertions"]["dwell_boundary_normal"] = _g20im["w_v"] == "查验正常"
assert all(stats["assertions"].values()), stats["assertions"]
with open(os.path.join(HERE, "stats.json"), "w", encoding="utf-8") as f:
    json.dump(stats, f, ensure_ascii=False, indent=2)
print("stats.json written")
print("ALL DONE")
# === END ===
