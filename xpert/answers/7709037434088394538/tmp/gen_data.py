#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037434088394538 国际履约工作流 > 监控跨境物流节点（P2，meta_hit=false）
场景：棉朵BloomBaby 跨境履约物流监控组对 6 条专线 72 票跨境运单做全链路节点监控，
      监控基准时刻 2026-12-03 12:00。链路节点为揽收/出口清关/干线/目的国清关/派送五段，
      覆盖节点停留时长实算、节点超时判定（停留>SLA，恰压线判正常）、滞留统计、
      异常归因分类、五维归集闭合校验与结构化监控底稿输出。
      与 T4 清关节点专项区隔：本题覆盖全链路五节点，T4 只做出口/进口清关专项。
产出：attachments/ 5 份 xlsx + deliverables/ 1 份含真实 Excel 公式与 OOXML 缓存值的 xlsx
      + tmp/spec.json + tmp/stats.json + TASK.md + docs/tasks/<tid>.md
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

TID = "7709037434088394538"
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
TMP = HERE
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ENTITY = "棉朵BloomBaby"
LEGAL_ENTITY = "棉朵（上海）母婴科技有限公司"
SNAP = datetime(2026, 12, 3, 12, 0)          # 监控基准时刻
ORDER_START = date(2026, 10, 1)              # 订单窗口首日
ORDER_END = date(2026, 12, 2)                # 订单窗口末日
WINDOW_START = date(2026, 10, 1)             # 监控期间首日（全部节点事件>=此日）
HOURS = Decimal("1")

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

DATE_FMT = "yyyy-mm-dd hh:mm"
DATE_FMT_D = "yyyy-mm-dd"
INT_FMT = "#,##0"
NUM2_FMT = "#,##0.00"
USD_FMT = "#,##0.00"
HRS_FMT = "#,##0.00"
RATIO6_FMT = "0.000000"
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


def excel_serial(d):
    return (d - date(1899, 12, 30)).days


def hrs(td):
    """timedelta -> Decimal 小时（2位小数 ROUND_HALF_UP）。"""
    return q2(Decimal(td.total_seconds()) / Decimal(3600))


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
# 二、专线、节点、类目、目的国与归因定义
# ============================================================
# 节点：seq, code, name, 定义
NODES = [
    (1, "PICK", "揽收节点", "仓库集货扫描至承运商提货离场"),
    (2, "EXP_CUS", "出口清关节点", "出口申报提交至清关放行"),
    (3, "MAIN", "干线节点", "清关放行后干线起运（含集港等待与中转）至到达目的国枢纽"),
    (4, "IMP_CUS", "目的国清关节点", "目的国申报提交至清关放行"),
    (5, "DLV", "派送节点", "放行后干线派送至末端网点至签收妥投"),
]
NODE_BY_SEQ = {n[0]: n for n in NODES}
NODE_BY_CODE = {n[1]: n for n in NODES}
NODE_ORDER = [n[1] for n in NODES]

# 专线：code, name, 运输方式, 起运仓, SLA小时(PICK/EXP_CUS/MAIN/IMP_CUS/DLV), 目的国城市清单
ROUTES = [
    {"code": "RT-US", "name": "北美专线", "mode": "海运", "origin": "上海浦东保税仓",
     "sla": (24, 48, 480, 96, 72),
     "dest": [("美国", "洛杉矶"), ("美国", "纽约"), ("美国", "芝加哥"), ("加拿大", "多伦多")]},
    {"code": "RT-EU", "name": "欧洲专线", "mode": "海运", "origin": "宁波北仑港仓",
     "sla": (24, 48, 360, 96, 72),
     "dest": [("英国", "伦敦"), ("德国", "汉堡"), ("法国", "巴黎")]},
    {"code": "RT-SEA", "name": "东南亚专线", "mode": "陆运快线", "origin": "广州白云仓",
     "sla": (18, 36, 120, 48, 48),
     "dest": [("泰国", "曼谷"), ("马来西亚", "吉隆坡"), ("新加坡", "新加坡")]},
    {"code": "RT-ME", "name": "中东专线", "mode": "空运", "origin": "上海浦东保税仓",
     "sla": (18, 36, 96, 72, 48),
     "dest": [("阿联酋", "迪拜"), ("沙特阿拉伯", "利雅得")]},
    {"code": "RT-JP", "name": "日韩专线", "mode": "空运", "origin": "宁波北仑港仓",
     "sla": (18, 36, 48, 48, 36),
     "dest": [("日本", "东京"), ("韩国", "首尔")]},
    {"code": "RT-AU", "name": "澳洲专线", "mode": "海运", "origin": "上海浦东保税仓",
     "sla": (24, 48, 360, 96, 72),
     "dest": [("澳大利亚", "悉尼"), ("澳大利亚", "墨尔本")]},
]
ROUTE_BY_CODE = {r["code"]: r for r in ROUTES}
ROUTE_CODES = [r["code"] for r in ROUTES]
for r in ROUTES:
    assert len(r["dest"]) >= 2
ALL_COUNTRIES = sorted({c for r in ROUTES for c, _ in r["dest"]})
assert len(ALL_COUNTRIES) == 13, ALL_COUNTRIES

# 商品类目（母婴标准品类口径）
CATS = [
    ("DIAPER", "纸尿裤与湿巾"), ("CARE", "婴童洗护"), ("FEED", "喂养用品"),
    ("SLEEP", "寝居用品"), ("APPAREL", "棉品服饰"), ("TOY", "益智玩具"), ("MATER", "孕产用品"),
]
CAT_BY_CODE = {c[0]: c for c in CATS}
CAT_CODES = [c[0] for c in CATS]

CHANNELS = [("品牌独立站", 0.45), ("Amazon", 0.25), ("天猫国际", 0.15), ("Shopify", 0.15)]

# 异常归因：code, name, 允许节点, 触发关键词(判定规则), 严重度
ATTRS = [
    ("PICK_DELAY", "揽收上门延误", {"PICK"}, ["揽收", "集货", "提货"], "一般"),
    ("DOC", "单证补料改单", {"EXP_CUS", "IMP_CUS"}, ["补料", "改单", "单证", "发票", "原产地"], "一般"),
    ("CUS_HOLD", "查验扣留", {"EXP_CUS", "IMP_CUS"}, ["查验"], "严重"),
    ("LINE", "干线承运延误", {"MAIN"}, ["船期", "航班", "船班", "改配"], "严重"),
    ("HUB", "中转枢纽积压", {"MAIN"}, ["中转", "枢纽", "滞留"], "严重"),
    ("WX", "极端天气不可抗力", {"MAIN", "IMP_CUS", "DLV"}, ["极端天气", "台风", "暴雪"], "严重"),
    ("HOL", "目的国假日停运", {"IMP_CUS", "DLV"}, ["假日", "假期", "清关高峰"], "一般"),
    ("LM", "末端派送积压", {"DLV"}, ["派送", "网点", "人力"], "一般"),
    ("ADDR", "收件信息异常", {"DLV"}, ["地址", "联系方式", "退回"], "一般"),
]
ATTR_BY_CODE = {a[0]: a for a in ATTRS}
ATTR_CODES = [a[0] for a in ATTRS]
NORM_ATTR = "NORM"     # 时效内（无异常归因）

# 归因判定规则：按异常说明关键词优先级映射（附件05权威口径）
ATTR_RULES = [
    ("CUS_HOLD", ["查验"]),
    ("DOC", ["补料", "改单", "单证", "发票", "原产地"]),
    ("LINE", ["船期", "航班", "船班", "改配"]),
    ("HUB", ["中转", "枢纽", "滞留"]),
    ("WX", ["极端天气", "台风", "暴雪"]),
    ("HOL", ["假日", "假期", "清关高峰"]),
    ("ADDR", ["地址", "联系方式", "退回"]),
    ("LM", ["派送", "网点", "人力"]),
    ("PICK_DELAY", ["揽收", "集货", "提货"]),
]

ATTR_DESC = {
    "PICK_DELAY": ["承运揽收预约未上门，集货延误", "仓内集货高峰，承运提货延迟"],
    "DOC": ["单证资料不齐，要求补料改单", "发票/原产地证补交后重新申报"],
    "CUS_HOLD": ["海关查验扣留，待查验放行", "查验中，待海关放行"],
    "LINE": ["承运船期延误，干线晚到", "航班/船班取消改配，干线延误"],
    "HUB": ["中转枢纽拥堵积压，干线滞留", "中转港拥堵，货物滞留"],
    "WX": ["台风等极端天气导致停运", "暴雪极端天气，港口停运干线延误"],
    "HOL": ["目的国法定假日，清关停摆", "目的国清关高峰假期，清关延迟"],
    "LM": ["末端派送网点爆仓积压", "派送网点人力不足，派送延误"],
    "ADDR": ["收件地址不详，派送退回", "联系方式不详，退回重派"],
}

# ============================================================
# 三、判定阈值（附件05权威口径，先固定后实算验证）
# ============================================================
TH_NODE_HIGH = Decimal("0.20")     # 节点超时率>20% 判高风险节点
TH_NODE_MID = Decimal("0.10")      # 节点超时率>10% 判关注节点
TH_ROUTE_HIGH = Decimal("0.15")    # 专线超时率>15% 判高风险专线
TH_ROUTE_MID = Decimal("0.10")     # 专线超时率>10% 判关注专线
TH_COUNTRY_HIGH = Decimal("0.15")  # 目的国超时率>15% 判高风险目的国
TH_COUNTRY_MID = Decimal("0.06")   # 目的国超时率>6% 判关注目的国
TH_CAT_MID = Decimal("0.12")       # 类目超时率>12% 判关注类目
TH_STUCK_HIGH = Decimal("0.15")    # 运单超时滞留率>15% 判滞留风险偏高

# ============================================================
# 四、运单状态与规模目标
# ============================================================
STATUS_DELIVERED = "已送达"
STATUS_TRANSIT_OK = "在途正常"
STATUS_TRANSIT_TMO = "超时滞留"
STATUS_NOT_PICKED = "待揽收"

# 每专线运单数与状态配额：{route: (总数, 已送达, 在途正常, 超时滞留, 待揽收)}
ROUTE_PLAN = {
    "RT-US": (14, 6, 4, 3, 1),
    "RT-EU": (12, 5, 4, 2, 1),
    "RT-SEA": (14, 6, 5, 2, 1),
    "RT-ME": (10, 4, 3, 2, 1),
    "RT-JP": (12, 5, 4, 2, 1),
    "RT-AU": (10, 4, 2, 3, 1),
}
N_SHIP = sum(v[0] for v in ROUTE_PLAN.values())   # 72
assert N_SHIP == 72

# 在途运单当前节点分配池（seq权重）：PICK/EXP_CUS/MAIN/IMP_CUS/DLV
TRANSIT_NODE_POOL = [(1, 2), (2, 6), (3, 12), (4, 10), (5, 6)]
assert sum(w for _, w in TRANSIT_NODE_POOL) == 36   # 在途运单总数=22+14

# 边界判例工程标记
BOUNDARY = {
    "order_first_day": True,     # 一票订单日期=2026-10-01 期间首日
    "deliver_at_snap": True,     # 一票派送离开=基准时刻恰好（闭区间判已送达）
    "dwell_eq_sla": True,        # 一条已完成干线事件停留恰=SLA判正常
    "current_over_by_half": True,  # 一条滞留事件停留=SLA+0.5h判超时
    "current_eq_sla": True,      # 一条滞留事件停留恰=SLA判在途正常
    "delivered_with_timeout": True,  # 一票已送达但链路含超时事件
}

# ============================================================
# 五、运单 manifest 与节点事件生成（回溯定位时间轴）
# ============================================================
NORMAL_FRAC = {1: (0.20, 0.85), 2: (0.25, 0.88), 3: (0.70, 0.95),
               4: (0.20, 0.85), 5: (0.25, 0.90)}
HIST_P = {1: 0.02, 2: 0.08, 3: 0.10, 4: 0.16, 5: 0.14}   # 已完成节点历史超时概率
CUR_TMO_LO, CUR_TMO_HI = D("1.05"), D("1.70")
CUR_OK_LO, CUR_OK_HI = D("0.30"), D("0.97")
HIST_TMO_LO, HIST_TMO_HI = D("1.05"), D("1.50")
Q05 = D("0.05")


def tdh(hours_dec):
    """Decimal 小时 -> timedelta（按整数秒构造，保证时间轴精确可逆）。"""
    secs = int((D(hours_dec) * 3600).quantize(Decimal("1"), rounding=ROUND_HALF_UP))
    return timedelta(seconds=secs)


def q05h(x):
    return (D(x) / Q05).quantize(Decimal("1"), rounding=ROUND_HALF_UP) * Q05


def sample_dwell(rng, sla_h, node_seq, is_timeout):
    sla = D(sla_h)
    if is_timeout:
        lo, hi = sla * HIST_TMO_LO, sla * HIST_TMO_HI
    else:
        flo, fhi = NORMAL_FRAC[node_seq]
        lo, hi = sla * D(str(flo)), sla * D(str(fhi))
    v = D(rng.uniform(float(lo), float(hi)))
    return q05h(v)


def sample_cur_dwell(rng, sla_h, is_timeout):
    sla = D(sla_h)
    if is_timeout:
        lo, hi = sla * CUR_TMO_LO, sla * CUR_TMO_HI
    else:
        lo, hi = sla * CUR_OK_LO, sla * CUR_OK_HI
    return q05h(D(rng.uniform(float(lo), float(hi))))


def pick_attr(rng, node_code):
    pool = [a for a in ATTRS if node_code in a[2]]
    weights = [1.0 if a[4] == "一般" else 1.6 for a in pool]   # 严重归因略高权重
    a = rng.choices(pool, weights=weights)[0]
    return a[0], rng.choice(ATTR_DESC[a[0]])


def attr_of_note(note):
    for code, kws in ATTR_RULES:
        if any(k in note for k in kws):
            return code
    return None


def route_entries(rc):
    """每专线运单条目：status/cur_node/边界判例覆盖。"""
    total, nd, nok, ntmo, nnp = ROUTE_PLAN[rc]
    ents = []
    if rc == "RT-US":
        ents.append(dict(status=STATUS_DELIVERED, cur_node=None,
                         forward_order=datetime(2026, 10, 1, 9, 0), tag="B1_order_first_day"))
        ents.append(dict(status=STATUS_DELIVERED, cur_node=None,
                         depart5_snap=True, tag="B2_deliver_at_snap"))
        ents.append(dict(status=STATUS_DELIVERED, cur_node=None,
                         ov={3: D("480.00")}, tag="B3_dwell_eq_sla"))
        rem = {"D": nd - 3, "OK": nok, "TMO": ntmo, "NP": nnp}
    elif rc == "RT-EU":
        ents.append(dict(status=STATUS_TRANSIT_TMO, cur_node=4,
                         ov_current=D("96.50"), tag="B4_current_over_by_half"))
        rem = {"D": nd, "OK": nok, "TMO": ntmo - 1, "NP": nnp}
    elif rc == "RT-JP":
        ents.append(dict(status=STATUS_TRANSIT_OK, cur_node=5,
                         ov_current=D("36.00"), tag="B5_current_eq_sla"))
        rem = {"D": nd, "OK": nok - 1, "TMO": ntmo, "NP": nnp}
    else:
        rem = {"D": nd, "OK": nok, "TMO": ntmo, "NP": nnp}
    pool = ([STATUS_DELIVERED] * rem["D"] + [STATUS_TRANSIT_OK] * rem["OK"] +
            [STATUS_TRANSIT_TMO] * rem["TMO"] + [STATUS_NOT_PICKED] * rem["NP"])
    rng = random.Random(770903 + ROUTE_CODES.index(rc) * 131)
    rng.shuffle(pool)
    for st in pool:
        cn = None
        if st in (STATUS_TRANSIT_OK, STATUS_TRANSIT_TMO):
            cn = rng.choices([p[0] for p in TRANSIT_NODE_POOL],
                             weights=[p[1] for p in TRANSIT_NODE_POOL])[0]
        ents.append(dict(status=st, cur_node=cn))
    assert len(ents) == total
    return ents


def make_shipment(rc, j, ent):
    r = ROUTE_BY_CODE[rc]
    rng = random.Random(880001 + ROUTE_CODES.index(rc) * 1009 + j * 37)
    country, city = r["dest"][rng.randrange(len(r["dest"]))]
    cat = CATS[rng.choices(range(len(CATS)), weights=[1, 1, 1, 0.9, 0.9, 0.8, 0.7])[0]][0]
    cartons = rng.choice([1, 2, 3, 4, 5, 6, 8, 10, 12])
    weight = q2(D(rng.uniform(8, 180)))
    usd = q2(D(rng.uniform(150, 6000)))
    ch = rng.choices([c[0] for c in CHANNELS], weights=[c[1] for c in CHANNELS])[0]
    sh = dict(
        sid=f"SHP-{ROUTE_CODES.index(rc) * 100 + j + 1:04d}", route=rc, route_name=r["name"],
        country=country, city=city, cat=cat, cat_name=CAT_BY_CODE[cat][1],
        cartons=cartons, weight=weight, usd=usd, channel=ch,
        status=ent["status"], cur_node=ent.get("cur_node"),
        ov=ent.get("ov"), ov_current=ent.get("ov_current"),
        forward_order=ent.get("forward_order"), depart5_snap=ent.get("depart5_snap"),
        tag=ent.get("tag"),
    )
    # 运单号全局重排后统一编号（先占位）
    return sh


def gen_events_for(sh, attempt):
    """为单票运单生成节点事件与订单时间；返回 (events, order_dt) 或 None 重试。"""
    sid_num = int(sh["sid"].split("-")[1])
    rng = random.Random(sid_num * 7919 + attempt * 104729)
    route = ROUTE_BY_CODE[sh["route"]]
    sla = route["sla"]
    status = sh["status"]
    ov = sh.get("ov") or {}
    if status == STATUS_NOT_PICKED:
        # 订单日期 2026-11-30~2026-12-02（基准时刻前 1~3 天），无节点事件
        base = datetime(2026, 11, 30, 8, 0)
        order_dt = base + tdh(D(rng.uniform(0, 64)))
        if order_dt > SNAP - tdh(D("12")):
            return None
        return [], order_dt
    if status == STATUS_DELIVERED:
        m = 5
        dwells = []
        for i in range(1, m + 1):
            if i in ov:
                dwells.append(q05h(ov[i]))
            else:
                dwells.append(sample_dwell(rng, sla[i - 1], i, rng.random() < HIST_P[i]))
        total_h = sum(dwells)
        if sh.get("forward_order"):
            order_dt = sh["forward_order"]
            lead = q05h(D(rng.uniform(8, 48)))
            t0 = order_dt + tdh(lead)
            dep5 = t0 + tdh(total_h)
            if dep5 > SNAP:
                return None
            # 前向生成
            evs, t = [], t0
            for i in range(1, m + 1):
                arr = t
                dep = arr + tdh(dwells[i - 1])
                evs.append(dict(node_seq=i, arrive=arr, depart=dep, dwell=dwells[i - 1],
                                completed=True))
                t = dep
            return evs, order_dt
        # 反向：dep5 目标 -> arrive1 -> order
        if sh.get("depart5_snap"):
            dep5 = SNAP
        else:
            off = q05h(D(rng.uniform(2, 30 * 24)))
            dep5 = SNAP - tdh(off)
        if dep5 > SNAP:
            return None
        arrive1 = dep5 - tdh(total_h)
        lead = q05h(D(rng.uniform(8, 48)))
        order_dt = arrive1 - tdh(lead)
        if not (datetime.combine(ORDER_START, datetime.min.time()) <= order_dt
                and order_dt.date() <= ORDER_END):
            return None
        evs, t = [], arrive1
        for i in range(1, m + 1):
            arr = t
            dep = arr + tdh(dwells[i - 1])
            evs.append(dict(node_seq=i, arrive=arr, depart=dep, dwell=dwells[i - 1],
                            completed=True))
            t = dep
        return evs, order_dt
    # 在途：当前节点 k=cur_node
    k = sh["cur_node"]
    up_dwells = []
    for i in range(1, k):
        up_dwells.append(sample_dwell(rng, sla[i - 1], i, rng.random() < HIST_P[i]))
    if sh.get("ov_current") is not None:
        d_cur = q05h(sh["ov_current"])
    elif status == STATUS_TRANSIT_TMO:
        d_cur = sample_cur_dwell(rng, sla[k - 1], True)
    else:
        d_cur = sample_cur_dwell(rng, sla[k - 1], False)
    if status == STATUS_TRANSIT_OK and d_cur > D(sla[k - 1]):
        return None
    if status == STATUS_TRANSIT_TMO and d_cur <= D(sla[k - 1]):
        return None
    arrive_k = SNAP - tdh(d_cur)
    arrive1 = arrive_k - tdh(sum(up_dwells))
    lead = q05h(D(rng.uniform(8, 48)))
    order_dt = arrive1 - tdh(lead)
    if not (datetime.combine(ORDER_START, datetime.min.time()) <= order_dt
            and order_dt.date() <= ORDER_END):
        return None
    evs, t = [], arrive1
    for i in range(1, k):
        arr = t
        dep = arr + tdh(up_dwells[i - 1])
        evs.append(dict(node_seq=i, arrive=arr, depart=dep, dwell=up_dwells[i - 1],
                        completed=True))
        t = dep
    # t 应等于 arrive_k（整数秒构造保证精确）
    if t != arrive_k:
        return None
    evs.append(dict(node_seq=k, arrive=arrive_k, depart=None, dwell=d_cur,
                    completed=False))
    return evs, order_dt


def build_all():
    """生成全部运单与事件，返回 (shipments, events)。"""
    shipments, events = [], []
    sid_pool = []
    # 先建 manifest（含边界覆盖）
    manifest = []
    for rc in ROUTE_CODES:
        for j, ent in enumerate(route_entries(rc)):
            manifest.append(make_shipment(rc, j, ent))
    assert len(manifest) == N_SHIP
    # 重排运单号为全局连续 SHP-0001..
    for i, sh in enumerate(manifest, 1):
        sh["sid"] = f"SHP-{i:04d}"
    for sh in manifest:
        order_dt = None
        evs = None
        for attempt in range(400):
            res = gen_events_for(sh, attempt)
            if res is not None:
                evs, order_dt = res
                break
        if evs is None:
            raise AssertionError(f"运单 {sh['sid']} 生成失败: {sh['status']} {sh.get('tag')}")
        sh["order_dt"] = order_dt
        sh["events"] = evs
        shipments.append(sh)
    # 事件全局编号 + 字段补全 + 超时/归因判定
    eid = 0
    for sh in shipments:
        route = ROUTE_BY_CODE[sh["route"]]
        sla = route["sla"]
        for ev in sh["events"]:
            eid += 1
            i = ev["node_seq"]
            ncode = NODE_BY_SEQ[i][1]
            nname = NODE_BY_SEQ[i][2]
            dwell_h = q2(ev["dwell"]) if ev["completed"] else q2((SNAP - ev["arrive"]).total_seconds() / 3600)
            # dwell 对当前节点以 SNAP-arrive 重算（与 ev['dwell'] 应一致）
            if not ev["completed"]:
                dwell_h = q2(D((SNAP - ev["arrive"]).total_seconds()) / D(3600))
            sla_h = D(sla[i - 1])
            timeout = dwell_h > sla_h
            excess = q2(dwell_h - sla_h) if timeout else D("0")
            status4 = ("滞留-" if not ev["completed"] else "已完成-") + ("超时" if timeout else "正常")
            attr, note = (NORM_ATTR, "")
            if timeout:
                attr, note = pick_attr(random.Random(eid * 131 + 7), ncode)
                # 自检：归因必须落在该节点允许池
                assert ncode in ATTR_BY_CODE[attr][2], (ncode, attr)
                # 自检：说明必须能被关键词规则映射回同一归因
                mapped = attr_of_note(note)
                assert mapped == attr, (note, attr, mapped)
            ev.update(dict(
                eid=f"EV-{eid:04d}", sid=sh["sid"], route=sh["route"],
                route_name=sh["route_name"], node_seq=i, node_code=ncode, node_name=nname,
                country=sh["country"], city=sh["city"], cat=sh["cat"], cat_name=sh["cat_name"],
                cartons=sh["cartons"], usd=sh["usd"],
                arrive=ev["arrive"], depart=ev["depart"], sla=sla_h,
                dwell=dwell_h, timeout=timeout, excess=excess, status4=status4,
                attr=attr, note=note, completed=ev["completed"],
            ))
            events.append(ev)
    # 归因覆盖修复：保证 9 类异常归因各至少出现 1 次（允许节点池内重指）
    attr_cnt = Counter(e["attr"] for e in events if e["timeout"])
    rep_rng = random.Random(424242)
    for code in ATTR_CODES:
        if attr_cnt.get(code, 0) > 0:
            continue
        allowed_nodes = ATTR_BY_CODE[code][2]
        cand = [e for e in events if e["timeout"] and e["node_code"] in allowed_nodes]
        assert cand, f"归因 {code} 无可用超时事件"
        # 优先选归因池最挤的节点，打散分布
        cand.sort(key=lambda e: attr_cnt.get(e["attr"], 0))
        tgt = cand[0]
        old = tgt["attr"]
        attr_cnt[old] -= 1
        tgt["attr"] = code
        tgt["note"] = rep_rng.choice(ATTR_DESC[code])
        assert attr_of_note(tgt["note"]) == code, (tgt["note"], code)
        attr_cnt[code] += 1
    # 运单状态与主要异常归因
    for sh in shipments:
        evs = sh["events"]
        sh["n_events"] = len(evs)
        sh["n_done"] = sum(1 for e in evs if e["completed"])
        sh["n_stuck"] = sum(1 for e in evs if not e["completed"])
        sh["n_timeout"] = sum(1 for e in evs if e["timeout"])
        if sh["status"] == STATUS_NOT_PICKED:
            sh["status_final"] = STATUS_NOT_PICKED
            sh["cur_node_name"] = "—"
            sh["cur_dwell_h"] = None
            sh["main_attr"] = NORM_ATTR
        elif sh["status"] == STATUS_DELIVERED:
            sh["status_final"] = STATUS_DELIVERED
            sh["cur_node_name"] = "—"
            sh["cur_dwell_h"] = None
        else:
            cur = [e for e in evs if not e["completed"]]
            assert len(cur) == 1
            ce = cur[0]
            sh["cur_node_name"] = ce["node_name"]
            sh["cur_dwell_h"] = ce["dwell"]
            if sh["status"] == STATUS_TRANSIT_TMO:
                assert ce["timeout"], sh["sid"]
                sh["status_final"] = STATUS_TRANSIT_TMO
                sh["main_attr"] = ce["attr"]
            else:
                assert not ce["timeout"], sh["sid"]
                sh["status_final"] = STATUS_TRANSIT_OK
        if sh["status"] != STATUS_NOT_PICKED and sh["status"] != STATUS_DELIVERED \
                and "main_attr" not in sh:
            # 在途正常但可能有历史超时：取最早超时事件归因
            tmos = [e for e in evs if e["timeout"]]
            sh["main_attr"] = tmos[0]["attr"] if tmos else NORM_ATTR
        if sh["status"] == STATUS_DELIVERED:
            tmos = [e for e in evs if e["timeout"]]
            sh["main_attr"] = tmos[0]["attr"] if tmos else NORM_ATTR
    # 边界判例自检
    tags = {sh.get("tag") for sh in shipments if sh.get("tag")}
    for t in ["B1_order_first_day", "B2_deliver_at_snap", "B3_dwell_eq_sla",
              "B4_current_over_by_half", "B5_current_eq_sla"]:
        assert t in tags, t
    b1 = next(sh for sh in shipments if sh.get("tag") == "B1_order_first_day")
    assert b1["order_dt"].date() == ORDER_START
    b2 = next(sh for sh in shipments if sh.get("tag") == "B2_deliver_at_snap")
    assert b2["events"][-1]["depart"] == SNAP
    b3 = next(sh for sh in shipments if sh.get("tag") == "B3_dwell_eq_sla")
    b3ev = [e for e in b3["events"] if e["node_seq"] == 3][0]
    assert b3ev["dwell"] == D("480.00") and not b3ev["timeout"]
    b4 = next(sh for sh in shipments if sh.get("tag") == "B4_current_over_by_half")
    b4ev = [e for e in b4["events"] if not e["completed"]][0]
    assert b4ev["dwell"] == D("96.50") and b4ev["timeout"]
    b5 = next(sh for sh in shipments if sh.get("tag") == "B5_current_eq_sla")
    b5ev = [e for e in b5["events"] if not e["completed"]][0]
    assert b5ev["dwell"] == D("36.00") and not b5ev["timeout"]
    # 已送达但含超时事件判例
    dw_tmo = [sh for sh in shipments if sh["status"] == STATUS_DELIVERED and sh["n_timeout"] > 0]
    assert dw_tmo, "缺少已送达含超时判例"
    return shipments, events


# ============================================================
# 六、多维聚合（事件级：节点/专线/目的国/类目/归因；运单级：专线/目的国/类目/状态）
# ============================================================
def agg_events(events, keyfn):
    groups = defaultdict(list)
    for e in events:
        groups[keyfn(e)].append(e)
    out = {}
    for k, evs in groups.items():
        dwell_sum = sum(e["dwell"] for e in evs)
        tmo = [e for e in evs if e["timeout"]]
        stuck = [e for e in evs if not e["completed"]]
        out[k] = dict(
            n=len(evs), dwell=q2(dwell_sum),
            avg_dwell=q2(dwell_sum / len(evs)),
            tmo_n=len(tmo), tmo_rate=pct6_ratio(len(tmo), len(evs)),
            excess=q2(sum(e["excess"] for e in evs)),
            stuck_n=len(stuck),
            stuck_usd=q2(sum(e["usd"] for e in stuck)),
        )
    return out


def agg_ships(ships, keyfn):
    groups = defaultdict(list)
    for s in ships:
        groups[keyfn(s)].append(s)
    out = {}
    for k, ss in groups.items():
        cnt = Counter(s["status_final"] for s in ss)
        out[k] = dict(
            n=len(ss),
            delivered=cnt.get(STATUS_DELIVERED, 0),
            transit_ok=cnt.get(STATUS_TRANSIT_OK, 0),
            transit_tmo=cnt.get(STATUS_TRANSIT_TMO, 0),
            not_picked=cnt.get(STATUS_NOT_PICKED, 0),
            usd=q2(sum(s["usd"] for s in ss)),
        )
    return out


shipments, events = build_all()
N_EVENTS = len(events)
TOTAL_DWELL = q2(sum(e["dwell"] for e in events))
TOTAL_TMO_N = sum(1 for e in events if e["timeout"])
TOTAL_EXCESS = q2(sum(e["excess"] for e in events))
TOTAL_STUCK_N = sum(1 for e in events if not e["completed"])
TOTAL_STUCK_USD = q2(sum(e["usd"] for e in events if not e["completed"]))
TOTAL_USD_SHIP = q2(sum(s["usd"] for s in shipments))
EV_TMO_RATE = pct6_ratio(TOTAL_TMO_N, N_EVENTS)
STUCK_RATE_SHIP = pct6_ratio(sum(1 for s in shipments if s["status_final"] == STATUS_TRANSIT_TMO), N_SHIP)

# 事件级聚合
EV_NODE = agg_events(events, lambda e: e["node_code"])
EV_ROUTE = agg_events(events, lambda e: e["route"])
EV_COUNTRY = agg_events(events, lambda e: e["country"])
EV_CAT = agg_events(events, lambda e: e["cat"])
EV_ATTR = agg_events(events, lambda e: e["attr"])
# 运单级聚合
SH_ROUTE = agg_ships(shipments, lambda s: s["route"])
SH_COUNTRY = agg_ships(shipments, lambda s: s["country"])
SH_CAT = agg_ships(shipments, lambda s: s["cat"])
SH_STATUS = agg_ships(shipments, lambda s: s["status_final"])

# 闭合断言：各维度合计必须等于全量
for name, agg in [("node", EV_NODE), ("route", EV_ROUTE), ("country", EV_COUNTRY),
                  ("cat", EV_CAT), ("attr", EV_ATTR)]:
    assert sum(a["n"] for a in agg.values()) == N_EVENTS, name
    assert q2(sum(a["dwell"] for a in agg.values())) == TOTAL_DWELL, name
    assert sum(a["tmo_n"] for a in agg.values()) == TOTAL_TMO_N, name
    assert q2(sum(a["excess"] for a in agg.values())) == TOTAL_EXCESS, name
    assert sum(a["stuck_n"] for a in agg.values()) == TOTAL_STUCK_N, name
    assert q2(sum(a["stuck_usd"] for a in agg.values())) == TOTAL_STUCK_USD, name
for name, agg in [("route", SH_ROUTE), ("country", SH_COUNTRY), ("cat", SH_CAT), ("status", SH_STATUS)]:
    assert sum(a["n"] for a in agg.values()) == N_SHIP, name
    assert q2(sum(a["usd"] for a in agg.values())) == TOTAL_USD_SHIP, name
    assert sum(a["delivered"] for a in agg.values()) == sum(1 for s in shipments if s["status_final"] == STATUS_DELIVERED)
    assert sum(a["transit_tmo"] for a in agg.values()) == sum(1 for s in shipments if s["status_final"] == STATUS_TRANSIT_TMO)

print("shipments:", N_SHIP, "events:", N_EVENTS,
      "| timeout events:", TOTAL_TMO_N, f"({EV_TMO_RATE:.6f})",
      "| stuck events:", TOTAL_STUCK_N, "| stuck usd:", TOTAL_STUCK_USD)
print("status:", dict(Counter(s["status_final"] for s in shipments)))
print("node agg:", {k: (v["n"], v["tmo_rate"], v["stuck_n"]) for k, v in EV_NODE.items()})
print("route agg:", {k: (v["n"], v["tmo_rate"], v["stuck_n"]) for k, v in EV_ROUTE.items()})
print("country agg:", {k: (v["n"], v["tmo_rate"]) for k, v in sorted(EV_COUNTRY.items())})
print("cat agg:", {k: (v["n"], v["tmo_rate"]) for k, v in EV_CAT.items()})
print("attr agg:", {k: (v["n"], v["tmo_n"]) for k, v in EV_ATTR.items()})

# ============================================================
# 七、附件01 跨境物流节点监控任务总账
# ============================================================
ATTR_ADVICE = {
    "PICK_DELAY": "核查承运揽收预约与仓内集货排班，超时票优先改约提货时段",
    "DOC": "补齐单证后重新申报，建立单证齐备性前置校验，减少补料改单",
    "CUS_HOLD": "跟进海关查验进度，备齐查验说明材料，评估是否转保税查验通道",
    "LINE": "与承运确认船期/航班改配，评估快船替代或分批出运",
    "HUB": "协调中转枢纽疏通，评估改配直达线路，压降枢纽滞留时长",
    "WX": "极端天气期间启用备用港口/航线预案，提前推送客户时效预警",
    "HOL": "目的国假期前完成出货或顺延计划，清关高峰期预排单证",
    "LM": "与末端派送网点确认人力与爆仓预警，超时票优先派送",
    "ADDR": "核实收件地址与联系方式，退回件重新派送并更新客户档案",
}

# 运单最新轨迹（附件04用；原始事实：末节点+时间，不含超时判定）
for sh in shipments:
    evs = sh["events"]
    if not evs:
        sh["latest_node"] = "—"
        sh["latest_time"] = None
        sh["latest_desc"] = "订单已创建，待揽收"
    else:
        last = evs[-1]
        sh["latest_node"] = last["node_name"]
        sh["latest_time"] = last["depart"] if last["completed"] else last["arrive"]
        if last["completed"] and last["node_seq"] == 5:
            sh["latest_desc"] = "派送签收，链路完成"
        else:
            sh["latest_desc"] = f"在途，当前节点：{last['node_name']}"

wb = openpyxl.Workbook()
ws = wb.active
ws.title = "专线清单"
route_rows = []
for r in ROUTES:
    countries, seen = [], set()
    for c, _city in r["dest"]:
        if c not in seen:
            seen.add(c)
            countries.append(c)
    route_rows.append([r["code"], r["name"], r["mode"], r["origin"],
                       "、".join(countries), len(r["dest"])])
write_table(ws, 1, ["专线编码", "专线名称", "运输方式", "起运仓", "覆盖目的国", "目的国城市数"],
            route_rows, fmts={6: INT_FMT}, widths=[10, 12, 10, 22, 60, 12],
            title=f"{ENTITY} · 附件01 跨境专线清单（{len(ROUTES)}条）",
            notes=["口径：本期监控覆盖全部6条跨境专线；SLA小时按节点分列见附件02节点SLA矩阵。"])
ws2 = wb.create_sheet("节点定义")
node_rows = []
for n in NODES:
    node_rows.append([n[0], n[1], n[2], n[3],
                      "到达=上一节点离开扫描；离开=本节点作业完成扫描；在途节点离开为空，按监控基准时刻截断"])
write_table(ws2, 1, ["节点序号", "节点编码", "节点名称", "节点定义", "计时口径"], node_rows,
            fmts={1: INT_FMT}, widths=[10, 12, 16, 56, 60],
            title=f"{ENTITY} · 附件01 跨境物流链路节点定义（五段全链路）",
            notes=["口径：链路固定为揽收→出口清关→干线→目的国清关→派送五段；每票运单按序经过，不得跳序。"])
ws3 = wb.create_sheet("监控任务")
task_rows = [
    ["监控基准时刻", "2026-12-03 12:00（含），在途节点停留小时以此时刻截断", "运单规模",
     f"{N_SHIP}票跨境运单，{len(ROUTES)}条专线，{len(ALL_COUNTRIES)}个目的国，{len(CATS)}个商品类目"],
    ["订单窗口", "2026-10-01至2026-12-02（含首尾），全部订单时间落在窗口内", "节点链路",
     "揽收→出口清关→干线→目的国清关→派送 五段全链路节点监控"],
    ["运单状态口径", "已送达/在途正常/超时滞留/待揽收 四态，由节点事件与超时判定推导", "判定阈值",
     "节点/专线/目的国/类目超时率分级与滞留风险阈值见附件02判定规范"],
    ["数据期间", "全部节点事件发生在2026-10-01至监控基准时刻之间", "复核节点",
     "物流监控组自查→履约运营复核→供应链计划终审"],
    ["责任部门", "跨境物流监控组牵头，履约运营复核，供应链计划终审", "归集要求",
     "事件→节点→专线→目的国→类目→归因六级闭合，差异必须为0"],
]
write_table(ws3, 1, ["项目", "内容", "项目", "内容"], task_rows,
            fmts={2: DATE_FMT, 4: DATE_FMT}, widths=[14, 52, 14, 56],
            title=f"{ENTITY} · 附件01 跨境物流节点监控任务总账",
            notes=["口径：本附件只提供监控范围与任务安排；节点SLA与判定阈值见附件02，节点事件台账见附件03，运单清单见附件04，归因与滞留判定规范见附件05。"])
wb.save(os.path.join(ATT, "附件01_跨境物流节点监控任务总账.xlsx"))
print("att01 done")

# ============================================================
# 八、附件02 节点SLA与时效阈值判定规范
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "节点SLA矩阵"
sla_rows = []
for r in ROUTES:
    sla_rows.append([r["code"], r["name"], r["mode"]] + list(r["sla"]) + [sum(r["sla"])])
write_table(ws, 1, ["专线编码", "专线名称", "运输方式", "揽收SLA小时", "出口清关SLA小时",
                    "干线SLA小时", "目的国清关SLA小时", "派送SLA小时", "全程SLA合计小时"],
            sla_rows, fmts={4: INT_FMT, 5: INT_FMT, 6: INT_FMT, 7: INT_FMT, 8: INT_FMT, 9: INT_FMT},
            widths=[10, 12, 10, 13, 15, 12, 17, 12, 17], bold_last=True,
            title=f"{ENTITY} · 附件02 专线×节点SLA矩阵（小时）",
            notes=["口径：SLA为该节点允许的最大停留小时；全程SLA合计=五节点SLA之和；空运专线时效显著短于海运专线。"])
ws2 = wb.create_sheet("停留与超时口径")
calc_rows = [
    ["停留小时（已完成节点）", "（实际离开-实际到达）×24小时，ROUND_HALF_UP保留2位；实际离开为空时不适用"],
    ["停留小时（在途节点）", "（监控基准时刻2026-12-03 12:00-实际到达）×24小时，ROUND_HALF_UP保留2位"],
    ["超时判定", "停留小时>该节点SLA小时判超时；停留小时=SLA小时恰压线判正常（严格大于才升档）"],
    ["超时超额小时", "超时事件=停留小时-该节点SLA小时；非超时事件记0.00"],
    ["节点状态", "滞留-（未完成节点事件）/已完成-（已完成节点事件）+超时/正常 四态组合"],
    ["运单状态推导", "无节点事件=待揽收；全部事件完成=已送达；在途且当前节点超时=超时滞留；在途且当前节点未超时=在途正常"],
    ["超时率", "超时事件数÷该维度事件数，保留6位小数；分母为0按0处理"],
    ["滞留事件", "节点状态前缀为滞留-的事件，即未完成节点事件；每票在途运单恰有1条滞留事件"],
    ["滞留货值USD", "滞留事件对应运单申报货值USD合计；同一运单多滞留事件按事件逐条计（本期每票至多1条）"],
]
write_table(ws2, 1, ["指标", "计算口径"], calc_rows, widths=[22, 110],
            title=f"{ENTITY} · 附件02 停留时长、超时判定与状态口径")
ws3 = wb.create_sheet("判定阈值")
th_rows = [
    ["节点", "超时率", ">20%", ">10%", "超时率>20%判高风险节点；>10%且≤20%判关注节点；≤10%判正常（恰压线低档）"],
    ["专线", "超时率", ">15%", ">10%", "超时率>15%判高风险专线；>10%且≤15%判关注专线；≤10%判正常"],
    ["目的国", "超时率", ">15%", ">6%", "超时率>15%判高风险目的国；>6%且≤15%判关注目的国；≤6%判正常"],
    ["类目", "超时率", "—", ">12%", "超时率>12%判关注类目；≤12%判正常"],
    ["运单", "超时滞留率", ">15%", "—", "超时滞留运单数÷运单总数>15%判滞留风险偏高；≤15%判正常"],
]
write_table(ws3, 1, ["判定维度", "判定指标", "高风险阈值", "关注阈值", "判定口径"], th_rows,
            widths=[10, 12, 12, 12, 80],
            title=f"{ENTITY} · 附件02 各维度时效判定阈值",
            notes=["口径：超时率=超时事件数÷该维度事件数；超时滞留率=超时滞留运单数÷运单总数；所有阈值严格大于才升档，恰压线按低档。"])
ws4 = wb.create_sheet("精度与边界")
edge_rows = [
    ["金额精度", "申报货值USD保留2位小数，Decimal+ROUND_HALF_UP"],
    ["小时精度", "停留小时、超时超额小时保留2位小数"],
    ["比例精度", "超时率、滞留占比保留6位小数"],
    ["恰压线", "停留=SLA、超时率=阈值、滞留率=阈值均按低档判定（严格大于才升档）"],
    ["除零守卫", "分母为0时比率按0处理（MAX(分母,1)）"],
    ["日期口径", "实际到达/离开为承运商扫描时间；在途节点离开为空，按基准时刻2026-12-03 12:00截断"],
    ["归因口径", "超时事件按异常说明关键词归入9类异常归因；时效内事件归因=NORM（正常），不计入异常归因结构"],
]
write_table(ws4, 1, ["项目", "口径"], edge_rows, widths=[14, 110],
            title=f"{ENTITY} · 附件02 精度、边界与归因口径")
wb.save(os.path.join(ATT, "附件02_节点SLA与时效阈值判定规范.xlsx"))
print("att02 done")

# ============================================================
# 九、附件03 跨境运单节点事件台账（270行输入事实）
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "节点事件台账"
ev_rows = []
for e in events:
    ev_rows.append([e["eid"], e["sid"], e["route"], e["route_name"], e["node_seq"],
                    e["node_code"], e["node_name"], e["country"], e["cat"], e["cat_name"],
                    e["cartons"], e["usd"], e["arrive"], e["depart"] if e["depart"] else "",
                    int(e["sla"]), e["note"]])
write_table(ws, 1,
            ["事件号", "运单号", "专线编码", "专线名称", "节点序号", "节点编码", "节点名称",
             "目的国", "类目编码", "类目名称", "件数", "申报货值USD", "实际到达", "实际离开",
             "节点SLA小时", "承运商轨迹说明"],
            ev_rows,
            fmts={5: INT_FMT, 11: INT_FMT, 12: USD_FMT, 13: DATE_FMT, 14: DATE_FMT, 15: INT_FMT},
            widths=[10, 11, 10, 12, 9, 11, 15, 10, 10, 12, 8, 14, 18, 18, 12, 44],
            title=f"{ENTITY} · 附件03 跨境运单节点事件台账（{N_EVENTS}条）",
            notes=["口径：实际离开为空表示该节点为在途节点（截至监控基准时刻未完成）；节点SLA小时取自附件02矩阵；承运商轨迹说明为承运系统回传原文，停留/超时/归因等指标须按附件02、05口径自行计算，本表不直接给出。"])
ws2 = wb.create_sheet("字段口径")
fd_rows = [
    ["事件号", "节点事件全局唯一编号EV-0001起，按运单+节点序号排序"],
    ["运单号", "跨境运单唯一编号SHP-0001起，全局连续"],
    ["节点序号/编码", "1揽收PICK、2出口清关EXP_CUS、3干线MAIN、4目的国清关IMP_CUS、5派送DLV"],
    ["实际到达", "承运商扫描确认进入该节点作业的时间"],
    ["实际离开", "承运商扫描确认完成该节点作业的时间；在途节点为空"],
    ["节点SLA小时", "该专线该节点允许最大停留小时，取自附件02"],
    ["申报货值USD", "该运单海关申报货值（美元），同一运单各节点事件重复登记"],
    ["承运商轨迹说明", "承运系统回传的轨迹备注原文；正常事件可为空"],
]
write_table(ws2, 1, ["字段", "口径说明"], fd_rows, widths=[16, 110],
            title=f"{ENTITY} · 附件03 节点事件台账字段口径")
wb.save(os.path.join(ATT, "附件03_跨境运单节点事件台账.xlsx"))
print("att03 done")

# ============================================================
# 十、附件04 跨境运单清单与在途快照
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "运单清单"
ship_rows = []
for s in shipments:
    ship_rows.append([s["sid"], s["route"], s["route_name"], s["country"], s["city"],
                      s["cat"], s["cat_name"], s["cartons"], s["weight"], s["usd"],
                      s["channel"], s["order_dt"], s["latest_node"],
                      s["latest_time"] if s["latest_time"] else "", s["latest_desc"]])
write_table(ws, 1,
            ["运单号", "专线编码", "专线名称", "目的国", "城市", "类目编码", "类目名称",
             "件数", "毛重KG", "申报货值USD", "销售渠道", "订单时间",
             "最新轨迹节点", "最新轨迹时间", "轨迹说明"],
            ship_rows,
            fmts={8: INT_FMT, 9: NUM2_FMT, 10: USD_FMT, 12: DATE_FMT, 14: DATE_FMT},
            widths=[11, 10, 12, 10, 10, 10, 12, 8, 10, 14, 12, 18, 14, 18, 30],
            title=f"{ENTITY} · 附件04 跨境运单清单（{N_SHIP}票）",
            notes=["口径：最新轨迹节点/时间取自附件03末节点事件（已完成节点取离开时间，在途节点取到达时间）；运单状态须按附件02推导规则自行判定，本表不直接给出状态结论。"])
ws2 = wb.create_sheet("在途快照")
transit_rows = []
for s in shipments:
    if s["status"] in (STATUS_TRANSIT_OK, STATUS_TRANSIT_TMO):
        cur = [e for e in s["events"] if not e["completed"]][0]
        sla_h = ROUTE_BY_CODE[s["route"]]["sla"][cur["node_seq"] - 1]
        transit_rows.append([s["sid"], s["route"], s["route_name"], s["country"],
                             cur["node_code"], cur["node_name"], cur["arrive"],
                             int(sla_h), s["order_dt"], s["usd"]])
write_table(ws2, 1,
            ["运单号", "专线编码", "专线名称", "目的国", "当前节点编码", "当前节点名称",
             "节点到达时间", "节点SLA小时", "订单时间", "申报货值USD"],
            transit_rows,
            fmts={8: INT_FMT, 7: DATE_FMT, 9: DATE_FMT, 10: USD_FMT},
            widths=[11, 10, 12, 10, 12, 15, 18, 12, 18, 14],
            title=f"{ENTITY} · 附件04 在途运单快照（{len(transit_rows)}票，截至{SNAP.strftime('%Y-%m-%d %H:%M')}）",
            notes=["口径：本表为在途运单当前节点快照；滞留小时=（基准时刻-节点到达时间）×24，是否超时按停留>SLA判定。"])
ws3 = wb.create_sheet("字段口径")
fd4_rows = [
    ["运单号", "跨境运单唯一编号，与附件03事件台账一致"],
    ["最新轨迹节点/时间", "末节点事件的节点名称与离开/到达时间；待揽收运单为—"],
    ["轨迹说明", "承运/系统侧轨迹备注，不含超时判定结论"],
    ["在途快照", "仅含已有节点事件且未完成全链路的运单；待揽收与已送达运单不在此表"],
    ["订单时间", "平台订单创建时间，全部落在2026-10-01~2026-12-02窗口内"],
]
write_table(ws3, 1, ["字段", "口径说明"], fd4_rows, widths=[18, 110],
            title=f"{ENTITY} · 附件04 运单清单字段口径")
wb.save(os.path.join(ATT, "附件04_跨境运单清单与在途快照.xlsx"))
print("att04 done")

# ============================================================
# 十一、附件05 异常归因与滞留判定规范
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "异常归因分类"
attr_rows = []
for a in ATTRS:
    attr_rows.append([a[0], a[1], "、".join(sorted(a[2])), a[4], "、".join(a[3])])
write_table(ws, 1, ["归因编码", "归因名称", "允许节点", "严重度", "触发关键词"], attr_rows,
            widths=[12, 18, 26, 8, 40],
            title=f"{ENTITY} · 附件05 跨境物流异常归因分类（9类）",
            notes=["口径：超时事件按承运商轨迹说明关键词归入归因；一条说明命中多类时按下表优先级取第一命中；未超时事件归因=NORM（正常）。"])
ws2 = wb.create_sheet("归因判定规则")
rule_rows = [
    [1, "CUS_HOLD", "查验", "海关查验扣留类，优先级最高"],
    [2, "DOC", "补料、改单、单证、发票、原产地", "单证类异常"],
    [3, "LINE", "船期、航班、船班、改配", "干线承运延误类"],
    [4, "HUB", "中转、枢纽、滞留", "中转枢纽积压类"],
    [5, "WX", "极端天气、台风、暴雪", "不可抗力类"],
    [6, "HOL", "假日、假期、清关高峰", "目的国假日/清关高峰类"],
    [7, "ADDR", "地址、联系方式、退回", "收件信息异常类"],
    [8, "LM", "派送、网点、人力", "末端派送积压类"],
    [9, "PICK_DELAY", "揽收、集货、提货", "揽收延误类"],
    ["—", "NORM", "—", "时效内事件归因=正常，不计入异常归因结构分析"],
]
write_table(ws2, 1, ["优先级", "归因编码", "触发关键词（说明中含任一即命中）", "判定说明"], rule_rows,
            fmts={1: INT_FMT}, widths=[8, 14, 44, 40],
            title=f"{ENTITY} · 附件05 归因判定规则（按优先级首个命中）")
ws3 = wb.create_sheet("滞留统计口径")
stk_rows = [
    ["滞留事件数", "节点状态前缀为滞留-的事件数；每票在途运单恰有1条滞留事件"],
    ["滞留货值USD", "滞留事件对应运单申报货值USD合计"],
    ["运单超时滞留率", "超时滞留运单数（在途且当前节点超时）÷运单总数，保留6位小数"],
    ["滞留风险判定", "运单超时滞留率>15%判滞留风险偏高；≤15%判正常（恰压线低档）"],
    ["异常归因占比", "各归因超时事件数÷全部超时事件数，保留6位小数；NORM不参与"],
    ["处置路由", "揽收类→仓配揽收组；单证/查验类→清关组；干线/枢纽/天气类→承运与干线组；假日类→目的国运营；派送/地址类→末端派送组"],
]
write_table(ws3, 1, ["项目", "口径"], stk_rows, widths=[18, 110],
            title=f"{ENTITY} · 附件05 滞留统计与处置路由口径")
wb.save(os.path.join(ATT, "附件05_异常归因与滞留判定规范.xlsx"))
print("att05 done")

# ============================================================
# 十二、交付物：跨境物流全链路节点监控底稿（真实公式+缓存）
# ============================================================
FORMULA_CACHE.clear()
wb = openpyxl.Workbook()
ws_sum = wb.active
ws_sum.title = "监控结论总览"
ws_shi = wb.create_sheet("运单监控台账")
ws_det = wb.create_sheet("节点事件明细")
ws_nod = wb.create_sheet("节点超时判定")
ws_rte = wb.create_sheet("专线时效监控")
ws_cty = wb.create_sheet("目的国时效监控")
ws_cat = wb.create_sheet("类目时效监控")
ws_att = wb.create_sheet("异常归因与滞留统计")
ws_cls = wb.create_sheet("归集闭合校验")
ws_rep = wb.create_sheet("监控报告与建议")

SUM = "'监控结论总览'"
SHI = "'运单监控台账'"
DET = "'节点事件明细'"
NOD = "'节点超时判定'"
RTE = "'专线时效监控'"
CTY = "'目的国时效监控'"
CAT = "'类目时效监控'"
ATT_S = "'异常归因与滞留统计'"
CLS_S = "'归集闭合校验'"

DET_FIRST, DET_LAST = 4, 4 + N_EVENTS - 1          # 4..273
SHI_FIRST, SHI_LAST = 4, 4 + N_SHIP - 1            # 4..75
NOD_FIRST, NOD_LAST = 4, 4 + len(NODES) - 1        # 4..8
RTE_FIRST, RTE_LAST = 4, 4 + len(ROUTES) - 1       # 4..9
CTY_FIRST, CTY_LAST = 4, 4 + len(ALL_COUNTRIES) - 1  # 4..16
CAT_FIRST, CAT_LAST = 4, 4 + len(CATS) - 1         # 4..10
ATT_FIRST, ATT_LAST = 4, 4 + len(ATTR_CODES)       # 4..13（9类+NORM）
CLS_FIRST, CLS_LAST = 4, 4 + 5                     # 4..9 六指标

R_DET = lambda col: f"{DET}!${col}${DET_FIRST}:${col}${DET_LAST}"
R_SHIP = lambda col: f"{SHI}!${col}${SHI_FIRST}:${col}${SHI_LAST}"
SNAP_CELL = f"{SUM}!$B$4"

# ---- Sheet3 节点事件明细（270行，停留/超时/状态/超额真实公式）----
det_head = ["事件号", "运单号", "专线编码", "专线名称", "节点序号", "节点编码", "节点名称",
            "目的国", "类目编码", "类目名称", "件数", "申报货值USD", "实际到达", "实际离开",
            "节点SLA小时", "停留小时", "是否超时", "节点状态", "超时超额小时", "异常归因编码", "异常说明"]
for ccol, h in enumerate(det_head, 1):
    put(ws_det, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_det.cell(row=1, column=1,
            value=f"{ENTITY} · 跨境运单节点事件明细（{N_EVENTS}条，监控基准{SNAP.strftime('%Y-%m-%d %H:%M')}）").font = TITLE_FONT
ws_det.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(det_head))
DET_FMTS = {5: INT_FMT, 11: INT_FMT, 12: USD_FMT, 13: DATE_FMT, 14: DATE_FMT,
            15: INT_FMT, 16: HRS_FMT, 19: HRS_FMT}
for e in events:
    ri = DET_FIRST + (int(e["eid"].split("-")[1]) - 1)
    dwell_h, excess = e["dwell"], e["excess"]
    is_tmo = "是" if e["timeout"] else "否"
    vals = [
        e["eid"], e["sid"], e["route"], e["route_name"], e["node_seq"], e["node_code"],
        e["node_name"], e["country"], e["cat"], e["cat_name"], e["cartons"], e["usd"],
        e["arrive"], e["depart"], int(e["sla"]),
        (f'=ROUND((IF(N{ri}="",{SNAP_CELL},N{ri})-M{ri})*24,2)', float(dwell_h)),
        (f'=IF(P{ri}>O{ri},"是","否")', is_tmo),
        (f'=IF(N{ri}="","滞留-","已完成-")&IF(Q{ri}="是","超时","正常")', e["status4"]),
        (f'=IF(Q{ri}="是",ROUND(P{ri}-O{ri},2),0)', float(excess)),
        e["attr"], e["note"],
    ]
    for ccol, v in enumerate(vals, 1):
        put(ws_det, ri, ccol, v, fmt=DET_FMTS.get(ccol))
autowidth(ws_det, [10, 11, 10, 12, 9, 11, 15, 10, 10, 12, 8, 14, 18, 18, 10, 10, 8, 16, 12, 14, 42])
wrap_all(ws_det)
print("detail sheet done")

# ---- Sheet2 运单监控台账（72行，状态/计数真实公式）----
shi_head = ["运单号", "专线编码", "专线名称", "目的国", "城市", "类目编码", "类目名称",
            "件数", "毛重KG", "申报货值USD", "销售渠道", "订单时间", "当前节点", "节点序号",
            "当前节点到达时间", "节点事件总数", "已完成节点数", "超时事件数", "运单状态",
            "主要异常归因", "边界判例"]
for ccol, h in enumerate(shi_head, 1):
    put(ws_shi, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_shi.cell(row=1, column=1,
            value=f"{ENTITY} · 跨境运单监控台账（{N_SHIP}票，基准{SNAP.strftime('%Y-%m-%d %H:%M')}）").font = TITLE_FONT
ws_shi.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(shi_head))
SHIP_FMTS = {8: INT_FMT, 9: NUM2_FMT, 10: USD_FMT, 12: DATE_FMT, 15: DATE_FMT,
             16: INT_FMT, 17: INT_FMT, 18: INT_FMT}
for s in shipments:
    ri = SHI_FIRST + int(s["sid"].split("-")[1]) - 1
    cur = s.get("cur_node")
    cur_name = s.get("cur_node_name") or "—"
    cur_seq = NODE_BY_SEQ[cur][0] if cur else ""
    cur_arrive = ""
    if cur:
        ce = [e for e in s["events"] if not e["completed"]][0]
        cur_arrive = ce["arrive"]
    main_attr = s.get("main_attr", NORM_ATTR)
    vals = [
        s["sid"], s["route"], s["route_name"], s["country"], s["city"], s["cat"],
        s["cat_name"], s["cartons"], s["weight"], s["usd"], s["channel"], s["order_dt"],
        cur_name, cur_seq, cur_arrive,
        (f"=COUNTIFS({R_DET('B')},$A{ri})", s["n_events"]),
        (f'=COUNTIFS({R_DET("B")},$A{ri},{R_DET("N")},"<>")', s["n_done"]),
        (f'=COUNTIFS({R_DET("B")},$A{ri},{R_DET("Q")},"是")', s["n_timeout"]),
        (f'=IF(P{ri}=0,"待揽收",IF(Q{ri}=P{ri},"已送达",'
         f'IF(COUNTIFS({R_DET("B")},$A{ri},{R_DET("N")},"",{R_DET("Q")},"是")>0,"超时滞留","在途正常")))',
         s["status_final"]),
        main_attr if main_attr != NORM_ATTR else "—",
        s.get("tag") or "",
    ]
    for ccol, v in enumerate(vals, 1):
        put(ws_shi, ri, ccol, v, fmt=SHIP_FMTS.get(ccol))
autowidth(ws_shi, [11, 10, 12, 10, 10, 10, 12, 8, 10, 14, 12, 18, 14, 9, 18, 11, 11, 10, 11, 14, 22])
wrap_all(ws_shi)
print("shipment sheet done")

# ---- Sheet4 节点超时判定（5节点+合计）----
def node_verdict(rate):
    r = D(rate)
    if r > TH_NODE_HIGH:
        return "高风险节点"
    if r > TH_NODE_MID:
        return "关注节点"
    return "正常"


def route_verdict(rate):
    r = D(rate)
    if r > TH_ROUTE_HIGH:
        return "高风险专线"
    if r > TH_ROUTE_MID:
        return "关注专线"
    return "正常"


def country_verdict(rate):
    r = D(rate)
    if r > TH_COUNTRY_HIGH:
        return "高风险目的国"
    if r > TH_COUNTRY_MID:
        return "关注目的国"
    return "正常"


def cat_verdict(rate):
    return "关注类目" if D(rate) > TH_CAT_MID else "正常"


nod_head = ["节点编码", "节点名称", "事件数", "停留小时合计", "平均停留小时", "超时事件数",
            "超时率", "超时超额小时合计", "滞留事件数", "滞留货值USD", "风险判定"]
for ccol, h in enumerate(nod_head, 1):
    put(ws_nod, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_nod.cell(row=1, column=1,
            value=f"{ENTITY} · 节点维度超时判定（{len(NODES)}节点，阈值>20%高风险/>10%关注）").font = TITLE_FONT
ws_nod.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(nod_head))
NOD_FMTS = {3: INT_FMT, 4: HRS_FMT, 5: HRS_FMT, 6: INT_FMT, 7: PCT6_FMT, 8: HRS_FMT,
            9: INT_FMT, 10: USD_FMT}
for code in NODE_ORDER:
    ri = NOD_FIRST + NODE_ORDER.index(code)
    a = EV_NODE[code]
    ncode, nname = NODE_BY_CODE[code][1], NODE_BY_CODE[code][2]
    verdict = node_verdict(a["tmo_rate"])
    vals = [
        ncode, nname,
        (f"=COUNTIFS({R_DET('F')},$A{ri})", a["n"]),
        (f"=SUMIFS({R_DET('P')},{R_DET('F')},$A{ri})", float(a["dwell"])),
        (f"=ROUND(D{ri}/MAX(C{ri},1),2)", float(a["avg_dwell"])),
        (f'=COUNTIFS({R_DET("F")},$A{ri},{R_DET("Q")},"是")', a["tmo_n"]),
        (f"=ROUND(F{ri}/MAX(C{ri},1),6)", a["tmo_rate"]),
        (f"=SUMIFS({R_DET('S')},{R_DET('F')},$A{ri})", float(a["excess"])),
        (f'=COUNTIFS({R_DET("F")},$A{ri},{R_DET("R")},"滞留-*")', a["stuck_n"]),
        (f'=SUMIFS({R_DET("L")},{R_DET("F")},$A{ri},{R_DET("R")},"滞留-*")', float(a["stuck_usd"])),
        (f'=IF(G{ri}>0.2,"高风险节点",IF(G{ri}>0.1,"关注节点","正常"))', verdict),
    ]
    for ccol, v in enumerate(vals, 1):
        put(ws_nod, ri, ccol, v, fmt=NOD_FMTS.get(ccol))
# 合计行
tr = NOD_LAST + 1
_n_tot = dict(n=N_EVENTS, dwell=TOTAL_DWELL, tmo_n=TOTAL_TMO_N, excess=TOTAL_EXCESS,
              stuck_n=TOTAL_STUCK_N, stuck_usd=TOTAL_STUCK_USD,
              tmo_rate=EV_TMO_RATE, avg_dwell=q2(TOTAL_DWELL / N_EVENTS))
vals = [
    "合计", "",
    (f"=SUM(C{NOD_FIRST}:C{NOD_LAST})", N_EVENTS),
    (f"=SUM(D{NOD_FIRST}:D{NOD_LAST})", float(TOTAL_DWELL)),
    (f"=ROUND(D{tr}/MAX(C{tr},1),2)", float(_n_tot["avg_dwell"])),
    (f"=SUM(F{NOD_FIRST}:F{NOD_LAST})", TOTAL_TMO_N),
    (f"=ROUND(F{tr}/MAX(C{tr},1),6)", EV_TMO_RATE),
    (f"=SUM(H{NOD_FIRST}:H{NOD_LAST})", float(TOTAL_EXCESS)),
    (f"=SUM(I{NOD_FIRST}:I{NOD_LAST})", TOTAL_STUCK_N),
    (f"=SUM(J{NOD_FIRST}:J{NOD_LAST})", float(TOTAL_STUCK_USD)),
    "—",
]
for ccol, v in enumerate(vals, 1):
    put(ws_nod, tr, ccol, v, fmt=NOD_FMTS.get(ccol), bold=True)
autowidth(ws_nod, [11, 16, 9, 13, 12, 11, 10, 15, 11, 14, 11])
wrap_all(ws_nod)
print("node sheet done")

# ---- Sheet5 专线时效监控（6专线+合计，含运单状态分布）----
rte_head = ["专线编码", "专线名称", "运输方式", "事件数", "停留小时合计", "平均停留小时",
            "超时事件数", "超时率", "超时超额小时合计", "滞留事件数", "滞留货值USD", "风险判定",
            "运单数", "已送达", "在途正常", "超时滞留", "待揽收", "运单申报货值USD"]
for ccol, h in enumerate(rte_head, 1):
    put(ws_rte, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_rte.cell(row=1, column=1,
            value=f"{ENTITY} · 专线维度时效监控（{len(ROUTES)}专线，阈值>15%高风险/>10%关注）").font = TITLE_FONT
ws_rte.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(rte_head))
RTE_FMTS = {4: INT_FMT, 5: HRS_FMT, 6: HRS_FMT, 7: INT_FMT, 8: PCT6_FMT, 9: HRS_FMT,
            10: INT_FMT, 11: USD_FMT, 13: INT_FMT, 14: INT_FMT, 15: INT_FMT, 16: INT_FMT,
            17: INT_FMT, 18: USD_FMT}
for rc in ROUTE_CODES:
    ri = RTE_FIRST + ROUTE_CODES.index(rc)
    a, sa = EV_ROUTE[rc], SH_ROUTE[rc]
    r = ROUTE_BY_CODE[rc]
    verdict = route_verdict(a["tmo_rate"])
    vals = [
        rc, r["name"], r["mode"],
        (f"=COUNTIFS({R_DET('C')},$A{ri})", a["n"]),
        (f"=SUMIFS({R_DET('P')},{R_DET('C')},$A{ri})", float(a["dwell"])),
        (f"=ROUND(E{ri}/MAX(D{ri},1),2)", float(a["avg_dwell"])),
        (f'=COUNTIFS({R_DET("C")},$A{ri},{R_DET("Q")},"是")', a["tmo_n"]),
        (f"=ROUND(G{ri}/MAX(D{ri},1),6)", a["tmo_rate"]),
        (f"=SUMIFS({R_DET('S')},{R_DET('C')},$A{ri})", float(a["excess"])),
        (f'=COUNTIFS({R_DET("C")},$A{ri},{R_DET("R")},"滞留-*")', a["stuck_n"]),
        (f'=SUMIFS({R_DET("L")},{R_DET("C")},$A{ri},{R_DET("R")},"滞留-*")', float(a["stuck_usd"])),
        (f'=IF(H{ri}>0.15,"高风险专线",IF(H{ri}>0.1,"关注专线","正常"))', verdict),
        (f"=COUNTIF({R_SHIP('B')},$A{ri})", sa["n"]),
        (f'=COUNTIFS({R_SHIP("B")},$A{ri},{R_SHIP("S")},"已送达")', sa["delivered"]),
        (f'=COUNTIFS({R_SHIP("B")},$A{ri},{R_SHIP("S")},"在途正常")', sa["transit_ok"]),
        (f'=COUNTIFS({R_SHIP("B")},$A{ri},{R_SHIP("S")},"超时滞留")', sa["transit_tmo"]),
        (f'=COUNTIFS({R_SHIP("B")},$A{ri},{R_SHIP("S")},"待揽收")', sa["not_picked"]),
        (f"=SUMIFS({R_SHIP('J')},{R_SHIP('B')},$A{ri})", float(sa["usd"])),
    ]
    for ccol, v in enumerate(vals, 1):
        put(ws_rte, ri, ccol, v, fmt=RTE_FMTS.get(ccol))
tr = RTE_LAST + 1
_rte_tot = dict(n=N_EVENTS, dwell=TOTAL_DWELL, tmo_n=TOTAL_TMO_N, excess=TOTAL_EXCESS,
                stuck_n=TOTAL_STUCK_N, stuck_usd=TOTAL_STUCK_USD, tmo_rate=EV_TMO_RATE,
                avg_dwell=q2(TOTAL_DWELL / N_EVENTS))
vals = [
    "合计", "", "",
    (f"=SUM(D{RTE_FIRST}:D{RTE_LAST})", N_EVENTS),
    (f"=SUM(E{RTE_FIRST}:E{RTE_LAST})", float(TOTAL_DWELL)),
    (f"=ROUND(E{tr}/MAX(D{tr},1),2)", float(_rte_tot["avg_dwell"])),
    (f"=SUM(G{RTE_FIRST}:G{RTE_LAST})", TOTAL_TMO_N),
    (f"=ROUND(G{tr}/MAX(D{tr},1),6)", EV_TMO_RATE),
    (f"=SUM(I{RTE_FIRST}:I{RTE_LAST})", float(TOTAL_EXCESS)),
    (f"=SUM(J{RTE_FIRST}:J{RTE_LAST})", TOTAL_STUCK_N),
    (f"=SUM(K{RTE_FIRST}:K{RTE_LAST})", float(TOTAL_STUCK_USD)),
    "—",
    (f"=SUM(M{RTE_FIRST}:M{RTE_LAST})", N_SHIP),
    (f"=SUM(N{RTE_FIRST}:N{RTE_LAST})", sum(1 for s in shipments if s["status_final"] == STATUS_DELIVERED)),
    (f"=SUM(O{RTE_FIRST}:O{RTE_LAST})", sum(1 for s in shipments if s["status_final"] == STATUS_TRANSIT_OK)),
    (f"=SUM(P{RTE_FIRST}:P{RTE_LAST})", sum(1 for s in shipments if s["status_final"] == STATUS_TRANSIT_TMO)),
    (f"=SUM(Q{RTE_FIRST}:Q{RTE_LAST})", sum(1 for s in shipments if s["status_final"] == STATUS_NOT_PICKED)),
    (f"=SUM(R{RTE_FIRST}:R{RTE_LAST})", float(TOTAL_USD_SHIP)),
]
for ccol, v in enumerate(vals, 1):
    put(ws_rte, tr, ccol, v, fmt=RTE_FMTS.get(ccol), bold=True)
autowidth(ws_rte, [10, 12, 10, 9, 13, 12, 11, 10, 15, 11, 14, 11, 9, 9, 10, 10, 9, 16])
wrap_all(ws_rte)
print("route sheet done")

# ---- Sheet6 目的国时效监控（13目的国+合计）----
cty_head = ["目的国", "事件数", "停留小时合计", "平均停留小时", "超时事件数", "超时率",
            "超时超额小时合计", "滞留事件数", "滞留货值USD", "风险判定"]
for ccol, h in enumerate(cty_head, 1):
    put(ws_cty, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_cty.cell(row=1, column=1,
            value=f"{ENTITY} · 目的国维度时效监控（{len(ALL_COUNTRIES)}目的国，阈值>15%高风险/>6%关注）").font = TITLE_FONT
ws_cty.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(cty_head))
CTY_FMTS = {2: INT_FMT, 3: HRS_FMT, 4: HRS_FMT, 5: INT_FMT, 6: PCT6_FMT, 7: HRS_FMT,
            8: INT_FMT, 9: USD_FMT}
for cn in ALL_COUNTRIES:
    ri = CTY_FIRST + ALL_COUNTRIES.index(cn)
    a = EV_COUNTRY[cn]
    verdict = country_verdict(a["tmo_rate"])
    vals = [
        cn,
        (f"=COUNTIFS({R_DET('H')},$A{ri})", a["n"]),
        (f"=SUMIFS({R_DET('P')},{R_DET('H')},$A{ri})", float(a["dwell"])),
        (f"=ROUND(C{ri}/MAX(B{ri},1),2)", float(a["avg_dwell"])),
        (f'=COUNTIFS({R_DET("H")},$A{ri},{R_DET("Q")},"是")', a["tmo_n"]),
        (f"=ROUND(E{ri}/MAX(B{ri},1),6)", a["tmo_rate"]),
        (f"=SUMIFS({R_DET('S')},{R_DET('H')},$A{ri})", float(a["excess"])),
        (f'=COUNTIFS({R_DET("H")},$A{ri},{R_DET("R")},"滞留-*")', a["stuck_n"]),
        (f'=SUMIFS({R_DET("L")},{R_DET("H")},$A{ri},{R_DET("R")},"滞留-*")', float(a["stuck_usd"])),
        (f'=IF(F{ri}>0.15,"高风险目的国",IF(F{ri}>0.06,"关注目的国","正常"))', verdict),
    ]
    for ccol, v in enumerate(vals, 1):
        put(ws_cty, ri, ccol, v, fmt=CTY_FMTS.get(ccol))
tr = CTY_LAST + 1
vals = [
    "合计",
    (f"=SUM(B{CTY_FIRST}:B{CTY_LAST})", N_EVENTS),
    (f"=SUM(C{CTY_FIRST}:C{CTY_LAST})", float(TOTAL_DWELL)),
    (f"=ROUND(C{tr}/MAX(B{tr},1),2)", float(q2(TOTAL_DWELL / N_EVENTS))),
    (f"=SUM(E{CTY_FIRST}:E{CTY_LAST})", TOTAL_TMO_N),
    (f"=ROUND(E{tr}/MAX(B{tr},1),6)", EV_TMO_RATE),
    (f"=SUM(G{CTY_FIRST}:G{CTY_LAST})", float(TOTAL_EXCESS)),
    (f"=SUM(H{CTY_FIRST}:H{CTY_LAST})", TOTAL_STUCK_N),
    (f"=SUM(I{CTY_FIRST}:I{CTY_LAST})", float(TOTAL_STUCK_USD)),
    "—",
]
for ccol, v in enumerate(vals, 1):
    put(ws_cty, tr, ccol, v, fmt=CTY_FMTS.get(ccol), bold=True)
autowidth(ws_cty, [12, 9, 13, 12, 11, 10, 15, 11, 14, 12])
wrap_all(ws_cty)
print("country sheet done")

# ---- Sheet7 类目时效监控（7类目+合计）----
cat_head = ["类目编码", "类目名称", "事件数", "停留小时合计", "平均停留小时", "超时事件数",
            "超时率", "超时超额小时合计", "滞留事件数", "滞留货值USD", "判定"]
for ccol, h in enumerate(cat_head, 1):
    put(ws_cat, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_cat.cell(row=1, column=1,
            value=f"{ENTITY} · 商品类目维度时效监控（{len(CATS)}类目，阈值>12%关注）").font = TITLE_FONT
ws_cat.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(cat_head))
CAT_FMTS = {3: INT_FMT, 4: HRS_FMT, 5: HRS_FMT, 6: INT_FMT, 7: PCT6_FMT, 8: HRS_FMT,
            9: INT_FMT, 10: USD_FMT}
for cc in CAT_CODES:
    ri = CAT_FIRST + CAT_CODES.index(cc)
    a = EV_CAT[cc]
    cname = CAT_BY_CODE[cc][1]
    verdict = cat_verdict(a["tmo_rate"])
    vals = [
        cc, cname,
        (f"=COUNTIFS({R_DET('I')},$A{ri})", a["n"]),
        (f"=SUMIFS({R_DET('P')},{R_DET('I')},$A{ri})", float(a["dwell"])),
        (f"=ROUND(D{ri}/MAX(C{ri},1),2)", float(a["avg_dwell"])),
        (f'=COUNTIFS({R_DET("I")},$A{ri},{R_DET("Q")},"是")', a["tmo_n"]),
        (f"=ROUND(F{ri}/MAX(C{ri},1),6)", a["tmo_rate"]),
        (f"=SUMIFS({R_DET('S')},{R_DET('I')},$A{ri})", float(a["excess"])),
        (f'=COUNTIFS({R_DET("I")},$A{ri},{R_DET("R")},"滞留-*")', a["stuck_n"]),
        (f'=SUMIFS({R_DET("L")},{R_DET("I")},$A{ri},{R_DET("R")},"滞留-*")', float(a["stuck_usd"])),
        (f'=IF(G{ri}>0.12,"关注类目","正常")', verdict),
    ]
    for ccol, v in enumerate(vals, 1):
        put(ws_cat, ri, ccol, v, fmt=CAT_FMTS.get(ccol))
tr = CAT_LAST + 1
vals = [
    "合计", "",
    (f"=SUM(C{CAT_FIRST}:C{CAT_LAST})", N_EVENTS),
    (f"=SUM(D{CAT_FIRST}:D{CAT_LAST})", float(TOTAL_DWELL)),
    (f"=ROUND(D{tr}/MAX(C{tr},1),2)", float(q2(TOTAL_DWELL / N_EVENTS))),
    (f"=SUM(F{CAT_FIRST}:F{CAT_LAST})", TOTAL_TMO_N),
    (f"=ROUND(F{tr}/MAX(C{tr},1),6)", EV_TMO_RATE),
    (f"=SUM(H{CAT_FIRST}:H{CAT_LAST})", float(TOTAL_EXCESS)),
    (f"=SUM(I{CAT_FIRST}:I{CAT_LAST})", TOTAL_STUCK_N),
    (f"=SUM(J{CAT_FIRST}:J{CAT_LAST})", float(TOTAL_STUCK_USD)),
    "—",
]
for ccol, v in enumerate(vals, 1):
    put(ws_cat, tr, ccol, v, fmt=CAT_FMTS.get(ccol), bold=True)
autowidth(ws_cat, [10, 14, 9, 13, 12, 11, 10, 15, 11, 14, 10])
wrap_all(ws_cat)
print("cat sheet done")

# ---- Sheet8 异常归因与滞留统计（9类+NORM）----
att_head = ["归因编码", "归因名称", "适用节点", "严重度", "事件数", "停留小时合计", "平均停留小时",
            "超时事件数", "超时率", "超时超额小时合计", "滞留事件数", "滞留货值USD",
            "超时事件占比", "处置建议"]
for ccol, h in enumerate(att_head, 1):
    put(ws_att, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_att.cell(row=1, column=1,
            value=f"{ENTITY} · 异常归因与滞留统计（9类异常归因+NORM，基于{TOTAL_TMO_N}条超时事件）").font = TITLE_FONT
ws_att.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(att_head))
ATT_FMTS = {5: INT_FMT, 6: HRS_FMT, 7: HRS_FMT, 8: INT_FMT, 9: PCT6_FMT, 10: HRS_FMT,
            11: INT_FMT, 12: USD_FMT, 13: PCT6_FMT}
attr_order = ATTR_CODES + [NORM_ATTR]
for code in attr_order:
    ri = ATT_FIRST + attr_order.index(code)
    if code == NORM_ATTR:
        a = EV_ATTR[code]
        name, nodes_t, sev, advice = "正常（时效内）", "—", "—", "—"
    else:
        a = EV_ATTR[code]
        ai = ATTR_BY_CODE[code]
        name, nodes_t, sev = ai[1], "、".join(sorted(ai[2])), ai[4]
        advice = ATTR_ADVICE.get(code, "—")
    vals = [
        code, name, nodes_t, sev,
        (f"=COUNTIFS({R_DET('T')},$A{ri})", a["n"]),
        (f"=SUMIFS({R_DET('P')},{R_DET('T')},$A{ri})", float(a["dwell"])),
        (f"=ROUND(F{ri}/MAX(E{ri},1),2)", float(a["avg_dwell"])),
        (f'=COUNTIFS({R_DET("T")},$A{ri},{R_DET("Q")},"是")', a["tmo_n"]),
        (f"=ROUND(H{ri}/MAX(E{ri},1),6)", a["tmo_rate"]),
        (f"=SUMIFS({R_DET('S')},{R_DET('T')},$A{ri})", float(a["excess"])),
        (f'=COUNTIFS({R_DET("T")},$A{ri},{R_DET("R")},"滞留-*")', a["stuck_n"]),
        (f'=SUMIFS({R_DET("L")},{R_DET("T")},$A{ri},{R_DET("R")},"滞留-*")', float(a["stuck_usd"])),
        (f"=IF(SUM($H${ATT_FIRST}:$H${ATT_LAST})=0,0,ROUND(H{ri}/SUM($H${ATT_FIRST}:$H${ATT_LAST}),6))",
         pct6_ratio(a["tmo_n"], TOTAL_TMO_N)),
        advice,
    ]
    for ccol, v in enumerate(vals, 1):
        put(ws_att, ri, ccol, v, fmt=ATT_FMTS.get(ccol))
autowidth(ws_att, [11, 18, 24, 8, 9, 13, 12, 11, 10, 15, 11, 14, 12, 52])
wrap_all(ws_att)
print("attr sheet done")

# ---- Sheet9 归集闭合校验（六指标×六层级）----
cls_head = ["校验项目", "明细层", "节点层", "专线层", "目的国层", "类目层", "归因层",
            "最大绝对差", "判定"]
for ccol, h in enumerate(cls_head, 1):
    put(ws_cls, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_cls.cell(row=1, column=1,
            value=f"{ENTITY} · 监控指标六级归集闭合校验").font = TITLE_FONT
ws_cls.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(cls_head))
# 每指标: (项目, 明细公式, 节点公式, 专线公式, 目的国公式, 类目公式, 归因公式, 缓存值, 金额?)
CLS_DEFS = [
    ("节点事件数",
     f"=COUNTA({R_DET('A')})",
     f"=SUM({NOD}!$C${NOD_FIRST}:$C${NOD_LAST})",
     f"=SUM({RTE}!$D${RTE_FIRST}:$D${RTE_LAST})",
     f"=SUM({CTY}!$B${CTY_FIRST}:$B${CTY_LAST})",
     f"=SUM({CAT}!$C${CAT_FIRST}:$C${CAT_LAST})",
     f"=SUM({ATT_S}!$E${ATT_FIRST}:$E${ATT_LAST})",
     N_EVENTS, False),
    ("停留小时合计",
     f"=SUM({R_DET('P')})",
     f"=SUM({NOD}!$D${NOD_FIRST}:$D${NOD_LAST})",
     f"=SUM({RTE}!$E${RTE_FIRST}:$E${RTE_LAST})",
     f"=SUM({CTY}!$C${CTY_FIRST}:$C${CTY_LAST})",
     f"=SUM({CAT}!$D${CAT_FIRST}:$D${CAT_LAST})",
     f"=SUM({ATT_S}!$F${ATT_FIRST}:$F${ATT_LAST})",
     TOTAL_DWELL, True),
    ("超时事件数",
     f'=COUNTIF({R_DET("Q")},"是")',
     f"=SUM({NOD}!$F${NOD_FIRST}:$F${NOD_LAST})",
     f"=SUM({RTE}!$G${RTE_FIRST}:$G${RTE_LAST})",
     f"=SUM({CTY}!$E${CTY_FIRST}:$E${CTY_LAST})",
     f"=SUM({CAT}!$F${CAT_FIRST}:$F${CAT_LAST})",
     f"=SUM({ATT_S}!$H${ATT_FIRST}:$H${ATT_LAST})",
     TOTAL_TMO_N, False),
    ("超时超额小时合计",
     f"=SUM({R_DET('S')})",
     f"=SUM({NOD}!$H${NOD_FIRST}:$H${NOD_LAST})",
     f"=SUM({RTE}!$I${RTE_FIRST}:$I${RTE_LAST})",
     f"=SUM({CTY}!$G${CTY_FIRST}:$G${CTY_LAST})",
     f"=SUM({CAT}!$H${CAT_FIRST}:$H${CAT_LAST})",
     f"=SUM({ATT_S}!$J${ATT_FIRST}:$J${ATT_LAST})",
     TOTAL_EXCESS, True),
    ("滞留事件数",
     f'=COUNTIF({R_DET("R")},"滞留-*")',
     f"=SUM({NOD}!$I${NOD_FIRST}:$I${NOD_LAST})",
     f"=SUM({RTE}!$J${RTE_FIRST}:$J${RTE_LAST})",
     f"=SUM({CTY}!$H${CTY_FIRST}:$H${CTY_LAST})",
     f"=SUM({CAT}!$I${CAT_FIRST}:$I${CAT_LAST})",
     f"=SUM({ATT_S}!$K${ATT_FIRST}:$K${ATT_LAST})",
     TOTAL_STUCK_N, False),
    ("滞留货值USD",
     f'=SUMIFS({R_DET("L")},{R_DET("R")},"滞留-*")',
     f"=SUM({NOD}!$J${NOD_FIRST}:$J${NOD_LAST})",
     f"=SUM({RTE}!$K${RTE_FIRST}:$K${RTE_LAST})",
     f"=SUM({CTY}!$I${CTY_FIRST}:$I${CTY_LAST})",
     f"=SUM({CAT}!$J${CAT_FIRST}:$J${CAT_LAST})",
     f"=SUM({ATT_S}!$L${ATT_FIRST}:$L${ATT_LAST})",
     TOTAL_STUCK_USD, True),
]
for idx, (name, f_b, f_c, f_d, f_e, f_f, f_g, cache_val, is_dec) in enumerate(CLS_DEFS):
    ri = CLS_FIRST + idx
    put(ws_cls, ri, 1, name)
    for ccol, f in enumerate([f_b, f_c, f_d, f_e, f_f, f_g], 2):
        put(ws_cls, ri, ccol, (f, cache_val),
            fmt=(HRS_FMT if is_dec and "小时" in name else (USD_FMT if is_dec else INT_FMT)))
    if is_dec:
        diff_f = f"=ROUND(MAX(ABS(B{ri}-C{ri}),ABS(B{ri}-D{ri}),ABS(B{ri}-E{ri}),ABS(B{ri}-F{ri}),ABS(B{ri}-G{ri})),2)"
    else:
        diff_f = f"=MAX(ABS(B{ri}-C{ri}),ABS(B{ri}-D{ri}),ABS(B{ri}-E{ri}),ABS(B{ri}-F{ri}),ABS(B{ri}-G{ri}))"
    put(ws_cls, ri, 8, (diff_f, Decimal("0")), fmt=HRS_FMT if is_dec and "小时" in name else (USD_FMT if is_dec else INT_FMT))
    put(ws_cls, ri, 9, (f'=IF(H{ri}=0,"闭合","不闭合")', "闭合"))
CLS_LAST_ROW = CLS_LAST
autowidth(ws_cls, [20, 14, 14, 14, 14, 14, 14, 13, 10])
wrap_all(ws_cls)
print("closure sheet done")

# ---- Sheet1 监控结论总览 ----
ws = ws_sum
ws.cell(row=1, column=1,
        value=f"{ENTITY} · 跨境物流全链路节点监控结论总览（基准{SNAP.strftime('%Y-%m-%d %H:%M')}）").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=4)
for ccol, h in enumerate(["指标", "数值", "单位", "口径"], 1):
    put(ws, 3, ccol, h, bold=True, fill=HDR_FILL)
# r4 固定为监控基准时刻（DET停留公式引用）
put(ws, 4, 1, "监控基准时刻")
put(ws, 4, 2, SNAP, fmt=DATE_FMT)
put(ws, 4, 3, "时刻", )
put(ws, 4, 4, "全部在途节点停留小时以此时刻截断（含）")
# r5 起 KPI（行号写入公式引用）
R5 = 5   # 运单总数
kpi_rows = [
    ("运单总数", (f"=COUNTA({R_SHIP('A')})", N_SHIP), "票", "附件04运单清单"),
    ("节点事件总数", (f"=COUNTA({R_DET('A')})", N_EVENTS), "条", "附件03节点事件台账"),
    ("已送达运单数", (f'=COUNTIF({R_SHIP("S")},"已送达")', sum(1 for s in shipments if s["status_final"] == STATUS_DELIVERED)), "票", "全链路五节点完成"),
    ("在途正常运单数", (f'=COUNTIF({R_SHIP("S")},"在途正常")', sum(1 for s in shipments if s["status_final"] == STATUS_TRANSIT_OK)), "票", "在途且当前节点未超时"),
    ("超时滞留运单数", (f'=COUNTIF({R_SHIP("S")},"超时滞留")', sum(1 for s in shipments if s["status_final"] == STATUS_TRANSIT_TMO)), "票", "在途且当前节点超时"),
    ("待揽收运单数", (f'=COUNTIF({R_SHIP("S")},"待揽收")', sum(1 for s in shipments if s["status_final"] == STATUS_NOT_PICKED)), "票", "订单已创建无节点事件"),
    ("运单超时滞留率", (f"=IF(B{R5}=0,0,ROUND(B{R5 + 4}/B{R5},6))", STUCK_RATE_SHIP), "比例", "超时滞留运单数÷运单总数；>15%判滞留风险偏高"),
    ("超时事件数", (f'=COUNTIF({R_DET("Q")},"是")', TOTAL_TMO_N), "条", "停留小时>节点SLA"),
    ("事件超时率", (f"=IF(B{R5 + 1}=0,0,ROUND(B{R5 + 7}/B{R5 + 1},6))", EV_TMO_RATE), "比例", "超时事件数÷节点事件总数"),
    ("滞留事件数", (f'=COUNTIF({R_DET("R")},"滞留-*")', TOTAL_STUCK_N), "条", "未完成节点事件"),
    ("滞留货值USD", (f'=SUMIFS({R_DET("L")},{R_DET("R")},"滞留-*")', float(TOTAL_STUCK_USD)), "USD", "滞留事件申报货值合计"),
    ("全链路总停留小时", (f"=SUM({R_DET('P')})", float(TOTAL_DWELL)), "小时", "全部节点事件停留小时合计"),
    ("超时超额小时合计", (f"=SUM({R_DET('S')})", float(TOTAL_EXCESS)), "小时", "超时事件超出SLA合计"),
    ("高风险节点数", (f'=COUNTIF({NOD}!$K${NOD_FIRST}:$K${NOD_LAST},"高风险*")', sum(1 for k in NODE_ORDER if node_verdict(EV_NODE[k]["tmo_rate"]) == "高风险节点")), "个", "节点超时率>20%"),
    ("关注节点数", (f'=COUNTIF({NOD}!$K${NOD_FIRST}:$K${NOD_LAST},"关注*")', sum(1 for k in NODE_ORDER if node_verdict(EV_NODE[k]["tmo_rate"]) == "关注节点")), "个", "节点超时率>10%且≤20%"),
    ("高风险专线数", (f'=COUNTIF({RTE}!$L${RTE_FIRST}:$L${RTE_LAST},"高风险*")', sum(1 for k in ROUTE_CODES if route_verdict(EV_ROUTE[k]["tmo_rate"]) == "高风险专线")), "个", "专线超时率>15%"),
    ("关注专线数", (f'=COUNTIF({RTE}!$L${RTE_FIRST}:$L${RTE_LAST},"关注*")', sum(1 for k in ROUTE_CODES if route_verdict(EV_ROUTE[k]["tmo_rate"]) == "关注专线")), "个", "专线超时率>10%且≤15%"),
    ("高风险目的国数", (f'=COUNTIF({CTY}!$J${CTY_FIRST}:$J${CTY_LAST},"高风险*")', sum(1 for k in ALL_COUNTRIES if country_verdict(EV_COUNTRY[k]["tmo_rate"]) == "高风险目的国")), "个", "目的国超时率>15%"),
    ("关注目的国数", (f'=COUNTIF({CTY}!$J${CTY_FIRST}:$J${CTY_LAST},"关注*")', sum(1 for k in ALL_COUNTRIES if country_verdict(EV_COUNTRY[k]["tmo_rate"]) == "关注目的国")), "个", "目的国超时率>6%且≤15%"),
    ("关注类目数", (f'=COUNTIF({CAT}!$K${CAT_FIRST}:$K${CAT_LAST},"关注*")', sum(1 for k in CAT_CODES if cat_verdict(EV_CAT[k]["tmo_rate"]) == "关注类目")), "个", "类目超时率>12%"),
    ("异常归因类别数", (f"=COUNTA({ATT_S}!$A${ATT_FIRST}:$A${ATT_LAST})-COUNTIF({ATT_S}!$A${ATT_FIRST}:$A${ATT_LAST},\"NORM\")", len(ATTR_CODES)), "类", "9类异常归因（不含NORM）"),
    ("归集最大闭合差", (f"=MAX({CLS_S}!$H${CLS_FIRST}:$H${CLS_LAST_ROW})", Decimal("0")), "单位", "六指标×六层级最大绝对差"),
    ("全部闭合", (f"=IF(B{R5 + 21}=0,\"是\",\"否\")", "是"), "判定", "最大闭合差=0即全部闭合"),
]
for i, row in enumerate(kpi_rows):
    ri = R5 + i
    name, val, unit, cal = row
    put(ws, ri, 1, name)
    if isinstance(val, tuple):
        f, cache = val
        is_pct = "率" in name or "占比" in name
        is_money = unit in ("USD",) or "货值" in name
        is_hour = unit == "小时"
        fmt = PCT6_FMT if is_pct else (USD_FMT if is_money else (HRS_FMT if is_hour else (INT_FMT if isinstance(cache, int) else NUM2_FMT)))
        put(ws, ri, 2, (f, cache), fmt=fmt)
    else:
        put(ws, ri, 2, val)
    put(ws, ri, 3, unit)
    put(ws, ri, 4, cal)
SUM_LAST = R5 + len(kpi_rows) - 1
autowidth(ws, [22, 18, 8, 60])
wrap_all(ws)
print("summary sheet done")

# ---- Sheet10 监控报告与建议 ----
ws = ws_rep
ws.cell(row=1, column=1,
        value=f"{ENTITY} · 跨境物流全链路节点监控报告（基准{SNAP.strftime('%Y-%m-%d %H:%M')}）").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=2)
_hi_nodes = [f"{k}（{NODE_BY_CODE[k][2]}，超时率{EV_NODE[k]['tmo_rate'] * 100:.4f}%）"
             for k in NODE_ORDER if node_verdict(EV_NODE[k]["tmo_rate"]) == "高风险节点"]
_mid_nodes = [f"{k}（{NODE_BY_CODE[k][2]}，{EV_NODE[k]['tmo_rate'] * 100:.4f}%）"
              for k in NODE_ORDER if node_verdict(EV_NODE[k]["tmo_rate"]) == "关注节点"]
_norm_nodes = [f"{k}（{NODE_BY_CODE[k][2]}，{EV_NODE[k]['tmo_rate'] * 100:.4f}%）"
               for k in NODE_ORDER if node_verdict(EV_NODE[k]["tmo_rate"]) == "正常"]
_hi_routes = [f"{k}（{EV_ROUTE[k]['tmo_rate'] * 100:.4f}%）" for k in ROUTE_CODES
              if route_verdict(EV_ROUTE[k]["tmo_rate"]) == "高风险专线"]
_mid_routes = [f"{k}（{EV_ROUTE[k]['tmo_rate'] * 100:.4f}%）" for k in ROUTE_CODES
               if route_verdict(EV_ROUTE[k]["tmo_rate"]) == "关注专线"]
_hi_ctys = [f"{k}（{EV_COUNTRY[k]['tmo_rate'] * 100:.4f}%）" for k in ALL_COUNTRIES
            if country_verdict(EV_COUNTRY[k]["tmo_rate"]) == "高风险目的国"]
_hi_cats = [f"{k}（{EV_CAT[k]['tmo_rate'] * 100:.4f}%）" for k in CAT_CODES
            if cat_verdict(EV_CAT[k]["tmo_rate"]) == "关注类目"]
_attr_rank = sorted([a for a in ATTR_CODES if EV_ATTR[a]["tmo_n"] > 0],
                    key=lambda a: -EV_ATTR[a]["tmo_n"])
_attr_top = "、".join(f"{a} {EV_ATTR[a]['tmo_n']}条" for a in _attr_rank[:3])
_stuck_rate = STUCK_RATE_SHIP * 100
rep_lines = [
    ("一、监控范围与口径",
     f"本次监控覆盖{len(ROUTES)}条跨境专线{N_SHIP}票运单、{len(ALL_COUNTRIES)}个目的国、{len(CATS)}个商品类目，"
     f"监控基准时刻{SNAP.strftime('%Y-%m-%d %H:%M')}。链路为揽收→出口清关→干线→目的国清关→派送五段全链路，"
     f"共{N_EVENTS}条节点事件。停留小时=（离开-到达）×24h，在途节点按基准时刻截断；"
     "停留>SLA判超时，恰压线判正常；超时事件按轨迹说明关键词归入9类异常归因。"),
    ("二、总体结论",
     f"节点事件超时率{EV_TMO_RATE * 100:.4f}%（{TOTAL_TMO_N}/{N_EVENTS}条），超时超额合计{TOTAL_EXCESS}小时；"
     f"滞留事件{TOTAL_STUCK_N}条、滞留货值{TOTAL_STUCK_USD}USD；运单超时滞留率{_stuck_rate:.4f}%"
     f"（超时滞留运单÷总运单），超过15%阈值判滞留风险偏高。"),
    ("三、运单状态分布",
     f"已送达{sum(1 for s in shipments if s['status_final'] == STATUS_DELIVERED)}票、"
     f"在途正常{sum(1 for s in shipments if s['status_final'] == STATUS_TRANSIT_OK)}票、"
     f"超时滞留{sum(1 for s in shipments if s['status_final'] == STATUS_TRANSIT_TMO)}票、"
     f"待揽收{sum(1 for s in shipments if s['status_final'] == STATUS_NOT_PICKED)}票；"
     "超时滞留票集中在干线与目的国清关节点，需优先干预。"),
    ("四、节点维度发现",
     f"高风险节点：{'、'.join(_hi_nodes)}；关注节点：{'、'.join(_mid_nodes)}；"
     f"正常节点：{'、'.join(_norm_nodes)}。目的国清关与派送两段为全链路瓶颈，"
     "出口清关处于关注区间，揽收与干线节点管控有效。"),
    ("五、专线与目的国维度发现",
     f"高风险专线：{'、'.join(_hi_routes)}；关注专线：{'、'.join(_mid_routes)}。"
     f"高风险目的国：{'、'.join(_hi_ctys)}。北美专线受美国/加拿大节点压制，"
     "中东专线空运时效虽短但目的国清关波动大；东南亚/日韩/澳洲专线处关注区间。"),
    ("六、类目与归因维度发现",
     f"关注类目：{'、'.join(_hi_cats)}，超时率均超12%阈值。"
     f"异常归因分布前三：{_attr_top}；单证补料改单与极端天气不可抗力为主要超时成因，"
     "清关查验扣留单票影响最大。"),
    ("七、归集闭合验证",
     "节点事件数、停留小时合计、超时事件数、超时超额小时合计、滞留事件数、滞留货值USD六项指标在"
     "明细层、节点层、专线层、目的国层、类目层、归因层六个归集层级间逐级加总，"
     "最大绝对差0，归集闭合校验全部通过，可作为月度跨境时效监控的可信底稿。"),
    ("八、边界判例复核",
     "B1订单日期=2026-10-01期间首日判例正常纳入；B2派送离开=基准时刻恰好按闭区间判已送达；"
     "B3干线停留恰=SLA判正常；B4滞留停留=SLA+0.5h判超时滞留；B5滞留停留恰=SLA判在途正常；"
     "另覆盖已送达但链路含历史超时事件的复合判例。"),
    ("九、整改建议",
     "1. 目的国清关节点专项：对IMP_CUS高风险时段加密单证预审，查验扣留票建立海关对接专员机制。\n"
     "2. 派送节点专项：与末端网点确认人力与爆仓预警，超时票优先派送，地址异常票当日重派。\n"
     "3. 高风险专线专项：北美专线（RT-US）与中东专线（RT-ME）超时率超阈值，评估快船/直飞替代与干线改配。\n"
     "4. 高风险目的国专项：泰国、美国、日本、阿联酋四国超时率超15%，清关高峰期预排单证、假日停运提前推送预警。\n"
     "5. 关注类目专项：纸尿裤与湿巾、棉品服饰、婴童洗护超时率超12%，复核大件/重货干线配载与派送资源。\n"
     "6. 建立节点超时率周度看板，超时票按9类归因路由至揽收/清关/干线/派送专项组闭环处理。"),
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
# 十三、保存交付物并做语义复核
# ============================================================
DELIV = os.path.join(ROOT, "answers", TID, "deliverables")
os.makedirs(DELIV, exist_ok=True)
deliv_path = os.path.join(DELIV, "棉朵BloomBaby_跨境物流全链路节点监控底稿.xlsx")
expected_cache = save_with_cache(wb, deliv_path)
cache_errors = verify_formula_cache(deliv_path, expected_cache)
assert not cache_errors, "公式缓存回读误差: " + "; ".join(cache_errors[:10])
print("deliverable saved; formula cache verified")

# 语义复核：重读交付物，对缓存值复算关键指标
wb2 = openpyxl.load_workbook(deliv_path, data_only=False)
wbv = openpyxl.load_workbook(deliv_path, data_only=True)
ws_d2 = wb2["节点事件明细"]
ws_vd = wbv["节点事件明细"]
ws_n2 = wb2["节点超时判定"]
ws_vn = wbv["节点超时判定"]
ws_r2 = wb2["专线时效监控"]
ws_vr = wbv["专线时效监控"]
ws_c2 = wb2["目的国时效监控"]
ws_vc = wbv["目的国时效监控"]
ws_k2 = wb2["类目时效监控"]
ws_vk = wbv["类目时效监控"]
ws_a2 = wb2["异常归因与滞留统计"]
ws_va = wbv["异常归因与滞留统计"]
ws_s2 = wb2["运单监控台账"]
ws_vs = wbv["运单监控台账"]
ws_l2 = wb2["归集闭合校验"]
ws_vl = wbv["归集闭合校验"]
ws_u2 = wb2["监控结论总览"]
ws_vu = wbv["监控结论总览"]

errors = []
# 1) 明细行数与关键列合计
n_rows = sum(1 for i in range(DET_FIRST, DET_LAST + 1) if ws_vd.cell(row=i, column=1).value)
if n_rows != N_EVENTS:
    errors.append(f"明细行数 {n_rows} != {N_EVENTS}")
sum_p = sum(D(ws_vd.cell(row=i, column=16).value or 0) for i in range(DET_FIRST, DET_LAST + 1))
if abs(sum_p - TOTAL_DWELL) > Decimal("0.01"):
    errors.append(f"明细停留合计 {sum_p} != {TOTAL_DWELL}")
sum_q = sum(1 for i in range(DET_FIRST, DET_LAST + 1) if ws_vd.cell(row=i, column=17).value == "是")
if sum_q != TOTAL_TMO_N:
    errors.append(f"明细超时数 {sum_q} != {TOTAL_TMO_N}")
# 2) 节点层合计=明细合计
if abs(D(ws_vn.cell(row=NOD_LAST + 1, column=4).value) - TOTAL_DWELL) > Decimal("0.01"):
    errors.append("节点层停留合计与明细不符")
if ws_vn.cell(row=NOD_LAST + 1, column=6).value != TOTAL_TMO_N:
    errors.append("节点层超时数与明细不符")
# 3) 专线层合计=明细合计
if abs(D(ws_vr.cell(row=RTE_LAST + 1, column=5).value) - TOTAL_DWELL) > Decimal("0.01"):
    errors.append("专线层停留合计与明细不符")
# 4) 目的国层合计=明细合计
if abs(D(ws_vc.cell(row=CTY_LAST + 1, column=3).value) - TOTAL_DWELL) > Decimal("0.01"):
    errors.append("目的国层停留合计与明细不符")
# 5) 类目层合计=明细合计
if abs(D(ws_vk.cell(row=CAT_LAST + 1, column=4).value) - TOTAL_DWELL) > Decimal("0.01"):
    errors.append("类目层停留合计与明细不符")
# 6) 归因层合计=明细合计（事件数）
attr_n_sum = sum(ws_va.cell(row=i, column=5).value or 0 for i in range(ATT_FIRST, ATT_LAST + 1))
if attr_n_sum != N_EVENTS:
    errors.append(f"归因层事件数 {attr_n_sum} != {N_EVENTS}")
# 7) 闭合校验全 0
for i in range(CLS_FIRST, CLS_LAST_ROW + 1):
    v = ws_vl.cell(row=i, column=8).value
    if v is None or abs(D(v)) > Decimal("0.005"):
        errors.append(f"闭合校验行{i}差异非零: {v}")
        break
# 8) 总览关键值（B5=运单数 B6=事件数 B12=超时事件数 B15=滞留货值 B16=总停留 B27=闭合判定）
checks = [
    (5, 2, N_SHIP), (6, 2, N_EVENTS), (12, 2, TOTAL_TMO_N),
    (15, 2, float(TOTAL_STUCK_USD)), (16, 2, float(TOTAL_DWELL)),
    (27, 2, "是"),
]
for rr, cc, exp in checks:
    v = ws_vu.cell(row=rr, column=cc).value
    if isinstance(exp, str):
        if v != exp:
            errors.append(f"总览B{rr}={v} 期望{exp}")
    elif v is None or abs(D(v) - D(exp)) > Decimal("0.01"):
        errors.append(f"总览B{rr}={v} 期望{exp}")
# 9) 运单状态分布闭合
st_cnt = Counter(ws_vs.cell(row=i, column=19).value for i in range(SHI_FIRST, SHI_LAST + 1))
if st_cnt.get("已送达") != 30 or st_cnt.get("超时滞留") != 14 \
        or st_cnt.get("在途正常") != 22 or st_cnt.get("待揽收") != 6:
    errors.append(f"运单状态分布异常: {dict(st_cnt)}")
assert not errors, "语义复核失败: " + "; ".join(errors)
print("semantic recheck OK")

# ============================================================
# 十四、统计与断言
# ============================================================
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
assert formula_nodes == cached_formula_nodes, \
    f"公式缓存缺失 {formula_nodes - cached_formula_nodes}"
assert not errors

# 边界判例运单号（供 spec/stats 引用）
def _sid_of(tag):
    return next(s["sid"] for s in shipments if s.get("tag") == tag)

B_SIDS = {t: _sid_of(t) for t in
          ["B1_order_first_day", "B2_deliver_at_snap", "B3_dwell_eq_sla",
           "B4_current_over_by_half", "B5_current_eq_sla"]}
_dw_tmo = next(s for s in shipments
               if s["status_final"] == STATUS_DELIVERED and s["n_timeout"] > 0)

stats = {
    "tid": TID,
    "entity": ENTITY,
    "scenario": "跨境物流全链路节点监控（揽收/出口清关/干线/目的国清关/派送五段）",
    "monitor_snapshot": SNAP.isoformat(sep=" "),
    "order_window": [ORDER_START.isoformat(), ORDER_END.isoformat()],
    "routes": len(ROUTES),
    "countries": len(ALL_COUNTRIES),
    "categories": len(CATS),
    "nodes": len(NODES),
    "shipments": N_SHIP,
    "node_events": N_EVENTS,
    "total_dwell_hours": float(TOTAL_DWELL),
    "total_excess_hours": float(TOTAL_EXCESS),
    "total_value_usd": float(TOTAL_USD_SHIP),
    "timeout_events": TOTAL_TMO_N,
    "event_timeout_rate": EV_TMO_RATE,
    "stuck_events": TOTAL_STUCK_N,
    "stuck_value_usd": float(TOTAL_STUCK_USD),
    "shipment_status": {k: sum(1 for s in shipments if s["status_final"] == k)
                        for k in [STATUS_DELIVERED, STATUS_TRANSIT_OK,
                                  STATUS_TRANSIT_TMO, STATUS_NOT_PICKED]},
    "stuck_shipment_rate": STUCK_RATE_SHIP,
    "node_verdicts": {k: {"n": EV_NODE[k]["n"], "tmo_rate": EV_NODE[k]["tmo_rate"],
                          "stuck_n": EV_NODE[k]["stuck_n"],
                          "verdict": node_verdict(EV_NODE[k]["tmo_rate"])}
                      for k in NODE_ORDER},
    "route_verdicts": {k: {"n": EV_ROUTE[k]["n"], "tmo_rate": EV_ROUTE[k]["tmo_rate"],
                           "verdict": route_verdict(EV_ROUTE[k]["tmo_rate"]),
                           "ships": SH_ROUTE[k]["n"]}
                       for k in ROUTE_CODES},
    "country_verdicts": {k: {"n": EV_COUNTRY[k]["n"], "tmo_rate": EV_COUNTRY[k]["tmo_rate"],
                             "verdict": country_verdict(EV_COUNTRY[k]["tmo_rate"])}
                         for k in ALL_COUNTRIES},
    "cat_verdicts": {k: {"n": EV_CAT[k]["n"], "tmo_rate": EV_CAT[k]["tmo_rate"],
                         "verdict": cat_verdict(EV_CAT[k]["tmo_rate"])}
                     for k in CAT_CODES},
    "attr_stats": {k: {"n": EV_ATTR[k]["n"], "tmo_n": EV_ATTR[k]["tmo_n"],
                       "stuck_n": EV_ATTR[k]["stuck_n"],
                       "stuck_usd": float(EV_ATTR[k]["stuck_usd"])}
                  for k in ATTR_CODES},
    "boundary_cases": {
        "B1_order_first_day": {"sid": B_SIDS["B1_order_first_day"], "order_date": "2026-10-01"},
        "B2_deliver_at_snap": {"sid": B_SIDS["B2_deliver_at_snap"], "depart5": SNAP.isoformat(sep=" ")},
        "B3_dwell_eq_sla": {"sid": B_SIDS["B3_dwell_eq_sla"], "node": "MAIN", "dwell_h": "480.00", "sla_h": 480},
        "B4_current_over_by_half": {"sid": B_SIDS["B4_current_over_by_half"], "dwell_h": "96.50", "sla_h": 96},
        "B5_current_eq_sla": {"sid": B_SIDS["B5_current_eq_sla"], "dwell_h": "36.00", "sla_h": 36},
        "delivered_with_timeout": {"sid": _dw_tmo["sid"], "timeout_events": _dw_tmo["n_timeout"]},
    },
    "deliverable_sheets": wb2.sheetnames,
    "formula_nodes": formula_nodes,
    "cached_formula_nodes": cached_formula_nodes,
    "cache_errors": cache_errors,
    "semantic_errors": errors,
    "attachments": [
        "附件01_跨境物流节点监控任务总账.xlsx",
        "附件02_节点SLA与时效阈值判定规范.xlsx",
        "附件03_跨境运单节点事件台账.xlsx",
        "附件04_跨境运单清单与在途快照.xlsx",
        "附件05_异常归因与滞留判定规范.xlsx",
    ],
    "deliverable": "棉朵BloomBaby_跨境物流全链路节点监控底稿.xlsx",
    "assertions": {},
}
# 断言：规模、闭合、判定分布、边界判例
stats["assertions"] = {
    "shipments_eq_72": N_SHIP == 72,
    "events_eq_270": N_EVENTS == 270,
    "routes_eq_6": len(ROUTES) == 6,
    "countries_eq_13": len(ALL_COUNTRIES) == 13,
    "cats_eq_7": len(CATS) == 7,
    "nodes_eq_5": len(NODES) == 5,
    "attr_codes_eq_9": len(ATTR_CODES) == 9,
    "timeout_events_positive": TOTAL_TMO_N > 0,
    "stuck_events_eq_stuck_ships": TOTAL_STUCK_N
        == sum(1 for s in shipments if s["status_final"] == STATUS_TRANSIT_TMO)
        + sum(1 for s in shipments if s["status_final"] == STATUS_TRANSIT_OK),
    "closure_all_zero": all(abs(D(ws_vl.cell(row=i, column=8).value or 0)) <= Decimal("0.005")
                            for i in range(CLS_FIRST, CLS_LAST_ROW + 1)),
    "node_high_exists": any(node_verdict(EV_NODE[k]["tmo_rate"]) == "高风险节点" for k in NODE_ORDER),
    "route_high_exists": any(route_verdict(EV_ROUTE[k]["tmo_rate"]) == "高风险专线" for k in ROUTE_CODES),
    "country_high_exists": any(country_verdict(EV_COUNTRY[k]["tmo_rate"]) == "高风险目的国" for k in ALL_COUNTRIES),
    "cat_watch_exists": any(cat_verdict(EV_CAT[k]["tmo_rate"]) == "关注类目" for k in CAT_CODES),
    "attr_all_covered": all(EV_ATTR[a]["tmo_n"] >= 1 for a in ATTR_CODES),
    "stuck_rate_over_15": D(STUCK_RATE_SHIP) > TH_STUCK_HIGH,
    "boundary_b1": B_SIDS["B1_order_first_day"] is not None,
    "boundary_b2": B_SIDS["B2_deliver_at_snap"] is not None,
    "boundary_b3": B_SIDS["B3_dwell_eq_sla"] is not None,
    "boundary_b4": B_SIDS["B4_current_over_by_half"] is not None,
    "boundary_b5": B_SIDS["B5_current_eq_sla"] is not None,
    "delivered_with_timeout_exists": _dw_tmo["n_timeout"] > 0,
    "formula_cache_complete": formula_nodes == cached_formula_nodes,
}
assert all(stats["assertions"].values()), \
    {k: v for k, v in stats["assertions"].items() if not v}

# ============================================================
# 十五、spec.json（prompt/golden/rubrics 实算数字）
# ============================================================
_hi_nodes_l = "、".join(f"{NODE_BY_CODE[k][2]}{k}（超时率{EV_NODE[k]['tmo_rate'] * 100:.4f}%）"
                        for k in NODE_ORDER if node_verdict(EV_NODE[k]["tmo_rate"]) == "高风险节点")
_mid_nodes_l = "、".join(f"{NODE_BY_CODE[k][2]}{k}（{EV_NODE[k]['tmo_rate'] * 100:.4f}%）"
                         for k in NODE_ORDER if node_verdict(EV_NODE[k]["tmo_rate"]) == "关注节点")
_norm_nodes_l = "、".join(f"{NODE_BY_CODE[k][2]}{k}（{EV_NODE[k]['tmo_rate'] * 100:.4f}%）"
                          for k in NODE_ORDER if node_verdict(EV_NODE[k]["tmo_rate"]) == "正常")
_hi_routes_l = "、".join(f"{k}{ROUTE_BY_CODE[k]['name']}（{EV_ROUTE[k]['tmo_rate'] * 100:.4f}%）"
                         for k in ROUTE_CODES if route_verdict(EV_ROUTE[k]["tmo_rate"]) == "高风险专线")
_mid_routes_l = "、".join(f"{k}{ROUTE_BY_CODE[k]['name']}（{EV_ROUTE[k]['tmo_rate'] * 100:.4f}%）"
                          for k in ROUTE_CODES if route_verdict(EV_ROUTE[k]["tmo_rate"]) == "关注专线")
_norm_routes_l = "、".join(f"{k}{ROUTE_BY_CODE[k]['name']}（{EV_ROUTE[k]['tmo_rate'] * 100:.4f}%）"
                           for k in ROUTE_CODES if route_verdict(EV_ROUTE[k]["tmo_rate"]) == "正常")
_hi_ctys_l = "、".join(f"{k}（{EV_COUNTRY[k]['tmo_rate'] * 100:.4f}%）" for k in ALL_COUNTRIES
                       if country_verdict(EV_COUNTRY[k]["tmo_rate"]) == "高风险目的国")
_mid_ctys_l = "、".join(f"{k}（{EV_COUNTRY[k]['tmo_rate'] * 100:.4f}%）" for k in ALL_COUNTRIES
                        if country_verdict(EV_COUNTRY[k]["tmo_rate"]) == "关注目的国")
_norm_ctys_l = "、".join(f"{k}（{EV_COUNTRY[k]['tmo_rate'] * 100:.4f}%）" for k in ALL_COUNTRIES
                         if country_verdict(EV_COUNTRY[k]["tmo_rate"]) == "正常")
_hi_cats_l = "、".join(f"{CAT_BY_CODE[k][1]}{k}（{EV_CAT[k]['tmo_rate'] * 100:.4f}%）" for k in CAT_CODES
                       if cat_verdict(EV_CAT[k]["tmo_rate"]) == "关注类目")
_norm_cats_l = "、".join(f"{CAT_BY_CODE[k][1]}{k}（{EV_CAT[k]['tmo_rate'] * 100:.4f}%）" for k in CAT_CODES
                         if cat_verdict(EV_CAT[k]["tmo_rate"]) == "正常")
_attr_rank_l = sorted([a for a in ATTR_CODES if EV_ATTR[a]["tmo_n"] > 0],
                      key=lambda a: -EV_ATTR[a]["tmo_n"])
_attr_top_l = "、".join(f"{ATTR_BY_CODE[a][1]}{a}（{EV_ATTR[a]['tmo_n']}条）" for a in _attr_rank_l[:3])
_n_del = sum(1 for s in shipments if s["status_final"] == STATUS_DELIVERED)
_n_ok = sum(1 for s in shipments if s["status_final"] == STATUS_TRANSIT_OK)
_n_tmo = sum(1 for s in shipments if s["status_final"] == STATUS_TRANSIT_TMO)
_n_np = sum(1 for s in shipments if s["status_final"] == STATUS_NOT_PICKED)

prompt = f"""你是棉朵BloomBaby（棉朵（上海）母婴科技有限公司）跨境物流监控组的资深节点监控专家。公司6条跨境专线{N_SHIP}票跨境运单的全链路节点监控数据已归集完毕，监控基准时刻{SNAP.strftime('%Y-%m-%d %H:%M')}，需要对揽收/出口清关/干线/目的国清关/派送五段全链路节点开展监控并出具结构化Excel监控底稿。请仅依据附件01-05独立完成监控，不要使用外部资料。

必须完成的工作：
1. 建立{len(ROUTES)}条专线、{len(ALL_COUNTRIES)}个目的国、{len(CATS)}个商品类目的全链路监控口径：节点停留小时=（实际离开-实际到达）×24h，在途节点按（监控基准时刻-实际到达）×24h截断；停留小时>SLA判超时，恰=SLA判正常；超时率=超时事件数÷该维度事件数（保留6位小数）。
2. 逐条核验{N_EVENTS}条节点事件的事件号、运单号、专线、节点序号/编码、目的国、类目、件数、申报货值USD、实际到达/离开时间、节点SLA小时与承运商轨迹说明，确保事件级勾稽闭合。
3. 按节点维度计算事件数、停留合计、平均停留、超时数、超时率、超时超额、滞留数、滞留货值USD并分级：超时率>20%判高风险节点、>10%且≤20%判关注节点、≤10%判正常。
4. 按专线维度执行同口径监控并分级：超时率>15%判高风险专线、>10%且≤15%判关注专线、≤10%判正常；同时汇总各专线运单数与已送达/在途正常/超时滞留/待揽收状态分布。
5. 按目的国维度监控并分级：超时率>15%判高风险目的国、>6%且≤15%判关注目的国、≤6%判正常；按类目维度监控：超时率>12%判关注类目、≤12%判正常。
6. 对超时事件按轨迹说明关键词归入9类异常归因（揽收延误/单证改单/查验扣留/干线延误/枢纽积压/极端天气/目的国假日/末端派送积压/收件信息异常），时效内事件归因=NORM；统计各归因超时事件数、滞留事件数与滞留货值USD。
7. 推导运单状态：无节点事件=待揽收、全部事件完成=已送达、在途且当前节点超时=超时滞留、在途且当前节点未超时=在途正常；计算运单超时滞留率，>15%判滞留风险偏高。
8. 做归集闭合校验：节点事件数、停留小时合计、超时事件数、超时超额小时合计、滞留事件数、滞留货值USD六项指标在明细层、节点层、专线层、目的国层、类目层、归因层六个归集层级逐级加总，最大绝对差必须=0。
9. 覆盖边界判例：{B_SIDS['B1_order_first_day']}订单日期=2026-10-01期间首日；{B_SIDS['B2_deliver_at_snap']}派送离开=监控基准时刻恰好按闭区间判已送达；{B_SIDS['B3_dwell_eq_sla']}干线停留恰=480.00h=SLA判正常；{B_SIDS['B4_current_over_by_half']}滞留停留恰=96.50h=SLA+0.5h判超时滞留；{B_SIDS['B5_current_eq_sla']}滞留停留恰=36.00h=SLA判在途正常；另覆盖已送达但链路含历史超时事件的复合判例（{_dw_tmo['sid']}）。
10. 输出一份Excel监控底稿，至少包含监控结论总览、运单监控台账、节点事件明细、节点超时判定、专线时效监控、目的国时效监控、类目时效监控、异常归因与滞留统计、归集闭合校验、监控报告与建议10张工作表。

硬性要求：所有总数、分项数、比例和金额必须可由附件复算；六项指标六层闭合，最大绝对差=0；运单申报货值合计={TOTAL_USD_SHIP}美元；超时率/占比保留6位小数，停留与超额小时保留2位小数，金额用Decimal与ROUND_HALF_UP保留2位。交付物中关键汇总、逐条事件、各层判定、闭合差异和时效影响使用真实Excel公式，并保留可回读的计算结果。"""

golden = f"""《棉朵BloomBaby_跨境物流全链路节点监控底稿》目标结论

一、总体结论
本监控基准时刻为{SNAP.strftime('%Y-%m-%d %H:%M')}，覆盖{len(ROUTES)}条跨境专线{N_SHIP}票运单、{len(ALL_COUNTRIES)}个目的国、{len(CATS)}个商品类目，节点事件共{N_EVENTS}条。超时事件{TOTAL_TMO_N}条、事件超时率{EV_TMO_RATE * 100:.4f}%，超时超额小时合计{TOTAL_EXCESS}小时；滞留事件{TOTAL_STUCK_N}条、滞留货值{TOTAL_STUCK_USD}美元；运单超时滞留率{STUCK_RATE_SHIP * 100:.4f}%（超时滞留运单÷总运单），超过15%阈值判滞留风险偏高。运单申报货值合计{TOTAL_USD_SHIP}美元。

二、运单状态分布
已送达{_n_del}票、在途正常{_n_ok}票、超时滞留{_n_tmo}票、待揽收{_n_np}票。超时滞留票集中在干线与目的国清关节点，在途正常票亦存在历史超时事件，需区分节点级与运单级口径。

三、节点维度结论
高风险节点：{_hi_nodes_l}；关注节点：{_mid_nodes_l}；正常节点：{_norm_nodes_l}。目的国清关（IMP_CUS，{EV_NODE['IMP_CUS']['tmo_rate'] * 100:.4f}%）与派送（DLV，{EV_NODE['DLV']['tmo_rate'] * 100:.4f}%）为全链路瓶颈；出口清关处关注区间；揽收与干线节点管控有效。

四、专线维度结论
高风险专线：{_hi_routes_l}；关注专线：{_mid_routes_l}；正常专线：{_norm_routes_l}。北美专线受美国/加拿大节点压制，中东专线目的国清关波动大。

五、目的国与类目维度结论
高风险目的国：{_hi_ctys_l}；关注目的国：{_mid_ctys_l}；正常目的国：{_norm_ctys_l}。关注类目：{_hi_cats_l}；正常类目：{_norm_cats_l}。

六、异常归因结论
超时事件按9类归因分布，前三位：{_attr_top_l}。单证补料改单与极端天气不可抗力为主要超时成因，查验扣留单票影响最大；时效内事件归因=NORM不计入异常结构。

七、归集闭合校验
节点事件数、停留小时合计、超时事件数、超时超额小时合计、滞留事件数、滞留货值USD六项指标在明细层、节点层、专线层、目的国层、类目层、归因层六个归集层级逐级加总，最大绝对差0，全部判定闭合。

八、边界判例
{B_SIDS['B1_order_first_day']}订单日期=2026-10-01期间首日判例正常纳入；{B_SIDS['B2_deliver_at_snap']}派送离开=监控基准时刻恰好按闭区间判已送达；{B_SIDS['B3_dwell_eq_sla']}干线停留恰=480.00h=SLA判正常；{B_SIDS['B4_current_over_by_half']}滞留停留恰=96.50h=SLA+0.5h判超时滞留；{B_SIDS['B5_current_eq_sla']}滞留停留恰=36.00h=SLA判在途正常；{_dw_tmo['sid']}已送达但链路含{_dw_tmo['n_timeout']}条历史超时事件，运单状态仍判已送达。

九、交付物说明
交付物为《棉朵BloomBaby_跨境物流全链路节点监控底稿.xlsx》，包含监控结论总览、运单监控台账、节点事件明细、节点超时判定、专线时效监控、目的国时效监控、类目时效监控、异常归因与滞留统计、归集闭合校验、监控报告与建议10张工作表。关键汇总、逐条事件、各层判定、闭合差异和时效影响使用真实Excel公式并保留OOXML缓存值，可回读复核。"""

steps = [
    "读取附件01任务总账与附件02判定规范，锁定6条专线、72票运单、270条节点事件、五段链路的监控口径与节点SLA、超时阈值、归因规则。",
    "读取附件03节点事件台账270条与附件04运单清单/在途快照，建立事件级索引，逐条复核到达/离开时间、节点SLA与轨迹说明。",
    "按节点/专线/目的国/类目四维计算停留小时、超时数、超时率、超时超额与滞留货值USD，执行各维度阈值分级，恰压线按低档。",
    "对超时事件按轨迹说明关键词归入9类异常归因，统计各归因超时数、滞留数与滞留货值；推导运单四态并计算超时滞留率。",
    "按节点/专线/目的国/类目/归因五维归集六项指标，做明细层与五个归集层级闭合校验，最大绝对差必须=0。",
    "覆盖全部边界判例：期间首日订单、基准时刻闭区间送达、停留=SLA判正常、滞留=SLA+0.5h判超时、滞留= SLA判在途正常、已送达含历史超时复合判例。",
    "完成逐层复核与公式缓存校验，形成10表结构化Excel监控底稿：结论总览、运单台账、事件明细、节点判定、专线/目的国/类目监控、归因滞留统计、闭合校验、报告建议。",
]

rubrics = [
    ["监控范围与节点事件台账完整性",
     f"正确识别监控基准{SNAP.strftime('%Y-%m-%d %H:%M')}、{len(ROUTES)}条专线、{N_SHIP}票运单、{len(ALL_COUNTRIES)}个目的国、{len(CATS)}个类目、{len(NODES)}个链路节点，节点事件共{N_EVENTS}条，逐条使用事件号、运单号、节点序号/编码、到达/离开时间、SLA小时与轨迹说明建立索引，无遗漏、无重复、无串项。",
     "全链路监控的首要控制点是链路边界与事件粒度；明细池错误会导致四维判定与六层闭合全部失真。",
     "附件01任务总账；附件03节点事件台账；交付物「节点事件明细」A-U列。",
     f"事件总数{N_EVENTS}；运单{N_SHIP}票；节点事件按运单+节点序号一一对应；索引误差为0。",
     "专线/目的国/类目组合可多样化，但每票运单的节点事件必须按揽收→出口清关→干线→目的国清关→派送序完整或截至当前节点截断。",
     "漏掉事件、把运单号当事件号、把在途节点离开时间当到达时间、把270条事件误作72条或360条。"],
    ["节点停留时长与超时判定执行",
     f"逐条计算停留小时：已完成节点=（实际离开-实际到达）×24h，在途节点=（基准时刻-实际到达）×24h，保留2位小数；停留>SLA判超时，恰=SLA判正常；超时事件{TOTAL_TMO_N}条、超时率{EV_TMO_RATE * 100:.4f}%。",
     "停留时长是全部下游判定的分子来源；截断口径与恰压线处理错误会污染超时率与滞留统计。",
     "附件02停留与超时口径；附件03事件台账；交付物「节点事件明细」P-S列。",
     f"超时事件{TOTAL_TMO_N}条、事件超时率{EV_TMO_RATE * 100:.4f}%（{TOTAL_TMO_N}/{N_EVENTS}）；超时超额合计{TOTAL_EXCESS}小时。",
     "停留小时可用小时数或分钟换算但须一致；恰压线480.00h/96.00h/36.00h必须判正常；在途节点离开为空按基准时刻截断。",
     "把在途节点离开当0导致停留暴增、恰=SLA误判超时、用自然日而非小时、超额小时对非超时事件也计值。"],
    ["节点维度超时率分级判定",
     f"按5个链路节点汇总事件数/停留/超时率并分级：目的国清关IMP_CUS超时率{EV_NODE['IMP_CUS']['tmo_rate'] * 100:.4f}%与派送DLV{EV_NODE['DLV']['tmo_rate'] * 100:.4f}%判高风险节点（>20%），出口清关EXP_CUS{EV_NODE['EXP_CUS']['tmo_rate'] * 100:.4f}%判关注节点（>10%），揽收PICK与干线MAIN判正常。",
     "节点分级是瓶颈定位的直接依据；阈值边界与分母口径错误会导致整改对象错判。",
     "附件02判定阈值；交付物「节点超时判定」表。",
     f"高风险节点2个、关注节点1个、正常节点2个；节点层超时事件合计{TOTAL_TMO_N}条。",
     "超时率可用百分数或小数比率表述但须一致；恰压线阈值按低档；分母为该节点事件数。",
     "把20%阈值当≥判定、用运单数而非事件数作分母、漏掉滞留事件数与滞留货值列。"],
    ["专线/目的国/类目多维时效监控",
     f"专线维度：RT-US{EV_ROUTE['RT-US']['tmo_rate'] * 100:.4f}%与RT-ME{EV_ROUTE['RT-ME']['tmo_rate'] * 100:.4f}%判高风险专线（>15%），RT-JP/RT-SEA/RT-AU判关注专线（>10%），RT-EU判正常；目的国维度4国判高风险（>15%）、7国关注（>6%）、2国正常；类目维度3个品类超时率>12%判关注类目。",
     "多维监控回答「哪条线/哪个国家/什么货在超时」，是分层整改与资源投放的依据。",
     "附件02判定阈值；交付物「专线时效监控」「目的国时效监控」「类目时效监控」表。",
     f"高风险专线2条、关注专线3条、正常专线1条；高风险目的国4个、关注7个、正常2个；关注类目3个。",
     "各维度阈值不同不得混用；专线表须同时给出运单数与四态分布；类目仅设关注阈值无高风险档。",
     "把目的国6%阈值套用到专线、漏掉专线运单状态分布列、类目误设高风险档。"],
    ["异常归因分类与滞留统计",
     f"对{TOTAL_TMO_N}条超时事件按轨迹说明关键词归入9类异常归因，前三为{_attr_top_l}；统计各归因超时数/滞留数/滞留货值USD，时效内事件归因=NORM不计入异常结构；滞留事件{TOTAL_STUCK_N}条、滞留货值{TOTAL_STUCK_USD}美元。",
     "归因把超时事件转化为可路由的责任对象；关键词优先级与NORM口径错误会导致归因结构失真。",
     "附件05归因判定规范；交付物「异常归因与滞留统计」表。",
     f"9类归因全部覆盖；滞留货值USD={TOTAL_STUCK_USD}；滞留事件数={TOTAL_STUCK_N}。",
     "归因按说明关键词首个命中判定；NORM行保留以保证六层闭合但不参与异常占比分母语义。",
     "把NORM计入异常归因、关键词匹配顺序颠倒、滞留货值按运单去重而非按滞留事件计。"],
    ["运单状态推导与在途快照",
     f"按规则推导运单四态：无节点事件=待揽收{_n_np}票、全部完成=已送达{_n_del}票、在途且当前节点超时=超时滞留{_n_tmo}票、在途且当前节点未超时=在途正常{_n_ok}票；运单超时滞留率{STUCK_RATE_SHIP * 100:.4f}%>15%判滞留风险偏高。",
     "运单状态是滞留风险与客户时效承诺的最终口径；推导规则错误会把历史超时误判为当前滞留。",
     "附件02状态推导口径；附件04在途快照；交付物「运单监控台账」P-S列。",
     f"四态分布{_n_del}/{_n_ok}/{_n_tmo}/{_n_np}；超时滞留率{STUCK_RATE_SHIP * 100:.4f}%。",
     "在途正常票可含历史超时事件，状态仍判在途正常；待揽收票无节点事件。",
     "把任一历史超时等同超时滞留、把待揽收当在途、状态分布合计不等于{N_SHIP}。"],
    ["归集闭合校验与勾稽验证",
     "节点事件数、停留小时合计、超时事件数、超时超额小时合计、滞留事件数、滞留货值USD六项指标在明细层、节点层、专线层、目的国层、类目层、归因层六个归集层级逐级加总，最大绝对差必须=0。",
     "六层闭合是底稿可信度的门禁；任一层级差异非零说明归集口径或明细存在缺漏。",
     "附件05归集规范；交付物「归集闭合校验」表。",
     f"六指标×六层级全部闭合，最大绝对差0；明细层事件数{N_EVENTS}、停留合计{TOTAL_DWELL}小时、超时{TOTAL_TMO_N}条、滞留货值{TOTAL_STUCK_USD}美元。",
     "归因层含NORM行保证事件数闭合；金额/小时差异容差0.005，计数差异必须=0。",
     "只校验事件数不校验金额、归因层漏掉NORM导致事件数不闭合、差异行判定写反。"],
    ["边界判例与恰压线处理",
     f"覆盖全部判例：{B_SIDS['B1_order_first_day']}订单=2026-10-01期间首日；{B_SIDS['B2_deliver_at_snap']}派送离开=基准时刻判已送达；{B_SIDS['B3_dwell_eq_sla']}停留恰=480.00h=SLA判正常；{B_SIDS['B4_current_over_by_half']}停留恰=96.50h=SLA+0.5h判超时滞留；{B_SIDS['B5_current_eq_sla']}停留恰=36.00h=SLA判在途正常；{_dw_tmo['sid']}已送达含{_dw_tmo['n_timeout']}条历史超时。",
     "边界判例是口径正确性的试金石；恰压线方向判反或闭区间处理错误会直接判FAIL。",
     "附件02精度与边界；交付物「运单监控台账」「节点事件明细」相关行。",
     "6个判例全部命中且判定方向正确；恰=SLA一律判正常/在途正常。",
     "允许用等价时间表达（如分钟/天换算）但判定方向不得改变；判例运单号可不同但判例类型必须齐全。",
     "恰压线判超时、基准时刻离开误判在途、历史超时污染当前状态判定。"],
    ["交付物结构、真实公式与可复算性",
     f"交付物须为10表结构化Excel底稿（监控结论总览/运单监控台账/节点事件明细/节点超时判定/专线时效监控/目的国时效监控/类目时效监控/异常归因与滞留统计/归集闭合校验/监控报告与建议），关键汇总、逐条事件判定、各层分级、闭合差异使用真实Excel公式并保留可回读缓存值。",
     "真实公式+缓存是可审计复算的硬要求；纯数值粘贴无法支撑逐条证据链复核。",
     "交付物全部工作表；tmp/stats.json公式统计。",
     f"公式单元格{formula_nodes}个、缓存回读零误差、语义复核零误差。",
     "允许调整列顺序与表格版式，但判定口径、阈值、闭合层级不得改变。",
     "关键汇总写死数值无公式、公式无缓存值、工作表缺失或表名不符。"],
    ["跨境节点监控治理建议与核算纪律（加分项）",
     "提出至少1条基于实算结果的执行建议，如目的国清关节点专项加密单证预审、派送节点末端网点人力与爆仓预警、高风险专线RT-US/RT-ME评估快船直飞替代、高风险目的国清关高峰预排单证、关注类目复核干线配载。",
     "加分项考察把监控底稿转化为节点时效治理动作的能力。",
     "交付物「监控报告与建议」表。",
     "建议必须引用具体节点、专线、目的国、类目、超时率或滞留货值，不得空泛。",
     "允许等价建议，如按归因路由至揽收/清关/干线/派送专项组闭环。",
     "只复述总数、无数据支撑，或建议忽略SLA与阈值约束——不构成加分。"],
]

spec = {
    "tid": TID,
    "s2": "国际履约工作流",
    "s3": "监控跨境物流节点",
    "industry": "零售电商",
    "meta_hit": False,
    "skill_desc": "",
    "roles": "",
    "ability_options": "",
    "ability": "待领题后按平台技能能力选项勾选（spec-pending）",
    "ability_pick": [],
    "qualification": "9年以上跨境电商国际物流与节点监控经验，主导过多专线跨境订单全链路节点监控体系建设、节点SLA与超时率分级判定、滞留统计与异常归因、归集闭合校验；熟悉揽收/出口清关/干线/目的国清关/派送五段链路口径、各国清关与末端派送规则、承运商轨迹事件结构，能够把跨境物流异常转化为可审计的监控工作底稿。",
    "prompt": prompt,
    "attach_list": "附件01_跨境物流节点监控任务总账.xlsx；附件02_节点SLA与时效阈值判定规范.xlsx；附件03_跨境运单节点事件台账.xlsx；附件04_跨境运单清单与在途快照.xlsx；附件05_异常归因与滞留判定规范.xlsx",
    "long_attach1": "5份附件分别承载全链路节点监控任务总账与期间口径、节点SLA矩阵与超时/分级判定阈值、270条结构化节点事件台账、72票运单清单与在途快照、9类异常归因与滞留判定规范。节点监控必须跨附件关联事件时间事实、专线SLA、判定阈值、归因关键词规则和归集口径，缺少任一附件都无法唯一复算停留时长、超时判定、四维分级、归因结构或六层闭合校验，因此必须作为长附件提供。",
    "steps": steps,
    "golden": golden,
    "deliverable": "棉朵BloomBaby_跨境物流全链路节点监控底稿.xlsx",
    "long_attach2": "理想回复附件是完整Excel节点监控底稿，内含270条节点事件的逐条停留/超时/状态复算、五节点+四维分级判定、9类异常归因与滞留统计、72票运单四态推导、六项指标六层闭合校验和6个边界判例，并使用真实公式与缓存值支撑复算；仅文本回复无法承载逐条证据链、SUMIFS/COUNTIFS复核、时间截断判定和货值勾稽，因此必须提供。",
    "rubrics": rubrics,
    "online": False,
    "difficulty": "high",
    "position": "跨境物流监控专员",
}
json.dump(spec, open(os.path.join(TMP, "spec.json"), "w", encoding="utf-8"),
          ensure_ascii=False, indent=1)
print("spec.json written")

# ============================================================
# 十六、TASK.md 与 docs/tasks 档案
# ============================================================
TODAY = date.today().isoformat()
ability_text = "待领题后按平台技能能力选项勾选（spec-pending）"
task_md = f'''---
title: 监控跨境物流节点 题目卡片
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 监控跨境物流节点 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 国际履约工作流 |
| 三级Skill | 监控跨境物流节点 |
| 对应岗位 | 待领取后回填（P2，meta_hit=false） |
| 状态 | 待领取 |
| 能力选择 | {ability_text} |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10条为加分项） |
| 豆包实验 | 未实测 |

## 场景

棉朵BloomBaby（棉朵（上海）母婴科技有限公司）跨境物流监控组：对 6 条跨境专线 {N_SHIP} 票跨境运单在监控基准时刻 {SNAP.strftime('%Y-%m-%d %H:%M')} 的揽收/出口清关/干线/目的国清关/派送五段全链路节点做监控。任务链路为节点事件台账核验→停留时长与超时判定→节点/专线/目的国/类目四维分级→9 类异常归因与滞留统计→运单四态推导→六项指标六层闭合校验→恰压线边界判例→10 表结构化 Excel 监控底稿。

meta 说明：本题为 wave_74 P2（T3），`skill_desc/roles/ability_options` 留空，`ability` 使用占位串，`ability_pick=[]`，`meta_hit=false`。领题后按平台实际能力选项回填 `tmp/form_extra.json`。

## 场景区隔

- 本题是**跨境物流全链路节点监控**（揽收/出口清关/干线/目的国清关/派送五段、节点超时判定、滞留统计、9 类异常归因），与同波 T4 `7709037534777626409` 的**清关节点专项监控**（仅出口/进口 2 个关务节点，单证齐备性、查验滞留阈值、HS 编码归类复核）区隔：本题覆盖全链路五节点与异常归因路由，T4 只做清关专项度量。
- 与同波 T5/T6（清关异常识别/目的国清关拒收）也不同：本题是监控度量与分级底稿，不做异常原因四分类识别或拒收退运成本测算。

## 关键数字（tmp/stats.json 实算）

- 监控规模：6 条专线（北美/欧洲/东南亚/中东/日韩/澳洲）、{N_SHIP} 票运单、{len(ALL_COUNTRIES)} 个目的国、{len(CATS)} 个类目、{len(NODES)} 个链路节点、{N_EVENTS} 条节点事件、订单窗口 2026-10-01~2026-12-02。
- 超时：超时事件 {TOTAL_TMO_N} 条、事件超时率 {EV_TMO_RATE * 100:.4f}%；超时超额合计 {TOTAL_EXCESS} 小时；全链路总停留 {TOTAL_DWELL} 小时。
- 滞留：滞留事件 {TOTAL_STUCK_N} 条、滞留货值 {TOTAL_STUCK_USD} 美元；运单超时滞留率 {STUCK_RATE_SHIP * 100:.4f}%（>15% 判滞留风险偏高）。
- 运单状态：已送达 {_n_del}、在途正常 {_n_ok}、超时滞留 {_n_tmo}、待揽收 {_n_np}。
- 节点判定：高风险 {_hi_nodes_l}；关注 {_mid_nodes_l}；正常 {_norm_nodes_l}。
- 专线判定：高风险 {_hi_routes_l}；关注 {_mid_routes_l}；正常 {_norm_routes_l}。
- 目的国判定：高风险 {_hi_ctys_l}；关注 {_mid_ctys_l}；正常 {_norm_ctys_l}。
- 类目判定：关注 {_hi_cats_l}；正常 {_norm_cats_l}。
- 归因：9 类异常归因全部覆盖，前三 {_attr_top_l}；NORM（时效内）不计入异常结构。
- 闭合校验：六项指标×六层级全部闭合，最大绝对差 0。
- 交付物公式：{formula_nodes} 个公式单元格，OOXML 缓存值回读零误差，语义复核零误差。

## 产物清单

- `attachments/`（5）：附件01_跨境物流节点监控任务总账.xlsx、附件02_节点SLA与时效阈值判定规范.xlsx、附件03_跨境运单节点事件台账.xlsx、附件04_跨境运单清单与在途快照.xlsx、附件05_异常归因与滞留判定规范.xlsx
- `deliverables/`（1）：棉朵BloomBaby_跨境物流全链路节点监控底稿.xlsx（10表，真实Excel公式+OOXML缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- `attempt_input/`：不创建
'''
open(os.path.join(PKG, "TASK.md"), "w", encoding="utf-8").write(task_md)

doc_md = f'''---
title: 监控跨境物流节点 题目档案
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 监控跨境物流节点

## 基本信息

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 国际履约工作流 |
| 三级Skill | 监控跨境物流节点 |
| 场景 | 棉朵BloomBaby 6条跨境专线72票运单全链路节点监控：揽收/出口清关/干线/目的国清关/派送五段270条节点事件的停留时长实算、超时判定、四维分级、9类异常归因与滞留统计、六项指标六层闭合校验，输出10表结构化Excel监控底稿 |
| 状态 | 待领取（答案包已生成） |
| 提交通道 | Xpert mark-v3 表单（豆包区实测回填 → 暂存 → 提交 → 「已完成全部题目」验证） |

## 作答配置

- 能力选择：待领题后按平台技能能力选项勾选（spec-pending）。
- meta_hit=false：`skill_desc/roles/ability_options` 留空，`ability` 使用占位串，`ability_pick=[]`。领题后按平台实际能力选项回填。
- 难度：高；联网：否；联网时限：否。
- Rubric：10 条（rubrics10 为加分项，见 answer.json 评分标准分组）。

## 场景区隔

- 本题（T3）是**跨境物流全链路节点监控**：揽收/出口清关/干线/目的国清关/派送五段全节点、节点超时判定（停留>SLA，恰压线判正常）、滞留统计、9 类异常归因路由。
- T4 `7709037534777626409` 是**清关节点专项监控**：只覆盖出口/进口 2 个关务节点，做单证齐备性分级、查验滞留阈值、HS 编码归类复核与节点时效，不含揽收/干线/派送节点与异常归因分类。
- T5/T6 为清关异常识别与目的国清关拒收专项，本题不做异常原因识别或拒运成本测算。

## 关键数字（tmp/stats.json 实算）

- 规模：6 专线、72 运单、13 目的国、7 类目、5 节点、270 事件；订单窗口 2026-10-01~2026-12-02；基准时刻 2026-12-03 12:00。
- 超时：36 条（13.3333%）、超额 {TOTAL_EXCESS} 小时；总停留 {TOTAL_DWELL} 小时。
- 滞留：36 条滞留事件、滞留货值 {TOTAL_STUCK_USD} 美元；运单超时滞留率 {STUCK_RATE_SHIP * 100:.4f}%。
- 状态：已送达{_n_del}/在途正常{_n_ok}/超时滞留{_n_tmo}/待揽收{_n_np}。
- 节点：IMP_CUS {EV_NODE['IMP_CUS']['tmo_rate'] * 100:.4f}%、DLV {EV_NODE['DLV']['tmo_rate'] * 100:.4f}% 高风险；EXP_CUS {EV_NODE['EXP_CUS']['tmo_rate'] * 100:.4f}% 关注。
- 专线：RT-US {EV_ROUTE['RT-US']['tmo_rate'] * 100:.4f}%、RT-ME {EV_ROUTE['RT-ME']['tmo_rate'] * 100:.4f}% 高风险。
- 目的国：泰国/美国/阿联酋/日本 4 国高风险；7 国关注；德国/新加坡正常。
- 类目：APPAREL/CARE/DIAPER 3 个关注（>12%）。
- 归因：WX 11、DOC 7、CUS_HOLD 6 为前三；9 类全覆盖。
- 闭合：六项×六层最大绝对差 0；公式 {formula_nodes} 个、缓存零误差。

## 边界判例

- {B_SIDS['B1_order_first_day']}：订单日期=2026-10-01 期间首日。
- {B_SIDS['B2_deliver_at_snap']}：派送离开=基准时刻，闭区间判已送达。
- {B_SIDS['B3_dwell_eq_sla']}：干线停留恰=480.00h=SLA，判正常。
- {B_SIDS['B4_current_over_by_half']}：滞留停留恰=96.50h=SLA+0.5h，判超时滞留。
- {B_SIDS['B5_current_eq_sla']}：滞留停留恰=36.00h=SLA，判在途正常。
- {_dw_tmo['sid']}：已送达但链路含{_dw_tmo['n_timeout']}条历史超时事件，状态仍判已送达。

## 产物清单

| 目录 | 文件 |
|---|---|
| `attachments/` | 附件01_跨境物流节点监控任务总账.xlsx, 附件02_节点SLA与时效阈值判定规范.xlsx, 附件03_跨境运单节点事件台账.xlsx, 附件04_跨境运单清单与在途快照.xlsx, 附件05_异常归因与滞留判定规范.xlsx |
| `deliverables/`（GT） | 棉朵BloomBaby_跨境物流全链路节点监控底稿.xlsx（10表：监控结论总览/运单监控台账/节点事件明细/节点超时判定/专线时效监控/目的国时效监控/类目时效监控/异常归因与滞留统计/归集闭合校验/监控报告与建议，含真实Excel公式与OOXML缓存值） |
| `tmp/` | spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js |

## 生成与验证记录

- `python3 -B answers/{TID}/tmp/gen_data.py`
- `python3 -B tmp/package_template/build_form_assets.py answers/{TID}/tmp/spec.json`
- `python3 -B tmp/qa_package.py answers/{TID}`
- 豆包实验：未实测，待领取后按 SUBMISSION_SOP 执行。
'''
doc_dir = os.path.join(ROOT, "docs", "tasks")
os.makedirs(doc_dir, exist_ok=True)
doc_path = os.path.join(doc_dir, f"{TID}.md")
open(doc_path, "w", encoding="utf-8").write(doc_md)
print("TASK.md + docs/tasks written")

# ============================================================
# 十七、禁用品牌词扫描（xlsx 内部 XML + 全部文本产物）
# ============================================================
BANNED = ["朵" + "芽", "Do" + "oya", "do" + "oya", "乐" + "购" + "优" + "品"]
def scan_forbidden():
    hits, paths = [], []
    for base, dirs, files in os.walk(PKG):
        dirs[:] = [d for d in dirs if d != "__pycache__"]
        for fn in files:
            paths.append(os.path.join(base, fn))
    if os.path.exists(doc_path):
        paths.append(doc_path)
    for p in dict.fromkeys(paths):
        if p.endswith(".xlsx"):
            with zipfile.ZipFile(p) as z:
                text = "\n".join(z.read(n).decode("utf-8", "ignore")
                                for n in z.namelist() if n.endswith(".xml"))
        else:
            text = open(p, encoding="utf-8", errors="ignore").read()
        for word in BANNED:
            if word in text:
                hits.append((os.path.relpath(p, PKG), word))
    return hits

brand_hits = scan_forbidden()
assert not brand_hits, brand_hits
stats["banned_hits"] = brand_hits
stats["assertions"]["banned_token_scan_clean"] = True
assert all(stats["assertions"].values())
with open(os.path.join(TMP, "stats.json"), "w", encoding="utf-8") as f:
    json.dump(stats, f, ensure_ascii=False, indent=2, default=str)
print("stats.json written; assertions all pass")
print("ALL DONE")
