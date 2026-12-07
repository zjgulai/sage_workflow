#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037538740145961 退货逆向履约工作流 > 核验退货物流信息（P2，meta_hit=false）
场景：棉朵BloomBaby 逆向物流单证核验——核验批次 RB2026-0415（核验基准日 2026-04-15），
      对 240 条退货物流单做退货单号/承运商/轨迹节点/签收信息四要素核验，
      识别信息缺失/单证不符/丢件/超时/轨迹断点五类异常，判定补录与升级流程；
      交叉核验 RMA 授权清单 260 条（已授权/已取消/已拒绝、应发未发、金额一致性）。
产出：attachments/ 5 份 xlsx + deliverables/ 1 份含真实 Excel 公式与 OOXML 缓存值的 xlsx + tmp/stats.json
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

TID = "7709037538740145961"
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
TMP = HERE
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ENTITY = "棉朵BloomBaby"
LEGAL_ENTITY = "棉朵（上海）母婴科技有限公司"
WAREHOUSE = "棉朵BloomBaby青浦退货仓"
BATCH_ID = "RB2026-0415"
BATCH_START = date(2026, 3, 16)
BATCH_END = date(2026, 4, 14)
CUTOFF = date(2026, 4, 15)
RETURNS_TOTAL = 240
RMA_TOTAL = 260
BREAK_GAP_H = 48          # 相邻轨迹节点间隔断点阈值（小时，>48 判定断点）
LOST_STALL_D = 5          # 未签收末节点停滞丢件阈值（天，>5 判定丢件嫌疑）
SIGN_TYPES = ["本人签收", "家人代收", "快递柜签收", "驿站代收"]
CATEGORIES = ["纸尿裤与湿巾", "喂养用品", "婴童洗护", "寝居用品", "出行用品", "棉品服饰", "益智玩具", "孕产用品"]
REASONS = ["七天无理由退货", "商品质量问题", "发错商品", "尺码不合适", "不喜欢/效果不符", "临期/破损退货"]

# 承运商：代码, 名称, 运单号前缀, 揽收→签收时效上限h, 丢件赔付倍数(按运费)
CARRIERS = [
    ("SF", "顺丰速运", "SF", 72, Decimal("2.0")),
    ("JD", "京东物流", "JD", 96, Decimal("2.5")),
    ("YT", "圆通速递", "YT", 120, Decimal("3.0")),
    ("ZT", "中通快递", "ZT", 120, Decimal("3.0")),
    ("MB", "自有物流", "MB", 96, Decimal("1.5")),
]
CARRIER_BY_NAME = {c[1]: c for c in CARRIERS}
CARRIER_NAMES = [c[1] for c in CARRIERS]
HUBS = ["上海转运中心", "杭州转运中心", "南京转运中心", "苏州分拨中心", "无锡分拨中心", "合肥分拨中心"]
LOC = {
    "揽收": "客户寄件地",
    "干线发出": "寄件地揽收点",
    "干线到达": "干线转运中心",
    "目的地网点": "青浦区派送网点",
    "派送中": "同城干线运输",
    "已签收": WAREHOUSE,
}
ANOMALY_TYPES = ["信息缺失", "单证不符", "丢件", "超时", "轨迹断点"]
ESC_MATRIX = [
    # 异常类型, 升级层级, 责任方, 处理时限h, 处理动作
    ("信息缺失", "L1客服补录", "客服售后专员", 24, "补录缺失字段并回传承运商核实"),
    ("单证不符", "L2履约核实", "逆向履约专员", 48, "核实授权状态/单号/承运商，确认是否拦截退货"),
    ("丢件", "L3异常升级", "逆向履约主管", 24, "启动承运商丢件核查与赔付流程，抚慰客户"),
    ("超时", "L2时效督办", "逆向物流专员", 48, "承运商时效核查，超2倍SLA启动时效索赔"),
    ("轨迹断点", "L1轨迹核实", "逆向物流专员", 48, "向承运商核实断点区间轨迹，恢复节点更新"),
]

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
EPOCH = datetime(1899, 12, 30)

DATE_FMT = "yyyy-mm-dd"
DT_FMT = "yyyy-mm-dd hh:mm"
INT_FMT = "#,##0"
NUM2_FMT = "#,##0.00"
NUM1_FMT = "#,##0.0"
RATIO4_FMT = "0.0000"
RATIO6_FMT = "0.000000"
PCT6_FMT = "0.000000%"


def D(x):
    return Decimal(str(x))


def q1(x):
    return Decimal(x).quantize(Decimal("0.1"), rounding=ROUND_HALF_UP)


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


def excel_serial_full(d):
    if isinstance(d, date) and not isinstance(d, datetime):
        d = datetime.combine(d, datetime.min.time())
    return (d - EPOCH).total_seconds() / 86400.0


def dt(x):
    return datetime.combine(x, datetime.min.time()) if isinstance(x, date) and not isinstance(x, datetime) else x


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
    """回读公式与缓存值，要求零误差（日期缓存按完整 Excel serial 比对）。"""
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
        if isinstance(exp, (int, float)) and isinstance(cval, (int, float)) and not isinstance(cval, bool):
            if abs(float(cval) - float(exp)) > 1e-6:
                errors.append(f"{sheet}!{coord} 缓存 {cval!r} != {exp!r}")
        elif isinstance(exp, (int, float)) and isinstance(cval, (datetime, date)):
            if abs(excel_serial_full(cval) - float(exp)) > 1e-6:
                errors.append(f"{sheet}!{coord} 缓存 {cval!r} != Excel serial {exp!r}")
        elif cval != exp:
            errors.append(f"{sheet}!{coord} 缓存 {cval!r} != {exp!r}")
    return errors


# ============================================================
# 二、退货物流数据生成（RMA清单 + 物流明细 + 轨迹节点）
# ============================================================
rng = random.Random(20260415)
SIGNED_POOL = [
    ["揽收", "干线发出", "干线到达", "目的地网点", "派送中", "已签收"],
    ["揽收", "干线发出", "干线到达", "派送中", "已签收"],
    ["揽收", "干线发出", "目的地网点", "派送中", "已签收"],
]
UNSIGNED_POOL = [
    ["揽收", "干线发出", "干线到达", "目的地网点", "派送中"],
    ["揽收", "干线发出", "干线到达", "目的地网点"],
    ["揽收", "干线发出", "干线到达", "派送中"],
]


def carrier_of(idx):
    return CARRIERS[idx % len(CARRIERS)]


def rma_id(n):
    return f"RT2026-{n:04d}"


def order_id(n):
    return f"SO2026-{300000 + n:06d}"


def tracking_no(carrier, idx, force_len10=False, force_bad=False):
    code, name, prefix, sla, mult = carrier
    if force_bad == "unknown_prefix":
        return "XX" + "".join(str((idx * 7 + k) % 10) for k in range(10))
    digits = 8 if force_len10 else 10
    return prefix + "".join(str((idx * 13 + k * 7 + 3) % 10) for k in range(digits))


def amount_of(idx):
    return q2(Decimal("39.90") + Decimal((idx * 37 + 11) % 560) + Decimal((idx * 7) % 90) / D(100))


def freight_of(idx):
    return q2(Decimal("6.80") + Decimal((idx * 13 + 5) % 148) / D(10))


def hub_for(idx):
    return HUBS[idx % len(HUBS)]


def gen_chain(t_pick, types, gaps, sign_type=None):
    """由节点类型序列与间隔小时生成节点列表；末节点时间=签收时间（若已签收）。"""
    nodes = []
    t = t_pick
    for i, typ in enumerate(types):
        if i > 0:
            t = t + timedelta(hours=gaps[i - 1])
        nodes.append(dict(type=typ, time=t, loc=(WAREHOUSE if typ == "已签收" else hub_for(i + len(types)))))
    return nodes


def gaps_normal(n, lo=6.0, hi=26.0):
    return [round(rng.uniform(lo, hi), 1) for _ in range(n)]


def build_return(idx, rid, anomaly, carrier, rng):
    """生成单条退货物流记录（含节点）。anomaly ∈ 正常/信息缺失/单证不符/丢件/超时/轨迹断点。"""
    code, name, prefix, sla_h, mult = carrier
    sla_d = sla_h / 24.0
    # ---- 退货时间/揽收时间基准 ----
    created = BATCH_START + timedelta(days=(idx * 7 + idx // 3) % 30)
    rec = dict(idx=idx, rid=rid, oid=order_id(idx), cat=CATEGORIES[idx % 8],
               qty=1 + idx % 3, amount=amount_of(idx), freight=freight_of(idx),
               carrier=name, carrier_code=code, prefix=prefix, sla_h=sla_h, mult=mult,
               created=created, nodes=[], sign_time=None, sign_type="", anomaly=anomaly,
               missing_fields=[], doc_issue="")

    signed = anomaly not in ("丢件",) and not (anomaly == "超时" and idx % 3 == 2) \
        and not (anomaly == "信息缺失" and idx % 5 == 3)
    # ---- 按异常类型构造轨迹 ----
    if anomaly == "丢件":
        signed = False
        # 末节点停滞 >5 天
        last_off = rng.uniform(LOST_STALL_D * 24 + 6, LOST_STALL_D * 24 + 70)
        last_t = datetime.combine(CUTOFF, datetime.min.time()) - timedelta(hours=last_off)
        types = UNSIGNED_POOL[idx % 3][:4] if idx % 2 else UNSIGNED_POOL[(idx + 1) % 3][:3]
        types = [t for t in types if t != "已签收"]
        ngap = len(types) - 1
        gaps = gaps_normal(ngap, 8, 30)
        total = sum(gaps)
        t_pick = last_t - timedelta(hours=total)
        nodes = gen_chain(t_pick, types, gaps)
    elif anomaly == "超时":
        # 一半已签收超时、一半未签收超时（在途但超过SLA）
        if idx % 3 == 2:
            signed = False
            stall_off = rng.uniform(20, 90)          # 末节点距今 <5天 → 非丢件
            last_t = datetime.combine(CUTOFF, datetime.min.time()) - timedelta(hours=stall_off)
            types = UNSIGNED_POOL[idx % 3]
            ngap = len(types) - 1
            span_min = sla_h + rng.uniform(10, 45)   # 揽收→基准日 > SLA
            gaps = gaps_normal(ngap, 8, 30)
            total = sum(gaps)
            need = span_min - stall_off             # total span 需 >= need
            if total < need:
                gaps[-1] += need - total + rng.uniform(2, 8)
            t_pick = last_t - timedelta(hours=sum(gaps))
            nodes = gen_chain(t_pick, types, gaps)
        else:
            signed = True
            types = SIGNED_POOL[idx % 3]
            ngap = len(types) - 1
            # 前 ngap-1 个正常间隔，末间隔补足到 SLA+over，保证总耗时>SLA且末间隔为正
            gaps = gaps_normal(ngap - 1, 6, 20)
            target = sla_h + rng.uniform(10, 45)
            last_gap = round(target - sum(gaps), 1)
            assert last_gap > 4, (rid, last_gap, sla_h)
            gaps.append(last_gap)
            t_pick = datetime.combine(created, datetime.min.time()) + timedelta(days=1, hours=rng.uniform(0, 8))
            nodes = gen_chain(t_pick, types, gaps)
    elif anomaly == "轨迹断点":
        # 全部已签收且总耗时<SLA：一个间隔>48h，其余间隔按 SLA 收紧
        signed = True
        types = SIGNED_POOL[idx % 3]
        ngap = len(types) - 1
        k = rng.randrange(ngap)
        per_hi = min(14.0, max(4.0, (sla_h - 56.0) / max(ngap - 1, 1)))
        gaps = [round(rng.uniform(3.5, per_hi), 1) for _ in range(ngap)]
        others_sum = sum(g for j, g in enumerate(gaps) if j != k)
        gap_big = round(sla_h - others_sum - rng.uniform(2, 6), 1)
        assert gap_big > BREAK_GAP_H, (rid, gap_big, sla_h, others_sum)
        gaps[k] = gap_big
        t_pick = datetime.combine(created, datetime.min.time()) + timedelta(days=1, hours=rng.uniform(0, 6))
        nodes = gen_chain(t_pick, types, gaps)
        total_h = (nodes[-1]["time"] - nodes[0]["time"]).total_seconds() / 3600
        assert total_h < sla_h, (rid, total_h, sla_h)
    elif anomaly == "信息缺失" and idx % 5 == 0:
        # 承运商缺失：轨迹正常，签收信息按 idx 奇偶给
        signed = idx % 2 == 1
        types = SIGNED_POOL[idx % 3] if signed else UNSIGNED_POOL[idx % 3]
        ngap = len(types) - 1
        gaps = gaps_normal(ngap, 8, 26)
        t_pick = datetime.combine(created, datetime.min.time()) + timedelta(days=1, hours=rng.uniform(0, 6))
        nodes = gen_chain(t_pick, types, gaps)
        rec["missing_fields"].append("承运商")
        rec["carrier"] = ""
        rec["carrier_code"] = ""
        rec["prefix"] = ""
    elif anomaly == "信息缺失" and idx % 5 == 1:
        # 运单号缺失：承运商保留，轨迹正常
        signed = idx % 2 == 0
        types = SIGNED_POOL[idx % 3] if signed else UNSIGNED_POOL[idx % 3]
        ngap = len(types) - 1
        gaps = gaps_normal(ngap, 8, 26)
        t_pick = datetime.combine(created, datetime.min.time()) + timedelta(days=1, hours=rng.uniform(0, 6))
        nodes = gen_chain(t_pick, types, gaps)
        rec["missing_fields"].append("退货物流单号")
        rec["tracking"] = ""
    elif anomaly == "信息缺失" and idx % 5 in (2, 3):
        # 轨迹节点不足：0-2 个节点
        nn = idx % 3  # 0,1,2
        if nn == 0:
            nodes = []
        else:
            types = ["揽收"] + (["干线发出"] if nn == 2 else [])
            gaps = gaps_normal(len(types) - 1, 8, 24)
            t_pick = datetime.combine(created, datetime.min.time()) + timedelta(days=1, hours=rng.uniform(0, 6))
            nodes = gen_chain(t_pick, types, gaps)
        rec["missing_fields"].append("轨迹节点")
    elif anomaly == "信息缺失" and idx % 5 == 4:
        # 签收信息部分缺失：签收时间/签收类型只填一项
        signed = idx % 2 == 0
        types = SIGNED_POOL[idx % 3] if signed else UNSIGNED_POOL[idx % 3]
        ngap = len(types) - 1
        gaps = gaps_normal(ngap, 8, 26)
        t_pick = datetime.combine(created, datetime.min.time()) + timedelta(days=1, hours=rng.uniform(0, 6))
        nodes = gen_chain(t_pick, types, gaps)
        rec["missing_fields"].append("签收信息")
        rec["sign_partial"] = idx % 2  # 0=有时间无类型, 1=有类型无时间
    else:
        # 正常 / 单证不符（字段完整，签收状态按 idx 决定）
        signed = idx % 4 != 3  # 约 75% 已签收，25% 在途正常
        types = SIGNED_POOL[idx % 3] if signed else UNSIGNED_POOL[idx % 3]
        ngap = len(types) - 1
        gaps = gaps_normal(ngap, 7, 24)
        # 未签收在途：揽收距今 < SLA，末节点近期（重试直到 elapsed<SLA 且停滞<5天）
        if not signed:
            nodes = []
            for _try in range(30):
                last_off = rng.uniform(3, min(30, sla_h * 0.35))
                gaps = gaps_normal(ngap, 5, 15)
                last_t = datetime.combine(CUTOFF, datetime.min.time()) - timedelta(hours=last_off)
                t_pick = last_t - timedelta(hours=sum(gaps))
                elapsed_h = (datetime.combine(CUTOFF, datetime.min.time()) - t_pick).total_seconds() / 3600
                if elapsed_h < sla_h * 0.9:
                    break
            else:
                raise AssertionError((rid, "unsigned normal cannot fit SLA", sla_h))
            nodes = gen_chain(t_pick, types, gaps)
            assert elapsed_h < sla_h, (rid, elapsed_h, sla_h)
        else:
            t_pick = datetime.combine(created, datetime.min.time()) + timedelta(days=1, hours=rng.uniform(0, 8))
            for _try in range(30):
                gaps = gaps_normal(ngap, 5, 15)
                nodes = gen_chain(t_pick, types, gaps)
                total_h = (nodes[-1]["time"] - nodes[0]["time"]).total_seconds() / 3600
                if total_h < sla_h * 0.88:
                    break
            else:
                raise AssertionError((rid, "signed normal cannot fit SLA", sla_h))
    rec["nodes"] = nodes
    if nodes:
        rec["pickup"] = nodes[0]["time"]
        rec["last_node"] = nodes[-1]
        rec["node_count"] = len(nodes)
        rec["last_type"] = nodes[-1]["type"]
        rec["last_time"] = nodes[-1]["time"]
    else:
        rec["pickup"] = None
        rec["last_node"] = None
        rec["node_count"] = 0
        rec["last_type"] = ""
        rec["last_time"] = None
    # ---- 签收信息 ----
    is_signed_node = bool(nodes) and nodes[-1]["type"] == "已签收"
    partial = rec.get("sign_partial")
    if is_signed_node and anomaly != "信息缺失":
        rec["sign_time"] = nodes[-1]["time"]
        rec["sign_type"] = SIGN_TYPES[idx % 4]
    elif anomaly == "信息缺失" and partial == 0:
        # 有签收时间无签收类型
        if nodes and nodes[-1]["type"] == "已签收":
            rec["sign_time"] = nodes[-1]["time"]
        else:
            rec["sign_time"] = datetime.combine(CUTOFF, datetime.min.time()) - timedelta(hours=30)
        rec["sign_type"] = ""
    elif anomaly == "信息缺失" and partial == 1:
        # 有签收类型无签收时间（末节点未签收）
        rec["sign_time"] = None
        rec["sign_type"] = SIGN_TYPES[idx % 4]
    elif anomaly == "信息缺失" and "签收信息" in rec["missing_fields"] and partial is None:
        pass
    return rec


# ---- 组装 240 条物流记录 ----
# A组：RMA 0001-0230 已授权匹配（230条）；B组：RMA 0231-0236 非已授权（6条）；C组：清单外 RT2026-0261~0264（4条）
# A组内异常分布：正常145、信息缺失28、丢件18、超时22、断点14、单证不符3（运单号格式）=230
quota = (["正常"] * 145 + ["信息缺失"] * 28 + ["丢件"] * 18 + ["超时"] * 22 + ["轨迹断点"] * 14
         + ["单证不符"] * 3)
rng.shuffle(quota)
assert len(quota) == 230

returns = []
for i in range(230):
    rid = rma_id(i + 1)  # RT2026-0001..0230
    anomaly = quota[i]
    carrier = carrier_of(i)
    rec = build_return(i, rid, anomaly, carrier, rng)
    # 单证不符-格式判例：3 条运单号前缀非法/与承运商不一致/签收节点不实（按出现顺序轮换）
    if anomaly == "单证不符":
        k = sum(1 for x in returns if x["anomaly"] == "单证不符")
        if k == 0:
            rec["tracking"] = tracking_no(carrier, i, force_bad="unknown_prefix")
            rec["doc_issue"] = "bad_prefix"
        elif k == 1:
            # 前缀与承运商不一致：用其他承运商前缀
            other = CARRIERS[(i + 2) % 5]
            rec["tracking"] = other[2] + "".join(str((i * 11 + j * 5 + 1) % 10) for j in range(10))
            rec["doc_issue"] = "prefix_mismatch"
        else:
            # 恰10位合法单号 + 最新节点已签收但签收时间缺失（签收节点不实）
            # 需最新节点=已签收，故强制重建已签收链
            rec["tracking"] = tracking_no(carrier, i, force_len10=True)
            rec["doc_issue"] = "sign_node_inconsistent"
            types = SIGNED_POOL[i % 3]
            ngap = len(types) - 1
            t_pick = datetime.combine(rec["created"], datetime.min.time()) + timedelta(days=1, hours=rng.uniform(0, 6))
            for _try in range(20):
                gaps = gaps_normal(ngap, 5, 13)
                nodes = gen_chain(t_pick, types, gaps)
                total_h = (nodes[-1]["time"] - nodes[0]["time"]).total_seconds() / 3600
                if total_h < rec["sla_h"] * 0.92:
                    break
            else:
                raise AssertionError((rid, "sign_node_inconsistent chain"))
            rec["nodes"] = nodes
            rec["pickup"] = nodes[0]["time"]
            rec["last_node"] = nodes[-1]
            rec["node_count"] = len(nodes)
            rec["last_type"] = nodes[-1]["type"]
            rec["last_time"] = nodes[-1]["time"]
            rec["sign_time"] = None
            rec["sign_type"] = ""
    if rec.get("tracking") is None:
        rec["tracking"] = tracking_no(carrier, i)
    returns.append(rec)

# B组：0231-0236（RMA 在册但状态=已取消/已拒绝）→ 单证不符
for j in range(6):
    idx = 230 + j
    rid = rma_id(231 + j)
    carrier = carrier_of(idx)
    rec = build_return(idx, rid, "单证不符", carrier, rng)
    rec["tracking"] = tracking_no(carrier, idx)
    rec["doc_issue"] = "rma_not_authorized"
    returns.append(rec)

# C组：0261-0264（不在 RMA 清单）→ 单证不符
for j in range(4):
    idx = 236 + j
    rid = rma_id(261 + j)
    carrier = carrier_of(idx)
    rec = build_return(idx, rid, "单证不符", carrier, rng)
    rec["tracking"] = tracking_no(carrier, idx)
    rec["doc_issue"] = "not_in_rma"
    returns.append(rec)

assert len(returns) == RETURNS_TOTAL

# ---- 边界判例修正（在 A 组内指定 index 覆盖生成） ----
# bc1: 签收耗时 == SLA（闭区间达标）→ 取 quota 中第一个"正常"且 idx%4!=3 的已签收记录
bc1_done = bc2_done = bc4_done = False
for rec in returns[:230]:
    if rec["anomaly"] != "正常":
        continue
    if not bc1_done and rec["nodes"] and rec["nodes"][-1]["type"] == "已签收":
        # 重建链：总耗时精确 = SLA，间隔均摊（避免单个间隔>48h误判断点）
        sla = rec["sla_h"]
        types = SIGNED_POOL[rec["idx"] % 3]
        ngap = len(types) - 1
        t_pick = rec["pickup"]
        per = round(sla / ngap, 2)
        gaps = [per] * (ngap - 1)
        gaps.append(round(sla - sum(gaps), 2))
        assert abs(sum(gaps) - sla) < 0.02 and all(0 < g < BREAK_GAP_H for g in gaps)
        rec["nodes"] = gen_chain(t_pick, types, gaps)
        rec["sign_time"] = rec["nodes"][-1]["time"]
        rec["sign_type"] = SIGN_TYPES[rec["idx"] % 4]
        rec["last_node"] = rec["nodes"][-1]
        rec["node_count"] = len(rec["nodes"])
        rec["last_type"] = rec["nodes"][-1]["type"]
        rec["last_time"] = rec["nodes"][-1]["time"]
        rec["boundary"] = "sign_hours_equals_sla"
        bc1_done = True
    elif not bc2_done and rec["nodes"] and rec["nodes"][-1]["type"] == "已签收" and rec["sla_h"] >= 96:
        # 一条间隔恰 =48h，其余正常，总耗时<SLA
        types = SIGNED_POOL[rec["idx"] % 3]
        ngap = len(types) - 1
        gaps = gaps_normal(ngap, 4, 9)
        k = 1 if ngap > 1 else 0
        gaps[k] = BREAK_GAP_H
        total = sum(gaps)
        if total < rec["sla_h"] - 4:
            rec["nodes"] = gen_chain(rec["pickup"], types, gaps)
            rec["sign_time"] = rec["nodes"][-1]["time"]
            rec["sign_type"] = SIGN_TYPES[rec["idx"] % 4]
            rec["last_node"] = rec["nodes"][-1]
            rec["node_count"] = len(rec["nodes"])
            rec["last_type"] = rec["nodes"][-1]["type"]
            rec["last_time"] = rec["nodes"][-1]["time"]
            rec["boundary"] = "gap_equals_48h"
            bc2_done = True
    elif not bc4_done:
        # 运单号恰 10 位（LEN>=10 边界，格式合法）
        rec["tracking"] = rec["prefix"] + "".join(str((rec["idx"] * 5 + j * 3 + 1) % 10) for j in range(8))
        assert len(rec["tracking"]) == 10
        rec["boundary"] = "tracking_len_equals_10"
        bc4_done = True
    if bc1_done and bc2_done and bc4_done:
        break
assert bc1_done and bc2_done and bc4_done

# bc3: 末节点距基准日恰 =5.0 天（丢件阈值边界→未签收超时落入"超时"）→ 取 quota 中一个"超时"未签收记录
for rec in returns[:230]:
    if rec["anomaly"] == "超时" and rec["idx"] % 3 == 2:
        # 重建：末节点 = CUTOFF-120h，揽收更早 → 超时但非丢件
        types = UNSIGNED_POOL[rec["idx"] % 3]
        ngap = len(types) - 1
        last_t = datetime.combine(CUTOFF, datetime.min.time()) - timedelta(hours=LOST_STALL_D * 24)
        gaps = [5.0, 6.0, 5.0, 4.0][:ngap]
        while len(gaps) < ngap:
            gaps.append(5.0)
        total = sum(gaps)
        t_pick = last_t - timedelta(hours=total)
        nodes = gen_chain(t_pick, types, gaps)
        # 校验：末节点距今恰120h；揽收距今>SL A → 超时；stall=5.0 不>5 → 非丢件
        assert abs((datetime.combine(CUTOFF, datetime.min.time()) - nodes[-1]["time"]).total_seconds() / 3600 - 120.0) < 0.01
        elapsed_h = (datetime.combine(CUTOFF, datetime.min.time()) - nodes[0]["time"]).total_seconds() / 3600
        assert elapsed_h > rec["sla_h"]
        rec["nodes"] = nodes
        rec["pickup"] = nodes[0]["time"]
        rec["last_node"] = nodes[-1]
        rec["node_count"] = len(nodes)
        rec["last_type"] = nodes[-1]["type"]
        rec["last_time"] = nodes[-1]["time"]
        rec["sign_time"] = None
        rec["sign_type"] = ""
        rec["boundary"] = "stall_equals_5d"
        break

# ---- 推导每条记录的判定字段（Python 侧，与交付物公式同口径） ----
def node_gaps(rec):
    """相邻节点间隔小时列表（首节点不计）。"""
    out = []
    for i in range(1, len(rec["nodes"])):
        out.append((rec["nodes"][i]["time"] - rec["nodes"][i - 1]["time"]).total_seconds() / 3600.0)
    return out


def max_gap_h(rec):
    g = node_gaps(rec)
    return max(g) if g else 0.0


def stall_days(rec):
    if not rec["last_time"]:
        return None
    return (datetime.combine(CUTOFF, datetime.min.time()) - rec["last_time"]).total_seconds() / 86400.0


def transit_hours(rec):
    if rec["sign_time"] and rec["pickup"]:
        return (rec["sign_time"] - rec["pickup"]).total_seconds() / 3600.0
    return None


def missing_hit(rec):
    if not rec["carrier"]:
        return True
    if not rec.get("tracking"):
        return True
    if rec["node_count"] < 3:
        return True
    if not any(n["type"] == "揽收" for n in rec["nodes"]):
        return True
    L, M = rec["sign_time"], rec["sign_type"]
    if (L is None) != (M == ""):
        return True
    return False


def doc_hit(rec):
    # 单证不符：RMA未授权在册 / 运单号前缀与承运商不一致或未知 / 承运商不在名录 / 签收类型非法 / 签收节点不实
    if rec["doc_issue"] == "not_in_rma":
        return True
    if rec["doc_issue"] in ("rma_not_authorized",):
        return True
    if rec["carrier"] and rec["carrier"] not in CARRIER_NAMES:
        return True
    if rec.get("tracking"):
        p = rec["tracking"][:2]
        if rec["carrier"]:
            exp = CARRIER_BY_NAME[rec["carrier"]][2] if rec["carrier"] in CARRIER_BY_NAME else ""
            if exp and p != exp:
                return True
        if p not in ("SF", "JD", "YT", "ZT", "MB"):
            return True
    if rec["sign_type"] and rec["sign_type"] not in SIGN_TYPES:
        return True
    if rec["last_type"] == "已签收" and rec["sign_time"] is None:
        return True
    if rec["last_type"] != "已签收" and rec["sign_type"] != "":
        # 未签收但填了签收类型 → 信息缺失已覆盖；此处不重复判
        pass
    return False


def classify(rec):
    """主异常类型判定（与交付物 W 列公式同口径，首匹配优先）。"""
    if missing_hit(rec):
        return "信息缺失"
    if doc_hit(rec):
        return "单证不符"
    if rec["sign_time"] is None and rec["last_time"] is not None:
        if stall_days(rec) is not None and stall_days(rec) > LOST_STALL_D:
            return "丢件"
    th = transit_hours(rec)
    if rec["sign_time"] is not None and th is not None and rec["carrier"]:
        # 与交付物 Q 列 ROUND(...,1) 同口径：先保留1位小时再与 SLA 比较
        if q1(th) > rec["sla_h"]:
            return "超时"
    if rec["sign_time"] is None and rec["pickup"] is not None and rec["carrier"]:
        elapsed_h = (datetime.combine(CUTOFF, datetime.min.time()) - rec["pickup"]).total_seconds() / 3600.0
        if elapsed_h > rec["sla_h"]:
            return "超时"
    if max_gap_h(rec) > BREAK_GAP_H:
        return "轨迹断点"
    return "正常"


# RMA 授权清单：260 条
# 已授权 250：0001-0230（有物流）+ 0237-0256（应发未发20）
# 非授权 10：0231-0236 已取消（有物流）、0257-0260 已拒绝（无物流）
rma_rows = []
for n in range(1, RMA_TOTAL + 1):
    rid = rma_id(n)
    if 231 <= n <= 236:
        status = "已取消"
    elif 257 <= n <= 260:
        status = "已拒绝"
    else:
        status = "已授权"
    auth_date = date(2026, 3, 8) + timedelta(days=(n * 5) % 34)
    rma_rows.append(dict(
        rid=rid, oid=order_id(n - 1), cat=CATEGORIES[(n - 1) % 8], qty=1 + (n % 3),
        amount=amount_of(n - 1) if n <= 236 else q2(Decimal("45.00") + Decimal((n * 29) % 400)),
        status=status, auth_date=auth_date, reason=REASONS[n % 6],
    ))
RMA_BY_ID = {r["rid"]: r for r in rma_rows}
AUTH_IDS = {r["rid"] for r in rma_rows if r["status"] == "已授权"}

# 物流记录与 RMA 金额勾稽：A/B 组退货金额 = RMA 应退金额
for rec in returns:
    rr = RMA_BY_ID.get(rec["rid"])
    if rr is not None:
        rec["amount"] = rr["amount"]  # 与授权金额一致（金额一致性核验用）
    rec["anomaly_final"] = classify(rec)
    assert rec["anomaly"] == rec["anomaly_final"] or (
        rec["anomaly"] == "单证不符" and rec["anomaly_final"] == "单证不符"), (rec["rid"], rec["anomaly"], rec["anomaly_final"])
    # 修正：个别"正常"记录若被 classify 判为其他类型需检查
    if rec["anomaly"] != rec["anomaly_final"]:
        print("RECLASSIFY", rec["rid"], rec["anomaly"], "->", rec["anomaly_final"], rec.get("doc_issue"), rec.get("missing_fields"))

# 统计
anomaly_cnt = Counter(r["anomaly_final"] for r in returns)
print("anomaly distribution:", dict(anomaly_cnt))
assert anomaly_cnt["正常"] == 145, anomaly_cnt
assert anomaly_cnt["信息缺失"] == 28, anomaly_cnt
assert anomaly_cnt["丢件"] == 18, anomaly_cnt
assert anomaly_cnt["超时"] == 22, anomaly_cnt
assert anomaly_cnt["轨迹断点"] == 14, anomaly_cnt
assert anomaly_cnt["单证不符"] == 13, anomaly_cnt

# 四要素核验（Python 侧，与公式同口径）
def e1_ok(rec):
    auth = rec["rid"] in AUTH_IDS
    trk = rec.get("tracking") or ""
    fmt = len(trk) >= 10 and bool(rec["carrier"]) and trk[:2] == CARRIER_BY_NAME[rec["carrier"]][2]
    return auth and fmt


def e2_ok(rec):
    return rec["carrier"] in CARRIER_NAMES


def e3_ok(rec):
    return rec["node_count"] >= 3 and sum(1 for n in rec["nodes"] if n["type"] == "揽收") >= 1


def e4_ok(rec):
    L, M, I = rec["sign_time"], rec["sign_type"], rec["last_type"]
    if (L is None) != (M == ""):
        return False
    if L is not None and M is not None and M != "" and M not in SIGN_TYPES:
        return False
    if I == "已签收":
        return L is not None
    return L is None


for rec in returns:
    rec["e"] = (e1_ok(rec), e2_ok(rec), e3_ok(rec), e4_ok(rec))
    rec["e_pass"] = all(rec["e"])
    rec["max_gap"] = max_gap_h(rec)
    rec["stall_d"] = stall_days(rec)
    rec["th_hours"] = transit_hours(rec)
    rec["gap_count_gt48"] = sum(1 for g in node_gaps(rec) if g > BREAK_GAP_H)
    # 赔付金额
    rec["compensate"] = q2(rec["freight"] * rec["mult"]) if rec["anomaly_final"] == "丢件" else Decimal("0.00")


# 异常说明文本（与 W 列公式判定同口径，供 X 列与升级表引用）
def build_reason(rec):
    t = rec["anomaly_final"]
    if t == "正常":
        return "—"
    if t == "信息缺失":
        parts = []
        if not rec["carrier"]:
            parts.append("承运商")
        if not rec.get("tracking"):
            parts.append("退货物流单号")
        if rec["node_count"] < 3 or not any(n["type"] == "揽收" for n in rec["nodes"]):
            parts.append("轨迹节点")
        L, M = rec["sign_time"], rec["sign_type"]
        if (L is None) != (M == ""):
            parts.append("签收信息")
        return "缺失字段：" + "、".join(parts) if parts else "必备字段缺失"
    if t == "单证不符":
        if rec["rid"] not in RMA_BY_ID:
            return "退货单号不在RMA授权清单（清单外）"
        if rec["rid"] in RMA_BY_ID and RMA_BY_ID[rec["rid"]]["status"] != "已授权":
            return "RMA授权状态非已授权"
        if rec.get("doc_issue") == "sign_node_inconsistent":
            return "最新节点已签收但签收时间缺失"
        if rec.get("doc_issue") == "bad_prefix":
            return "退货物流单号前缀非法"
        if rec.get("doc_issue") == "prefix_mismatch":
            return "运单号前缀与承运商不一致"
        if rec["carrier"] and rec["carrier"] not in CARRIER_NAMES:
            return "承运商不在合同名录"
        if rec["sign_type"] and rec["sign_type"] not in SIGN_TYPES:
            return "签收类型非法"
        return "单证要素与授权/规范不符"
    if t == "丢件":
        return f"末节点距基准日{q1(rec['stall_d'])}天>5天且未签收，判定丢件嫌疑"
    if t == "超时":
        if rec["sign_time"]:
            return f"签收耗时{q1(rec['th_hours'])}h>承运商时效上限{rec['sla_h']}h"
        elapsed = (datetime.combine(CUTOFF, datetime.min.time()) - rec["pickup"]).total_seconds() / 3600
        return f"揽收至基准日{q1(elapsed)}h>承运商时效上限{rec['sla_h']}h且未签收"
    if t == "轨迹断点":
        return f"存在相邻轨迹节点间隔{q1(rec['max_gap'])}h>48h"
    return "—"


for rec in returns:
    rec["anomaly_reason"] = build_reason(rec)

# RMA 侧派生
for r in rma_rows:
    hit = next((x for x in returns if x["rid"] == r["rid"]), None)
    r["has_logistics"] = hit is not None
    r["log_anomaly"] = hit["anomaly_final"] if hit else ""
    r["amount_consistent"] = ("—" if not hit else ("一致" if q2(hit["amount"]) == q2(r["amount"]) else "不符"))
    if r["status"] != "已授权":
        r["conclusion"] = "非授权状态"
    elif hit:
        r["conclusion"] = "已建物流单"
    else:
        r["conclusion"] = "应发未发"

# 汇总指标
sel_anomaly = [r for r in returns if r["anomaly_final"] != "正常"]
normal_rets = [r for r in returns if r["anomaly_final"] == "正常"]
fin = dict(
    goods_total=q2(sum(r["amount"] for r in returns)),
    goods_normal=q2(sum(r["amount"] for r in normal_rets)),
    goods_anomaly=q2(sum(r["amount"] for r in sel_anomaly)),
    freight_total=q2(sum(r["freight"] for r in returns)),
    freight_normal=q2(sum(r["freight"] for r in normal_rets)),
    freight_anomaly=q2(sum(r["freight"] for r in sel_anomaly)),
    compensate_total=q2(sum(r["compensate"] for r in returns)),
    lost_goods=q2(sum(r["amount"] for r in returns if r["anomaly_final"] == "丢件")),
)
assert q2(fin["goods_normal"] + fin["goods_anomaly"]) == fin["goods_total"]
assert q2(fin["freight_normal"] + fin["freight_anomaly"]) == fin["freight_total"]

carrier_cnt = Counter(r["carrier"] or "(缺失)" for r in returns)
print("carriers:", dict(carrier_cnt))
print("financial:", fin)

# 节点明细行
node_rows = []
for rec in returns:
    for i, nd in enumerate(rec["nodes"], 1):
        node_rows.append(dict(rid=rec["rid"], seq=i, ntype=nd["type"], time=nd["time"], loc=nd["loc"]))
node_rows.sort(key=lambda x: (x["rid"], x["seq"]))
# 校验节点按退货单号分组连续、时间递增
for rec in returns:
    ts = [n["time"] for n in rec["nodes"]]
    assert ts == sorted(ts), rec["rid"]
assert len(node_rows) > 0
NODE_LAST = 3 + len(node_rows)
print("node rows:", len(node_rows), "last row:", NODE_LAST)

# ============================================================
# 三、附件01 逆向物流批次总账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "批次概况"
batch_rows = [
    ["核验批次号", BATCH_ID, "核验基准日", CUTOFF],
    ["退货仓", WAREHOUSE, "所属公司", LEGAL_ENTITY],
    ["品牌", ENTITY, "批次覆盖期", f"{BATCH_START.isoformat()}~{BATCH_END.isoformat()}"],
    ["退货物流单数", RETURNS_TOTAL, "RMA授权清单数", RMA_TOTAL],
    ["承运商数量", len(CARRIERS), "核验责任组", "逆向履约组+客服售后组"],
    ["时效口径", "揽收→签收时限按承运商合同（附件04）", "断点阈值", f"相邻节点间隔>{BREAK_GAP_H}小时"],
    ["丢件阈值", f"未签收且末节点距基准日>{LOST_STALL_D}天", "核验方式", "四要素核验+异常分类+补录升级判定"],
]
write_table(ws, 1, ["项目", "内容", "项目", "内容"], batch_rows,
            fmts={4: DATE_FMT, 8: DATE_FMT}, widths=[18, 46, 18, 46],
            title=f"{ENTITY} · 附件01 逆向物流核验批次总账（{BATCH_ID}）",
            notes=["口径：本附件只提供批次边界与时效阈值输入事实；核验规则见附件02，物流明细见附件03，承运商合同见附件04，授权清单见附件05。"])
ws2 = wb.create_sheet("批次节点")
node_sched = [
    ["批次创建", date(2026, 3, 16), "逆向履约组", "退货物流单集中接入，生成核验批次"],
    ["揽收截止", BATCH_END, "逆向物流专员", "末批退货揽收完成，轨迹数据冻结"],
    ["核验基准日", CUTOFF, "逆向履约组", "以该日 24:00 为轨迹/签收数据截点"],
    ["异常复核", date(2026, 4, 18), "逆向履约主管", "补录与升级单分派复核"],
    ["索赔截止", date(2026, 4, 25), "财务结算专员", "丢件/超时赔付与挂账核销"],
]
write_table(ws2, 1, ["节点", "日期", "责任角色", "说明"], node_sched,
            fmts={2: DATE_FMT}, widths=[14, 12, 18, 60],
            title=f"{ENTITY} · 附件01 核验批次节点")
ws3 = wb.create_sheet("承运商批次量")
car_rows = []
for c in CARRIERS:
    code, name, prefix, sla, mult = c
    car_rows.append([name, code, prefix, sla, f"{q2(mult * 100) / D(100)}倍",
                     sum(1 for r in returns if r["carrier"] == name),
                     sum(1 for r in returns if r["carrier"] == "" )])
write_table(ws3, 1, ["承运商", "代码", "运单号前缀", "时效上限h", "丢件赔付倍数", "本批承运票数", "承运商缺失票数"],
            car_rows, fmts={4: INT_FMT, 6: INT_FMT, 7: INT_FMT},
            widths=[14, 8, 12, 12, 14, 14, 16],
            title=f"{ENTITY} · 附件01 本批承运商结构（输入事实）",
            notes=["口径：承运票数为批次输入分布，不代表核验结果；缺失承运商的单独归集在末行说明。"],
            bold_last=True)
wb.save(os.path.join(ATT, "附件01_逆向物流批次总账.xlsx"))
print("att01 done")

# ============================================================
# 四、附件02 退货物流核验规范
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "四要素核验规则"
elem_rows = [
    ["E1", "退货单号核验", "退货单号（RMA号）须在附件05授权清单内且授权状态=已授权；退货物流单号非空、长度≥10位且前缀与承运商对应（附件04）", "通过/不通过"],
    ["E2", "承运商核验", "承运商非空且在附件04合同承运商名录内", "通过/不通过"],
    ["E3", "轨迹节点核验", "轨迹节点数≥3、含揽收节点、节点时间不晚于核验基准日", "通过/不通过"],
    ["E4", "签收信息核验", "签收时间与签收类型同空（在途）或同非空且类型∈{本人签收,家人代收,快递柜签收,驿站代收}；最新节点=已签收时签收时间必填", "通过/不通过/未签收"],
]
write_table(ws, 1, ["要素编号", "要素名称", "核验口径", "判定值"], elem_rows,
            widths=[10, 14, 96, 18],
            title=f"{ENTITY} · 附件02 退货物流四要素核验规则",
            notes=["口径：四要素为单证要素完整性/有效性核验；物流异常（丢件/超时/断点）在异常分类层判定，不改变要素结论。"])
ws2 = wb.create_sheet("异常分类与优先级")
anom_rows = [
    ["信息缺失", "承运商/退货物流单号/轨迹节点(<3或缺揽收)/签收信息部分缺失", "必备字段为空或节点不足，无法完成核验", "L1客服补录"],
    ["单证不符", "RMA未授权在册/不在清单、运单号前缀与承运商不一致或未知前缀、承运商不在名录、签收类型非法、签收节点与签收时间不一致", "字段有值但与授权/规范不符", "L2履约核实"],
    ["丢件", "未签收且最新轨迹节点距核验基准日>5天", "末端停滞疑似丢件", "L3异常升级"],
    ["超时", "已签收耗时>承运商SLA，或未签收且揽收至基准日>SLA", "时效超合同上限", "L2时效督办"],
    ["轨迹断点", "任意相邻轨迹节点间隔>48小时", "轨迹链路中断", "L1轨迹核实"],
]
write_table(ws2, 1, ["异常类型", "判定条件", "业务含义", "默认升级层级"], anom_rows,
            widths=[12, 72, 30, 14],
            title=f"{ENTITY} · 附件02 物流异常分类与优先级",
            notes=["口径：异常分类按 信息缺失→单证不符→丢件→超时→轨迹断点→正常 顺序首匹配归类，每票物流单仅归一个主异常类型；恰等于阈值按未超处理（闭区间）。"])
ws3 = wb.create_sheet("升级矩阵")
esc_rows = [list(r) for r in ESC_MATRIX]
write_table(ws3, 1, ["异常类型", "升级层级", "责任方", "处理时限h", "处理动作"], esc_rows,
            fmts={4: INT_FMT}, widths=[12, 14, 18, 12, 52],
            title=f"{ENTITY} · 附件02 补录与升级流程矩阵",
            notes=["口径：信息缺失走补录流程；单证不符/超时/断点走核实流程；丢件直接L3升级并启动赔付。处理时限自核验基准日次日起算。"])
ws4 = wb.create_sheet("判定口径")
crit_rows = [
    ["核验基准日", f"{CUTOFF.isoformat()} 24:00，轨迹与签收数据以该时点截断"],
    ["四要素结论", "四项要素全部通过→通过；任一不通过→不通过；要素结论不直接等于异常判定"],
    ["异常优先级", "信息缺失>单证不符>丢件>超时>轨迹断点；前一判定命中即归类，不再叠加"],
    ["丢件判定", f"签收时间为空 且 (基准日-最新节点时间)>{LOST_STALL_D}天；恰=5天按未超处理"],
    ["超时判定", "已签收：(签收时间-揽收时间)>承运商时效上限h；未签收：(基准日-揽收时间)>时效上限h；恰=上限按达标"],
    ["断点判定", f"任意相邻节点间隔>{BREAK_GAP_H}小时；恰=48小时按未断"],
    ["单号格式", "运单号长度≥10位且前2位=承运商运单号前缀（附件04）"],
    ["签收类型枚举", "、".join(SIGN_TYPES)],
    ["金额口径", "退货商品金额=RMA应退金额（授权口径）；运费=承运商结算运费；丢件赔付=运费×承运商赔付倍数"],
]
write_table(ws4, 1, ["判定主题", "口径说明"], crit_rows, widths=[16, 120],
            title=f"{ENTITY} · 附件02 判定口径汇总")
wb.save(os.path.join(ATT, "附件02_退货物流核验规范.xlsx"))
print("att02 done")

# ============================================================
# 五、附件03 退货物流明细台账（输入事实）
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "退货物流明细"
det_rows = []
for rec in returns:
    st = rec["sign_time"]
    det_rows.append([
        rec["rid"], rec["oid"], rec["cat"], rec["amount"], rec["freight"],
        rec["carrier"] or "(空)", rec.get("tracking") or "(空)", rec["node_count"],
        rec["last_type"] or "(无)", rec["last_time"], rec["pickup"], st,
        rec["sign_type"] or "(空)", f"附件03-{rec['idx'] + 1:03d}",
    ])
write_table(ws, 1,
            ["退货单号", "原订单号", "品类", "退货商品金额元", "逆向运费元", "承运商", "退货物流单号",
             "轨迹节点数", "最新节点类型", "最新节点时间", "揽收时间", "签收时间", "签收类型", "证据位置"],
            det_rows,
            fmts={4: NUM2_FMT, 5: NUM2_FMT, 10: DT_FMT, 11: DT_FMT, 12: DT_FMT},
            widths=[15, 15, 12, 14, 12, 12, 15, 10, 12, 18, 18, 18, 12, 16],
            title=f"{ENTITY} · 附件03 退货物流明细台账（{RETURNS_TOTAL}票，核验批次{BATCH_ID}）",
            notes=["口径：承运商/运单号为空以'(空)'登记；签收时间为空表示截至基准日未签收；节点数/最新节点/揽收时间为承运商系统登记值，与轨迹节点明细互证。"])
ws2 = wb.create_sheet("轨迹节点明细")
nd_rows = []
for nr in node_rows:
    nd_rows.append([nr["rid"], nr["seq"], nr["ntype"], nr["time"], nr["loc"]])
write_table(ws2, 1, ["退货单号", "节点序号", "节点类型", "节点时间", "节点地点"], nd_rows,
            fmts={4: DT_FMT}, widths=[15, 9, 12, 18, 22],
            title=f"{ENTITY} · 附件03 轨迹节点明细（{len(nd_rows)}条节点）",
            notes=["口径：节点按退货单号+节点序号排序；节点时间为承运商回传时间；已签收节点地点=退货仓。"])
ws3 = wb.create_sheet("字段口径")
fd_rows = [
    ["退货单号", "公司RMA退货授权编号，格式RT2026-XXXX；须与附件05清单对应"],
    ["退货物流单号", "承运商运单号，前缀对应承运商（SF/JD/YT/ZT/MB）"],
    ["轨迹节点数", "截至基准日回传的轨迹节点条数；0表示无轨迹回传"],
    ["最新节点类型", "时间最新的轨迹节点类型：揽收/干线发出/干线到达/目的地网点/派送中/已签收"],
    ["签收时间", "退货仓签收时间；为空=截至基准日未签收"],
    ["签收类型", "本人签收/家人代收/快递柜签收/驿站代收；与签收时间同空或同非空"],
    ["证据位置", "附件03内明细行定位号，可回查原始登记行"],
]
write_table(ws3, 1, ["字段", "口径说明"], fd_rows, widths=[16, 110],
            title=f"{ENTITY} · 附件03 字段口径")
wb.save(os.path.join(ATT, "附件03_退货物流明细台账.xlsx"))
print("att03 done")

# ============================================================
# 六、附件04 承运商服务与时效台账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "合同承运商名录"
car_rows = []
for i, c in enumerate(CARRIERS, 1):
    code, name, prefix, sla, mult = c
    car_rows.append([f"CW{i:02d}", name, code, prefix, sla, mult,
                     "覆盖全国干线+末端派送", "已签订逆向物流服务协议"])
write_table(ws, 1, ["合同编号", "承运商", "代码", "运单号前缀", "时效上限h", "丢件赔付倍数",
                    "服务范围", "合同状态"], car_rows,
            fmts={5: INT_FMT, 6: NUM2_FMT}, widths=[10, 14, 8, 12, 12, 12, 30, 24],
            title=f"{ENTITY} · 附件04 合同承运商名录（{len(CARRIERS)}家）",
            notes=["口径：时效上限=揽收→签收时限；丢件赔付=运费×赔付倍数；仅名录内承运商可承接退货物流。"])
ws2 = wb.create_sheet("时效与赔付标准")
sla_rows = [
    ["时效上限口径", "自承运商揽收节点时间起算至退货仓签收节点时间；未签收的以核验基准日代替签收时间判超时"],
    ["断点阈值", f"相邻轨迹节点时间间隔>{BREAK_GAP_H}小时判定轨迹断点"],
    ["丢件阈值", f"未签收且最新节点距基准日>{LOST_STALL_D}天判定丢件嫌疑"],
    ["赔付口径", "丢件件按运费×承运商赔付倍数计赔；超时件记录时效差但不直接计赔"],
    ["核验基准日", CUTOFF],
]
write_table(ws2, 1, ["标准项", "说明"], sla_rows, fmts={2: DATE_FMT}, widths=[16, 110],
            title=f"{ENTITY} · 附件04 时效与赔付标准")
ws3 = wb.create_sheet("异常处理渠道")
ch_rows = [
    ["顺丰速运", "SF客服专线9505XXXXXX", "2小时", "丢件/超时工单直连"],
    ["京东物流", "JD物流异常专线", "4小时", "时效异常自动上报"],
    ["圆通速递", "YT客服与网点", "8小时", "断点需网点核实"],
    ["中通快递", "ZT客服专线", "8小时", "断点需网点核实"],
    ["自有物流", "内部车队调度", "1小时", "自有车队直接核查"],
]
write_table(ws3, 1, ["承运商", "异常联系渠道", "响应时限", "备注"], ch_rows,
            widths=[14, 30, 12, 30], title=f"{ENTITY} · 附件04 异常处理渠道")
wb.save(os.path.join(ATT, "附件04_承运商服务与时效台账.xlsx"))
print("att04 done")

# ============================================================
# 七、附件05 RMA退货授权清单
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "RMA退货授权清单"
rma_det = []
for r in rma_rows:
    rma_det.append([r["rid"], r["oid"], r["cat"], r["qty"], r["amount"], r["status"],
                    r["auth_date"], r["reason"], f"RMA-{r['rid'][-4:]}"])
write_table(ws, 1,
            ["退货单号", "原订单号", "品类", "退货数量", "应退金额元", "授权状态", "授权日期", "退货原因", "证据位置"],
            rma_det,
            fmts={5: NUM2_FMT, 7: DATE_FMT}, widths=[15, 15, 12, 9, 12, 10, 12, 18, 14],
            title=f"{ENTITY} · 附件05 RMA退货授权清单（{RMA_TOTAL}条）",
            notes=["口径：授权状态∈{已授权,已取消,已拒绝}；退货物流单仅对已授权RMA有效；应退金额为授权口径金额。"],
            bold_last=True)
ws2 = wb.create_sheet("授权口径")
auth_rows = [
    ["已授权", "允许发起退货物流，退货单号在物流核验中视为在册有效"],
    ["已取消", "授权已撤销；若仍产生退货物流单按单证不符处理"],
    ["已拒绝", "授权被拒绝；同上按单证不符处理"],
    ["应发未发", "已授权但截至基准日未建退货物流单，列入催办清单"],
]
write_table(ws2, 1, ["授权状态", "口径说明"], auth_rows, widths=[12, 100],
            title=f"{ENTITY} · 附件05 授权口径")
wb.save(os.path.join(ATT, "附件05_RMA退货授权清单.xlsx"))
print("att05 done")

# ============================================================
# 八、交付物：逆向物流单证核验方案（真实公式+缓存）
# ============================================================
FORMULA_CACHE.clear()
wb = openpyxl.Workbook()
ws_sum = wb.active
ws_sum.title = "核验结论总览"
ws_det = wb.create_sheet("退货物流核验明细")
ws_nd = wb.create_sheet("轨迹节点明细")
ws_ano = wb.create_sheet("异常件分类与时效分析")
ws_esc = wb.create_sheet("补录与升级判定")
ws_rma = wb.create_sheet("RMA授权清单核验")
ws_rep = wb.create_sheet("核验报告与后续动作")

DET = "'退货物流核验明细'"
ND = "'轨迹节点明细'"
RMA = "'RMA授权清单核验'"
ANO = "'异常件分类与时效分析'"
SUM = "'核验结论总览'"
D_FIRST, D_LAST = 4, 4 + RETURNS_TOTAL - 1          # 4..243
ND_FIRST, ND_LAST = 4, NODE_LAST                   # 节点明细数据区
RMA_FIRST, RMA_LAST = 4, 4 + RMA_TOTAL - 1         # 4..263
ANO_TAB = f"{ANO}!$B$4:$E$8"                      # 承运商名录表

# ---- Sheet2 退货物流核验明细 ----
det_head = ["退货单号", "原订单号", "品类", "退货商品金额", "逆向运费", "承运商", "退货物流单号",
            "轨迹节点数", "最新节点类型", "最新节点时间", "揽收时间", "签收时间", "签收类型",
            "承运商时效上限h", "断点间隔数", "末节点距基准日天数", "签收耗时h",
            "E1退货单号", "E2承运商", "E3轨迹节点", "E4签收信息", "四要素结论", "异常类型", "异常说明",
            "丢件赔付金额", "证据位置", "是否已签收", "RMA在册标记"]
for ccol, h in enumerate(det_head, 1):
    put(ws_det, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_det.cell(row=1, column=1, value=f"{ENTITY} · {WAREHOUSE} 退货物流核验明细（{RETURNS_TOTAL}票）").font = TITLE_FONT
ws_det.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(det_head))

DET_R = lambda col: f"{DET}!${col}${D_FIRST}:${col}${D_LAST}"
ND_R = lambda col: f"{ND}!${col}${ND_FIRST}:${col}${ND_LAST}"
RMA_R = lambda col: f"{RMA}!${col}${RMA_FIRST}:${col}${RMA_LAST}"


def anomaly_formula(r):
    """W 列异常类型公式：信息缺失→单证不符→丢件→超时→轨迹断点→正常 首匹配。"""
    return (
        f'=IF(OR($F{r}="",$G{r}="",$H{r}<3,'
        f'COUNTIFS({ND_R('A')},$A{r},{ND_R('C')},"揽收")=0,'
        f'OR(AND($L{r}<>"",$M{r}=""),AND($L{r}="",$M{r}<>""))),"信息缺失",'
        f'IF(OR(COUNTIFS({RMA_R('A')},$A{r},{RMA_R('F')},"已授权")=0,'
        f'AND($G{r}<>"",IFERROR(LEFT($G{r},2)<>VLOOKUP($F{r},{ANO_TAB},2,FALSE),TRUE)),'
        f'$S{r}="不通过",'
        f'AND($M{r}<>"",NOT(OR($M{r}="本人签收",$M{r}="家人代收",$M{r}="快递柜签收",$M{r}="驿站代收"))),'
        f'OR(AND($I{r}="已签收",$L{r}=""),AND($I{r}<>"已签收",$L{r}<>""))),"单证不符",'
        f'IF(AND($L{r}="",$P{r}>5),"丢件",'
        f'IF(OR(AND($L{r}<>"",$Q{r}>$N{r}),'
        f'AND($L{r}="",({SUM}!$C$3-IF($K{r}="",0,$K{r}))*24>$N{r})),"超时",'
        f'IF($O{r}>0,"轨迹断点","正常")))))'
    )


for i, rec in enumerate(returns, D_FIRST):
    r = i
    trk = rec.get("tracking") or ""
    carrier = rec["carrier"]
    sign_t = rec["sign_time"]
    sign_ty = rec["sign_type"]
    last_t = rec["last_time"]
    pickup = rec["pickup"]
    vals = [
        rec["rid"], rec["oid"], rec["cat"], rec["amount"], rec["freight"],
        carrier if carrier else None, trk if trk else None,
        (f"=COUNTIF({ND_R('A')},$A{r})", rec["node_count"]),
        rec["last_type"] or "(无)",
        (f'=IFERROR(LOOKUP(2,1/({ND_R('A')}=$A{r}),{ND_R('D')}),"")',
         excel_serial_full(last_t) if last_t else ""),
        (f'=IFERROR(LOOKUP(2,1/(({ND_R('A')}=$A{r})*({ND_R('C')}="揽收")),{ND_R('D')}),"")',
         excel_serial_full(pickup) if pickup else ""),
        sign_t, sign_ty if sign_ty else None,
        (f'=IFERROR(VLOOKUP($F{r},{ANO_TAB},3,FALSE),"")', rec["sla_h"] if carrier else ""),
        (f'=COUNTIFS({ND_R('A')},$A{r},{ND_R('F')},">{BREAK_GAP_H}")', rec["gap_count_gt48"]),
        (f'=IF(AND(J{r}<>"",J{r}>0),ROUND({SUM}!$C$3-J{r},1),0)',
         q1(stall_days(rec)) if rec["stall_d"] is not None else 0),
        (f'=IF(AND(L{r}<>"",K{r}<>""),ROUND((L{r}-K{r})*24,1),"")',
         q1(rec["th_hours"]) if rec["th_hours"] is not None else ""),
        (f'=IF(AND(COUNTIFS({RMA_R('A')},$A{r},{RMA_R('F')},"已授权")>0,'
         f'$G{r}<>"",LEN($G{r})>=10,LEFT($G{r},2)=IFERROR(VLOOKUP($F{r},{ANO_TAB},2,FALSE),""))),"通过","不通过")',
         "通过" if rec["e"][0] else "不通过"),
        (f'=IF(OR($F{r}="顺丰速运",$F{r}="京东物流",$F{r}="圆通速递",$F{r}="中通快递",$F{r}="自有物流"),"通过","不通过")',
         "通过" if rec["e"][1] else "不通过"),
        (f'=IF(AND($H{r}>=3,COUNTIFS({ND_R('A')},$A{r},{ND_R('C')},"揽收")>=1),"通过","不通过")',
         "通过" if rec["e"][2] else "不通过"),
        (f'=IF(AND(OR(AND(L{r}="",M{r}=""),AND(L{r}<>"",M{r}<>"",OR(M{r}="本人签收",M{r}="家人代收",M{r}="快递柜签收",M{r}="驿站代收"))),'
         f'IF($I{r}="已签收",L{r}<>"",L{r}="")),"通过","不通过")',
         "通过" if rec["e"][3] else "不通过"),
        (f"=IF(AND(R{r},S{r},T{r},U{r}),\"通过\",\"不通过\")",
         "通过" if rec["e_pass"] else "不通过"),
        (anomaly_formula(r), rec["anomaly_final"]),
        rec["anomaly_reason"],
        (f'=IF(W{r}="丢件",ROUND(E{r}*IFERROR(VLOOKUP($F{r},{ANO_TAB},4,FALSE),0),2),0)', rec["compensate"]),
        f"附件03-{rec['idx'] + 1:03d}",
        (f'=IF(L{r}<>"","是","否")', "是" if rec["sign_time"] else "否"),
        (f"=IF(COUNTIF({RMA_R('A')},$A{r})>0,\"在册\",\"清单外\")",
         "在册" if rec["rid"] in RMA_BY_ID else "清单外"),
    ]
    fmts = {4: NUM2_FMT, 5: NUM2_FMT, 8: INT_FMT, 10: DT_FMT, 11: DT_FMT, 12: DT_FMT,
            14: INT_FMT, 15: INT_FMT, 16: NUM1_FMT, 17: NUM1_FMT, 25: NUM2_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_det, i, col, val, fmt=fmts.get(col))
autowidth(ws_det, [14, 14, 11, 12, 10, 11, 14, 9, 11, 16, 16, 16, 11, 12, 10, 12, 10,
                    9, 9, 9, 9, 11, 10, 40, 12, 15, 10, 11])
wrap_all(ws_det)
print("detail sheet done")

# ---- Sheet3 轨迹节点明细 ----
nd_head = ["退货单号", "节点序号", "节点类型", "节点时间", "节点地点", "距上节点小时", "末节点标记"]
for ccol, h in enumerate(nd_head, 1):
    put(ws_nd, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_nd.cell(row=1, column=1, value=f"{ENTITY} · {WAREHOUSE} 轨迹节点明细（{len(node_rows)}条）").font = TITLE_FONT
ws_nd.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(nd_head))
# 按 (单号,序号) 排序写入；F 间隔公式引用上一行（同单内）；G 末节点标记引用下一行单号
sorted_nr = sorted(node_rows, key=lambda x: (x["rid"], x["seq"]))
# 建立 (rid,seq)->行号 映射用于断言
for ri, nr in enumerate(sorted_nr, ND_FIRST):
    gap_cache = ""
    if nr["seq"] > 1:
        prev = next(x for x in sorted_nr if x["rid"] == nr["rid"] and x["seq"] == nr["seq"] - 1)
        gap_h = (nr["time"] - prev["time"]).total_seconds() / 3600.0
        gap_cache = q1(gap_h)
    is_last = (ri == ND_LAST) or (ri - ND_FIRST + 1 < len(sorted_nr)
                                  and sorted_nr[ri - ND_FIRST + 1]["rid"] != nr["rid"])
    vals = [
        nr["rid"], nr["seq"], nr["ntype"], nr["time"], nr["loc"],
        (f'=IF(B{ri}=1,"",ROUND((D{ri}-D{ri-1})*24,1))', gap_cache),
        (f'=IF($A{ri+1}<>$A{ri},"末节点","")', "末节点" if is_last else ""),
    ]
    fmts = {4: DT_FMT, 6: NUM1_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_nd, ri, col, val, fmt=fmts.get(col))
autowidth(ws_nd, [15, 9, 12, 18, 24, 13, 10])
wrap_all(ws_nd)
print("node sheet done")

# ---- Sheet4 异常件分类与时效分析 ----
ws = ws_ano
ws.cell(row=1, column=1, value=f"{ENTITY} · {WAREHOUSE} 异常件分类与时效分析").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=14)
# 承运商名录表 B4:E8
for ccol, h in enumerate(["承运商", "运单号前缀", "时效上限h", "丢件赔付倍数"], 2):
    put(ws, 3, ccol, h, bold=True, fill=HDR_FILL)
for ci, c in enumerate(CARRIERS):
    code, name, prefix, sla, mult = c
    put(ws, 4 + ci, 2, name)
    put(ws, 4 + ci, 3, prefix)
    put(ws, 4 + ci, 4, sla, fmt=INT_FMT)
    put(ws, 4 + ci, 5, mult, fmt=NUM2_FMT)
# 异常类型分布 r11-18
ws.cell(row=10, column=1, value="异常类型分布").font = TITLE_FONT
type_head = ["异常类型", "件数", "占物流单比", "涉及退货金额元", "涉及运费元", "丢件赔付金额元"]
for ccol, h in enumerate(type_head, 1):
    put(ws, 11, ccol, h, bold=True, fill=HDR_FILL)
type_stats = []
for t in ANOMALY_TYPES + ["正常"]:
    cnt = anomaly_cnt[t]
    amt = q2(sum(r["amount"] for r in returns if r["anomaly_final"] == t))
    fr = q2(sum(r["freight"] for r in returns if r["anomaly_final"] == t))
    comp = q2(sum(r["compensate"] for r in returns if r["anomaly_final"] == t))
    type_stats.append((t, cnt, amt, fr, comp))
for ti, (t, cnt, amt, fr, comp) in enumerate(type_stats):
    r = 12 + ti
    put(ws, r, 1, t)
    put(ws, r, 2, (f"=COUNTIF({DET_R('W')},A{r})", cnt), fmt=INT_FMT)
    put(ws, r, 3, (f"=ROUND(B{r}/COUNTA({DET_R('A')}),6)", pct6_ratio(cnt, RETURNS_TOTAL)), fmt=PCT6_FMT)
    put(ws, r, 4, (f"=SUMIFS({DET_R('D')},{DET_R('W')},A{r})", amt), fmt=NUM2_FMT)
    put(ws, r, 5, (f"=SUMIFS({DET_R('E')},{DET_R('W')},A{r})", fr), fmt=NUM2_FMT)
    put(ws, r, 6, (f"=SUMIFS({DET_R('Y')},{DET_R('W')},A{r})", comp), fmt=NUM2_FMT)
tr = 18
put(ws, tr, 1, "合计", bold=True)
put(ws, tr, 2, (f"=SUM(B12:B17)", RETURNS_TOTAL), fmt=INT_FMT, bold=True)
put(ws, tr, 3, (f"=ROUND(B{tr}/COUNTA({DET_R('A')}),6)", 1.0), fmt=PCT6_FMT, bold=True)
put(ws, tr, 4, (f"=SUM(D12:D17)", fin["goods_total"]), fmt=NUM2_FMT, bold=True)
put(ws, tr, 5, (f"=SUM(E12:E17)", fin["freight_total"]), fmt=NUM2_FMT, bold=True)
put(ws, tr, 6, (f"=SUM(F12:F17)", fin["compensate_total"]), fmt=NUM2_FMT, bold=True)
# 承运商时效与赔付核验 r21-27
ws.cell(row=20, column=1, value="承运商时效与赔付核验").font = TITLE_FONT
car_head = ["承运商", "物流单数", "已签收数", "在途未签收数", "正常数", "异常数",
            "信息缺失", "单证不符", "丢件", "超时", "断点", "平均签收耗时h", "SLA达标率", "赔付金额元"]
for ccol, h in enumerate(car_head, 1):
    put(ws, 21, ccol, h, bold=True, fill=HDR_FILL)
ws.row_dimensions[21].height = 42
for ci, c in enumerate(CARRIERS):
    code, name, prefix, sla, mult = c
    r = 22 + ci
    signed_n = sum(1 for x in returns if x["carrier"] == name and x["sign_time"])
    transit_n = sum(1 for x in returns if x["carrier"] == name and not x["sign_time"])
    ok_n = sum(1 for x in returns if x["carrier"] == name and x["anomaly_final"] == "正常")
    ano_n = sum(1 for x in returns if x["carrier"] == name and x["anomaly_final"] != "正常")
    per_type = {t: sum(1 for x in returns if x["carrier"] == name and x["anomaly_final"] == t) for t in ANOMALY_TYPES}
    avg_h = (sum(q1(x["th_hours"]) for x in returns if x["carrier"] == name and x["th_hours"] is not None) / signed_n) if signed_n else ""
    ontime = sum(1 for x in returns if x["carrier"] == name and x["sign_time"] and x["th_hours"] is not None and q1(x["th_hours"]) <= sla)
    sla_rate = pct6_ratio(ontime, signed_n) if signed_n else ""
    comp = q2(sum(x["compensate"] for x in returns if x["carrier"] == name))
    car_total = sum(1 for x in returns if x["carrier"] == name)
    vals = [
        name,
        (f"=COUNTIFS({DET_R('F')},$A{r})", car_total),
        (f'=COUNTIFS({DET_R('F')},$A{r},{DET_R('AA')},"是")', signed_n),
        (f'=COUNTIFS({DET_R('F')},$A{r},{DET_R('AA')},"否")', transit_n),
        (f'=COUNTIFS({DET_R('F')},$A{r},{DET_R('W')},"正常")', ok_n),
        (f'=COUNTIFS({DET_R('F')},$A{r},{DET_R('W')},"<>正常")', ano_n),
        (f'=COUNTIFS({DET_R('F')},$A{r},{DET_R('W')},"信息缺失")', per_type["信息缺失"]),
        (f'=COUNTIFS({DET_R('F')},$A{r},{DET_R('W')},"单证不符")', per_type["单证不符"]),
        (f'=COUNTIFS({DET_R('F')},$A{r},{DET_R('W')},"丢件")', per_type["丢件"]),
        (f'=COUNTIFS({DET_R('F')},$A{r},{DET_R('W')},"超时")', per_type["超时"]),
        (f'=COUNTIFS({DET_R('F')},$A{r},{DET_R('W')},"轨迹断点")', per_type["轨迹断点"]),
        (f'=IF(C{r}=0,"",AVERAGEIFS({DET_R('Q')},{DET_R('F')},$A{r}))', avg_h),
        (f'=IF(C{r}=0,"",ROUND(COUNTIFS({DET_R('F')},$A{r},{DET_R('AA')},"是",{DET_R('Q')},"<="&{ANO}!$D${r - 18})/C{r},6))', sla_rate),
        (f"=SUMIFS({DET_R('Y')},{DET_R('F')},$A{r})", comp),
    ]
    fmts = {2: INT_FMT, 3: INT_FMT, 4: INT_FMT, 5: INT_FMT, 6: INT_FMT, 7: INT_FMT, 8: INT_FMT,
            9: INT_FMT, 10: INT_FMT, 11: INT_FMT, 12: NUM1_FMT, 13: PCT6_FMT, 14: NUM2_FMT}
    for col, val in enumerate(vals, 1):
        put(ws, r, col, val, fmt=fmts.get(col))
ctr = 27
put(ws, ctr, 1, "合计", bold=True)
tot_signed = sum(1 for x in returns if x["sign_time"])
tot_ontime = sum(1 for x in returns if x["sign_time"] and x["th_hours"] is not None and q1(x["th_hours"]) <= x["sla_h"])
for col, (f, cache, fmt) in enumerate([
    (None, None, None),
    (f"=SUM(B22:B26)", RETURNS_TOTAL, INT_FMT),
    (f"=SUM(C22:C26)", tot_signed, INT_FMT),
    (f"=SUM(D22:D26)", RETURNS_TOTAL - tot_signed, INT_FMT),
    (f"=SUM(E22:E26)", sum(1 for x in returns if x["anomaly_final"] == "正常"), INT_FMT),
    (f"=SUM(F22:F26)", sum(1 for x in returns if x["anomaly_final"] != "正常"), INT_FMT),
    (f"=SUM(G22:G26)", anomaly_cnt["信息缺失"], INT_FMT),
    (f"=SUM(H22:H26)", anomaly_cnt["单证不符"], INT_FMT),
    (f"=SUM(I22:I26)", anomaly_cnt["丢件"], INT_FMT),
    (f"=SUM(J22:J26)", anomaly_cnt["超时"], INT_FMT),
    (f"=SUM(K22:K26)", anomaly_cnt["轨迹断点"], INT_FMT),
    (None, "—", None),
    (f'=IF(C{ctr}=0,"",ROUND(SUMPRODUCT(C22:C26,M22:M26)/C{ctr},6))',
     pct6_ratio(tot_ontime, tot_signed) if tot_signed else "", PCT6_FMT),
    (f"=SUM(N22:N26)", fin["compensate_total"], NUM2_FMT),
], 1):
    if f:
        put(ws, ctr, col, (f, cache), fmt=fmt, bold=True)
    else:
        put(ws, ctr, col, cache if cache is not None else "", bold=True)
autowidth(ws, [13, 10, 10, 12, 9, 9, 10, 10, 8, 8, 8, 13, 11, 13])
wrap_all(ws)
print("ano sheet done")

# ---- Sheet5 补录与升级判定 ----
ws = ws_esc
ws.cell(row=1, column=1, value=f"{ENTITY} · {WAREHOUSE} 补录与升级判定明细").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=10)
for ccol, h in enumerate(["异常类型", "升级层级", "责任方", "处理时限h", "处理动作"], 1):
    put(ws, 3, ccol, h, bold=True, fill=HDR_FILL)
for ri, er in enumerate(ESC_MATRIX, 4):
    for col, v in enumerate(er, 1):
        put(ws, ri, col, v, fmt=INT_FMT if col == 4 else None)
esc_head = ["退货单号", "原订单号", "异常类型", "异常说明", "升级层级", "责任方", "处理时限h",
            "预计完成时间", "处理动作", "核验状态"]
for ccol, h in enumerate(esc_head, 1):
    put(ws, 9, ccol, h, bold=True, fill=HDR_FILL)
ano_recs = [r for r in returns if r["anomaly_final"] != "正常"]
assert len(ano_recs) == 95
for ri, rec in enumerate(ano_recs, 10):
    layer = next(e[1] for e in ESC_MATRIX if e[0] == rec["anomaly_final"])
    owner = next(e[2] for e in ESC_MATRIX if e[0] == rec["anomaly_final"])
    hours = next(e[3] for e in ESC_MATRIX if e[0] == rec["anomaly_final"])
    action = next(e[4] for e in ESC_MATRIX if e[0] == rec["anomaly_final"])
    vals = [
        rec["rid"], rec["oid"],
        (f"=VLOOKUP($A{ri},{DET}!$A${D_FIRST}:$AB${D_LAST},23,FALSE)", rec["anomaly_final"]),
        (f"=VLOOKUP($A{ri},{DET}!$A${D_FIRST}:$AB${D_LAST},24,FALSE)", rec["anomaly_reason"]),
        (f"=VLOOKUP($C{ri},$A$4:$E$8,2,FALSE)", layer),
        (f"=VLOOKUP($C{ri},$A$4:$E$8,3,FALSE)", owner),
        (f"=VLOOKUP($C{ri},$A$4:$E$8,4,FALSE)", hours),
        (f"={SUM}!$C$3+G{ri}/24", excel_serial_full(CUTOFF + timedelta(hours=hours))),
        (f"=VLOOKUP($C{ri},$A$4:$E$8,5,FALSE)", action),
        (f'=IF($C{ri}="信息缺失","待补录","待核实")', "待补录" if rec["anomaly_final"] == "信息缺失" else "待核实"),
    ]
    for col, val in enumerate(vals, 1):
        put(ws, ri, col, val, fmt=DT_FMT if col == 8 else (INT_FMT if col == 7 else None))
autowidth(ws, [14, 15, 10, 44, 14, 16, 12, 15, 40, 10])
wrap_all(ws)
print("esc sheet done")

# ---- Sheet6 RMA授权清单核验 ----
ws = ws_rma
ws.cell(row=1, column=1, value=f"{ENTITY} · {WAREHOUSE} RMA退货授权清单核验（{RMA_TOTAL}条）").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=13)
rma_head = ["退货单号", "原订单号", "品类", "退货数量", "应退金额", "授权状态", "授权日期",
            "退货原因", "是否已建物流单", "物流异常类型", "金额一致性", "核验结论", "证据位置"]
for ccol, h in enumerate(rma_head, 1):
    put(ws, 3, ccol, h, bold=True, fill=HDR_FILL)
ws.row_dimensions[3].height = 30
for ri, r in enumerate(rma_rows, RMA_FIRST):
    has_log = r["has_logistics"]
    vals = [
        r["rid"], r["oid"], r["cat"], r["qty"], r["amount"], r["status"], r["auth_date"], r["reason"],
        (f"=IF(COUNTIF({DET_R('A')},$A{ri})>0,\"是\",\"否\")", "是" if has_log else "否"),
        (f'=IF(I{ri}="是",VLOOKUP($A{ri},{DET}!$A${D_FIRST}:$AB${D_LAST},23,FALSE),"")',
         r["log_anomaly"] if has_log else ""),
        (f'=IF(I{ri}<>"是","—",IF(ABS(VLOOKUP($A{ri},{DET}!$A${D_FIRST}:$E${D_LAST},4,FALSE)-E{ri})<0.005,"一致","不符"))',
         r["amount_consistent"]),
        (f'=IF($F{ri}<>"已授权","非授权状态",IF(I{ri}="是","已建物流单","应发未发"))', r["conclusion"]),
        f"RMA-{r['rid'][-4:]}",
    ]
    fmts = {5: NUM2_FMT, 7: DATE_FMT}
    for col, val in enumerate(vals, 1):
        put(ws, ri, col, val, fmt=fmts.get(col))
autowidth(ws, [15, 15, 12, 9, 12, 10, 12, 18, 13, 12, 12, 12, 14])
wrap_all(ws)
print("rma sheet done")

# ---- Sheet1 核验结论总览 ----
ws = ws_sum
ws.cell(row=1, column=1, value=f"{ENTITY} · {WAREHOUSE} 逆向物流单证核验结论总览").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=4)
put(ws, 2, 1, "核验批次号", bold=True)
put(ws, 2, 2, BATCH_ID)
put(ws, 2, 3, "核验基准日", bold=True)
put(ws, 3, 3, CUTOFF, fmt=DATE_FMT)
put(ws, 4, 3, "退货仓", bold=True)
put(ws, 4, 4, WAREHOUSE)
ws.cell(row=6, column=1, value="指标").font = HDR_FONT
for ccol, h in enumerate(["指标", "数值", "单位", "口径"], 1):
    put(ws, 6, ccol, h, bold=True, fill=HDR_FILL)

ano_by_type = {t: anomaly_cnt[t] for t in ANOMALY_TYPES}
cleared_out = sum(1 for r in returns if r["rid"] not in RMA_BY_ID)
non_auth_log = sum(1 for r in returns if r["rid"] in RMA_BY_ID and RMA_BY_ID[r["rid"]]["status"] != "已授权")
auth_with_log = sum(1 for r in rma_rows if r["status"] == "已授权" and r["has_logistics"])
no_ship = sum(1 for r in rma_rows if r["status"] == "已授权" and not r["has_logistics"])
anomaly_total = RETURNS_TOTAL - anomaly_cnt["正常"]
# 行位：表头row6，数据自row7起依序排列；闭合公式引用实际行号
summary_rows = [
    ("退货物流单总数", (f"=COUNTA({DET_R('A')})", RETURNS_TOTAL), "票", "核验批次物流单规模"),                                   # r7
    ("RMA授权清单总数", (f"=COUNTA({RMA_R('A')})", RMA_TOTAL), "条", "附件05授权清单"),                                          # r8
    ("四要素核验通过数", (f'=COUNTIF({DET_R('V')},"通过")', sum(1 for r in returns if r["e_pass"])), "票", "E1-E4全部通过"),   # r9
    ("四要素核验不通过数", (f'=COUNTIF({DET_R('V')},"不通过")', sum(1 for r in returns if not r["e_pass"])), "票", "任一要素不通过"),  # r10
    ("核验正常件数", (f'=COUNTIF({DET_R('W')},"正常")', anomaly_cnt["正常"]), "票", "无异常"),                                   # r11
    ("核验异常件数", (f'=COUNTIF({DET_R('W')},"<>正常")', anomaly_total), "票", "五类异常合计"),                                # r12
    ("信息缺失件数", (f'=COUNTIF({DET_R('W')},"信息缺失")', ano_by_type["信息缺失"]), "票", "必备字段缺失/节点不足"),            # r13
    ("单证不符件数", (f'=COUNTIF({DET_R('W')},"单证不符")', ano_by_type["单证不符"]), "票", "单证要素与授权/规范不符"),            # r14
    ("丢件件数", (f'=COUNTIF({DET_R('W')},"丢件")', ano_by_type["丢件"]), "票", "末节点停滞>5天未签收"),                        # r15
    ("超时件数", (f'=COUNTIF({DET_R('W')},"超时")', ano_by_type["超时"]), "票", "签收/在途超承运商SLA"),                        # r16
    ("轨迹断点件数", (f'=COUNTIF({DET_R('W')},"轨迹断点")', ano_by_type["轨迹断点"]), "票", "相邻节点间隔>48h"),                 # r17
    ("异常类型合计校验", ("=B13+B14+B15+B16+B17", anomaly_total), "票", "五类异常合计=异常件数"),                              # r18
    ("异常类型合计差", ("=B18-B12", 0), "票", "闭合校验=0"),                                                                    # r19
    ("已签收件数", (f'=COUNTIF({DET_R('AA')},"是")', sum(1 for r in returns if r["sign_time"])), "票", "签收时间非空"),          # r20
    ("在途未签收件数", (f'=COUNTIF({DET_R('AA')},"否")', sum(1 for r in returns if not r["sign_time"])), "票", "截至基准日未签收"),  # r21
    ("签收+在途闭合差", ("=B20+B21-B7", 0), "票", "已签收+在途=物流单总数"),                                                    # r22
    ("RMA已授权数", (f'=COUNTIF({RMA_R('F')},"已授权")', sum(1 for r in rma_rows if r["status"] == "已授权")), "条", "授权状态=已授权"),  # r23
    ("RMA非授权数", (f'=COUNTIF({RMA_R('F')},"<>已授权")', sum(1 for r in rma_rows if r["status"] != "已授权")), "条", "已取消/已拒绝"),  # r24
    ("RMA清单闭合差", ("=B23+B24-B8", 0), "条", "已授权+非授权=清单总数"),                                                      # r25
    ("已授权且有物流单数", (f'=COUNTIFS({RMA_R('I')},"是",{RMA_R('F')},"已授权")', auth_with_log), "条", "授权且已建物流"),       # r26
    ("应发未发数", (f'=COUNTIF({RMA_R('L')},"应发未发")', no_ship), "条", "已授权未建物流单"),                                   # r27
    ("授权闭合差", ("=B26+B27-B23", 0), "条", "有物流+应发未发=已授权"),                                                        # r28
    ("清单外物流单数", (f'=COUNTIF({DET_R('AB')},"清单外")', cleared_out), "票", "退货单号不在RMA清单"),                         # r29
    ("在册非授权发货数", (f'=COUNTIFS({RMA_R('F')},"<>已授权",{RMA_R('I')},"是")', non_auth_log), "票", "RMA非授权但已建物流单"),   # r30
    ("退货商品金额合计", (f"=SUM({DET_R('D')})", fin["goods_total"]), "元", "240票退货金额"),                                     # r31
    ("正常件退货金额", (f'=SUMIFS({DET_R('D')},{DET_R('W')},"正常")', fin["goods_normal"]), "元", "正常件金额"),                  # r32
    ("异常件退货金额", (f'=SUMIFS({DET_R('D')},{DET_R('W')},"<>正常")', fin["goods_anomaly"]), "元", "异常件金额"),               # r33
    ("金额闭合差", ("=B32+B33-B31", Decimal("0.00")), "元", "正常+异常=总额"),                                                   # r34
    ("逆向运费合计", (f"=SUM({DET_R('E')})", fin["freight_total"]), "元", "240票运费"),                                           # r35
    ("正常件运费", (f'=SUMIFS({DET_R('E')},{DET_R('W')},"正常")', fin["freight_normal"]), "元", "正常件运费"),                    # r36
    ("异常件运费", (f'=SUMIFS({DET_R('E')},{DET_R('W')},"<>正常")', fin["freight_anomaly"]), "元", "异常件运费"),                 # r37
    ("运费闭合差", ("=B36+B37-B35", Decimal("0.00")), "元", "正常+异常=总额"),                                                   # r38
    ("丢件赔付合计", (f"=SUM({DET_R('Y')})", fin["compensate_total"]), "元", "丢件运费×赔付倍数"),                               # r39
    ("丢件涉及货值", (f'=SUMIFS({DET_R('D')},{DET_R('W')},"丢件")', fin["lost_goods"]), "元", "丢件件退货金额"),                 # r40
    ("物流单闭合差", ("=B7-B11-B12", 0), "票", "总数=正常+异常"),                                                                # r41
    ("RMA金额一致性不符数", (f'=COUNTIF({RMA_R('K')},"不符")', sum(1 for r in rma_rows if r["amount_consistent"] == "不符")), "条", "应=0"),  # r42
]
MONEY_ROWS = {31, 32, 33, 34, 35, 36, 37, 38, 39, 40}
# 写表头与行
for col, h in enumerate(["指标", "数值", "单位", "口径"], 1):
    put(ws, 6, col, h, bold=True, fill=HDR_FILL)
for ri, row in enumerate(summary_rows, 7):
    for col, val in enumerate(row, 1):
        fmt = None
        if col == 2 and isinstance(val, tuple):
            if ri in MONEY_ROWS:
                fmt = NUM2_FMT
            elif isinstance(val[1], int):
                fmt = INT_FMT
        put(ws, ri, col, val, fmt=fmt)
autowidth(ws, [26, 18, 8, 56])
wrap_all(ws)
print("summary sheet done")

# ---- Sheet7 核验报告与后续动作 ----
fmt_wan = lambda x: f"{q2(x) / D(10000):.2f}"
report_rows = [
    ["核验结论", f"批次{BATCH_ID}共核验退货物流单{RETURNS_TOTAL}票：四要素通过{sum(1 for r in returns if r['e_pass'])}票、不通过{sum(1 for r in returns if not r['e_pass'])}票；判定正常{anomaly_cnt['正常']}票、异常{RETURNS_TOTAL - anomaly_cnt['正常']}票（信息缺失{ano_by_type['信息缺失']}、单证不符{ano_by_type['单证不符']}、丢件{ano_by_type['丢件']}、超时{ano_by_type['超时']}、轨迹断点{ano_by_type['轨迹断点']}）。", "核验结论总览"],
    ["异常分布", f"丢件{ano_by_type['丢件']}票涉及退货货值{fmt_wan(fin['lost_goods'])}万元，预计赔付{fin['compensate_total']:.2f}元；超时{ano_by_type['超时']}票需时效核查；断点{ano_by_type['轨迹断点']}票需承运商轨迹核实；信息缺失{ano_by_type['信息缺失']}票走补录，单证不符{ano_by_type['单证不符']}票走履约核实。", "异常件分类与时效分析"],
    ["RMA交叉核验", f"RMA清单{RMA_TOTAL}条：已授权{sum(1 for r in rma_rows if r['status'] == '已授权')}条（有物流单{auth_with_log}、应发未发{no_ship}），非授权{sum(1 for r in rma_rows if r['status'] != '已授权')}条；清单外物流单{cleared_out}票、在册非授权发货{non_auth_log}票；金额一致性不符{sum(1 for r in rma_rows if r['amount_consistent'] == '不符')}条。", "RMA授权清单核验"],
    ["金额勾稽", f"退货商品金额合计{fin['goods_total']:.2f}元（正常{fin['goods_normal']:.2f}+异常{fin['goods_anomaly']:.2f}，差0.00）；逆向运费合计{fin['freight_total']:.2f}元（正常{fin['freight_normal']:.2f}+异常{fin['freight_anomaly']:.2f}，差0.00）；丢件赔付{fin['compensate_total']:.2f}元。", "核验结论总览"],
    ["后续动作", "信息缺失票24h内补录；单证不符票48h内履约核实并确认是否拦截；丢件票立即L3升级启动赔付与客户抚慰；超时票48h内承运商时效核查、超2倍SLA启动索赔；断点票48h内向承运商核实断点区间。", "补录与升级判定"],
    ["前置治理", "将四要素核验规则、异常优先级、断点48h/丢件5天/SLA时效阈值写入逆向物流单证核验门禁；RMA授权状态与承运商名录版本化管理，避免口径漂移。", "退货物流核验明细"],
]
write_table(ws_rep, 1, ["报告主题", "结论与动作", "依据位置"], report_rows,
            widths=[14, 120, 26],
            title=f"{ENTITY} · {WAREHOUSE} 逆向物流单证核验报告与后续动作",
            notes=[f"出具主体：{LEGAL_ENTITY}逆向履约组；核验基准日{CUTOFF.isoformat()}，批次{BATCH_ID}。"])

deliverable_name = f"{ENTITY}_青浦退货仓逆向物流单证核验方案.xlsx"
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
    """独立回读交付物缓存，按规则逐项复算关键判定、汇总与勾稽。"""
    errors = []
    wbv = openpyxl.load_workbook(path, data_only=True)
    wsd = wbv["退货物流核验明细"]
    wsn = wbv["轨迹节点明细"]
    wsa = wbv["异常件分类与时效分析"]
    wse = wbv["补录与升级判定"]
    wsr = wbv["RMA授权清单核验"]
    wss = wbv["核验结论总览"]
    by_rid = {r["rid"]: r for r in returns}
    rma_by = {r["rid"]: r for r in rma_rows}
    for r in range(D_FIRST, D_LAST + 1):
        rid = wsd.cell(r, 1).value
        rec = by_rid[rid]
        if wsd.cell(r, 23).value != rec["anomaly_final"]:
            errors.append(f"{rid} 异常类型缓存错误: {wsd.cell(r, 23).value!r}!={rec['anomaly_final']!r}")
        if wsd.cell(r, 24).value != rec["anomaly_reason"]:
            errors.append(f"{rid} 异常说明缓存错误")
        if wsd.cell(r, 8).value != rec["node_count"]:
            errors.append(f"{rid} 节点数缓存错误")
        if int(wsd.cell(r, 15).value) != rec["gap_count_gt48"]:
            errors.append(f"{rid} 断点间隔数缓存错误")
        if wsd.cell(r, 27).value != ("是" if rec["sign_time"] else "否"):
            errors.append(f"{rid} 签收标记缓存错误")
        exp_comp = float(rec["compensate"])
        if abs(float(wsd.cell(r, 25).value) - exp_comp) > 0.005:
            errors.append(f"{rid} 赔付缓存错误")
    for r in range(RMA_FIRST, RMA_LAST + 1):
        rid = wsr.cell(r, 1).value
        rr = rma_by[rid]
        if wsr.cell(r, 9).value != ("是" if rr["has_logistics"] else "否"):
            errors.append(f"RMA {rid} 物流标记缓存错误")
        if wsr.cell(r, 12).value != rr["conclusion"]:
            errors.append(f"RMA {rid} 核验结论缓存错误: {wsr.cell(r, 12).value!r}!={rr['conclusion']!r}")
        if wsr.cell(r, 11).value != rr["amount_consistent"]:
            errors.append(f"RMA {rid} 金额一致性缓存错误")
    checks = {"B7": RETURNS_TOTAL, "B8": RMA_TOTAL, "B11": anomaly_cnt["正常"],
              "B12": RETURNS_TOTAL - anomaly_cnt["正常"], "B18": RETURNS_TOTAL - anomaly_cnt["正常"],
              "B19": 0, "B20": sum(1 for r in returns if r["sign_time"]),
              "B21": sum(1 for r in returns if not r["sign_time"]), "B22": 0,
              "B23": 250, "B24": 10, "B25": 0, "B26": auth_with_log, "B27": no_ship, "B28": 0,
              "B29": cleared_out, "B30": non_auth_log,
              "B34": 0, "B38": 0, "B41": 0, "B42": 0}
    for coord, exp in checks.items():
        got = wss[coord].value
        if got != exp:
            errors.append(f"总览{coord}缓存错误: {got!r}!={exp!r}")
    for coord in ("B31", "B32", "B33", "B35", "B36", "B37", "B39", "B40"):
        if wss[coord].value is None:
            errors.append(f"总览{coord}空值")
    if q2(D(wss["B32"].value) + D(wss["B33"].value) - D(wss["B31"].value)) != Decimal("0.00"):
        errors.append("总览金额勾稽差非0")
    if q2(D(wss["B36"].value) + D(wss["B37"].value) - D(wss["B35"].value)) != Decimal("0.00"):
        errors.append("总览运费勾稽差非0")
    # 补录升级 sheet 抽查
    esc_by_rid = {wse.cell(r, 1).value: r for r in range(10, 10 + len(ano_recs))}
    for rec in ano_recs[:10] + ano_recs[-5:]:
        r = esc_by_rid.get(rec["rid"])
        if r is None:
            errors.append(f"升级表缺 {rec['rid']}")
            continue
        if wse.cell(r, 3).value != rec["anomaly_final"]:
            errors.append(f"升级表 {rec['rid']} 类型缓存错误")
        if wse.cell(r, 7).value != next(e[3] for e in ESC_MATRIX if e[0] == rec["anomaly_final"]):
            errors.append(f"升级表 {rec['rid']} 时限缓存错误")
    return errors


semantic_errors = validate_deliverable_semantics(deliverable_path)
assert not semantic_errors, semantic_errors[:10]
print(f"deliverable semantic validation: errors={len(semantic_errors)}")

# ============================================================
# 九、附件公式误存扫描、spec/TASK/docs/stats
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

# ============================================================
# 十、spec.json / TASK.md / docs/tasks / stats.json / 禁用词扫描
# ============================================================
prompt = f"""你是{ENTITY}逆向履约组的资深物流核验专家。{WAREHOUSE}收到核验批次{BATCH_ID}（核验基准日{CUTOFF.isoformat()}），需要对{RETURNS_TOTAL}票退货物流单完成逆向物流单证核验，并出具完整Excel核验工作底稿。请仅依据附件01-05独立完成，不要使用外部资料。

必须完成的工作：
1. 建立{RETURNS_TOTAL}票退货物流单索引：退货单号、原订单号、品类、退货金额、运费、承运商、运单号、轨迹节点、签收信息，核对证据位置与字段口径。
2. 按附件02四要素规则逐票核验：E1退货单号（RMA在授权清单且状态=已授权+运单号格式合法）、E2承运商（在合同名录）、E3轨迹节点（≥3且含揽收）、E4签收信息（字段自洽+类型枚举+签收节点一致）。
3. 按附件02异常优先级逐票分类：信息缺失→单证不符→丢件（未签收且末节点停滞>5天）→超时（签收/在途超承运商SLA）→轨迹断点（相邻节点间隔>48h）→正常，每票仅归一个主异常类型。
4. 对全部异常票判定补录/升级流程：信息缺失走L1客服补录24h，单证不符走L2履约核实48h，丢件直接L3异常升级24h，超时走L2时效督办48h，断点走L1轨迹核实48h。
5. 交叉核验附件05 RMA授权清单{RMA_TOTAL}条：授权状态、是否已建物流单、应发未发、物流异常类型回查、退货金额与应退金额一致性。
6. 实算退货商品金额、逆向运费、丢件赔付（运费×承运商赔付倍数），输出勾稽校验；识别恰压线判例（签收耗时=SLA、间隔=48h、停滞=5天、运单号=10位）。
7. 输出一份Excel核验方案，至少包含核验结论总览、退货物流核验明细、轨迹节点明细、异常件分类与时效分析、补录与升级判定、RMA授权清单核验、核验报告与后续动作。

硬性要求：所有总数、分项数、比例和金额必须可由附件复算；{RETURNS_TOTAL}票总量=正常+异常；异常五类合计=异常总数；已签收+在途=总数；RMA清单=已授权+非授权；已授权=有物流单+应发未发；正常+异常金额/运费分项合计=总额，勾稽差=0。比例保留6位小数，金额用Decimal与ROUND_HALF_UP保留2位。交付物中关键汇总、逐票判定、异常分类、升级判定、RMA核验和金额勾稽使用真实Excel公式，并保留可回读的计算结果。"""

steps = [
    "读取附件01批次总账、节点与承运商结构，确认核验基准日2026-04-15与240票/260条规模。",
    "读取附件03退货物流明细与轨迹节点明细、字段口径，建立240票退货单索引与节点级证据链。",
    "按附件02四要素规则逐票判定E1-E4：单号在册与格式、承运商名录、节点数与揽收、签收字段自洽与枚举。",
    "按异常优先级逐票分类五类异常；对丢件/超时/断点用节点间隔、末节点停滞天数、签收耗时与SLA实算判定。",
    "按升级矩阵对95票异常逐票判定补录/核实/升级层级、责任方与处理时限。",
    "交叉核验RMA清单260条：授权状态、物流单匹配、应发未发、金额一致性，回查物流异常类型。",
    "完成COUNTIF/COUNTIFS/SUMIFS逐项复核、计数闭合、金额勾稽和公式缓存校验，形成可审计Excel核验方案。",
]

golden = f"""《{ENTITY}_{WAREHOUSE}逆向物流单证核验方案》目标结论

一、总体结论
核验批次{BATCH_ID}共{RETURNS_TOTAL}票退货物流单、RMA授权清单{RMA_TOTAL}条。四要素核验通过{sum(1 for r in returns if r['e_pass'])}票、不通过{sum(1 for r in returns if not r['e_pass'])}票；判定正常{anomaly_cnt['正常']}票、异常{RETURNS_TOTAL - anomaly_cnt['正常']}票，异常率{pct6_percent(RETURNS_TOTAL - anomaly_cnt['正常'], RETURNS_TOTAL)}。异常分布：信息缺失{ano_by_type['信息缺失']}、单证不符{ano_by_type['单证不符']}、丢件{ano_by_type['丢件']}、超时{ano_by_type['超时']}、轨迹断点{ano_by_type['轨迹断点']}，五类合计{RETURNS_TOTAL - anomaly_cnt['正常']}闭合。

二、四要素核验
E1退货单号：RMA在授权清单且状态=已授权、运单号长度≥10位且前缀与承运商一致；E2承运商在合同名录5家内；E3轨迹节点≥3且含揽收节点；E4签收时间与签收类型同空或同非空且类型∈四类枚举、最新节点=已签收时签收时间必填。要素不通过{sum(1 for r in returns if not r['e_pass'])}票，主要集中于信息缺失与单证不符类。

三、异常识别
丢件{ano_by_type['丢件']}票：未签收且末节点距基准日>5天，涉及退货货值{fmt_wan(fin['lost_goods'])}万元，预计赔付{fin['compensate_total']:.2f}元；超时{ano_by_type['超时']}票按承运商SLA逐票核算签收/在途耗时；断点{ano_by_type['轨迹断点']}票存在相邻节点间隔>48小时；信息缺失{ano_by_type['信息缺失']}票缺承运商/运单号/轨迹节点/签收信息；单证不符{ano_by_type['单证不符']}票含清单外{cleared_out}票、在册非授权{non_auth_log}票及单号格式异常。恰压线判例：签收耗时=SLA、间隔=48h、停滞=5天、运单号=10位均按闭区间正确判定。

四、补录与升级
95票异常全部完成流程判定：信息缺失→L1客服补录24h；单证不符→L2履约核实48h；丢件→L3异常升级24h并启动赔付；超时→L2时效督办48h；断点→L1轨迹核实48h。

五、RMA交叉核验
清单{RMA_TOTAL}条：已授权{sum(1 for r in rma_rows if r['status'] == '已授权')}条（有物流单{auth_with_log}、应发未发{no_ship}），非授权{sum(1 for r in rma_rows if r['status'] != '已授权')}条；清单外物流单{cleared_out}票、在册非授权发货{non_auth_log}票；金额一致性不符{sum(1 for r in rma_rows if r['amount_consistent'] == '不符')}条。

六、金额勾稽
退货商品金额合计{fin['goods_total']:.2f}元=正常{fin['goods_normal']:.2f}+异常{fin['goods_anomaly']:.2f}（差0.00）；逆向运费合计{fin['freight_total']:.2f}元=正常{fin['freight_normal']:.2f}+异常{fin['freight_anomaly']:.2f}（差0.00）；丢件赔付{fin['compensate_total']:.2f}元。

七、交付物说明
交付物为《{deliverable_name}》，含核验结论总览、退货物流核验明细、轨迹节点明细、异常件分类与时效分析、补录与升级判定、RMA授权清单核验、核验报告与后续动作7张工作表。关键汇总、逐票判定、异常分类、升级判定、RMA核验和金额勾稽使用真实Excel公式并保留OOXML缓存值，可回读复核。"""

rubrics = [
    ["物流单与RMA索引完整性",
     f"正确识别退货物流单{RETURNS_TOTAL}票、RMA授权清单{RMA_TOTAL}条、轨迹节点{len(node_rows)}条，逐票建立退货单号/原订单号/品类/金额/运费/承运商/运单号/节点/签收全字段索引，无遗漏、无重复、无串项。",
     "单证核验的首要控制点是对象边界与索引一致性；物流单与RMA清单口径不同（240票vs260条），混淆会导致交叉核验全部失真。",
     "附件01「批次概况」、附件03「退货物流明细」「轨迹节点明细」、附件05「RMA退货授权清单」；交付物「退货物流核验明细」A-G列、「RMA授权清单核验」。",
     f"物流单{RETURNS_TOTAL}、RMA{RMA_TOTAL}、节点{len(node_rows)}；索引误差为0。",
     "物流单号与RMA号同属RT2026-XXXX号段但口径不同；清单外物流单（0261-0264）只在物流侧出现；节点按单号+序号排序。",
     "漏票、把RMA清单数当物流单数、把节点数当票数、清单外单号误并入RMA。"],
    ["四要素核验执行",
     f"逐票判定E1-E4：E1退货单号（RMA在册且状态=已授权+运单号≥10位且前缀=承运商前缀）、E2承运商在5家合同名录、E3节点≥3且含揽收、E4签收字段自洽+类型枚举+签收节点一致；四要素通过{sum(1 for r in returns if r['e_pass'])}票、不通过{sum(1 for r in returns if not r['e_pass'])}票。",
     "四要素是单证完整性硬边界；要素判定必须逐票公式化，不能抽样或目测。",
     "附件02「四要素核验规则」、附件03明细、附件04承运商名录、附件05授权清单；交付物「退货物流核验明细」R-U列。",
     f"通过{sum(1 for r in returns if r['e_pass'])}、不通过{sum(1 for r in returns if not r['e_pass'])}；要素误差为0。",
     "运单号前缀须与承运商对应（非仅合法前缀）；签收类型枚举四类；最新节点=已签收时签收时间必填；恰=10位按合法。",
     "只核总数不核逐票、前缀只查合法不查承运商一致、签收类型枚举放宽、签收节点与签收时间不一致未识别。"],
    ["异常分类判定与优先级",
     f"按 信息缺失→单证不符→丢件→超时→轨迹断点→正常 首匹配归类：信息缺失{ano_by_type['信息缺失']}、单证不符{ano_by_type['单证不符']}、丢件{ano_by_type['丢件']}、超时{ano_by_type['超时']}、轨迹断点{ano_by_type['轨迹断点']}、正常{anomaly_cnt['正常']}，每票仅归一个主异常类型。",
     "异常分类是核验结论核心；优先级保证信息缺失优先于单证不符、丢件优先于超时，避免一票多归导致计数不闭合。",
     "附件02「异常分类与优先级」「判定口径」、附件03节点明细；交付物「退货物流核验明细」W-X列、「异常件分类与时效分析」。",
     f"异常合计{RETURNS_TOTAL - anomaly_cnt['正常']}；五类{ano_by_type['信息缺失']+ano_by_type['单证不符']+ano_by_type['丢件']+ano_by_type['超时']+ano_by_type['轨迹断点']}闭合；误差为0。",
     "丢件=未签收且末节点停滞>5天；超时=签收耗时>SLA或未签收揽收至基准日>SLA；断点=相邻间隔>48h；恰=阈值按未超。",
     "丢件与超时混淆、断点当超时、信息缺失与单证不符边界不清、一票多类重复计数。"],
    ["时效与轨迹深度分析",
     f"按承运商核算物流单数、已签收/在途、平均签收耗时h、SLA达标率、赔付金额；断点按相邻节点间隔>48h判定，丢件按末节点停滞>5天判定，超时按承运商SLA（SF72/JD96/YT120/ZT120/MB96）判定。",
     "时效分析把异常分类落到承运商合同口径；SLA逐承运商不同，混用会导致超时误判。",
     "附件04「合同承运商名录」「时效与赔付标准」、附件03节点明细；交付物「异常件分类与时效分析」承运商表。",
     "5家承运商分组合计=240票；SLA达标率分母=已签收数；断点阈值48h、丢件阈值5天。",
     "用统一时效替代分承运商SLA、分母用总票数而非已签收数、间隔阈值用24h或72h、停滞天数用自然日含端点。",
     "SLA张冠李戴、达标率分母错误、断点/丢件阈值口径漂移、只给总数不给分承运商。"],
    ["补录与升级流程判定",
     f"对{RETURNS_TOTAL - anomaly_cnt['正常']}票异常逐票判定：信息缺失→L1客服补录24h、单证不符→L2履约核实48h、丢件→L3异常升级24h、超时→L2时效督办48h、轨迹断点→L1轨迹核实48h；责任方与处理动作与附件02矩阵一致。",
     "补录与升级是异常闭环关键；层级/责任方/时限必须与规范矩阵逐项对应，不得自造口径。",
     "附件02「升级矩阵」「补录流程」、附件04「异常处理渠道」；交付物「补录与升级判定」。",
     f"异常{RETURNS_TOTAL - anomaly_cnt['正常']}票全部有层级/责任方/时限；时限误差为0。",
     "信息缺失=补录非升级；丢件=L3立即升级；时限自基准日次日起算；责任方按矩阵。",
     "异常票漏判流程、层级与类型错配、时限单位混用（天/小时）、责任方写成泛称。"],
    ["RMA清单交叉核验",
     f"核验RMA清单{RMA_TOTAL}条：已授权{sum(1 for r in rma_rows if r['status'] == '已授权')}、非授权{sum(1 for r in rma_rows if r['status'] != '已授权')}；已授权有物流单{auth_with_log}、应发未发{no_ship}；清单外物流单{cleared_out}票、在册非授权发货{non_auth_log}票；逐条回查物流异常类型与金额一致性（不符{sum(1 for r in rma_rows if r['amount_consistent'] == '不符')}）。",
     "RMA交叉核验把物流单证与授权事实对齐；应发未发与清单外单是双向差异，漏一侧即核验不完整。",
     "附件05「RMA退货授权清单」「授权口径」、附件03明细；交付物「RMA授权清单核验」。",
     f"清单{RMA_TOTAL}=已授权{sum(1 for r in rma_rows if r['status'] == '已授权')}+非授权{sum(1 for r in rma_rows if r['status'] != '已授权')}；已授权=有物流{auth_with_log}+应发未发{no_ship}；金额不符=0。",
     "已取消/已拒绝RMA产生物流单按单证不符；应发未发仅指已授权无物流；金额按应退金额口径比对。",
     "只核物流单不核RMA、应发未发漏统计、金额一致性用四舍五入口径放宽、非授权状态误判为已授权。"],
    ["边界判例与恰压线识别",
     f"完整识别恰压线判例：签收耗时=承运商SLA判达标、相邻间隔=48h判未断、末节点停滞=5天判非丢件（落超时）、运单号=10位判格式合法、已授权RMA边界号段判在册。",
     "恰压线判例是核验规则边界正确性的试金石；闭区间口径下边界值必须判达标/未超/合法，不能误判为异常。",
     "附件02「判定口径」、附件04「时效与赔付标准」；交付物「退货物流核验明细」「异常件分类与时效分析」。",
     "签收耗时=SLA、间隔=48h、停滞=5天、单号=10位共4类判例；判定误差为0。",
     "恰等于SLA/48h/5天/10位按达标/未断/非丢件/合法处理（闭区间）；下放优先原则不适用本场景。",
     "把耗时=SLA当超时、间隔=48h当断点、停滞=5天当丢件、单号=10位当格式非法。"],
    ["汇总闭合、公式与金额勾稽",
     f"交付物使用真实Excel公式：{RETURNS_TOTAL}票逐票四要素与异常判定、{len(node_rows)}条节点间隔、{RMA_TOTAL}条RMA核验、5家承运商时效、95票升级判定；计数闭合（{RETURNS_TOTAL}=正常{anomaly_cnt['正常']}+异常{RETURNS_TOTAL-anomaly_cnt['正常']}）、金额勾稽差=0；OOXML缓存回读零误差。",
     "核验方案必须可复算可审计；公式与缓存保证工作底稿可读、可算、可审，计数与金额闭合是硬约束。",
     "附件01-05全部、交付物「核验结论总览」B4-B35；「退货物流核验明细」H-AB列。",
     f"正常{anomaly_cnt['正常']}+异常{RETURNS_TOTAL-anomaly_cnt['正常']}={RETURNS_TOTAL}；退货金额{fin['goods_total']:.2f}=正常{fin['goods_normal']:.2f}+异常{fin['goods_anomaly']:.2f}；容差0.01元。",
     "公式可采用等效Excel写法，但结果、口径和缓存值不得偏离；占比6dp舍入残差≤0.00001属正常。",
     "只写定性结论不列逐票判定、硬编码结果冒充公式、缺缓存值、分项合计不等于总额、勾稽差非0。"],
    ["证据链与单证一致性",
     f"逐票判定须携带证据位置且与附件03台账一一对应；轨迹节点明细须支撑间隔/停滞/耗时复算；承运商须与附件04合同名录一致；RMA核验须与附件05清单逐条对应、金额一致性不符=0。",
     "证据链是核验结论可审计、可复核的前提；节点明细是断点/丢件/超时判定的唯一证据，承运商名录是E2/SLA/赔付的唯一依据。",
     "附件03「字段口径」「轨迹节点明细」、附件04「合同承运商名录」、附件05「RMA退货授权清单」；交付物「退货物流核验明细」Z列、「轨迹节点明细」、「RMA授权清单核验」。",
     f"{RETURNS_TOTAL}票证据位置非空率100%；承运商口径矛盾数=0；RMA核验覆盖率={RMA_TOTAL}/{RMA_TOTAL}=100%；金额不符=0。",
     "证据位置可采用附件03行号或台账定位号等可复核引用方式；节点时间以承运商回传为准；金额以RMA应退口径为准。",
     "缺失证据位置无法回查、节点明细与汇总值矛盾未识别、承运商与名录不一致、RMA金额比对口径错误、只给结论不给证据链。"],
    ["核验报告与治理建议（加分项）",
     "在完成基础核验外，给出可执行的逆向物流治理建议：丢件高发承运商赔付谈判与路由调整、超时件时效SLA分级管理、断点承运商轨迹回传整改、信息缺失字段在承运商接口侧补齐校验、单证不符拦截前置到揽收环节、应发未发催办与清单外单号源头管控。",
     "高质量核验不仅定位本次异常，还应把规则沉淀为逆向物流门禁，降低后续单证异常率。",
     "交付物「核验报告与后续动作」「异常件分类与时效分析」「补录与升级判定」。",
     "至少提出3项可执行建议，且与本次丢件/超时/断点/缺失/不符数据直接对应。",
     "建议可侧重流程、系统或承运商治理，但不得改变本次已适用的核验规则、阈值和升级矩阵。",
     "泛泛写加强管理、未引用具体类型/承运商/数字、建议绕过授权或赔付约束、把建议当成已执行结论。"],
]

spec = {
    "tid": TID,
    "s2": "退货逆向履约工作流",
    "s3": "核验退货物流信息",
    "industry": "零售电商",
    "meta_hit": False,
    "skill_desc": "",
    "roles": "",
    "ability_options": "",
    "ability": "待领题后按平台技能能力选项勾选（spec-pending）",
    "ability_pick": [],
    "qualification": "8年以上电商逆向物流与退货履约经验，主导过退货单证核验、承运商时效管理、丢件索赔与异常升级流程建设；熟悉四要素核验、SLA时效判定、轨迹断点识别、RMA授权交叉核对和补录升级矩阵，能够把逆向物流核验转化为可审计的Excel工作底稿。",
    "prompt": prompt,
    "attach_list": "附件01_逆向物流批次总账.xlsx；附件02_退货物流核验规范.xlsx；附件03_退货物流明细台账.xlsx；附件04_承运商服务与时效台账.xlsx；附件05_RMA退货授权清单.xlsx",
    "long_attach1": "5份附件分别承载核验批次与时效阈值、四要素核验规则与异常分类升级矩阵、240票退货物流明细与轨迹节点、承运商合同名录与SLA赔付标准、RMA退货授权清单。物流单证核验必须跨附件关联物流明细、节点证据、核验规范、承运商合同和授权清单，缺少任一附件都无法唯一复算四要素判定、异常分类、升级流程或RMA交叉核验，因此必须作为长附件提供。",
    "steps": steps,
    "golden": golden,
    "deliverable": deliverable_name,
    "long_attach2": "理想回复附件是完整Excel逆向物流单证核验方案，内含240票逐票四要素判定与异常分类、1100余条轨迹节点间隔核验、95票补录升级判定、260条RMA授权交叉核验、5家承运商时效赔付分析、金额勾稽和核验报告，并使用真实公式与缓存值支撑复算；仅文本回复无法承载逐票证据链、COUNTIFS复核和金额勾稽，因此必须提供。",
    "rubrics": rubrics,
    "online": False,
    "difficulty": "high",
    "position": "逆向物流与退货核验专家",
}
json.dump(spec, open(os.path.join(TMP, "spec.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)

task_md = f'''---
title: 核验退货物流信息 题目卡片
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 核验退货物流信息 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 退货逆向履约工作流 |
| 三级Skill | 核验退货物流信息 |
| 对应岗位 | 待领取后回填（P2，meta_hit=false） |
| 状态 | 待领取 |
| 能力选择 | 待领题后按平台技能能力选项勾选（spec-pending） |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

{WAREHOUSE} 逆向物流单证核验（批次{BATCH_ID}，基准日{CUTOFF.isoformat()}）：对 {RETURNS_TOTAL} 票退货物流单做退货单号/承运商/轨迹节点/签收信息四要素核验，识别信息缺失/单证不符/丢件/超时/轨迹断点五类异常，判定补录与升级流程，并交叉核验 RMA 授权清单 {RMA_TOTAL} 条。任务链路为批次索引→四要素核验→异常分类→升级判定→RMA交叉核验→金额勾稽→闭合校验。

meta 说明：本题为 wave_70 T5 P2，`skill_desc/roles/ability_options` 留空，`ability` 使用占位串，`ability_pick=[]`，`meta_hit=false`。领题后按平台实际能力选项回填 `tmp/form_extra.json`；平台能力选项数量/顺序以领取时为准。

## 关键数字（tmp/stats.json 实算）

- 物流单 {RETURNS_TOTAL} 票、RMA 清单 {RMA_TOTAL} 条、轨迹节点 {len(node_rows)} 条；四要素通过 {sum(1 for r in returns if r['e_pass'])}、不通过 {sum(1 for r in returns if not r['e_pass'])}。
- 异常 {RETURNS_TOTAL - anomaly_cnt['正常']} 票：信息缺失 {ano_by_type['信息缺失']}、单证不符 {ano_by_type['单证不符']}、丢件 {ano_by_type['丢件']}、超时 {ano_by_type['超时']}、轨迹断点 {ano_by_type['轨迹断点']}；正常 {anomaly_cnt['正常']}。
- RMA：已授权 {sum(1 for r in rma_rows if r['status'] == '已授权')}（有物流 {auth_with_log}+应发未发 {no_ship}）、非授权 {sum(1 for r in rma_rows if r['status'] != '已授权')}；清单外 {cleared_out}、在册非授权 {non_auth_log}。
- 金额：退货货值 {fin['goods_total']:.2f} 元、运费 {fin['freight_total']:.2f} 元、丢件赔付 {fin['compensate_total']:.2f} 元；勾稽差 0.00。
- 交付物公式：{len(expected_cache)} 个公式单元格，OOXML 缓存值回读零误差。

## 产物清单

- `attachments/`（5）：附件01_逆向物流批次总账.xlsx、附件02_退货物流核验规范.xlsx、附件03_退货物流明细台账.xlsx、附件04_承运商服务与时效台账.xlsx、附件05_RMA退货授权清单.xlsx
- `deliverables/`（1）：{deliverable_name}（7 表，真实 Excel 公式+OOXML 缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94 行=70 rubric+24 其他）
- `attempt_input/`：不创建
'''
open(os.path.join(PKG, "TASK.md"), "w", encoding="utf-8").write(task_md)

doc_md = f'''---
title: 核验退货物流信息 题目档案
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 核验退货物流信息

## 基本信息

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 退货逆向履约工作流 |
| 三级Skill | 核验退货物流信息 |
| 对应岗位 | 待领取后回填（P2，meta_hit=false） |
| 场景 | {WAREHOUSE} 逆向物流单证核验：对批次{BATCH_ID}（基准日{CUTOFF.isoformat()}）{RETURNS_TOTAL}票退货物流单做四要素核验与五类异常识别，判定补录升级流程，交叉核验RMA清单{RMA_TOTAL}条，输出可审计Excel核验方案 |
| 状态 | 待领取（答案包已生成） |
| 提交通道 | Xpert mark-v3 表单（豆包区实测回填 → 暂存 → 提交 → 「已完成全部题目」验证） |

## 作答配置

- 能力选择：待领题后按平台技能能力选项勾选（spec-pending）；平台能力选项数量/顺序以领取时为准。
- meta_hit=false：`skill_desc/roles/ability_options` 留空，`ability` 使用占位串，`ability_pick=[]`。领题后按平台实际能力选项回填。
- 难度：高；联网：否；联网时限：否。
- Rubric：10 条（rubrics10 为加分项，见 answer.json 评分标准分组）。

## 场景区隔

- 本题是**逆向物流在途单证核验**（退货单号/承运商/轨迹节点/签收信息四要素+异常分类+补录升级），与同 s2 的 T1 收货差异核验（RMA预期vs实收四维比对、质检分级、差异金额）不同：T1 在退货仓收货环节比对实物，本题在物流在途环节核验单证与轨迹。
- 与 T2 更新退货库存状态（质检分级→可售/残品/报废/返修流转）、T3 换货补发联动库存、T4 逆向履约成本归集、T6/T7 退货分流规则均不同：本题只做物流信息核验与异常升级判定，不涉及库存状态、成本归集或分流规则。
- 异常分类按 信息缺失→单证不符→丢件→超时→轨迹断点→正常 首匹配归类；恰压线按闭区间判达标/未超/合法。

## 关键数字（tmp/stats.json 实算）

- 物流单 {RETURNS_TOTAL} 票、RMA 清单 {RMA_TOTAL} 条、节点 {len(node_rows)} 条；四要素通过 {sum(1 for r in returns if r['e_pass'])}、不通过 {sum(1 for r in returns if not r['e_pass'])}。
- 异常 {RETURNS_TOTAL - anomaly_cnt['正常']} 票：信息缺失 {ano_by_type['信息缺失']}、单证不符 {ano_by_type['单证不符']}、丢件 {ano_by_type['丢件']}、超时 {ano_by_type['超时']}、断点 {ano_by_type['轨迹断点']}；正常 {anomaly_cnt['正常']}。
- RMA：已授权 {sum(1 for r in rma_rows if r['status'] == '已授权')}（有物流 {auth_with_log}+应发未发 {no_ship}）、非授权 {sum(1 for r in rma_rows if r['status'] != '已授权')}；清单外 {cleared_out}、在册非授权 {non_auth_log}。
- 金额：退货货值 {fin['goods_total']:.2f} 元、运费 {fin['freight_total']:.2f} 元、丢件赔付 {fin['compensate_total']:.2f} 元；勾稽差 0.00。
- 公式质量：交付物 {len(expected_cache)} 个公式单元格，OOXML 缓存值回读零误差。

## 产物清单

| 目录 | 文件 |
|---|---|
| `attachments/` | 附件01_逆向物流批次总账.xlsx, 附件02_退货物流核验规范.xlsx, 附件03_退货物流明细台账.xlsx, 附件04_承运商服务与时效台账.xlsx, 附件05_RMA退货授权清单.xlsx |
| `deliverables/`（GT） | {deliverable_name}（7 表：核验结论总览/退货物流核验明细/轨迹节点明细/异常件分类与时效分析/补录与升级判定/RMA授权清单核验/核验报告与后续动作，含真实 Excel 公式与 OOXML 缓存值） |
| `tmp/` | spec.json / gen_data.py / stats.json / build 产物（rubrics_fill/form_extra/fill_task/upload_files） |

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
# 十一、禁用词扫描与 stats.json
# ============================================================
BANNED = ["朵" + "芽", "do" + "oya", "乐" + "购" + "优" + "品"]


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
            if word in lower:
                hits.append((os.path.relpath(p, PKG), word))
    return hits


brand_hits = scan_forbidden()
assert not brand_hits, brand_hits[:5]

stats = dict(
    tid=TID, entity=ENTITY, legal_entity=LEGAL_ENTITY, warehouse=WAREHOUSE,
    batch_id=BATCH_ID, generated_date=TODAY,
    batch_start=BATCH_START.isoformat(), batch_end=BATCH_END.isoformat(), cutoff=CUTOFF.isoformat(),
    scenario="逆向物流单证核验：四要素核验+五类异常识别+补录升级判定+RMA交叉核验",
    carriers=[dict(code=c[0], name=c[1], prefix=c[2], sla_h=c[3], mult=float(c[4])) for c in CARRIERS],
    thresholds=dict(break_gap_h=BREAK_GAP_H, lost_stall_d=LOST_STALL_D, sign_types=SIGN_TYPES),
    logistics=dict(
        total=RETURNS_TOTAL, node_rows=len(node_rows),
        signed=sum(1 for r in returns if r["sign_time"]),
        transit=sum(1 for r in returns if not r["sign_time"]),
        e_pass=sum(1 for r in returns if r["e_pass"]),
        e_fail=sum(1 for r in returns if not r["e_pass"]),
        per_carrier=dict(carrier_cnt),
    ),
    anomalies=dict(
        total=sum(1 for r in returns if r["anomaly_final"] != "正常"),
        normal=anomaly_cnt["正常"],
        by_type=dict(anomaly_cnt),
        esc_counts={t: sum(1 for r in returns if r["anomaly_final"] == t) for t in ANOMALY_TYPES},
    ),
    rma=dict(
        total=RMA_TOTAL,
        authorized=sum(1 for r in rma_rows if r["status"] == "已授权"),
        non_authorized=sum(1 for r in rma_rows if r["status"] != "已授权"),
        with_logistics=auth_with_log, no_shipment=no_ship,
        out_of_list=cleared_out, non_auth_shipped=non_auth_log,
        amount_mismatch=sum(1 for r in rma_rows if r["amount_consistent"] == "不符"),
    ),
    financial=dict(
        goods_total=float(fin["goods_total"]), goods_normal=float(fin["goods_normal"]),
        goods_anomaly=float(fin["goods_anomaly"]),
        freight_total=float(fin["freight_total"]), freight_normal=float(fin["freight_normal"]),
        freight_anomaly=float(fin["freight_anomaly"]),
        compensate_total=float(fin["compensate_total"]), lost_goods=float(fin["lost_goods"]),
        goods_closure=float(q2(fin["goods_normal"] + fin["goods_anomaly"] - fin["goods_total"])),
        freight_closure=float(q2(fin["freight_normal"] + fin["freight_anomaly"] - fin["freight_total"])),
    ),
    boundary_cases=[
        dict(case="签收耗时=SLA", rule="超时判定闭区间：=上限按达标", count=1),
        dict(case="相邻间隔=48h", rule="断点判定闭区间：=48h按未断", count=1),
        dict(case="末节点停滞=5天", rule="丢件判定闭区间：=5天按未超（落超时）", count=1),
        dict(case="运单号=10位", rule="单号格式闭区间：≥10位按合法", count=1),
    ],
    formula_verification=dict(
        formula_cells=len(expected_cache), cached_formula_nodes=cached_formula_nodes,
        cache_errors=len(formula_errors), semantic_errors=len(semantic_errors),
        zero_error=len(formula_errors) == 0, semantic_zero_error=len(semantic_errors) == 0,
    ),
    files=dict(
        attachments=[os.path.basename(p) for p in attachment_paths],
        deliverable=deliverable_name, attachment_count=len(attachment_paths), deliverable_count=1,
    ),
    items=[dict(
        rid=r["rid"], oid=r["oid"], cat=r["cat"], amount=float(r["amount"]),
        freight=float(r["freight"]), carrier=r["carrier"] or "", tracking=r.get("tracking") or "",
        node_count=r["node_count"], last_type=r["last_type"],
        sign_time=r["sign_time"].isoformat() if r["sign_time"] else "",
        sign_type=r["sign_type"], anomaly=r["anomaly_final"], reason=r["anomaly_reason"],
        e1=r["e"][0], e2=r["e"][1], e3=r["e"][2], e4=r["e"][3],
        max_gap=round(r["max_gap"], 1), stall_d=(round(r["stall_d"], 2) if r["stall_d"] is not None else None),
        th_hours=(round(r["th_hours"], 1) if r["th_hours"] is not None else None),
        compensate=float(r["compensate"]),
    ) for r in returns],
    assertions=dict(
        returns_is_240=len(returns) == RETURNS_TOTAL,
        rma_is_260=len(rma_rows) == RMA_TOTAL,
        anomaly_closure=sum(1 for r in returns if r["anomaly_final"] != "正常") == RETURNS_TOTAL - anomaly_cnt["正常"],
        normal_count=anomaly_cnt["正常"] == 145,
        missing_count=anomaly_cnt["信息缺失"] == 28,
        invalid_count=anomaly_cnt["单证不符"] == 13,
        lost_count=anomaly_cnt["丢件"] == 18,
        timeout_count=anomaly_cnt["超时"] == 22,
        break_count=anomaly_cnt["轨迹断点"] == 14,
        rma_closure=sum(1 for r in rma_rows if r["status"] == "已授权") + sum(1 for r in rma_rows if r["status"] != "已授权") == RMA_TOTAL,
        auth_closure=auth_with_log + no_ship == sum(1 for r in rma_rows if r["status"] == "已授权"),
        amount_consistent_all=sum(1 for r in rma_rows if r["has_logistics"] and r["amount_consistent"] == "一致") == auth_with_log + non_auth_log,
        financial_closure=q2(fin["goods_normal"] + fin["goods_anomaly"]) == fin["goods_total"],
        freight_closure=q2(fin["freight_normal"] + fin["freight_anomaly"]) == fin["freight_total"],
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
    "returns": len(returns), "rma": len(rma_rows), "nodes": len(node_rows),
    "anomalies": dict(anomaly_cnt), "cleared_out": cleared_out, "non_auth": non_auth_log,
    "no_ship": no_ship, "financial": {k: float(v) for k, v in fin.items()},
    "formulas": len(expected_cache),
}, ensure_ascii=False, sort_keys=True))
print("files:", sorted(os.listdir(ATT)), "|", sorted(os.listdir(DEL)))
