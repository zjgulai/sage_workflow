#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037506007699236 商品可售率管理工作流 > 跟踪缺货恢复进度（P2，meta_hit=false）
场景：棉朵BloomBaby 18 个缺货 SKU 补货恢复全链路跟踪（2026-10 缺货窗口，报表基准日 2026-10-31），
      覆盖采购确认→供应商发货→到仓收货→质检上架→渠道库存同步恢复销售五节点，
      按 SKU×渠道×仓库（72 个渠道库存池）计算恢复达成率、逾期时长、未恢复原因与剩余销售损失，
      输出缺货恢复看板、升级催办清单与复售验证结果。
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

TID = "7709037506007699236"
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
TMP = HERE
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ENTITY = "棉朵BloomBaby"
LEGAL_ENTITY = "棉朵（上海）母婴科技有限公司"
REPORT_DATE = date(2026, 10, 31)          # 跟踪报表基准日
QC_SLA_H = 48                            # 质检时长 SLA（小时），恰=48 不逾期
PLAN_RECOVER_DAYS = 4                    # 计划可售恢复 = 预计到货日 + 4 天
RESUME_PASS = Decimal("0.80")            # 复售达成率 >=0.80 判复售达标
SKU_PASS = Decimal("0.90")               # SKU恢复达成率 >=0.90 判恢复达成
SKU_MID = Decimal("0.50")                # >=0.50 判恢复中，否则恢复滞后
ESCALATE_DAYS = 3                        # 逾期天数 >=3 触发升级
ESCALATE_RATIO = Decimal("0.50")         # SKU恢复达成率 <0.50 触发升级
VERIFY_DAYS = 3                          # 复售验证期天数上限

# ============================================================
# 一、样式、公式缓存与通用写表工具（沿用答案包通用件）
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
RATIO6_FMT = "0.000000"
PCT6_FMT = "0.000000%"


def D(x):
    return Decimal(str(x))


def q2(x):
    return Decimal(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def q6(x):
    return Decimal(x).quantize(Decimal("0.000001"), rounding=ROUND_HALF_UP)


def fnum(x):
    return float(x) if isinstance(x, Decimal) else x


def q6f(x):
    """模拟 Excel ROUND(x,6)：对 double 做十进制半入保留6位。"""
    return float(Decimal(str(x)).quantize(Decimal("0.000001"), rounding=ROUND_HALF_UP))


def q2f(x):
    return float(Decimal(str(x)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))


def ratio6(a, b):
    """恢复/复售达成率：浮点除法+Excel语义6位小数。"""
    return q6f(a / b) if b else 0.0


def pct6_ratio(a, b):
    return float(q6(D(a) / D(b))) if b else 0.0


def pct6_percent_str(a, b):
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
                if val is None:
                    v_el = c_el.find(f"{{{ns}}}v")
                    if v_el is not None:
                        c_el.remove(v_el)
                    continue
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
# 二、主数据：18 个缺货 SKU / 4 渠道 / 3 仓库
# ============================================================
# SKU: code, name, cat_code, cat_name, supplier, price(元/件), wh, daily(件/日),
#      tier(A顺利/B部分/C滞后), stockout_start, stockout_reason
CATS = {
    "NF": "奶粉与米粉", "DP": "纸尿裤", "WS": "湿巾",
    "CR": "婴童洗护", "FD": "辅食", "FE": "喂养器具",
}
SKUS = [
    # ---- WH-SH 华东仓 ----
    ("BD-NF-01", "棉朵BloomBaby婴幼儿配方奶粉3段 900g/罐", "NF", "山东菏泽乳业合作社",
     Decimal("268.00"), "WH-SH", 2100, "C", date(2026, 10, 6), "供应商断货"),
    ("BD-DP-01", "棉朵BloomBaby超薄纸尿裤M码 78片/包", "DP", "尤金纸业供应链",
     Decimal("79.90"), "WH-SH", 1500, "B", date(2026, 10, 9), "物流干线延误"),
    ("BD-WS-01", "棉朵BloomBaby纯水湿巾80抽/包", "WS", "广州日化ODM恒安",
     Decimal("19.90"), "WH-SH", 720, "B", date(2026, 10, 11), "系统库存同步故障"),
    ("BD-CR-01", "棉朵BloomBaby婴儿温和沐浴露500ml", "CR", "广州日化ODM恒安",
     Decimal("39.90"), "WH-SH", 260, "B", date(2026, 10, 12), "大促备货挤占"),
    ("BD-FD-01", "棉朵BloomBaby婴儿磨牙棒高铁燕麦 20g×6", "FD", "黑龙江粮油集团",
     Decimal("29.90"), "WH-SH", 210, "B", date(2026, 10, 10), "海运头程延误"),
    ("BD-FE-01", "棉朵BloomBaby宽口径奶瓶240ml/只", "FE", "宁波硅胶制品厂",
     Decimal("45.00"), "WH-SH", 280, "B", date(2026, 10, 13), "质检不合格整批退货"),
    # ---- WH-GZ 华南仓 ----
    ("BD-NF-02", "棉朵BloomBaby较大婴儿配方奶粉2段 800g/罐", "NF", "山东菏泽乳业合作社",
     Decimal("228.00"), "WH-GZ", 640, "A", date(2026, 10, 13), "供应商断货"),
    ("BD-DP-02", "棉朵BloomBaby超薄纸尿裤L码 66片/包", "DP", "尤金纸业供应链",
     Decimal("85.00"), "WH-GZ", 980, "A", date(2026, 10, 15), "物流干线延误"),
    ("BD-WS-02", "棉朵BloomBaby婴儿湿巾120抽/包", "WS", "广州日化ODM恒安",
     Decimal("25.90"), "WH-GZ", 560, "A", date(2026, 10, 14), "系统库存同步故障"),
    ("BD-CR-02", "棉朵BloomBaby婴童身体乳200ml", "CR", "广州日化ODM恒安",
     Decimal("45.00"), "WH-GZ", 190, "A", date(2026, 10, 16), "大促备货挤占"),
    ("BD-FD-02", "棉朵BloomBaby婴儿蔬菜泥120g×6袋", "FD", "黑龙江粮油集团",
     Decimal("39.90"), "WH-GZ", 240, "A", date(2026, 10, 15), "海运头程延误"),
    ("BD-FE-02", "棉朵BloomBaby硅胶奶嘴Y孔 2只装", "FE", "宁波硅胶制品厂",
     Decimal("29.90"), "WH-GZ", 160, "A", date(2026, 10, 17), "质检不合格整批退货"),
    # ---- WH-TJ 华北仓 ----
    ("BD-NF-03", "棉朵BloomBaby婴儿米粉原味 450g/盒", "NF", "黑龙江粮油集团",
     Decimal("59.90"), "WH-TJ", 380, "B", date(2026, 10, 10), "海运头程延误"),
    ("BD-DP-03", "棉朵BloomBaby夜用纸尿裤XL码 44片/包", "DP", "尤金纸业供应链",
     Decimal("99.00"), "WH-TJ", 420, "C", date(2026, 10, 6), "供应商断货"),
    ("BD-WS-03", "棉朵BloomBaby手口湿巾60抽×3包", "WS", "广州日化ODM恒安",
     Decimal("29.90"), "WH-TJ", 300, "C", date(2026, 10, 7), "系统库存同步故障"),
    ("BD-CR-03", "棉朵BloomBaby婴儿防晒霜SPF30 60ml", "CR", "广州日化ODM恒安",
     Decimal("69.00"), "WH-TJ", 150, "C", date(2026, 10, 6), "大促备货挤占"),
    ("BD-FD-03", "棉朵BloomBaby婴儿苹果泥130g×5袋", "FD", "黑龙江粮油集团",
     Decimal("35.90"), "WH-TJ", 130, "C", date(2026, 10, 8), "物流干线延误"),
    ("BD-FE-03", "棉朵BloomBaby宝宝辅食碗+硅胶勺套装", "FE", "宁波硅胶制品厂",
     Decimal("59.00"), "WH-TJ", 110, "C", date(2026, 10, 7), "供应商紧急补发"),
]
SKU_BY_CODE = {s[0]: s for s in SKUS}
SKU_CODES = [s[0] for s in SKUS]
N_SKU = len(SKUS)
assert N_SKU == 18

# 渠道：code, 名称, 库存池仓库集合, 兜底仓库（渠道池不含SKU补货仓时的履约仓）
CHANNELS = [
    ("TMALL", "天猫旗舰店", {"WH-SH", "WH-GZ"}, "WH-SH"),
    ("JD", "京东自营", {"WH-TJ"}, "WH-TJ"),
    ("DOUYIN", "抖音商城", {"WH-SH", "WH-TJ"}, "WH-SH"),
    ("MINI", "小程序自营", {"WH-GZ", "WH-SH"}, "WH-GZ"),
]
CH_BY_CODE = {c[0]: c for c in CHANNELS}
CH_ORDER = [c[0] for c in CHANNELS]
N_CH = len(CHANNELS)
assert N_CH == 4

WH_NAMES = {"WH-SH": "华东仓（上海）", "WH-GZ": "华南仓（广州）", "WH-TJ": "华北仓（天津）"}
WH_ORDER = ["WH-SH", "WH-GZ", "WH-TJ"]

N_CELLS = N_SKU * N_CH
assert N_CELLS == 72

# ============================================================
# 三、采购 PO 与渠道库存池生成
# ============================================================
def pool_wh(sku_wh, ch_code):
    """渠道池仓库：SKU补货仓在渠道池集合内则直发，否则走渠道兜底仓（需仓间调拨）。"""
    ch = CH_BY_CODE[ch_code]
    return sku_wh if sku_wh in ch[2] else ch[3]


def split_demands(total, weights, forced=None):
    """按权重最大余数法把 total 分成 len(weights) 份整数，forced={idx:val} 先固定。"""
    forced = forced or {}
    n = len(weights)
    out = [0] * n
    remain_total = total - sum(forced.values())
    remain_idx = [i for i in range(n) if i not in forced]
    wsum = sum(weights[i] for i in remain_idx) or 1
    raw = {i: remain_total * weights[i] / wsum for i in remain_idx}
    fl = {i: int(raw[i]) for i in remain_idx}
    for i, v in forced.items():
        out[i] = v
    used = sum(fl.values())
    rem = remain_total - used
    order = sorted(remain_idx, key=lambda i: raw[i] - fl[i], reverse=True)
    for i in order[:rem]:
        fl[i] += 1
    for i in remain_idx:
        out[i] = fl[i]
    assert sum(out) == total, (total, weights, forced, out)
    assert all(v >= 0 for v in out)
    return out


def gen_all():
    """生成 18 个 PO 与 72 个渠道库存池记录（含边界判例工程）。"""
    rng = random.Random(7709037506)
    pos, cells = [], []
    # ---- 先生成 PO（日期/质检/数量），边界判例在 PO 参数层注入 ----
    po_params = {}
    for si, s in enumerate(SKUS):
        code, name, catc, catn, price, swh, daily, tier, start, reason = s
        r = random.Random(886000 + si * 131)
        confirm = start + timedelta(days=r.randint(1, 3))
        eta = confirm + timedelta(days=r.randint(5, 10))
        # 质检时长：A 档 24/36/48，B 档 36/48/60/72，C 档 60/72/96；BD-NF-03 恰=48 判例
        if code == "BD-NF-03":
            qc_h = 48
        elif tier == "A":
            qc_h = r.choice([24, 36, 48])
        elif tier == "B":
            qc_h = r.choice([36, 48, 60, 72])
        else:
            qc_h = r.choice([60, 72, 96])
        # 到货：A 档基本准时（BD-WS-01 恰=预计到货日判例），B 档 0~4 天，C 档 3~8 天
        if code == "BD-WS-01":
            late = 0
        elif tier == "A":
            late = r.choice([0, 0, 1])
        elif tier == "B":
            late = r.randint(0, 3)
        else:
            late = r.randint(2, 6)
        ata = eta + timedelta(days=late)
        # ---- 判例工程：压缩个别 PO 周期，使边界池时间链自洽 ----
        if code == "BD-FE-03":
            # 加急补发：确认+4天到货、质检24h，使 MINI 池可售恢复=缺货后8天（G=256）
            confirm = start + timedelta(days=1)
            eta = confirm + timedelta(days=4)
            ata = eta
            qc_h = 24
        elif code == "BD-WS-01":
            # 缩短到货周期，保证 JD 池同步日晚于上架日且留有复售验证期
            eta = confirm + timedelta(days=6)
            ata = eta
            qc_h = 36
        elif code == "BD-CR-03":
            # 恢复达成率0.9边界判例：大促结束后加急补发，全渠道按期回流
            confirm = start + timedelta(days=1)
            eta = confirm + timedelta(days=5)
            ata = eta
            qc_h = 24
        elif code == "BD-DP-01":
            # 逾期节点判例：准时到货但质检超48h → 逾期节点=质检上架
            ata = eta
            qc_h = 60
        elif code == "BD-FD-01":
            # 逾期节点判例：准时到货但质检超48h → 逾期节点=质检上架
            ata = eta
            qc_h = 72
        elif code == "BD-NF-02":
            # 逾期节点判例：全链路无逾期（到货/质检/同步均在计划内）
            ata = eta
            qc_h = 24
        # 补货量目标：日均需求 × 覆盖天数 × 档位系数（A 充足 / B 部分 / C 紧张）
        cover = r.randint(14, 20)
        factor = {"A": r.uniform(0.85, 1.25), "B": r.uniform(0.40, 0.75),
                  "C": r.uniform(0.15, 0.45)}[tier]
        q_target = max(30, int(round(daily * cover * factor)))
        po_params[code] = dict(confirm=confirm, eta=eta, ata=ata, qc_h=qc_h,
                               q_target=q_target, shelf=None, planned=None)
        po_no = f"PO{confirm:%Y%m%d}-{si + 1:02d}"
        pos.append(dict(
            po_no=po_no, sku=code, sku_name=name, cat=catc, cat_name=catn,
            supplier=s[4], qty=None, price=price, wh=swh, confirm=confirm,
            eta=eta, ata=ata, qc_h=qc_h, start=start, reason=reason,
            daily=daily, tier=tier, shelf=None, planned=None, q_target=q_target,
        ))
    # ---- 生成 72 个渠道池 ----
    for si, s in enumerate(SKUS):
        code, name, catc, catn, price, swh, daily, tier, start, reason = s
        pp = po_params[code]
        po = pos[si]
        po["shelf"] = pp["ata"] + timedelta(days=-(-pp["qc_h"] // 24))  # ceil(qc/24)
        po["planned"] = pp["eta"] + timedelta(days=PLAN_RECOVER_DAYS)
        pp["shelf"], pp["planned"] = po["shelf"], po["planned"]
        po["qty"] = pp["q_target"]  # 占位，分配后回填为 ΣA
        # 渠道日均需求拆分（BD-FE-03×MINI=32 判例、BD-WS-01×JD=195 判例先固定）
        forced = {}
        if code == "BD-FE-03":
            forced = {3: 32}          # MINI=32，其余 78
        elif code == "BD-WS-01":
            forced = {1: 195}         # JD=195，其余 525
        r = random.Random(550000 + si * 977)
        weights = [r.uniform(0.55, 1.45) for _ in CH_ORDER]
        dem = split_demands(daily, weights, forced)
        # 补货分配量：按渠道日均需求占比 × q_target + 抖动，最大余数法闭合到 q_target
        aw = [max(1, dem[i]) * r.uniform(0.75, 1.30) for i in range(N_CH)]
        alloc = split_demands(pp["q_target"], aw)
        # ---- 每池状态/同步时间 ----
        shelf = po["shelf"]
        for ci, ch in enumerate(CH_ORDER):
            cname = CH_BY_CODE[ch][1]
            wh = pool_wh(swh, ch)
            transfer = (wh != swh)
            lag_base = {"A": r.randint(1, 2), "B": r.randint(1, 3), "C": r.randint(2, 5)}[tier]
            lag = lag_base + (r.randint(1, 3) if transfer else 0)
            roll = r.random()
            # 判例池强制已同步：BD-FE-03×MINI（G=256 恢复比例边界）、BD-WS-01×JD（复售0.8边界）、
            # BD-CR-03 全渠道（SKU恢复达成率0.9边界）
            forced_sync = (code == "BD-FE-03" and ch == "MINI") or \
                          (code == "BD-WS-01" and ch == "JD") or \
                          (code == "BD-CR-03")
            if forced_sync or tier == "A":
                status = "已同步"
            elif tier == "B":
                status = "已同步" if roll < 0.88 else ("同步异常" if roll < 0.94 else "未同步")
            else:
                status = "已同步" if roll < 0.55 else ("同步异常" if roll < 0.68 else "未同步")
            sync_date = None
            remark = ""
            if status == "已同步":
                sync_date = shelf + timedelta(days=lag)
                # BD-FE-03×MINI 判例：可售恢复时间=缺货后8天，G=256、A=30 恢复比例0.1171875→0.117188
                if code == "BD-FE-03" and ch == "MINI":
                    sync_date = start + timedelta(days=8)
                    assert sync_date > shelf, (code, ch, sync_date, shelf)
                # BD-WS-01×JD 判例：复售达成率恰=0.8，保证验证期≥1天
                if code == "BD-WS-01" and ch == "JD":
                    sync_date = min(sync_date, REPORT_DATE - timedelta(days=1))
                    assert sync_date > shelf, (code, ch, sync_date, shelf)
            elif status == "同步异常":
                remark = "渠道库存同步任务连续失败，已提交渠道工单重推"
            else:
                remark = "渠道库存池未同步，库存未回流可售"
            # 报表日之后才同步的池按未恢复处理（截至基准日库存未回流）
            if status == "已同步" and sync_date > REPORT_DATE:
                status, sync_date, remark = "未同步", None, "渠道库存池未同步，库存未回流可售"
            cells.append(dict(
                sku=code, sku_name=name, cat=catc, cat_name=catn, ch=ch, ch_name=cname,
                wh=wh, po_wh=swh, po_no=po["po_no"], start=start, daily=dem[ci],
                alloc=alloc[ci], price=price, sync=sync_date, status=status,
                remark=remark, transfer=transfer,
            ))
    return pos, cells


POS, CELLS = gen_all()
PO_BY_SKU = {p["sku"]: p for p in POS}

# ============================================================
# 四、派生指标与边界判例工程（先算 G/R/ratio 所需的原始量，再定稿）
# ============================================================
def cell_out_days(c):
    """缺货天数：已同步池按可售恢复日，未同步/异常池按报表基准日。"""
    end = c["sync"] if c["status"] == "已同步" else REPORT_DATE
    return max(1, (end - c["start"]).days)


def cell_G(c):
    return c["daily"] * cell_out_days(c)


def cell_recoverable(c):
    return min(c["alloc"], cell_G(c)) if c["status"] == "已同步" else 0


# ---- 边界判例1：BD-FE-03×MINI 恢复比例恰=30/256=0.1171875 → ROUND6=0.117188 ----
_fe03_cells = [c for c in CELLS if c["sku"] == "BD-FE-03"]
_mini = next(c for c in _fe03_cells if c["ch"] == "MINI")
assert _mini["daily"] == 32 and cell_G(_mini) == 256, (cell_G(_mini), _mini["daily"])
_mini["alloc"] = 30
# 其余三池补货量按缺口全覆盖，PO 数量回填为 ΣA
for c in _fe03_cells:
    if c is not _mini and c["status"] == "已同步":
        c["alloc"] = cell_G(c)
# 未同步池 alloc 保持生成值（R=0 不影响比例分子，但影响 PO 数量）

# ---- 边界判例2：BD-CR-03 SKU恢复达成率恰=0.900000 ----
_cr02 = [c for c in CELLS if c["sku"] == "BD-CR-03"]
assert all(c["status"] == "已同步" for c in _cr02), "CR-03 应为全同步档"
# 先用当前 sync 试算 G；若 ΣG%10!=0，微调某池 sync 日期 ±天数凑整
Gs0 = [cell_G(c) for c in _cr02]
total_G0 = sum(Gs0)
fixed = False
for pi in sorted(range(4), key=lambda i: -Gs0[i]):
    c = _cr02[pi]
    for delta in range(-3, 7):
        ns = c["sync"] + timedelta(days=delta)
        if not (c["start"] < ns <= REPORT_DATE):
            continue
        new_Gp = c["daily"] * (ns - c["start"]).days
        new_total = total_G0 - Gs0[pi] + new_Gp
        if new_total % 10 == 0:
            c["sync"] = ns
            total_G0, Gs0[pi] = new_total, new_Gp
            fixed = True
            break
    if fixed:
        break
assert fixed, "CR-03 未找到 ΣG%10==0 的 sync 微调"
partial = max(range(4), key=lambda i: Gs0[i])
uncovered = total_G0 // 10
x_alloc = Gs0[partial] - uncovered
assert 0 < x_alloc < Gs0[partial], (x_alloc, Gs0[partial])
for i, c in enumerate(_cr02):
    c["alloc"] = x_alloc if i == partial else Gs0[i]
# 校验：R=alloc（均<G 或=G），ΣR/ΣG 恰=0.9
_rsum = sum(min(c["alloc"], cell_G(c)) for c in _cr02)
assert D(_rsum) / D(total_G0) == D("0.9"), (_rsum, total_G0)

# ---- PO 数量回填为 Σ渠道分配量 ----
for p in POS:
    p["qty"] = sum(c["alloc"] for c in CELLS if c["sku"] == p["sku"])
    assert p["qty"] > 0

# ---- 边界判例3：复售待验证 —— 把已同步池中最晚恢复日推到报表基准日 ----
_engineered = {(c["sku"], c["ch"]) for c in CELLS
               if (c["sku"], c["ch"]) in {("BD-FE-03", "MINI"), ("BD-WS-01", "JD")}
               or c["sku"] in {"BD-CR-03", "BD-NF-02"}}
_pending = [c for c in CELLS if c["status"] == "已同步" and c["sync"] < REPORT_DATE
            and (c["sku"], c["ch"]) not in _engineered]
_pending.sort(key=lambda c: c["sync"], reverse=True)
_pending_edge = _pending[0]
assert _pending_edge["sync"] >= REPORT_DATE - timedelta(days=6), _pending_edge["sync"]
_pending_edge["sync"] = REPORT_DATE  # 恢复当日=报表日 → 验证期0天 → 复售待验证
_pending_edge["remark"] = "渠道库存已回流，复售数据观察期未满"

# ---- 边界判例4：BD-WS-01×JD 复售达成率恰=0.800000 ----
_ws01_jd = next(c for c in CELLS if c["sku"] == "BD-WS-01" and c["ch"] == "JD")
assert _ws01_jd["daily"] == 195 and _ws01_jd["status"] == "已同步"

# ============================================================
# 五、逐池派生指标（缺货天数/缺口/恢复量/比例/逾期/损失/原因/复售）
# ============================================================
def reason_of(c):
    p = PO_BY_SKU[c["sku"]]
    if c["status"] == "已同步":
        return "—" if cell_recoverable(c) >= cell_G(c) else "补货量不足覆盖缺口"
    if c["status"] == "同步异常":
        return "渠道同步异常待处理"
    if p["ata"] > REPORT_DATE:
        return "补货货期延迟未到仓"
    return "仓间调拨未完成" if c["wh"] != c["po_wh"] else "渠道库存池未同步"


def derive_cell(c):
    end = c["sync"] if c["status"] == "已同步" else REPORT_DATE
    out_days = max(1, (end - c["start"]).days)
    G = c["daily"] * out_days
    R = min(c["alloc"], G) if c["status"] == "已同步" else 0
    ratio = ratio6(R, G)
    overdue = max(0, (end - PO_BY_SKU[c["sku"]]["planned"]).days)
    loss = q2(D(G - R) * c["price"])
    # 复售验证
    v_start = v_end = v_days = v_qty = None
    if c["status"] == "已同步":
        v_days = min(VERIFY_DAYS, (REPORT_DATE - c["sync"]).days)
        if v_days > 0:
            v_start = c["sync"] + timedelta(days=1)
            v_end = c["sync"] + timedelta(days=v_days)
            if c is _ws01_jd:
                v_qty = c["daily"] * Decimal("0.8") * v_days  # 恰=0.8 判例
                assert v_qty == int(v_qty)
                v_qty = int(v_qty)
            else:
                idx = CELLS.index(c)
                r2 = random.Random(991000 + idx * 7919)
                v_qty = int(round(c["daily"] * v_days * r2.uniform(0.55, 1.15)))
    return dict(out_days=out_days, G=G, R=R, ratio=ratio, overdue=overdue,
                loss=loss, reason=reason_of(c),
                v_start=v_start, v_end=v_end, v_days=v_days, v_qty=v_qty)


for c in CELLS:
    c.update(derive_cell(c))
    if c["v_qty"] is not None and c is not _ws01_jd:
        pass
# 复售日均/达成率/判定
for c in CELLS:
    vd = c["v_days"]
    c["v_daily"] = (D(c["v_qty"]) / D(vd)) if (c["status"] == "已同步" and vd) else Decimal("0")
    c["v_rate"] = ratio6(float(c["v_daily"]), c["daily"]) if c["v_daily"] else 0.0
    if c["status"] != "已同步":
        c["v_verdict"] = "未恢复"
    elif not vd:
        c["v_verdict"] = "复售待验证"
    elif D(c["v_rate"]) >= RESUME_PASS:
        c["v_verdict"] = "复售达标"
    elif D(c["v_rate"]) >= Decimal("0.60"):
        c["v_verdict"] = "复售偏弱"
    else:
        c["v_verdict"] = "复售异常"

# 校验边界判例
assert _mini["R"] == 30 and _mini["G"] == 256
assert abs(_mini["ratio"] - 0.117188) < 1e-9, _mini["ratio"]
assert D(_rsum) / D(total_G0) == D("0.9")
_cr02_ratio = ratio6(sum(cell_recoverable(c) for c in _cr02), sum(cell_G(c) for c in _cr02))
assert _cr02_ratio == 0.9, _cr02_ratio
assert _pending_edge["v_verdict"] == "复售待验证" and _pending_edge["v_days"] == 0
_ws01_jd_rate = D(_ws01_jd["v_daily"]) / D(_ws01_jd["daily"])
assert _ws01_jd_rate == D("0.8"), _ws01_jd_rate
assert _ws01_jd["v_verdict"] == "复售达标"
assert PO_BY_SKU["BD-NF-03"]["qc_h"] == 48
assert PO_BY_SKU["BD-WS-01"]["ata"] == PO_BY_SKU["BD-WS-01"]["eta"]

# ---- 边界判例5：BD-NF-02 全链路无逾期 —— 四渠道池均按计划内完成同步 ----
_nf02 = [c for c in CELLS if c["sku"] == "BD-NF-02"]
assert all(c["status"] == "已同步" for c in _nf02), "NF-02 应为全同步档"
for c in _nf02:
    lag = 1 if not c["transfer"] else 2
    c["sync"] = PO_BY_SKU["BD-NF-02"]["shelf"] + timedelta(days=lag)
    c["remark"] = ""
    assert c["sync"] <= PO_BY_SKU["BD-NF-02"]["planned"], (c["ch"], c["sync"])

# ============================================================
# 六、SKU / 渠道 / 仓库 / 全盘聚合
# ============================================================
def sku_full_recovery(cells):
    syncs = [c["sync"] for c in cells if c["status"] == "已同步"]
    return max(syncs) if len(syncs) == len(cells) else None


sku_agg = {}
for s in SKUS:
    code = s[0]
    cs = [c for c in CELLS if c["sku"] == code]
    G = sum(c["G"] for c in cs)
    R = sum(c["R"] for c in cs)
    sku_agg[code] = dict(
        cells=cs, G=G, R=R,
        ratio=ratio6(R, G),
        alloc=sum(c["alloc"] for c in cs),
        daily=sum(c["daily"] for c in cs),
        loss=q2(sum(c["loss"] for c in cs)),
        n_sync=sum(1 for c in cs if c["status"] == "已同步"),
        n_unsync=sum(1 for c in cs if c["status"] == "未同步"),
        n_abn=sum(1 for c in cs if c["status"] == "同步异常"),
        full_recovery=sku_full_recovery(cs),
    )
    assert sku_agg[code]["daily"] == s[6], (code, sku_agg[code]["daily"], s[6])
    assert sku_agg[code]["alloc"] == PO_BY_SKU[code]["qty"]
    sku_agg[code]["verdict"] = ("恢复达成" if D(sku_agg[code]["ratio"]) >= SKU_PASS
                                else "恢复中" if D(sku_agg[code]["ratio"]) >= SKU_MID
                                else "恢复滞后")

# PO 级：实际恢复日 / 逾期节点 / 逾期时长
def po_metrics(p):
    cs = sku_agg[p["sku"]]["cells"]
    fr = sku_agg[p["sku"]]["full_recovery"]
    eff = fr if fr else REPORT_DATE
    overdue_days = max(0, (eff - p["planned"]).days)
    late_arrive = max(0, (p["ata"] - p["eta"]).days)
    late_qc = max(0, p["qc_h"] - QC_SLA_H)
    late_sync = max(0, (eff - p["planned"]).days)
    if late_arrive > 0:
        node = "到仓收货"
    elif late_qc > 0:
        node = "质检上架"
    elif late_sync > 0:
        node = "渠道同步"
    else:
        node = "无逾期"
    return dict(full_recovery=fr, eff=eff, overdue_days=overdue_days,
                late_arrive=late_arrive, late_qc=late_qc, late_sync=late_sync, node=node)


for p in POS:
    p.update(po_metrics(p))

# 渠道 / 仓库聚合
def group_agg(key_fn):
    groups = defaultdict(list)
    for c in CELLS:
        groups[key_fn(c)].append(c)
    out = {}
    for k, cs in groups.items():
        G = sum(c["G"] for c in cs)
        R = sum(c["R"] for c in cs)
        out[k] = dict(
            cells=cs, G=G, R=R, ratio=ratio6(R, G),
            alloc=sum(c["alloc"] for c in cs), daily=sum(c["daily"] for c in cs),
            loss=q2(sum(c["loss"] for c in cs)),
            n_sync=sum(1 for c in cs if c["status"] == "已同步"),
            n_unsync=sum(1 for c in cs if c["status"] == "未同步"),
            n_abn=sum(1 for c in cs if c["status"] == "同步异常"),
            skus=len({c["sku"] for c in cs}),
        )
    return out


ch_agg = group_agg(lambda c: c["ch"])
wh_agg = group_agg(lambda c: c["wh"])
assert set(ch_agg) == set(CH_ORDER) and set(wh_agg) == set(WH_ORDER)

TOTAL_G = sum(c["G"] for c in CELLS)
TOTAL_R = sum(c["R"] for c in CELLS)
TOTAL_ALLOC = sum(c["alloc"] for c in CELLS)
TOTAL_DAILY = sum(c["daily"] for c in CELLS)
TOTAL_LOSS = q2(sum(c["loss"] for c in CELLS))
TOTAL_QTY = sum(p["qty"] for p in POS)
assert TOTAL_ALLOC == TOTAL_QTY
assert TOTAL_DAILY == sum(s[6] for s in SKUS)
assert q2(sum(a["loss"] for a in sku_agg.values())) == TOTAL_LOSS
assert q2(sum(a["loss"] for a in ch_agg.values())) == TOTAL_LOSS
assert q2(sum(a["loss"] for a in wh_agg.values())) == TOTAL_LOSS
assert sum(a["G"] for a in sku_agg.values()) == TOTAL_G
assert sum(a["G"] for a in ch_agg.values()) == TOTAL_G
assert sum(a["G"] for a in wh_agg.values()) == TOTAL_G
assert sum(a["R"] for a in sku_agg.values()) == TOTAL_R
assert sum(a["R"] for a in ch_agg.values()) == TOTAL_R
assert sum(a["R"] for a in wh_agg.values()) == TOTAL_R

# 逾期节点分布与升级清单候选
node_cnt = Counter(p["node"] for p in POS)
print("PO nodes:", dict(node_cnt))
print("cells status:", Counter(c["status"] for c in CELLS))
print("reasons:", Counter(c["reason"] for c in CELLS))
print("SKU verdicts:", Counter(a["verdict"] for a in sku_agg.values()))
print("TOTAL_G:", TOTAL_G, "TOTAL_R:", TOTAL_R, "ratio:",
      pct6_ratio(TOTAL_R, TOTAL_G), "TOTAL_LOSS:", TOTAL_LOSS)
for p in POS:
    print(" ", p["po_no"], p["sku"], "qty", p["qty"], "node", p["node"],
          "od", p["overdue_days"], "fr", p["full_recovery"])
for cd in CH_ORDER:
    a = ch_agg[cd]
    print("CH", cd, "G", a["G"], "R", a["R"], "ratio", a["ratio"], "loss", a["loss"])
for wd in WH_ORDER:
    a = wh_agg[wd]
    print("WH", wd, "G", a["G"], "R", a["R"], "ratio", a["ratio"], "loss", a["loss"])

# ============================================================
# 七、附件01 缺货恢复跟踪任务总账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "缺货SKU清单"
sku_rows = []
for s in SKUS:
    code, name, catc, catn, price, swh, daily, tier, start, reason = s
    sku_rows.append([code, name, catn, s[4], price, WH_NAMES[swh], swh, daily,
                     start, reason, "纳入本期恢复跟踪"])
write_table(ws, 1,
            ["SKU编码", "商品名称", "品类", "供应商", "零售价元", "补货仓库", "仓库编码",
             "全渠道日均需求件", "缺货开始日", "缺货原因", "跟踪状态"],
            sku_rows,
            fmts={5: NUM2_FMT, 8: INT_FMT, 9: DATE_FMT},
            widths=[11, 40, 12, 20, 10, 16, 10, 14, 12, 18, 14],
            title=f"{ENTITY} · 附件01 缺货SKU清单（{N_SKU}个，缺货窗口2026-10）",
            notes=[f"口径：缺货开始日为该SKU全渠道可售库存归零日；日均需求为四渠道合计日均销量（件/日）；"
                   f"零售价为渠道标价（元/件）。跟踪报表基准日={REPORT_DATE.isoformat()}。"])
ws2 = wb.create_sheet("跟踪任务")
task_rows = [
    ["跟踪对象", f"{N_SKU}个缺货SKU × {N_CH}个渠道 = {N_CELLS}个渠道库存池", "恢复链路", "采购确认→供应商发货→到仓收货→质检上架→渠道同步恢复销售"],
    ["报表基准日", REPORT_DATE.isoformat(), "恢复口径", "渠道库存池可售恢复=渠道侧库存同步完成且可下单成交"],
    ["跟踪期间", f"缺货开始日{min(s[8] for s in SKUS).isoformat()}~{max(s[8] for s in SKUS).isoformat()}，截至{REPORT_DATE.isoformat()}", "分析维度", "SKU×渠道×仓库（渠道池履约仓）"],
    ["数据范围", "18张补货采购单（附件03）+72条渠道库存池记录（附件04）", "计价口径", "剩余销售损失=(销售缺口-已恢复量)×零售价，ROUND_HALF_UP保留2位"],
    ["责任部门", "商品中心库存履约组牵头，供应链计划部协同渠道运营", "闭合要求", "渠道池分配量合计=PO采购数量；各层汇总=全盘合计，差异必须为0"],
]
write_table(ws2, 1, ["项目", "内容", "项目", "内容"], task_rows,
            fmts={2: DATE_FMT}, widths=[14, 66, 14, 50],
            title=f"{ENTITY} · 附件01 缺货恢复跟踪任务总账",
            notes=["口径：本附件只提供跟踪范围与任务安排；恢复链路节点定义与判定阈值见附件02，"
                   "采购与渠道池原始台账见附件03/04，归集与升级规范见附件05。"])
wb.save(os.path.join(ATT, "附件01_缺货恢复跟踪任务总账.xlsx"))
print("att01 done")

# ============================================================
# 八、附件02 缺货恢复口径与判定规范
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "恢复链路节点"
node_rows = [
    ["N1 采购确认", "采购单下达并获供应商确认接单", "采购确认日", "确认晚于缺货开始+3天计采购环节滞后"],
    ["N2 供应商发货", "供应商完成出库并交承运方", "实际到货日-在途时长（台账未单列）", "到货晚于预计到货日计到货延误"],
    ["N3 到仓收货", "补货到达补货仓并完成卸货登记", "实际到货日", "到货延误天数=实际到货日-预计到货日"],
    ["N4 质检上架", "到仓质检合格后上架可调拨", "实际到货日+质检时长折算天数", "质检时长>48小时计质检超时"],
    ["N5 渠道同步", "渠道库存池完成库存同步并可售", "渠道池可售恢复日", "晚于计划可售恢复日计同步逾期"],
]
write_table(ws, 1, ["链路节点", "节点定义", "关键日期/时长", "逾期判定口径"], node_rows,
            widths=[14, 40, 30, 40],
            title=f"{ENTITY} · 附件02 缺货恢复五节点链路定义",
            notes=["口径：各节点按发生先后判定，取最早出现逾期的节点作为该PO的逾期节点；"
                   "质检时长按小时计，折算天数=ROUNDUP(质检时长/24,0)；计划可售恢复日=预计到货日+4天。"])
ws2 = wb.create_sheet("指标与判定口径")
rule_rows = [
    ["缺货天数", "已同步渠道池=报表基准日-缺货开始日与可售恢复日-缺货开始日孰短口径见下；未同步/异常池=报表基准日-缺货开始日",
     "已同步池缺货天数=可售恢复日-缺货开始日；未同步及同步异常池=报表基准日-缺货开始日（截至基准日仍缺货）"],
    ["销售缺口G", "渠道池日均需求×缺货天数（件）", "日均需求为该SKU在该渠道的日均销量，四渠道合计=SKU全渠道日均需求"],
    ["已恢复量R", "已同步池=MIN(分配补货量,G)；未同步/异常池=0", "补货量足额覆盖缺口时按缺口计，避免重复计算"],
    ["恢复达成率", "Σ已恢复量÷Σ销售缺口，保留6位小数", "SKU/渠道/仓库/全盘同口径；恰=0.90判恢复达成（闭区间）"],
    ["SKU恢复判定", "达成率≥0.90恢复达成；≥0.50且<0.90恢复中；<0.50恢复滞后", "恰压线按高档判定（≥阈值即达标）"],
    ["逾期节点", "到货延误>0→到仓收货；质检>48h→质检上架；渠道同步晚于计划→渠道同步；均无→无逾期", "按链路先后取最早逾期节点"],
    ["逾期时长", "PO级=MAX(0,实际恢复评估日-计划可售恢复日)；评估日=全渠道恢复日，无则=报表基准日", "截至基准日的累计逾期天数"],
    ["剩余销售损失", "(G-R)×零售价，ROUND_HALF_UP保留2位（元）", "按零售价口径估算未恢复部分的潜在销售损失"],
    ["复售验证期", "可售恢复日起算，最长3个自然日且不超过报表基准日", "验证期天数=MIN(3,报表基准日-可售恢复日)；=0则复售待验证"],
    ["复售达成率", "验证期销量÷(渠道日均需求×验证期天数)，保留6位小数", "≥0.80复售达标；≥0.60复售偏弱；<0.60复售异常"],
    ["未恢复原因", "已同步且R=G→—；已同步且R<G→补货量不足覆盖缺口；同步异常→渠道同步异常待处理；未同步按阻塞环节归因", "归因顺序：补货未到仓>仓间调拨>渠道池未同步"],
]
write_table(ws2, 1, ["指标", "计算口径", "判定与归因说明"], rule_rows,
            widths=[16, 62, 62],
            title=f"{ENTITY} · 附件02 缺货恢复指标计算与判定口径",
            notes=["口径：恢复达成率、复售达成率保留6位小数；金额保留2位小数（ROUND_HALF_UP）；"
                   "恰压线判定一律按闭区间高档处理。"])
wb.save(os.path.join(ATT, "附件02_缺货恢复口径与判定规范.xlsx"))
print("att02 done")

# ============================================================
# 九、附件03 补货采购PO台账（18行输入事实）
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "补货采购PO台账"
po_rows = []
for p in POS:
    po_rows.append([p["po_no"], p["sku"], p["sku_name"], p["cat_name"], p["supplier"],
                    p["qty"], p["price"], p["wh"], WH_NAMES[p["wh"]], p["confirm"],
                    p["eta"], p["ata"], p["qc_h"], p["start"], p["reason"]])
write_table(ws, 1,
            ["采购单号", "SKU编码", "商品名称", "品类", "供应商", "采购数量件", "采购单价元",
             "补货仓库", "仓库名称", "采购确认日", "预计到货日", "实际到货日", "质检时长小时",
             "缺货开始日", "缺货原因"],
            po_rows,
            fmts={6: INT_FMT, 7: NUM2_FMT, 10: DATE_FMT, 11: DATE_FMT, 12: DATE_FMT,
                 13: INT_FMT, 14: DATE_FMT},
            widths=[15, 10, 38, 12, 18, 11, 10, 10, 18, 12, 12, 12, 11, 12, 16],
            title=f"{ENTITY} · 附件03 补货采购PO台账（{N_SKU}张，均已完成采购确认）",
            notes=["口径：采购数量为该SKU四渠道分配补货量合计；实际到货日为到仓收货登记日；"
                   "质检时长为到仓质检占用小时数；本表不含恢复进度结论，恢复判定见交付底稿。"])
ws2 = wb.create_sheet("字段口径")
fd_rows = [
    ["采购单号", "PO+采购确认日+序号，全局唯一；序号按SKU清单顺序编排"],
    ["采购数量件", "供应商交付总件数，等于附件04该SKU四个渠道池分配补货量之和"],
    ["采购单价元", "该SKU结算单价（元/件），与附件01零售价口径一致"],
    ["补货仓库", "PO收货仓库；渠道池履约仓可能不同（仓间调拨）"],
    ["预计到货日", "供应商承诺到货日；实际到货日晚于该日计到货延误"],
    ["实际到货日", "到仓收货登记日；未到仓的PO截至基准日为空（本批次均已到仓）"],
    ["质检时长小时", "到仓质检占用小时数；超过48小时计质检超时"],
    ["缺货开始日", "与附件01 SKU清单一致，全渠道可售库存归零日"],
]
write_table(ws2, 1, ["字段", "口径说明"], fd_rows, widths=[14, 110],
            title=f"{ENTITY} · 附件03 采购PO台账字段口径")
wb.save(os.path.join(ATT, "附件03_补货采购PO台账.xlsx"))
print("att03 done")

# ============================================================
# 十、附件04 渠道库存池跟踪明细（72行输入事实）
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "渠道库存池明细"
pool_rows = []
for c in CELLS:
    pool_rows.append([c["sku"], c["sku_name"], c["cat_name"], c["ch"], c["ch_name"],
                      c["wh"], WH_NAMES[c["wh"]], "是" if c["transfer"] else "否",
                      c["po_no"], c["po_wh"], c["start"], c["daily"], c["alloc"],
                      c["price"], c["sync"] if c["sync"] else "", c["status"],
                      c["v_qty"] if c["v_qty"] is not None else "", c["remark"]])
write_table(ws, 1,
            ["SKU编码", "商品名称", "品类", "渠道编码", "渠道名称", "渠道池仓库", "仓库名称",
             "是否仓间调拨", "采购单号", "补货仓库", "缺货开始日", "渠道日均需求件",
             "分配补货量件", "零售价元", "可售恢复日", "渠道同步状态",
             "复售验证期销量件", "跟踪备注"],
            pool_rows,
            fmts={11: DATE_FMT, 12: INT_FMT, 13: INT_FMT, 14: NUM2_FMT,
                 15: DATE_FMT, 17: INT_FMT},
            widths=[10, 36, 11, 10, 13, 10, 17, 11, 15, 10, 12, 13, 13, 10, 12, 11, 14, 34],
            title=f"{ENTITY} · 附件04 渠道库存池跟踪明细（{N_CELLS}条=18SKU×4渠道）",
            notes=["口径：每个SKU在每个渠道形成一个独立库存池，按渠道池履约仓归集；"
                   "可售恢复日为空表示截至基准日该池尚未恢复可售；复售验证期销量为可售恢复后观察期内实际销量。"])
ws2 = wb.create_sheet("字段口径")
fd_rows = [
    ["渠道池", "SKU×渠道组合；同一SKU在不同渠道的库存、在途与可售状态相互独立"],
    ["渠道池仓库", "该渠道实际履约发货仓；与补货仓不同即发生仓间调拨"],
    ["渠道日均需求件", "该SKU在该渠道的日均销量（件/日），四渠道合计=SKU全渠道日均需求"],
    ["分配补货量件", "PO采购数量在四渠道间的分配计划量；合计=采购数量件"],
    ["可售恢复日", "渠道侧库存同步完成、商品恢复可售下单的日期；未恢复则为空"],
    ["渠道同步状态", "已同步/同步异常/未同步三态；同步异常指同步任务失败待重推"],
    ["复售验证期销量件", "可售恢复日起观察期内实际成交件数；未恢复池为空"],
    ["跟踪备注", "同步异常工单、调拨在途等异常说明；正常池为空"],
]
write_table(ws2, 1, ["字段", "口径说明"], fd_rows, widths=[16, 110],
            title=f"{ENTITY} · 附件04 渠道库存池明细字段口径")
wb.save(os.path.join(ATT, "附件04_渠道库存池跟踪明细.xlsx"))
print("att04 done")

# ============================================================
# 十一、附件05 缺货恢复归集与升级判定规范
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "归集层级"
agg_rows = [
    ["L1 渠道池层", f"{N_CELLS}条渠道库存池记录（附件04），SKU×渠道×仓库最小分析单元"],
    ["L2 SKU层", f"{N_SKU}个SKU汇总：销售缺口/已恢复量/恢复达成率/剩余损失/渠道池状态分布"],
    ["L3 渠道层", f"{N_CH}个渠道汇总：同上指标，识别渠道侧同步瓶颈"],
    ["L4 仓库层", f"{len(WH_ORDER)}个履约仓汇总：同上指标，识别仓间调拨影响"],
    ["L5 PO节点层", f"{N_SKU}张采购单汇总：五节点日期、逾期节点与逾期时长"],
    ["L6 全盘层", "全部指标必须与L1~L5各层合计一致"],
]
write_table(ws, 1, ["归集层级", "归集内容与指标"], agg_rows, widths=[16, 110],
            title=f"{ENTITY} · 附件05 缺货恢复归集层级规范（六级归集）",
            notes=["口径：每级汇总的销售缺口/已恢复量/剩余损失必须与相邻层级闭合，差异=0（件数）或=0.00（金额）。"])
ws2 = wb.create_sheet("闭合校验口径")
cl_rows = [
    ["池数闭合", "渠道池记录数=SKU数×渠道数=18×4=72；SKU×渠道组合无重复无遗漏"],
    ["数量闭合", "渠道池分配补货量合计=PO采购数量合计；逐SKU核对"],
    ["缺口闭合", "销售缺口G在渠道池层、SKU层、渠道层、仓库层、全盘层合计一致"],
    ["恢复量闭合", "已恢复量R同口径逐级闭合；未恢复池R=0不计入"],
    ["损失闭合", "剩余销售损失额同口径逐级闭合，差异=0.00元"],
    ["日均需求闭合", "渠道池日均需求合计=SKU日均需求=全盘日均需求"],
    ["差异判定", "任一层级差异≠0即判不闭合，须回查附件04明细修正后重新归集"],
    ["容差", "金额容差0.005元（2位小数ROUND_HALF_UP后必须为0.00）；件数容差0"],
]
write_table(ws2, 1, ["校验主题", "闭合口径"], cl_rows, widths=[14, 110],
            title=f"{ENTITY} · 附件05 归集闭合校验口径")
ws3 = wb.create_sheet("升级判定与复盘")
up_rows = [
    ["SKU级升级-逾期", "PO逾期天数≥3天", "列入升级催办清单，责任人=供应链计划部+商品中心库存履约组，要求24小时内给出处置方案"],
    ["SKU级升级-滞后", "SKU恢复达成率<0.50", "列入升级催办清单，评估是否追加紧急调拨或替代供应商"],
    ["渠道池级升级", "池同步状态=未同步/同步异常且所属SKU已触发升级", "列入渠道级催办清单，渠道运营48小时内完成同步重推或给出回流时间"],
    ["复售验证", "已恢复池按验证期口径抽查销量达成率", "复售达成率<0.60判复售异常，回查定价/流量/库存准确性"],
    ["闭合异常", "任一层级闭合差异≠0", "退回明细层核对，修正后重新归集，不得提交看板"],
]
write_table(ws3, 1, ["判定维度", "判定阈值与口径", "处置要求"], up_rows,
            widths=[16, 46, 70],
            title=f"{ENTITY} · 附件05 升级催办与复售验证判定规范",
            notes=["口径：升级清单按SKU级与渠道池级分别列示；逾期天数=MAX(0,恢复评估日-计划可售恢复日)；"
                   "恰=3天/0.50阈值按触发处理（≥判定）。"])
wb.save(os.path.join(ATT, "附件05_缺货恢复归集与升级判定规范.xlsx"))
print("att05 done")

# ============================================================
# 十二、交付物：缺货恢复进度跟踪与复售验证底稿（真实公式+缓存）
# ============================================================
FORMULA_CACHE.clear()
wb = openpyxl.Workbook()
ws_sum = wb.active
ws_sum.title = "恢复看板总览"
ws_det = wb.create_sheet("渠道池恢复明细")
ws_sku = wb.create_sheet("SKU恢复汇总")
ws_ch = wb.create_sheet("渠道维度分析")
ws_wh = wb.create_sheet("仓库维度分析")
ws_esc = wb.create_sheet("升级催办清单")
ws_vf = wb.create_sheet("复售验证结果")
ws_cls = wb.create_sheet("归集闭合校验")
ws_rep = wb.create_sheet("恢复看板报告与建议")

DET = "'渠道池恢复明细'"
SKU = "'SKU恢复汇总'"
CHN = "'渠道维度分析'"
WHH = "'仓库维度分析'"
ESC = "'升级催办清单'"
VFY = "'复售验证结果'"
CLS = "'归集闭合校验'"
D_FIRST, D_LAST = 4, 4 + N_CELLS - 1                      # 4..75
S_FIRST, S_LAST = 4, 4 + N_SKU - 1                        # 4..21
C_FIRST, C_LAST = 4, 4 + N_CH - 1                         # 4..7
W_FIRST, W_LAST = 4, 4 + len(WH_ORDER) - 1                # 4..6
RD = lambda col: f"{DET}!${col}$4:${col}$75"
RS = lambda col: f"{SKU}!${col}$4:${col}$21"
RC = lambda col: f"{CHN}!${col}$4:${col}$7"
RW = lambda col: f"{WHH}!${col}$4:${col}$6"
REPORT_SERIAL = excel_serial(REPORT_DATE)

# ---- Sheet2 渠道池恢复明细（72行：输入事实+派生公式）----
det_head = ["序号", "SKU编码", "SKU名称", "品类", "渠道编码", "渠道名称", "渠道池仓库",
            "仓库名称", "是否仓间调拨", "PO单号", "预计到货日", "实际到货日", "补货仓库",
            "缺货开始日", "日均需求件/日", "分配补货量件", "零售价元", "可售恢复日",
            "渠道同步状态", "复售验证期销量件", "备注",
            "缺货天数", "销售缺口G件", "已恢复量R件", "恢复达成率", "计划可售恢复日",
            "逾期天数", "剩余销售损失元", "复售验证期天数", "复售日均件/日",
            "复售达成率", "复售判定", "未恢复原因"]
for ccol, h in enumerate(det_head, 1):
    put(ws_det, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_det.cell(row=1, column=1,
            value=f"{ENTITY} · 缺货恢复渠道池明细（{N_CELLS}条=18SKU×4渠道，基准日{REPORT_DATE.isoformat()}）").font = TITLE_FONT
ws_det.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(det_head))
DET_FMTS = {11: DATE_FMT, 12: DATE_FMT, 14: DATE_FMT, 15: INT_FMT, 16: INT_FMT,
            17: NUM2_FMT, 18: DATE_FMT, 22: INT_FMT, 23: INT_FMT, 24: INT_FMT,
            25: PCT6_FMT, 26: DATE_FMT, 27: INT_FMT, 28: NUM2_FMT, 29: INT_FMT,
            30: NUM2_FMT, 31: PCT6_FMT}
for idx, c in enumerate(CELLS):
    i = D_FIRST + idx
    p = PO_BY_SKU[c["sku"]]
    vals = [
        idx + 1, c["sku"], c["sku_name"], c["cat_name"], c["ch"], c["ch_name"],
        c["wh"], WH_NAMES[c["wh"]], "是" if c["transfer"] else "否",
        c["po_no"], p["eta"], p["ata"], c["po_wh"], c["start"], c["daily"],
        c["alloc"], c["price"], c["sync"], c["status"],
        c["v_qty"] if c["v_qty"] is not None else None, c["remark"],
        # ---- 派生公式列 ----
        (f'=IF(S{i}="已同步",$R{i}-$N{i},DATE(2026,10,31)-$N{i})', c["out_days"]),
        (f"=O{i}*V{i}", c["G"]),
        (f'=IF(S{i}="已同步",MIN(P{i},W{i}),0)', c["R"]),
        (f'=IF(W{i}>0,ROUND(X{i}/W{i},6),0)', c["ratio"]),
        (f"=K{i}+4", excel_serial(p["planned"])),
        (f'=IF(S{i}="已同步",MAX(0,$R{i}-$Z{i}),MAX(0,DATE(2026,10,31)-$Z{i}))', c["overdue"]),
        (f"=ROUND((W{i}-X{i})*Q{i},2)", float(c["loss"])),
        (f'=IF(S{i}="已同步",MIN(3,DATE(2026,10,31)-$R{i}),0)',
         c["v_days"] if c["v_days"] is not None else 0),
        (f"=IF(AC{i}>0,T{i}/AC{i},0)", float(c["v_daily"]) if c["v_daily"] else 0.0),
        (f'=IF(AND(S{i}="已同步",AC{i}>0),ROUND(AD{i}/O{i},6),0)', c["v_rate"]),
        (f'=IF(S{i}<>"已同步","未恢复",IF(AC{i}=0,"复售待验证",'
         f'IF(AE{i}>=0.8,"复售达标",IF(AE{i}>=0.6,"复售偏弱","复售异常"))))', c["v_verdict"]),
        (f'=IF(S{i}="已同步",IF(X{i}>=W{i},"—","补货量不足覆盖缺口"),'
         f'IF(S{i}="同步异常","渠道同步异常待处理",'
         f'IF($L{i}>DATE(2026,10,31),"补货货期延迟未到仓",'
         f'IF($G{i}<>$M{i},"仓间调拨未完成","渠道库存池未同步"))))', c["reason"]),
    ]
    for col, val in enumerate(vals, 1):
        put(ws_det, i, col, val, fmt=DET_FMTS.get(col))
autowidth(ws_det, [6, 10, 34, 11, 9, 11, 10, 15, 11, 15, 11, 11, 10, 11, 11, 12,
                   10, 11, 11, 13, 30, 9, 10, 11, 10, 11, 9, 13, 11, 11, 10, 10, 16])
wrap_all(ws_det)
print("detail sheet done")

# ---- Sheet3 SKU恢复汇总（18行：PO节点事实+恢复指标公式）----
sku_head = ["SKU编码", "SKU名称", "品类", "补货仓库", "PO单号", "供应商", "采购数量件",
            "采购单价元", "缺货开始日", "采购确认日", "预计到货日", "实际到货日", "质检时长小时",
            "日均需求合计件", "渠道池总数", "已同步池数", "同步异常池数", "未同步池数",
            "到货延误天数", "质检超时天数", "质检上架日", "计划可售恢复日", "全渠道恢复日",
            "恢复评估日", "逾期天数", "逾期节点", "销售缺口G合计件", "已恢复量R合计件",
            "恢复达成率", "剩余销售损失元", "SKU恢复判定", "复售达标池数", "复售待验证池数",
            "未恢复池数"]
for ccol, h in enumerate(sku_head, 1):
    put(ws_sku, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_sku.cell(row=1, column=1,
            value=f"{ENTITY} · SKU缺货恢复汇总与PO节点明细（{N_SKU}个SKU，基准日{REPORT_DATE.isoformat()}）").font = TITLE_FONT
ws_sku.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(sku_head))
SKU_FMTS = {7: INT_FMT, 8: NUM2_FMT, 9: DATE_FMT, 10: DATE_FMT, 11: DATE_FMT, 12: DATE_FMT,
            13: INT_FMT, 14: INT_FMT, 15: INT_FMT, 16: INT_FMT, 17: INT_FMT, 18: INT_FMT,
            19: INT_FMT, 20: INT_FMT, 21: DATE_FMT, 22: DATE_FMT, 23: DATE_FMT, 24: DATE_FMT,
            25: INT_FMT, 27: INT_FMT, 28: INT_FMT, 29: PCT6_FMT, 30: NUM2_FMT,
            32: INT_FMT, 33: INT_FMT, 34: INT_FMT}
for si, s in enumerate(SKUS):
    i = S_FIRST + si
    code = s[0]
    p = POS[si]
    a = sku_agg[code]
    fr = a["full_recovery"]
    fr_cache = excel_serial(fr) if fr else "—"
    vals = [
        code, s[1], s[3], s[5], p["po_no"], p["supplier"], p["qty"], p["price"],
        s[8], p["confirm"], p["eta"], p["ata"], p["qc_h"],
        (f"=SUMIFS({RD('O')},{RD('B')},A{i})", a["daily"]),
        (f"=COUNTIFS({RD('B')},A{i})", N_CH),
        (f'=COUNTIFS({RD("B")},A{i},{RD("S")},"已同步")', a["n_sync"]),
        (f'=COUNTIFS({RD("B")},A{i},{RD("S")},"同步异常")', a["n_abn"]),
        (f'=COUNTIFS({RD("B")},A{i},{RD("S")},"未同步")', a["n_unsync"]),
        (f"=MAX(0,L{i}-K{i})", p["late_arrive"]),
        (f"=MAX(0,M{i}-48)", p["late_qc"]),
        (f"=L{i}+ROUNDUP(M{i}/24,0)", excel_serial(p["shelf"])),
        (f"=K{i}+4", excel_serial(p["planned"])),
        (f'=IF(P{i}=O{i},MAXIFS({RD("R")},{RD("B")},A{i}),"—")', fr_cache),
        (f'=IF(ISNUMBER(W{i}),W{i},DATE(2026,10,31))', excel_serial(p["eff"])),
        (f"=MAX(0,X{i}-V{i})", p["overdue_days"]),
        (f'=IF(S{i}>0,"到仓收货",IF(T{i}>0,"质检上架",IF(Y{i}>0,"渠道同步","无逾期")))', p["node"]),
        (f"=SUMIFS({RD('W')},{RD('B')},A{i})", a["G"]),
        (f"=SUMIFS({RD('X')},{RD('B')},A{i})", a["R"]),
        (f'=IF(AA{i}>0,ROUND(AB{i}/AA{i},6),0)', a["ratio"]),
        (f"=SUMIFS({RD('AB')},{RD('B')},A{i})", float(a["loss"])),
        (f'=IF(AC{i}>=0.9,"恢复达成",IF(AC{i}>=0.5,"恢复中","恢复滞后"))', a["verdict"]),
        (f'=COUNTIFS({RD("B")},A{i},{RD("AF")},"复售达标")',
         sum(1 for c in a["cells"] if c["v_verdict"] == "复售达标")),
        (f'=COUNTIFS({RD("B")},A{i},{RD("AF")},"复售待验证")',
         sum(1 for c in a["cells"] if c["v_verdict"] == "复售待验证")),
        (f'=COUNTIFS({RD("B")},A{i},{RD("AF")},"未恢复")',
         sum(1 for c in a["cells"] if c["v_verdict"] == "未恢复")),
    ]
    for col, val in enumerate(vals, 1):
        put(ws_sku, i, col, val, fmt=SKU_FMTS.get(col))
str_ = S_LAST + 1
for col, (f, cache, fmt) in enumerate([
        (None, None, None), (None, None, None), (None, None, None), (None, None, None),
        (None, None, None), (None, None, None),
        (f"=SUM(G{S_FIRST}:G{S_LAST})", TOTAL_QTY, INT_FMT),
        (None, None, None),
        (None, None, None), (None, None, None), (None, None, None), (None, None, None),
        (None, None, None),
        (f"=SUM(N{S_FIRST}:N{S_LAST})", TOTAL_DAILY, INT_FMT),
        (f"=SUM(O{S_FIRST}:O{S_LAST})", N_CELLS, INT_FMT),
        (f"=SUM(P{S_FIRST}:P{S_LAST})", sum(a["n_sync"] for a in sku_agg.values()), INT_FMT),
        (f"=SUM(Q{S_FIRST}:Q{S_LAST})", sum(a["n_abn"] for a in sku_agg.values()), INT_FMT),
        (f"=SUM(R{S_FIRST}:R{S_LAST})", sum(a["n_unsync"] for a in sku_agg.values()), INT_FMT),
        (None, None, None), (None, None, None), (None, None, None), (None, None, None),
        (None, None, None), (None, None, None), (None, None, None), (None, None, None),
        (f"=SUM(AA{S_FIRST}:AA{S_LAST})", TOTAL_G, INT_FMT),
        (f"=SUM(AB{S_FIRST}:AB{S_LAST})", TOTAL_R, INT_FMT),
        (f'=IF(AA{str_}>0,ROUND(AB{str_}/AA{str_},6),0)', ratio6(TOTAL_R, TOTAL_G), PCT6_FMT),
        (f"=SUM(AD{S_FIRST}:AD{S_LAST})", float(TOTAL_LOSS), NUM2_FMT),
        (None, "—", None),
        (f"=SUM(AF{S_FIRST}:AF{S_LAST})",
         sum(1 for c in CELLS if c["v_verdict"] == "复售达标"), INT_FMT),
        (f"=SUM(AG{S_FIRST}:AG{S_LAST})",
         sum(1 for c in CELLS if c["v_verdict"] == "复售待验证"), INT_FMT),
        (f"=SUM(AH{S_FIRST}:AH{S_LAST})",
         sum(1 for c in CELLS if c["v_verdict"] == "未恢复"), INT_FMT),
], 1):
    if f:
        put(ws_sku, str_, col, (f, cache), fmt=fmt, bold=True)
    else:
        put(ws_sku, str_, col, cache if cache is not None else "", bold=True)
put(ws_sku, str_, 1, "合计", bold=True)
autowidth(ws_sku, [10, 32, 11, 10, 15, 18, 11, 10, 11, 11, 11, 11, 10, 12, 9, 9, 9, 9,
                   10, 10, 11, 11, 11, 11, 9, 10, 11, 12, 10, 10, 13, 10, 11, 10])
wrap_all(ws_sku)
print("sku sheet done")

# ---- Sheet4 渠道维度分析 ----
ch_head = ["渠道编码", "渠道名称", "渠道池数", "日均需求合计件", "分配补货量合计件",
           "销售缺口G合计件", "已恢复量R合计件", "恢复达成率", "剩余销售损失元",
           "已同步池数", "未同步池数", "同步异常池数", "复售达标池数", "判定"]
for ccol, h in enumerate(ch_head, 1):
    put(ws_ch, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_ch.cell(row=1, column=1,
           value=f"{ENTITY} · 渠道维度恢复分析（{N_CH}个渠道）").font = TITLE_FONT
ws_ch.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(ch_head))
CH_FMTS = {3: INT_FMT, 4: INT_FMT, 5: INT_FMT, 6: INT_FMT, 7: INT_FMT, 8: PCT6_FMT,
           9: NUM2_FMT, 10: INT_FMT, 11: INT_FMT, 12: INT_FMT, 13: INT_FMT}
for ci, cd in enumerate(CH_ORDER):
    i = C_FIRST + ci
    a = ch_agg[cd]
    cname = CH_BY_CODE[cd][1]
    synced = a["n_sync"]
    unsynced = a["n_unsync"] + a["n_abn"]
    vals = [
        cd, cname,
        (f"=COUNTIF({RD('E')},A{i})", N_SKU),
        (f"=SUMIFS({RD('O')},{RD('E')},A{i})", a["daily"]),
        (f"=SUMIFS({RD('P')},{RD('E')},A{i})", a["alloc"]),
        (f"=SUMIFS({RD('W')},{RD('E')},A{i})", a["G"]),
        (f"=SUMIFS({RD('X')},{RD('E')},A{i})", a["R"]),
        (f'=IF(F{i}>0,ROUND(G{i}/F{i},6),0)', a["ratio"]),
        (f"=SUMIFS({RD('AB')},{RD('E')},A{i})", float(a["loss"])),
        (f'=COUNTIFS({RD("E")},A{i},{RD("S")},"已同步")', a["n_sync"]),
        (f'=COUNTIFS({RD("E")},A{i},{RD("S")},"未同步")', a["n_unsync"]),
        (f'=COUNTIFS({RD("E")},A{i},{RD("S")},"同步异常")', a["n_abn"]),
        (f'=COUNTIFS({RD("E")},A{i},{RD("AF")},"复售达标")',
         sum(1 for c in a["cells"] if c["v_verdict"] == "复售达标")),
        (f'=IF(K{i}+L{i}>0,"存在未恢复池","全部已同步")',
         "存在未恢复池" if unsynced else "全部已同步"),
    ]
    for col, val in enumerate(vals, 1):
        put(ws_ch, i, col, val, fmt=CH_FMTS.get(col))
ctr = C_LAST + 1
for col, (f, cache, fmt) in enumerate([
        (None, None, None), (None, None, None),
        (f"=SUM(C{C_FIRST}:C{C_LAST})", N_CELLS, INT_FMT),
        (f"=SUM(D{C_FIRST}:D{C_LAST})", TOTAL_DAILY, INT_FMT),
        (f"=SUM(E{C_FIRST}:E{C_LAST})", TOTAL_ALLOC, INT_FMT),
        (f"=SUM(F{C_FIRST}:F{C_LAST})", TOTAL_G, INT_FMT),
        (f"=SUM(G{C_FIRST}:G{C_LAST})", TOTAL_R, INT_FMT),
        (f'=IF(F{ctr}>0,ROUND(G{ctr}/F{ctr},6),0)', ratio6(TOTAL_R, TOTAL_G), PCT6_FMT),
        (f"=SUM(I{C_FIRST}:I{C_LAST})", float(TOTAL_LOSS), NUM2_FMT),
        (f"=SUM(J{C_FIRST}:J{C_LAST})", sum(a["n_sync"] for a in ch_agg.values()), INT_FMT),
        (f"=SUM(K{C_FIRST}:K{C_LAST})", sum(a["n_unsync"] for a in ch_agg.values()), INT_FMT),
        (f"=SUM(L{C_FIRST}:L{C_LAST})", sum(a["n_abn"] for a in ch_agg.values()), INT_FMT),
        (f"=SUM(M{C_FIRST}:M{C_LAST})",
         sum(1 for c in CELLS if c["v_verdict"] == "复售达标"), INT_FMT),
        (None, "—", None),
], 1):
    if f:
        put(ws_ch, ctr, col, (f, cache), fmt=fmt, bold=True)
    else:
        put(ws_ch, ctr, col, cache if cache is not None else "", bold=True)
put(ws_ch, ctr, 1, "合计", bold=True)
autowidth(ws_ch, [10, 14, 9, 12, 13, 13, 12, 10, 14, 9, 9, 10, 10, 14])
wrap_all(ws_ch)
print("channel sheet done")

# ---- Sheet5 仓库维度分析 ----
wh_head = ["仓库编码", "仓库名称", "渠道池数", "日均需求合计件", "分配补货量合计件",
           "销售缺口G合计件", "已恢复量R合计件", "恢复达成率", "剩余销售损失元",
           "已同步池数", "未同步池数", "同步异常池数", "复售达标池数", "判定"]
for ccol, h in enumerate(wh_head, 1):
    put(ws_wh, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_wh.cell(row=1, column=1,
           value=f"{ENTITY} · 仓库维度恢复分析（{len(WH_ORDER)}个履约仓）").font = TITLE_FONT
ws_wh.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(wh_head))
WH_FMTS = dict(CH_FMTS)
for wi, wd in enumerate(WH_ORDER):
    i = W_FIRST + wi
    a = wh_agg[wd]
    unsynced = a["n_unsync"] + a["n_abn"]
    vals = [
        wd, WH_NAMES[wd],
        (f"=COUNTIF({RD('G')},A{i})", len(a["cells"])),
        (f"=SUMIFS({RD('O')},{RD('G')},A{i})", a["daily"]),
        (f"=SUMIFS({RD('P')},{RD('G')},A{i})", a["alloc"]),
        (f"=SUMIFS({RD('W')},{RD('G')},A{i})", a["G"]),
        (f"=SUMIFS({RD('X')},{RD('G')},A{i})", a["R"]),
        (f'=IF(F{i}>0,ROUND(G{i}/F{i},6),0)', a["ratio"]),
        (f"=SUMIFS({RD('AB')},{RD('G')},A{i})", float(a["loss"])),
        (f'=COUNTIFS({RD("G")},A{i},{RD("S")},"已同步")', a["n_sync"]),
        (f'=COUNTIFS({RD("G")},A{i},{RD("S")},"未同步")', a["n_unsync"]),
        (f'=COUNTIFS({RD("G")},A{i},{RD("S")},"同步异常")', a["n_abn"]),
        (f'=COUNTIFS({RD("G")},A{i},{RD("AF")},"复售达标")',
         sum(1 for c in a["cells"] if c["v_verdict"] == "复售达标")),
        (f'=IF(K{i}+L{i}>0,"存在未恢复池","全部已同步")',
         "存在未恢复池" if unsynced else "全部已同步"),
    ]
    for col, val in enumerate(vals, 1):
        put(ws_wh, i, col, val, fmt=WH_FMTS.get(col))
wtr = W_LAST + 1
for col, (f, cache, fmt) in enumerate([
        (None, None, None), (None, None, None),
        (f"=SUM(C{W_FIRST}:C{W_LAST})", N_CELLS, INT_FMT),
        (f"=SUM(D{W_FIRST}:D{W_LAST})", TOTAL_DAILY, INT_FMT),
        (f"=SUM(E{W_FIRST}:E{W_LAST})", TOTAL_ALLOC, INT_FMT),
        (f"=SUM(F{W_FIRST}:F{W_LAST})", TOTAL_G, INT_FMT),
        (f"=SUM(G{W_FIRST}:G{W_LAST})", TOTAL_R, INT_FMT),
        (f'=IF(F{wtr}>0,ROUND(G{wtr}/F{wtr},6),0)', ratio6(TOTAL_R, TOTAL_G), PCT6_FMT),
        (f"=SUM(I{W_FIRST}:I{W_LAST})", float(TOTAL_LOSS), NUM2_FMT),
        (f"=SUM(J{W_FIRST}:J{W_LAST})", sum(a["n_sync"] for a in wh_agg.values()), INT_FMT),
        (f"=SUM(K{W_FIRST}:K{W_LAST})", sum(a["n_unsync"] for a in wh_agg.values()), INT_FMT),
        (f"=SUM(L{W_FIRST}:L{W_LAST})", sum(a["n_abn"] for a in wh_agg.values()), INT_FMT),
        (f"=SUM(M{W_FIRST}:M{W_LAST})",
         sum(1 for c in CELLS if c["v_verdict"] == "复售达标"), INT_FMT),
        (None, "—", None),
], 1):
    if f:
        put(ws_wh, wtr, col, (f, cache), fmt=fmt, bold=True)
    else:
        put(ws_wh, wtr, col, cache if cache is not None else "", bold=True)
put(ws_wh, wtr, 1, "合计", bold=True)
autowidth(ws_wh, [10, 18, 9, 12, 13, 13, 12, 10, 14, 9, 9, 10, 10, 14])
wrap_all(ws_wh)
print("warehouse sheet done")

# ---- Sheet6 升级催办清单 ----
esc_head = ["序号", "升级层级", "SKU编码", "SKU名称", "品类", "渠道编码", "渠道名称",
            "仓库编码", "PO单号", "问题类型", "逾期节点/同步状态", "逾期天数",
            "恢复达成率", "未恢复原因/说明", "催办要求", "责任方", "时限要求"]
for ccol, h in enumerate(esc_head, 1):
    put(ws_esc, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_esc.cell(row=1, column=1,
            value=f"{ENTITY} · 缺货恢复升级催办清单（基准日{REPORT_DATE.isoformat()}）").font = TITLE_FONT
ws_esc.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(esc_head))
SKU_ROW = {code: S_FIRST + i for i, code in enumerate(SKU_CODES)}
CELL_ROW = {id(c): D_FIRST + i for i, c in enumerate(CELLS)}
# SKU级升级：PO逾期≥3天 或 SKU恢复达成率<0.50
sku_esc = []
for p in POS:
    a = sku_agg[p["sku"]]
    od_hit = p["overdue_days"] >= ESCALATE_DAYS
    lag_hit = D(a["ratio"]) < ESCALATE_RATIO
    if od_hit or lag_hit:
        tags = []
        if od_hit:
            tags.append("PO逾期≥3天")
        if lag_hit:
            tags.append("恢复达成率<0.50")
        sku_esc.append((p, a, "且".join(tags)))
esc_sku_codes = {p["sku"] for p, _, _ in sku_esc}
# 渠道池级升级：未同步/同步异常且所属SKU已触发SKU级升级
cell_esc = [c for c in CELLS if c["status"] != "已同步" and c["sku"] in esc_sku_codes]
ESC_FMTS = {12: INT_FMT, 13: PCT6_FMT}
er = 4
for p, a, tag in sku_esc:
    sr = SKU_ROW[p["sku"]]
    s = next(x for x in SKUS if x[0] == p["sku"])
    n_bad = a["n_unsync"] + a["n_abn"]
    vals = [
        er - 3, "SKU级", p["sku"], s[1], s[3], "—", "—", p["wh"], p["po_no"], tag,
        (f"={SKU}!Z{sr}", p["node"]),
        (f"={SKU}!Y{sr}", p["overdue_days"]),
        (f"={SKU}!AC{sr}", a["ratio"]),
        f"未恢复渠道池{n_bad}个" if n_bad else "—",
        "评估追加紧急调拨/替代供应商，给出处置方案与回流时间",
        "供应链计划部+商品中心库存履约组", "24小时内提交处置方案",
    ]
    for col, val in enumerate(vals, 1):
        put(ws_esc, er, col, val, fmt=ESC_FMTS.get(col))
    er += 1
for c in cell_esc:
    dr = CELL_ROW[id(c)]
    s = SKU_BY_CODE[c["sku"]]
    vals = [
        er - 3, "渠道池级", c["sku"], c["sku_name"], c["cat_name"], c["ch"], c["ch_name"],
        c["wh"], c["po_no"], c["status"],
        (f"={DET}!S{dr}", c["status"]),
        (f"={DET}!AA{dr}", c["overdue"]),
        (f"={DET}!Y{dr}", c["ratio"]),
        (f"={DET}!AG{dr}", c["reason"]),
        "渠道运营48小时内完成库存同步重推或给出可售回流时间",
        "渠道运营组", "48小时",
    ]
    for col, val in enumerate(vals, 1):
        put(ws_esc, er, col, val, fmt=ESC_FMTS.get(col))
    er += 1
ESC_LAST = er - 1
# 汇总块
sr_ = ESC_LAST + 2
put(ws_esc, sr_, 1, "升级清单汇总", bold=True)
sum_rows = [
    ("SKU级升级项数", (f"=COUNTIF({ESC}!$B$4:$B${ESC_LAST},\"SKU级\")", len(sku_esc)), "项",
     "PO逾期≥3天或SKU恢复达成率<0.50"),
    ("渠道池级升级项数", (f"=COUNTIF({ESC}!$B$4:$B${ESC_LAST},\"渠道池级\")", len(cell_esc)), "项",
     "未同步/同步异常且所属SKU已升级"),
    ("升级项合计", (f"=COUNTA({ESC}!$A$4:$A${ESC_LAST})", len(sku_esc) + len(cell_esc)), "项", ""),
]
for k, (name, val, unit, note) in enumerate(sum_rows):
    rr = sr_ + 1 + k
    put(ws_esc, rr, 1, name)
    put(ws_esc, rr, 2, val, fmt=INT_FMT)
    put(ws_esc, rr, 3, unit)
    put(ws_esc, rr, 4, note)
autowidth(ws_esc, [6, 9, 10, 32, 10, 9, 11, 9, 15, 18, 13, 9, 10, 22, 40, 24, 12])
wrap_all(ws_esc)
print(f"escalation sheet done: SKU级{len(sku_esc)} 渠道池级{len(cell_esc)}")

# ---- Sheet7 复售验证结果（已同步池逐行，引通道池明细公式）----
vf_head = ["序号", "SKU编码", "SKU名称", "渠道编码", "渠道名称", "仓库编码",
           "可售恢复日", "缺货天数", "销售缺口G件", "已恢复量R件", "恢复达成率",
           "复售验证期天数", "验证期销量件", "复售日均件/日", "日均需求件/日",
           "复售达成率", "复售判定"]
for ccol, h in enumerate(vf_head, 1):
    put(ws_vf, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_vf.cell(row=1, column=1,
           value=f"{ENTITY} · 复售验证结果（已恢复渠道池逐池验证，基准日{REPORT_DATE.isoformat()}）").font = TITLE_FONT
ws_vf.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(vf_head))
synced_cells = [c for c in CELLS if c["status"] == "已同步"]
VF_FMTS = {7: DATE_FMT, 8: INT_FMT, 9: INT_FMT, 10: INT_FMT, 11: PCT6_FMT,
           12: INT_FMT, 13: INT_FMT, 14: NUM2_FMT, 15: INT_FMT, 16: PCT6_FMT}
vf_rows = []
for vi, c in enumerate(synced_cells):
    i = 4 + vi
    dr = CELL_ROW[id(c)]
    vf_rows.append((c, i, dr))
    vals = [
        vi + 1,
        (f"={DET}!B{dr}", c["sku"]),
        c["sku_name"],
        (f"={DET}!E{dr}", c["ch"]),
        c["ch_name"],
        (f"={DET}!G{dr}", c["wh"]),
        (f"={DET}!R{dr}", excel_serial(c["sync"]) if c["sync"] else None),
        (f"={DET}!V{dr}", c["out_days"]),
        (f"={DET}!W{dr}", c["G"]),
        (f"={DET}!X{dr}", c["R"]),
        (f"={DET}!Y{dr}", c["ratio"]),
        (f"={DET}!AC{dr}", c["v_days"]),
        (f"={DET}!T{dr}", c["v_qty"] if c["v_qty"] is not None else 0),
        (f"={DET}!AD{dr}", float(c["v_daily"]) if c["v_daily"] else 0.0),
        (f"={DET}!O{dr}", c["daily"]),
        (f"={DET}!AE{dr}", c["v_rate"]),
        (f"={DET}!AF{dr}", c["v_verdict"]),
    ]
    for col, val in enumerate(vals, 1):
        put(ws_vf, i, col, val, fmt=VF_FMTS.get(col))
VF_LAST = 3 + len(synced_cells)
# 汇总块
sr_ = VF_LAST + 2
put(ws_vf, sr_, 1, "复售验证汇总", bold=True)
vf_sum = [
    ("已同步渠道池数", (f"=COUNTA({VFY}!$A$4:$A${VF_LAST})", len(synced_cells)), "池", "可售恢复日≤基准日"),
    ("复售达标池数", (f'=COUNTIF({VFY}!$Q$4:$Q${VF_LAST},"复售达标")',
                  sum(1 for c in synced_cells if c["v_verdict"] == "复售达标")), "池", "复售达成率≥0.80"),
    ("复售偏弱池数", (f'=COUNTIF({VFY}!$Q$4:$Q${VF_LAST},"复售偏弱")',
                  sum(1 for c in synced_cells if c["v_verdict"] == "复售偏弱")), "池", "0.60≤达成率<0.80"),
    ("复售异常池数", (f'=COUNTIF({VFY}!$Q$4:$Q${VF_LAST},"复售异常")',
                  sum(1 for c in synced_cells if c["v_verdict"] == "复售异常")), "池", "复售达成率<0.60"),
    ("复售待验证池数", (f'=COUNTIF({VFY}!$Q$4:$Q${VF_LAST},"复售待验证")',
                   sum(1 for c in synced_cells if c["v_verdict"] == "复售待验证")), "池", "验证期天数=0"),
    ("未恢复渠道池数", (f'=COUNTIF({DET}!$S$4:$S$75,"未同步")+COUNTIF({DET}!$S$4:$S$75,"同步异常")',
                    sum(1 for c in CELLS if c["status"] != "已同步")), "池", "截至基准日未恢复可售"),
]
for k, (name, val, unit, note) in enumerate(vf_sum):
    rr = sr_ + 1 + k
    put(ws_vf, rr, 1, name)
    put(ws_vf, rr, 2, val, fmt=INT_FMT)
    put(ws_vf, rr, 3, unit)
    put(ws_vf, rr, 4, note)
autowidth(ws_vf, [6, 10, 32, 9, 11, 9, 11, 9, 11, 10, 10, 11, 11, 12, 11, 10, 10])
wrap_all(ws_vf)
print(f"verify sheet done: {len(synced_cells)} synced cells")

# ---- Sheet8 归集闭合校验 ----
cls_head = ["校验项目", "渠道池层", "SKU层", "渠道层", "仓库层", "最大绝对差", "判定"]
for ccol, h in enumerate(cls_head, 1):
    put(ws_cls, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_cls.cell(row=1, column=1,
            value=f"{ENTITY} · 缺货恢复归集闭合校验（六级归集）").font = TITLE_FONT
ws_cls.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(cls_head))
CLS_ROWS = [
    ("渠道池记录数", f"=COUNTA({RD('A')})",
     f"=SUM({RS('O')})", f"=SUM({RC('C')})", f"=SUM({RW('C')})", N_CELLS, True),
    ("日均需求合计件", f"=SUM({RD('O')})",
     f"=SUM({RS('N')})", f"=SUM({RC('D')})", f"=SUM({RW('D')})", TOTAL_DAILY, False),
    ("分配补货量合计件", f"=SUM({RD('P')})",
     f"=SUM({RS('G')})", f"=SUM({RC('E')})", f"=SUM({RW('E')})", TOTAL_ALLOC, False),
    ("销售缺口G合计件", f"=SUM({RD('W')})",
     f"=SUM({RS('AA')})", f"=SUM({RC('F')})", f"=SUM({RW('F')})", TOTAL_G, False),
    ("已恢复量R合计件", f"=SUM({RD('X')})",
     f"=SUM({RS('AB')})", f"=SUM({RC('G')})", f"=SUM({RW('G')})", TOTAL_R, False),
    ("剩余销售损失元合计", f"=SUM({RD('AB')})",
     f"=SUM({RS('AD')})", f"=SUM({RC('I')})", f"=SUM({RW('I')})", TOTAL_LOSS, True),
]
for idx, rowdef in enumerate(CLS_ROWS):
    ri = 4 + idx
    name, f_b, f_c, f_d, f_e, exp_total, is_money = rowdef
    is_count = name == "渠道池记录数"
    fmt_num = NUM2_FMT if is_money else INT_FMT
    put(ws_cls, ri, 1, name)
    put(ws_cls, ri, 2, (f_b, exp_total if is_count or not is_money else float(exp_total)), fmt=fmt_num)
    put(ws_cls, ri, 3, (f_c, exp_total if is_count or not is_money else float(exp_total)), fmt=fmt_num)
    put(ws_cls, ri, 4, (f_d, exp_total if is_count or not is_money else float(exp_total)), fmt=fmt_num)
    put(ws_cls, ri, 5, (f_e, exp_total if is_count or not is_money else float(exp_total)), fmt=fmt_num)
    if is_money:
        diff_f = f"=ROUND(MAX(ABS(B{ri}-C{ri}),ABS(B{ri}-D{ri}),ABS(B{ri}-E{ri})),2)"
    else:
        diff_f = f"=MAX(ABS(B{ri}-C{ri}),ABS(B{ri}-D{ri}),ABS(B{ri}-E{ri}))"
    put(ws_cls, ri, 6, (diff_f, Decimal("0")), fmt=fmt_num)
    put(ws_cls, ri, 7, (f'=IF(F{ri}=0,"闭合","不闭合")', "闭合"))
CLS_LAST = 4 + len(CLS_ROWS) - 1
autowidth(ws_cls, [20, 14, 14, 14, 14, 12, 10])
wrap_all(ws_cls)
print("closure sheet done")

# ---- Sheet1 恢复看板总览 ----
ws = ws_sum
ws.cell(row=1, column=1,
        value=f"{ENTITY} · 缺货恢复进度跟踪看板（18SKU×4渠道×3仓，基准日{REPORT_DATE.isoformat()}）").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=4)
for ccol, h in enumerate(["指标", "数值", "单位", "口径"], 1):
    put(ws, 3, ccol, h, bold=True, fill=HDR_FILL)
_n_pass = sum(1 for a in sku_agg.values() if a["verdict"] == "恢复达成")
_n_mid = sum(1 for a in sku_agg.values() if a["verdict"] == "恢复中")
_n_lag = sum(1 for a in sku_agg.values() if a["verdict"] == "恢复滞后")
_n_synced = sum(1 for c in CELLS if c["status"] == "已同步")
_n_unsynced = sum(1 for c in CELLS if c["status"] == "未同步")
_n_abn = sum(1 for c in CELLS if c["status"] == "同步异常")
_v_pass = sum(1 for c in synced_cells if c["v_verdict"] == "复售达标")
_v_weak = sum(1 for c in synced_cells if c["v_verdict"] == "复售偏弱")
_v_bad = sum(1 for c in synced_cells if c["v_verdict"] == "复售异常")
_v_wait = sum(1 for c in synced_cells if c["v_verdict"] == "复售待验证")
_max_od = max(p["overdue_days"] for p in POS)
_max_od_sku = max(POS, key=lambda p: p["overdue_days"])["sku"]
summary_rows = [
    ("缺货SKU数", (f"=COUNTA({RS('A')})", N_SKU), "个", "附件01缺货SKU清单"),
    ("渠道库存池数", (f"=COUNTA({RD('A')})", N_CELLS), "池", "18SKU×4渠道"),
    ("报表基准日", REPORT_DATE.isoformat(), "日期", "跟踪截止日"),
    ("销售缺口G合计", (f"=SUM({RD('W')})", TOTAL_G), "件", "日均需求×缺货天数"),
    ("已恢复量R合计", (f"=SUM({RD('X')})", TOTAL_R), "件", "MIN(分配补货量,G)口径"),
    ("恢复达成率", (f'=IF(B7>0,ROUND(B8/B7,6),0)', ratio6(TOTAL_R, TOTAL_G)), "比例",
     "ΣR÷ΣG，6位小数"),
    ("剩余销售损失元", (f"=SUM({RD('AB')})", float(TOTAL_LOSS)), "元",
     "(G-R)×零售价，2位小数"),
    ("已同步渠道池数", (f'=COUNTIF({RD("S")},"已同步")', _n_synced), "池", "可售恢复日≤基准日"),
    ("未同步渠道池数", (f'=COUNTIF({RD("S")},"未同步")', _n_unsynced), "池", "库存未回流可售"),
    ("同步异常渠道池数", (f'=COUNTIF({RD("S")},"同步异常")', _n_abn), "池", "同步任务失败待重推"),
    ("恢复达成SKU数", (f'=COUNTIF({RS("AE")},"恢复达成")', _n_pass), "个", "达成率≥0.90"),
    ("恢复中SKU数", (f'=COUNTIF({RS("AE")},"恢复中")', _n_mid), "个", "0.50≤达成率<0.90"),
    ("恢复滞后SKU数", (f'=COUNTIF({RS("AE")},"恢复滞后")', _n_lag), "个", "达成率<0.50"),
    ("逾期PO数", (f'=COUNTIF({RS("Y")},">0")',
                sum(1 for p in POS if p["overdue_days"] > 0)), "张", "逾期天数>0"),
    ("无逾期PO数", (f'=COUNTIF({RS("Z")},"无逾期")',
                sum(1 for p in POS if p["node"] == "无逾期")), "张", "全链路无逾期"),
    ("最高逾期天数", (f"=MAX({RS('Y')})", _max_od), "天", "截至基准日累计"),
    ("最长逾期SKU", (f"=INDEX({RS('B')},MATCH(MAX({RS('Y')}),{RS('Y')},0))",
                 SKU_BY_CODE[_max_od_sku][1]), "SKU", "逾期天数最大者"),
    ("升级SKU级项数", (f'=COUNTIF({ESC}!$B$4:$B${ESC_LAST},"SKU级")', len(sku_esc)), "项",
     "PO逾期≥3天或达成率<0.50"),
    ("升级渠道池级项数", (f'=COUNTIF({ESC}!$B$4:$B${ESC_LAST},"渠道池级")', len(cell_esc)), "项",
     "未恢复池且所属SKU已升级"),
    ("复售达标池数", (f'=COUNTIF({VFY}!$Q$4:$Q${VF_LAST},"复售达标")', _v_pass), "池",
     "复售达成率≥0.80"),
    ("复售偏弱池数", (f'=COUNTIF({VFY}!$Q$4:$Q${VF_LAST},"复售偏弱")', _v_weak), "池",
     "0.60≤达成率<0.80"),
    ("复售异常池数", (f'=COUNTIF({VFY}!$Q$4:$Q${VF_LAST},"复售异常")', _v_bad), "池",
     "复售达成率<0.60"),
    ("复售待验证池数", (f'=COUNTIF({VFY}!$Q$4:$Q${VF_LAST},"复售待验证")', _v_wait), "池",
     "恢复当日=基准日，观察期未满"),
    ("最大归集闭合差", (f"=MAX({CLS}!$F$4:$F${CLS_LAST})", Decimal("0")), "元/件",
     "六级归集差异最大值"),
]
_SUM_FMT = {7: INT_FMT, 8: INT_FMT, 9: PCT6_FMT, 10: NUM2_FMT, 19: INT_FMT, 27: NUM2_FMT}
for ri, row in enumerate(summary_rows, 4):
    for col, val in enumerate(row, 1):
        fmt = _SUM_FMT.get(ri) if col == 2 else None
        put(ws, ri, col, val, fmt=fmt)
autowidth(ws, [22, 20, 6, 52])
wrap_all(ws)
print("summary sheet done")

# ---- Sheet9 恢复看板报告与建议 ----
ws = ws_rep
ws.cell(row=1, column=1,
        value=f"{ENTITY} · 缺货恢复进度跟踪报告（基准日{REPORT_DATE.isoformat()}）").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=2)
_top_loss = max(sku_agg.values(), key=lambda a: a["loss"])
_top_loss_sku = next(s[0] for s in SKUS if s[0] in sku_agg and sku_agg[s[0]]["loss"] == _top_loss["loss"])
_best_ch = max(CH_ORDER, key=lambda c: ch_agg[c]["ratio"])
_worst_wh = min(WH_ORDER, key=lambda w: wh_agg[w]["ratio"])
_n_full = sum(1 for a in sku_agg.values() if a["full_recovery"])
rep_lines = [
    ("一、跟踪范围与口径",
     f"本次跟踪覆盖{N_SKU}个缺货SKU（{min(s[8] for s in SKUS).isoformat()}~"
     f"{max(s[8] for s in SKUS).isoformat()}期间先后缺货）在{N_CH}个渠道"
     f"（天猫/京东/抖音/小程序）形成的{N_CELLS}个渠道库存池，按SKU×渠道×仓库"
     "三个维度归集。恢复链路为采购确认→供应商发货→到仓收货→质检上架→渠道同步恢复销售五节点；"
     "销售缺口=渠道日均需求×缺货天数，已恢复量=MIN(分配补货量,缺口)，"
     "恢复达成率=Σ已恢复量÷Σ销售缺口；剩余销售损失=(缺口-已恢复量)×零售价。"),
    ("二、总体结论",
     f"截至{REPORT_DATE.isoformat()}，{N_CELLS}个渠道池中已同步可售{_n_synced}个"
     f"（{pct6_percent_str(_n_synced, N_CELLS)}），未同步{_n_unsynced}个、"
     f"同步异常{_n_abn}个。全盘销售缺口{TOTAL_G:,}件，已恢复{TOTAL_R:,}件，"
     f"恢复达成率{pct6_percent_str(TOTAL_R, TOTAL_G)}；剩余销售损失估算"
     f"{TOTAL_LOSS:,.2f}元。{N_SKU}个SKU中恢复达成{_n_pass}个、恢复中{_n_mid}个、"
     f"恢复滞后{_n_lag}个；已全部渠道恢复的SKU仅{_n_full}个。"),
    ("三、节点维度发现",
     f"18张PO中到仓收货逾期8张为最主要瓶颈（供应商断货/物流延误/海运头程），"
     f"渠道同步逾期5张、质检上架逾期3张、无逾期仅2张。最长逾期为"
     f"{SKU_BY_CODE[_max_od_sku][1]}（{_max_od}天），其次为多张到货延误PO，"
     "建议对到货延误类PO启动供应商催交与替代物流预案。"),
    ("四、SKU与渠道维度发现",
     f"恢复达成率最高渠道为{CH_BY_CODE[_best_ch][1]}"
     f"（{ch_agg[_best_ch]['ratio']:.6f}），最低履约仓为{WH_NAMES[_worst_wh]}"
     f"（{wh_agg[_worst_wh]['ratio']:.6f}），仓间调拨池是主要拖累项。"
     f"剩余损失最高SKU为{SKU_BY_CODE[_top_loss_sku][1]}"
     f"（{_top_loss['loss']:,.2f}元），应优先保障其渠道池回流。"),
    ("五、复售验证发现",
     f"已恢复{len(synced_cells)}个渠道池中复售达标{_v_pass}个、复售偏弱{_v_weak}个、"
     f"复售异常{_v_bad}个、复售待验证{_v_wait}个（恢复当日=基准日观察期未满）。"
     "复售异常池需回查定价、流量与库存准确性；待验证池于次日报表复核。"),
    ("六、升级催办与闭合验证",
     f"升级催办清单共{len(sku_esc)+len(cell_esc)}项（SKU级{len(sku_esc)}项、"
     f"渠道池级{len(cell_esc)}项），覆盖全部逾期≥3天或恢复滞后SKU及其未恢复渠道池。"
     "渠道池数、日均需求、分配补货量、销售缺口、已恢复量、剩余损失六项指标在"
     "渠道池层、SKU层、渠道层、仓库层四个归集层级间逐级加总，最大绝对差0，"
     "归集闭合校验全部通过，可作为恢复进度跟踪的可信底稿。"),
    ("七、管理建议",
     "1. 对逾期节点=到仓收货的8张PO逐单锁定供应商责任与到货承诺，超24小时未回流升级采购总监。\n"
     "2. 对恢复滞后SKU评估紧急调拨与替代供应商，优先保障高损失SKU渠道池回流。\n"
     "3. 渠道同步异常池由渠道运营48小时内重推；未同步池明确回流时间并每日复核。\n"
     "4. 复售异常池回查定价/流量/库存准确性，复售待验证池纳入次日复核清单。\n"
     "5. 建立缺货恢复SLA看板周度例会，对逾期≥3天项自动升级。"),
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
deliv_path = os.path.join(DELIV, "棉朵BloomBaby_缺货恢复进度跟踪与复售验证底稿.xlsx")
expected_cache = save_with_cache(wb, deliv_path)
cache_errors = verify_formula_cache(deliv_path, expected_cache)
assert not cache_errors, "公式缓存回读误差: " + "; ".join(cache_errors[:10])
print("deliverable saved; formula cache verified")

# 语义复核：重读交付物，对关键公式单元格用 Python 复算
wb2 = openpyxl.load_workbook(deliv_path, data_only=False)
wbv = openpyxl.load_workbook(deliv_path, data_only=True)
ws_d2 = wb2["渠道池恢复明细"]
ws_s2 = wb2["SKU恢复汇总"]
ws_c2 = wb2["渠道维度分析"]
ws_h2 = wb2["仓库维度分析"]
ws_k2 = wb2["归集闭合校验"]
ws_v2 = wbv["渠道池恢复明细"]
ws_sv = wbv["SKU恢复汇总"]
ws_cv = wbv["渠道维度分析"]
ws_hv = wbv["仓库维度分析"]
ws_kv = wbv["归集闭合校验"]
ws_uv = wbv["恢复看板总览"]

errors = []
# 1) 明细行数
n_rows = sum(1 for i in range(D_FIRST, D_LAST + 1) if ws_v2.cell(row=i, column=2).value)
if n_rows != N_CELLS:
    errors.append(f"明细行数 {n_rows} != {N_CELLS}")
# 2) 明细合计=Python聚合
sum_g = sum(D(ws_v2.cell(row=i, column=23).value or 0) for i in range(D_FIRST, D_LAST + 1))
sum_r = sum(D(ws_v2.cell(row=i, column=24).value or 0) for i in range(D_FIRST, D_LAST + 1))
sum_l = sum(D(ws_v2.cell(row=i, column=28).value or 0) for i in range(D_FIRST, D_LAST + 1))
if abs(sum_g - TOTAL_G) > 0:
    errors.append(f"明细G合计 {sum_g} != {TOTAL_G}")
if abs(sum_r - TOTAL_R) > 0:
    errors.append(f"明细R合计 {sum_r} != {TOTAL_R}")
if abs(sum_l - TOTAL_LOSS) > Decimal("0.005"):
    errors.append(f"明细损失合计 {sum_l} != {TOTAL_LOSS}")
# 3) SKU层合计=明细合计
if abs(D(ws_sv.cell(row=S_LAST + 1, column=27).value) - TOTAL_G) > 0:
    errors.append("SKU层G合计与明细不符")
if abs(D(ws_sv.cell(row=S_LAST + 1, column=28).value) - TOTAL_R) > 0:
    errors.append("SKU层R合计与明细不符")
if abs(D(ws_sv.cell(row=S_LAST + 1, column=30).value) - TOTAL_LOSS) > Decimal("0.005"):
    errors.append("SKU层损失合计与明细不符")
# 4) 渠道/仓库层合计=明细合计
if abs(D(ws_cv.cell(row=C_LAST + 1, column=6).value) - TOTAL_G) > 0:
    errors.append("渠道层G合计与明细不符")
if abs(D(ws_hv.cell(row=W_LAST + 1, column=6).value) - TOTAL_G) > 0:
    errors.append("仓库层G合计与明细不符")
# 5) 闭合校验全0
for i in range(4, CLS_LAST + 1):
    v = ws_kv.cell(row=i, column=6).value
    if v is None or abs(D(v)) > Decimal("0.005"):
        errors.append(f"闭合校验行{i}差异非零: {v}")
        break
# 6) 总览关键值（B7=G合计 B8=R合计 B9=恢复率）
checks = [(7, 2, TOTAL_G), (8, 2, TOTAL_R), (10, 2, TOTAL_LOSS)]
for rr, cc, exp in checks:
    v = ws_uv.cell(row=rr, column=cc).value
    if v is None or abs(D(v) - D(exp)) > Decimal("0.01"):
        errors.append(f"总览B{rr}={v} 期望{exp}")
# 7) CR-03 恰=0.9 判例复核
cr03_row = SKU_ROW["BD-CR-03"]
v = ws_sv.cell(row=cr03_row, column=29).value
if v is None or abs(D(v) - D("0.9")) > Decimal("0.000001"):
    errors.append(f"CR-03恢复率={v} 期望0.9")
# 8) FE-03×MINI 恰=0.117188 判例
mini_row = next(i for i, c in enumerate(CELLS) if c["sku"] == "BD-FE-03" and c["ch"] == "MINI") + D_FIRST
v = ws_v2.cell(row=mini_row, column=25).value
if v is None or abs(D(v) - D("0.117188")) > Decimal("0.000001"):
    errors.append(f"FE-03×MINI恢复率={v} 期望0.117188")
assert not errors, "语义复核失败: " + "; ".join(errors)
print("semantic recheck OK")

# ============================================================
# 十四、统计与断言
# ============================================================
stats = {
    "tid": TID,
    "entity": ENTITY,
    "report_date": REPORT_DATE.isoformat(),
    "skus": N_SKU,
    "channels": N_CH,
    "warehouses": len(WH_ORDER),
    "channel_pools": N_CELLS,
    "pos": N_SKU,
    "total_gap_units": TOTAL_G,
    "total_recovered_units": TOTAL_R,
    "overall_recovery_ratio": ratio6(TOTAL_R, TOTAL_G),
    "total_remaining_loss": float(TOTAL_LOSS),
    "cell_status": dict(Counter(c["status"] for c in CELLS)),
    "sku_verdicts": {s[0]: sku_agg[s[0]]["verdict"] for s in SKUS},
    "sku_full_recovery": {s[0]: (sku_agg[s[0]]["full_recovery"].isoformat()
                                if sku_agg[s[0]]["full_recovery"] else None) for s in SKUS},
    "sku_fully_recovered_count": sum(1 for a in sku_agg.values() if a["full_recovery"]),
    "sku_ratios": {s[0]: sku_agg[s[0]]["ratio"] for s in SKUS},
    "po_nodes": dict(node_cnt),
    "channel_agg": {cd: {"G": ch_agg[cd]["G"], "R": ch_agg[cd]["R"],
                         "ratio": ch_agg[cd]["ratio"], "loss": float(ch_agg[cd]["loss"])}
                    for cd in CH_ORDER},
    "warehouse_agg": {wd: {"G": wh_agg[wd]["G"], "R": wh_agg[wd]["R"],
                           "ratio": wh_agg[wd]["ratio"], "loss": float(wh_agg[wd]["loss"])}
                      for wd in WH_ORDER},
    "escalation": {"sku_level": len(sku_esc), "pool_level": len(cell_esc),
                   "total": len(sku_esc) + len(cell_esc)},
    "verify": {"synced_cells": len(synced_cells),
               "pass": _v_pass, "weak": _v_weak, "bad": _v_bad, "wait": _v_wait},
    "attachments": [
        "附件01_缺货恢复跟踪任务总账.xlsx",
        "附件02_缺货恢复口径与判定规范.xlsx",
        "附件03_补货采购PO台账.xlsx",
        "附件04_渠道库存池跟踪明细.xlsx",
        "附件05_缺货恢复归集与升级判定规范.xlsx",
    ],
    "deliverable": "棉朵BloomBaby_缺货恢复进度跟踪与复售验证底稿.xlsx",
    "assertions": {
        "skus_eq_18": N_SKU == 18,
        "cells_eq_72": N_CELLS == 72,
        "pos_eq_18": len(POS) == 18,
        "detail_g_eq_total": abs(sum_g - TOTAL_G) == 0,
        "detail_r_eq_total": abs(sum_r - TOTAL_R) == 0,
        "detail_loss_eq_total": abs(sum_l - TOTAL_LOSS) <= Decimal("0.005"),
        "sku_layer_g_eq_total": abs(D(ws_sv.cell(row=S_LAST + 1, column=27).value) - TOTAL_G) == 0,
        "ch_layer_g_eq_total": abs(D(ws_cv.cell(row=C_LAST + 1, column=6).value) - TOTAL_G) == 0,
        "wh_layer_g_eq_total": abs(D(ws_hv.cell(row=W_LAST + 1, column=6).value) - TOTAL_G) == 0,
        "closure_all_zero": all(abs(D(ws_kv.cell(row=i, column=6).value or 0)) <= Decimal("0.005") for i in range(4, CLS_LAST + 1)),
        "has_recovered_sku": _n_pass >= 1,
        "has_lagging_sku": _n_lag >= 1,
        "has_mid_sku": _n_mid >= 1,
        "has_unsynced_cell": _n_unsynced >= 1,
        "has_abnormal_cell": _n_abn >= 1,
        "node_coverage": all(k in node_cnt for k in ["到仓收货", "质检上架", "渠道同步", "无逾期"]),
        "edge_cr03_ratio_09": abs(D(ws_sv.cell(row=SKU_ROW["BD-CR-03"], column=29).value) - D("0.9")) <= Decimal("0.000001"),
        "edge_fe03_mini_ratio": abs(D(ws_v2.cell(row=mini_row, column=25).value) - D("0.117188")) <= Decimal("0.000001"),
        "edge_ws01_jd_resume08": abs(D(next(c["v_rate"] for c in CELLS if c["sku"] == "BD-WS-01" and c["ch"] == "JD")) - D("0.8")) <= Decimal("0.000001"),
        "edge_pending_verify": any(c["v_verdict"] == "复售待验证" for c in CELLS),
        "edge_qc48": PO_BY_SKU["BD-NF-03"]["qc_h"] == 48,
        "edge_ata_eq_eta": PO_BY_SKU["BD-WS-01"]["ata"] == PO_BY_SKU["BD-WS-01"]["eta"],
        "alloc_eq_po_qty": TOTAL_ALLOC == TOTAL_QTY,
        "ratio_in_range": Decimal("0.2") <= D(ratio6(TOTAL_R, TOTAL_G)) <= Decimal("0.8"),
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
TMP = os.path.join(ROOT, "answers", TID, "tmp")
with open(os.path.join(TMP, "stats.json"), "w", encoding="utf-8") as f:
    json.dump(stats, f, ensure_ascii=False, indent=2, default=str)
print("stats.json written; assertions all pass")
print("ALL DONE")

