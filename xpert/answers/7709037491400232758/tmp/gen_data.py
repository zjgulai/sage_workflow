#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037491400232758 零售定价管理工作流 > 核验商品价格规则（P2，meta_hit=false）
场景：棉朵BloomBaby 20个SKU×6渠道共120条价格快照，覆盖渠道价盘一致性、
      最低毛利红线、促销价与日常价关系、价保/满减/优惠券叠加规则核验与违规清单输出。
产出：attachments/ 5份xlsx + deliverables/ 1份含真实Excel公式与OOXML缓存值的xlsx + tmp/stats.json + tmp/spec.json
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

TID = "7709037491400232758"
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
TMP = HERE
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ENTITY = "棉朵BloomBaby"
LEGAL_ENTITY = "棉朵（上海）母婴科技有限公司"
SNAPSHOT_DATE = date(2026, 4, 18)
PERIOD_START = date(2026, 4, 12)
PERIOD_END = date(2026, 4, 18)
REPORT_DATE = date(2026, 4, 22)
TODAY = date(2026, 12, 4)

PRICE_TOL = Decimal("0.03")       # 单渠道挂牌价相对标准日常价绝对偏离≤3%
SPREAD_TOL = Decimal("0.04")      # SKU跨渠道挂牌价带宽≤4%
MARGIN_REDLINE = Decimal("0.18")  # 净毛利率<18%判低于红线，恰等于判达标
PROMO_DEEP = Decimal("0.70")      # 促销价/渠道挂牌价<70%判折扣过深，恰等于判合规
PP_MIN_DAYS = 7                   # 价保天数<7判不足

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
RATIO6_FMT = "0.000000"
PCT2_FMT = "0.00%"
PCT6_FMT = "0.000000%"


def D(x):
    return Decimal(str(x))


def q2(x):
    return Decimal(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def q6(x):
    return Decimal(x).quantize(Decimal("0.000001"), rounding=ROUND_HALF_UP)


def fnum(x):
    return float(x) if isinstance(x, Decimal) else x


def money(x):
    return f"{q2(D(x)):,.2f}"


def pct_text(x):
    return f"{q6(D(x) * D(100)):,.6f}%"


def put(ws, row, col, val, fmt=None, bold=False, fill=None):
    """写单元格；val=(公式, 缓存值) 时记录OOXML缓存。"""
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
    """按固定版式写表。返回(header_row, first_data_row, last_data_row)。"""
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
    """保存xlsx，并把公式计算结果写入OOXML cached value。"""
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


def excel_serial(d):
    return (d - date(1899, 12, 30)).days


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
# 二、SKU、渠道、活动规则与价格快照生成
# ============================================================
# SKU：编码、名称、品类、单位成本、标准日常价
SKUS = [
    ("BB-DP001", "云朵柔薄纸尿裤NB30", "纸尿裤", Decimal("33.60"), Decimal("69.00")),
    ("BB-DP002", "云朵柔薄纸尿裤S36", "纸尿裤", Decimal("38.40"), Decimal("79.00")),
    ("BB-DP003", "云朵柔薄拉拉裤L32", "纸尿裤", Decimal("45.60"), Decimal("89.00")),
    ("BB-DP004", "透气棉柔纸尿裤XL28", "纸尿裤", Decimal("47.20"), Decimal("92.00")),
    ("BB-WC001", "婴儿柔润洗发沐浴露300ml", "婴童洗护", Decimal("24.80"), Decimal("59.00")),
    ("BB-WC002", "婴儿倍护润肤乳200ml", "婴童洗护", Decimal("26.40"), Decimal("62.00")),
    ("BB-WC003", "婴儿护臀膏50g", "婴童洗护", Decimal("29.25"), Decimal("45.00")),
    ("BB-FD001", "PPSU宽口奶瓶240ml", "喂养用品", Decimal("38.50"), Decimal("89.00")),
    ("BB-FD002", "硅胶安抚奶嘴2只装", "喂养用品", Decimal("16.80"), Decimal("39.00")),
    ("BB-FD003", "保温吸管杯300ml", "喂养用品", Decimal("46.80"), Decimal("109.00")),
    ("BB-SL001", "A类纯棉婴儿睡袋", "寝居用品", Decimal("72.00"), Decimal("169.00")),
    ("BB-SL002", "六层纱布盖毯", "寝居用品", Decimal("39.60"), Decimal("99.00")),
    ("BB-SL003", "婴儿透气定型枕", "寝居用品", Decimal("51.35"), Decimal("79.00")),
    ("BB-AP001", "纯棉婴儿连体衣", "棉品服饰", Decimal("28.80"), Decimal("69.00")),
    ("BB-AP002", "婴儿纱布睡袍", "棉品服饰", Decimal("34.50"), Decimal("89.00")),
    ("BB-AP003", "新生儿棉品礼盒5件", "棉品服饰", Decimal("68.00"), Decimal("159.00")),
    ("BB-MT001", "孕产妇护理垫10片", "孕产用品", Decimal("21.60"), Decimal("49.00")),
    ("BB-MT002", "防溢乳垫100片", "孕产用品", Decimal("44.85"), Decimal("69.00")),
    ("BB-TO001", "感官训练布书", "益智玩具", Decimal("29.25"), Decimal("45.00")),
    ("BB-BD001", "婴儿棉柔安心礼盒", "礼盒组合", Decimal("61.60"), Decimal("99.00")),
]
SKU_BY_CODE = {s[0]: s for s in SKUS}
N_SKUS = len(SKUS)

# 渠道：编码、名称、扣点率、渠道类型
CHANNELS = [
    ("TM", "天猫旗舰店", Decimal("0.050"), "平台旗舰店"),
    ("JD", "京东自营", Decimal("0.080"), "平台自营"),
    ("DY", "抖音商城", Decimal("0.060"), "内容电商"),
    ("PDD", "拼多多官方店", Decimal("0.045"), "社交电商"),
    ("WX", "微信小程序", Decimal("0.015"), "私域商城"),
    ("O2O", "线下O2O门店", Decimal("0.000"), "线下即时零售"),
]
CHANNEL_BY_CODE = {c[0]: c for c in CHANNELS}
N_CHANNELS = len(CHANNELS)

# 活动：ID、类型、允许满减、允许优惠券、允许双重叠加、价保补偿预算、开始、结束、说明
ACTIVITIES = [
    ("ACT-DAILY", "日常销售", "是", "是", "是", "是", date(2026, 4, 12), date(2026, 4, 18),
     "非活动期日常价销售；平台基础优惠如发生则按规则允许叠加"),
    ("ACT-STRAIGHT", "直降促销", "是", "是", "是", "是", date(2026, 4, 12), date(2026, 4, 18),
     "活动页直降价为基础价，满减与优惠券可按规定双重叠加，价保补偿已入预算"),
    ("ACT-SECKILL", "限时秒杀", "否", "否", "否", "否", date(2026, 4, 15), date(2026, 4, 18),
     "秒杀价为封闭价格，不得再叠满减或优惠券，未配置价保补偿预算"),
    ("ACT-FULL", "满减活动", "是", "是", "否", "是", date(2026, 4, 12), date(2026, 4, 18),
     "满减与优惠券可单用但不得同时叠加，价保补偿已入预算"),
    ("ACT-COUPON", "店铺券活动", "否", "是", "否", "否", date(2026, 4, 13), date(2026, 4, 18),
     "店铺券活动不得叠满减，未配置价保补偿预算"),
    ("ACT-MEMBER", "会员专享", "是", "是", "是", "是", date(2026, 4, 12), date(2026, 4, 18),
     "会员价可叠满减与优惠券，价保补偿已入预算"),
]
ACT_BY_ID = {a[0]: a for a in ACTIVITIES}
N_ACTIVITIES = len(ACTIVITIES)

BASE_OFFSETS = [Decimal("0.000"), Decimal("0.008"), Decimal("-0.006"),
                Decimal("-0.014"), Decimal("0.004"), Decimal("0.018")]


def activity_for(si, ci):
    patt = (si * 2 + ci) % 10
    if patt in (0, 1):
        return "ACT-STRAIGHT"
    if patt == 2:
        return "ACT-FULL"
    if patt == 3:
        return "ACT-COUPON"
    if patt == 4:
        return "ACT-MEMBER"
    if patt == 5:
        return "ACT-SECKILL"
    return "ACT-DAILY"


def gen_snapshots():
    rows = []
    seq = 1
    for si, sku in enumerate(SKUS):
        code, name, cat, cost, std = sku
        for ci, ch in enumerate(CHANNELS):
            chcode, chname, comm, chtype = ch
            jitter = Decimal(((si + ci) % 3) - 1) / Decimal(1000)
            dev = BASE_OFFSETS[ci] + jitter
            price = q2(std * (Decimal(1) + dev))
            # 恰压线与价盘偏离判例
            if code == "BB-DP002" and chcode == "JD":
                price = Decimal("81.37")       # 恰=+3.000000%，按一致
            if code == "BB-DP004" and chcode == "PDD":
                price = Decimal("88.14")
            if code == "BB-WC003" and chcode == "O2O":
                price = Decimal("46.71")
            if code == "BB-SL002" and chcode == "DY":
                price = Decimal("95.44")
            if code == "BB-MT001" and chcode == "WX":
                price = Decimal("50.67")
            if code == "BB-WC001":
                price = {"TM": Decimal("59.00"), "JD": Decimal("60.36"), "DY": Decimal("58.60"),
                         "PDD": Decimal("58.00"), "WX": Decimal("59.40"), "O2O": Decimal("60.00")}[chcode]
            if code == "BB-BD001" and chcode == "TM":
                price = Decimal("99.00")

            act = activity_for(si, ci)
            if act == "ACT-DAILY":
                factor = Decimal("1")
            elif act == "ACT-STRAIGHT":
                factor = Decimal("0.86") + Decimal((si + ci) % 4) * Decimal("0.02")
            elif act == "ACT-SECKILL":
                factor = Decimal("0.68") + Decimal((si + ci) % 3) * Decimal("0.04")
            elif act == "ACT-FULL":
                factor = Decimal("0.93") + Decimal((si + ci) % 2) * Decimal("0.02")
            elif act == "ACT-COUPON":
                factor = Decimal("0.94") + Decimal((si + ci) % 2) * Decimal("0.02")
            else:
                factor = Decimal("0.87") + Decimal((si + ci) % 3) * Decimal("0.02")
            promo = q2(price * factor)

            # 促销折扣率恰=70%判合规；促销价未低于日常价判违规
            if code == "BB-AP003" and chcode == "TM":
                act = "ACT-STRAIGHT"
                price = Decimal("159.00")
                promo = Decimal("111.30")
            if code == "BB-DP003" and chcode == "DY":
                act = "ACT-STRAIGHT"
                promo = price
            # 毛利恰压线/低于红线与叠加判例
            if code == "BB-BD001":
                if chcode == "TM":
                    act = "ACT-COUPON"
                    promo = Decimal("92.00")
                elif chcode == "JD":
                    act = "ACT-MEMBER"
                    promo = Decimal("84.00")
                elif chcode == "PDD":
                    act = "ACT-FULL"
                    promo = Decimal("84.00")
                elif chcode == "DY":
                    act = "ACT-SECKILL"
                    promo = Decimal("70.00")
                else:
                    act = "ACT-DAILY"
                    promo = price

            full_th = full_amt = coup_th = coup_amt = Decimal("0")
            if act == "ACT-FULL":
                full_amt = [Decimal("5"), Decimal("8"), Decimal("10"), Decimal("15")][(si + ci) % 4]
                full_th = q2(promo * Decimal("0.80"))
                if (si + ci) % 3 == 0:
                    coup_amt = Decimal("5")
                    coup_th = Decimal("0")
            elif act == "ACT-COUPON":
                coup_amt = [Decimal("3"), Decimal("5"), Decimal("8"), Decimal("12")][(si + ci) % 4]
                coup_th = Decimal("0") if (si + ci) % 2 == 0 else q2(promo * Decimal("0.60"))
                if (si + ci) % 4 == 0:
                    full_amt = Decimal("5")
                    full_th = q2(promo * Decimal("0.80"))
            elif act == "ACT-SECKILL":
                if (si + ci) % 2 == 0:
                    coup_amt = Decimal("5")
                    coup_th = Decimal("0")
                if (si + ci) % 3 == 0:
                    full_amt = Decimal("8")
                    full_th = q2(promo * Decimal("0.75"))
            elif act in ("ACT-STRAIGHT", "ACT-MEMBER"):
                if (si + ci) % 2 == 0:
                    coup_amt = Decimal("5") if promo < Decimal("100") else Decimal("10")
                    coup_th = Decimal("0")
                if (si + ci) % 3 == 1:
                    full_amt = Decimal("8") if promo < Decimal("120") else Decimal("12")
                    full_th = q2(promo * Decimal("0.80"))
            elif act == "ACT-DAILY" and (si + ci) % 7 == 0:
                coup_amt = Decimal("3")
                coup_th = Decimal("0")

            if code == "BB-BD001" and chcode == "TM":
                full_th = full_amt = coup_th = Decimal("0")
                coup_amt = Decimal("12")
            if code == "BB-BD001" and chcode == "JD":
                full_th = full_amt = coup_th = Decimal("0")
                coup_amt = Decimal("10")
            if code == "BB-BD001" and chcode == "PDD":
                full_th = Decimal("79.00")
                full_amt = Decimal("10")
                coup_th = Decimal("0")
                coup_amt = Decimal("5")
            if code == "BB-BD001" and chcode == "DY":
                full_th = full_amt = coup_th = Decimal("0")
                coup_amt = Decimal("5")

            pp_flag = "否"
            pp_days = 0
            pp_bench = Decimal("0")
            if act != "ACT-DAILY" and (si + ci) % 4 != 3:
                pp_flag = "是"
                pp_days = [7, 15, 30][(si + ci) % 3]
                pp_bench = q2(std * Decimal("0.90"))
            elif act == "ACT-DAILY" and (si + ci) % 5 == 0:
                pp_flag = "是"
                pp_days = 30
                pp_bench = q2(std * Decimal("0.80"))
            if (code, chcode) in {("BB-WC002", "JD"), ("BB-SL003", "DY"), ("BB-BD001", "DY")} and pp_flag == "是":
                pp_days = 5
            if code == "BB-BD001" and chcode in ("JD", "PDD", "DY"):
                pp_flag = "是"
                pp_days = 5 if chcode == "DY" else 15
                pp_bench = Decimal("80.00")
            if code == "BB-BD001" and chcode == "TM":
                pp_flag = "否"
                pp_days = 0
                pp_bench = Decimal("0")

            rows.append(dict(
                seq=seq, snap=f"PR-{seq:04d}", channel=chcode, channel_name=chname,
                channel_type=chtype, commission=comm, sku=code, sku_name=name, cat=cat,
                cost=cost, std_price=std, channel_price=price, activity=act,
                activity_type=ACT_BY_ID[act][1], promo_price=promo,
                full_th=full_th, full_amt=full_amt, coup_th=coup_th, coup_amt=coup_amt,
                pp_flag=pp_flag, pp_days=pp_days, pp_bench=pp_bench, snapshot_date=SNAPSHOT_DATE,
            ))
            seq += 1
    return rows


snapshots = gen_snapshots()
N_ROWS = len(snapshots)
assert N_ROWS == N_SKUS * N_CHANNELS == 120
assert [r["sku"] for r in snapshots[0:N_CHANNELS]] == [snapshots[0]["sku"]] * N_CHANNELS

# ============================================================
# 三、记录级实算、跨渠道价盘与违规事件工程
# ============================================================
def calc_row(r):
    act = ACT_BY_ID[r["activity"]]
    allow_full, allow_coupon, allow_double, pp_budget = act[2], act[3], act[4], act[5]
    full_get = r["full_amt"] if r["full_amt"] > 0 and r["promo_price"] >= r["full_th"] else Decimal("0")
    coup_get = r["coup_amt"] if r["coup_amt"] > 0 and r["promo_price"] >= r["coup_th"] else Decimal("0")
    eff_raw = r["promo_price"] - full_get - coup_get
    eff = q2(eff_raw if eff_raw > 0 else Decimal("0"))
    dev_rate = q6((r["channel_price"] - r["std_price"]) / r["std_price"])
    abs_dev = abs(dev_rate)
    consistency = "价盘偏离" if abs_dev > PRICE_TOL else "一致"
    margin_amt = q2(eff * (Decimal(1) - r["commission"]) - r["cost"])
    margin_rate = q6(margin_amt / eff) if eff else Decimal("0")
    margin_v = "低于毛利红线" if margin_rate < MARGIN_REDLINE else "达标"
    promo_ratio = q6(r["promo_price"] / r["channel_price"])
    if r["activity_type"] == "日常销售":
        promo_v = "不适用"
    elif r["promo_price"] >= r["channel_price"]:
        promo_v = "促销价未低于日常价"
    elif promo_ratio < PROMO_DEEP:
        promo_v = "促销折扣过深"
    else:
        promo_v = "合规"
    pp_diff = q2(r["pp_bench"] - eff) if r["pp_flag"] == "是" else Decimal("0")
    pp_days_v = "不适用" if r["pp_flag"] != "是" else ("价保天数不足" if r["pp_days"] < PP_MIN_DAYS else "合规")
    if r["pp_flag"] != "是":
        pp_pen_v = "不适用"
    elif pp_diff <= 0:
        pp_pen_v = "合规"
    else:
        pp_pen_v = "有价保预算" if pp_budget == "是" else "穿透价保基准"
    full_v = "未发生" if full_get == 0 else ("满减违规叠加" if allow_full == "否" else "合规")
    coup_v = "未发生" if coup_get == 0 else ("优惠券违规叠加" if allow_coupon == "否" else "合规")
    if full_get > 0 and coup_get > 0:
        double_v = "违规双重叠加" if allow_double == "否" else "合规"
    else:
        double_v = "未双重叠加"
    violations = []
    if consistency == "价盘偏离":
        violations.append("价盘偏离")
    if margin_v == "低于毛利红线":
        violations.append("低于毛利红线")
    if promo_v in ("促销价未低于日常价", "促销折扣过深"):
        violations.append(promo_v)
    if pp_days_v == "价保天数不足":
        violations.append(pp_days_v)
    if pp_pen_v == "穿透价保基准":
        violations.append(pp_pen_v)
    if full_v == "满减违规叠加":
        violations.append(full_v)
    if coup_v == "优惠券违规叠加":
        violations.append(coup_v)
    if double_v == "违规双重叠加":
        violations.append(double_v)
    r.update(dict(
        full_get=full_get, coup_get=coup_get, eff_price=eff,
        dev_rate=dev_rate, abs_dev=abs_dev, consistency=consistency,
        margin_amt=margin_amt, margin_rate=margin_rate, margin_v=margin_v,
        promo_ratio=promo_ratio, promo_v=promo_v, pp_diff=pp_diff,
        pp_days_v=pp_days_v, pp_pen_v=pp_pen_v, full_v=full_v,
        coup_v=coup_v, double_v=double_v, violation_count=len(violations),
        record_v="违规" if violations else "合规", violations=violations,
    ))
    return r


for idx, row in enumerate(snapshots):
    row["detail_row"] = 4 + idx
    calc_row(row)

# SKU跨渠道价盘：数据按SKU-major排列，交付物可用固定6行区间MIN/MAX。
sku_price_agg = {}
sku_margin_agg = {}
for si, sku in enumerate(SKUS):
    code = sku[0]
    rs = [r for r in snapshots if r["sku"] == code]
    prices = [r["channel_price"] for r in rs]
    effs = [r["eff_price"] for r in rs]
    rates = [r["margin_rate"] for r in rs]
    spread_amt = q2(max(prices) - min(prices))
    spread_rate = q6(spread_amt / sku[4])
    spread_v = "跨渠道价差超宽" if spread_rate > SPREAD_TOL else "一致"
    dev_cnt = sum(1 for r in rs if r["consistency"] == "价盘偏离")
    margin_bad = sum(1 for r in rs if r["margin_v"] == "低于毛利红线")
    min_rate = min(rates)
    min_channel = rs[rates.index(min_rate)]["channel_name"]
    sku_price_agg[code] = dict(
        row=4 + si, min_price=min(prices), max_price=max(prices),
        spread_amt=spread_amt, spread_rate=spread_rate, spread_v=spread_v,
        dev_cnt=dev_cnt, record_cnt=len(rs),
    )
    sku_margin_agg[code] = dict(
        row=4 + si, min_eff=min(effs), max_eff=max(effs), min_rate=min_rate,
        bad_cnt=margin_bad, record_cnt=len(rs), min_channel=min_channel,
        verdict="存在红线违规" if margin_bad else "达标",
    )

# 渠道与活动聚合
channel_agg = {}
for ch in CHANNELS:
    code = ch[0]
    rs = [r for r in snapshots if r["channel"] == code]
    consistent = sum(1 for r in rs if r["consistency"] == "一致")
    devcnt = len(rs) - consistent
    channel_agg[code] = dict(
        count=len(rs), consistent=consistent, deviation=devcnt,
        deviation_rate=q6(D(devcnt) / D(len(rs))),
        avg_abs_dev=q6(sum(r["abs_dev"] for r in rs) / D(len(rs))),
        violating=sum(1 for r in rs if r["record_v"] == "违规"),
    )
    channel_agg[code]["violating_rate"] = q6(D(channel_agg[code]["violating"]) / D(len(rs)))

activity_agg = {}
for act in ACTIVITIES:
    aid = act[0]
    rs = [r for r in snapshots if r["activity"] == aid]
    activity_agg[aid] = dict(
        count=len(rs),
        promo_not_lower=sum(1 for r in rs if r["promo_v"] == "促销价未低于日常价"),
        promo_deep=sum(1 for r in rs if r["promo_v"] == "促销折扣过深"),
        pp_days_bad=sum(1 for r in rs if r["pp_days_v"] == "价保天数不足"),
        pp_pen_bad=sum(1 for r in rs if r["pp_pen_v"] == "穿透价保基准"),
        full_bad=sum(1 for r in rs if r["full_v"] == "满减违规叠加"),
        coup_bad=sum(1 for r in rs if r["coup_v"] == "优惠券违规叠加"),
        double_bad=sum(1 for r in rs if r["double_v"] == "违规双重叠加"),
        violating=sum(1 for r in rs if r["record_v"] == "违规"),
    )
    activity_agg[aid]["event_count"] = sum(activity_agg[aid][k] for k in (
        "promo_not_lower", "promo_deep", "pp_days_bad", "pp_pen_bad", "full_bad", "coup_bad", "double_bad"))

# 违规事件：快照级8类 + SKU级跨渠道价差。
RULE_META = {
    "价盘偏离": ("R01", "渠道价盘一致性", "中", "绝对偏离率≤3.000000%，恰压线判一致",
               "回调渠道挂牌价至标准日常价±3%带宽内", "渠道运营经理"),
    "跨渠道价差超宽": ("R02", "跨渠道价盘带宽", "高", "跨渠道最高最低价差率≤4.000000%，恰压线判一致",
                   "统一跨渠道价盘，复核最低与最高渠道报价", "定价经理"),
    "低于毛利红线": ("R03", "最低毛利红线", "严重", "净毛利率≥18.000000%，恰压线判达标",
                   "收紧优惠或上调促销价，未恢复红线前不得发布", "定价经理"),
    "促销价未低于日常价": ("R04", "促销价与日常价关系", "高", "非日常活动促销价必须低于渠道挂牌价",
                       "更正促销价或退出活动资源位", "促销运营专员"),
    "促销折扣过深": ("R05", "促销价与日常价关系", "高", "促销折扣率≥70.000000%，恰压线判合规",
                     "上调促销价或拆分赠品权益，避免价格失真", "促销运营专员"),
    "价保天数不足": ("R06", "价保规则", "中", "价保服务天数不得少于7天",
                     "补足价保服务天数或下架价保承诺", "客户体验专员"),
    "穿透价保基准": ("R07", "价保规则", "高", "无补偿预算时到手价不得穿透价保基准价",
                     "配置价保补偿预算或上调到手价", "客户体验专员"),
    "满减违规叠加": ("R08", "满减叠加", "高", "活动规则禁止时不得叠加满减",
                     "关闭满减叠加或切换允许叠加的活动", "促销运营专员"),
    "优惠券违规叠加": ("R09", "优惠券叠加", "高", "活动规则禁止时不得叠加优惠券",
                      "撤回优惠券或调整活动叠加强管控", "促销运营专员"),
    "违规双重叠加": ("R10", "双重叠加", "严重", "活动禁止双叠时满减与优惠券不得同时生效",
                     "关闭双重叠加链路并回测到手价", "定价经理"),
}
SEV_RANK = {"严重": 0, "高": 1, "中": 2}

viol_events = []


def add_detail_event(r, rule):
    meta = RULE_META[rule]
    if rule == "价盘偏离":
        trigger, impact = r["abs_dev"], q2(abs(r["channel_price"] - r["std_price"]))
        trigger_ref, impact_ref = f"Y{r['detail_row']}", None
    elif rule == "低于毛利红线":
        trigger = r["margin_rate"]
        impact = q2(MARGIN_REDLINE * r["eff_price"] - r["margin_amt"])
        trigger_ref, impact_ref = f"AB{r['detail_row']}", None
    elif rule in ("促销价未低于日常价", "促销折扣过深"):
        trigger = r["promo_ratio"]
        if rule == "促销价未低于日常价":
            impact = q2(r["promo_price"] - r["channel_price"])
        else:
            impact = q2(PROMO_DEEP * r["channel_price"] - r["promo_price"])
        trigger_ref, impact_ref = f"AD{r['detail_row']}", None
    elif rule == "价保天数不足":
        trigger, impact = D(r["pp_days"]), Decimal("0")
        trigger_ref, impact_ref = f"R{r['detail_row']}", None
    elif rule == "穿透价保基准":
        trigger, impact = r["pp_diff"], r["pp_diff"]
        trigger_ref, impact_ref = f"AF{r['detail_row']}", None
    elif rule == "满减违规叠加":
        trigger, impact = r["full_get"], r["full_get"]
        trigger_ref, impact_ref = f"U{r['detail_row']}", None
    elif rule == "优惠券违规叠加":
        trigger, impact = r["coup_get"], r["coup_get"]
        trigger_ref, impact_ref = f"V{r['detail_row']}", None
    else:
        trigger, impact = q2(r["full_get"] + r["coup_get"]), q2(r["full_get"] + r["coup_get"])
        trigger_ref, impact_ref = None, None
    viol_events.append(dict(
        obj_type="快照", snap=r["snap"], channel=r["channel_name"], sku=r["sku"],
        rule=rule, rule_code=meta[0], dimension=meta[1], severity=meta[2],
        trigger=trigger, threshold=meta[3], impact=impact, advice=meta[4], owner=meta[5],
        detail_row=r["detail_row"], trigger_ref=trigger_ref, impact_ref=impact_ref,
        source=f"价格核验明细!A{r['detail_row']}:AM{r['detail_row']}",
    ))


for r in snapshots:
    for rule in r["violations"]:
        add_detail_event(r, rule)

for sku in SKUS:
    a = sku_price_agg[sku[0]]
    if a["spread_v"] == "跨渠道价差超宽":
        meta = RULE_META["跨渠道价差超宽"]
        viol_events.append(dict(
            obj_type="SKU", snap="全渠道", channel="全渠道", sku=sku[0],
            rule="跨渠道价差超宽", rule_code=meta[0], dimension=meta[1], severity=meta[2],
            trigger=a["spread_rate"], threshold=meta[3], impact=a["spread_amt"], advice=meta[4], owner=meta[5],
            detail_row=None, trigger_ref=None, impact_ref=None, cross_row=a["row"],
            source=f"渠道价盘核验!A{a['row']}:J{a['row']}",
        ))

viol_events.sort(key=lambda e: (SEV_RANK[e["severity"]], e["rule_code"], e["sku"], e["snap"]))
for i, e in enumerate(viol_events, 1):
    e["vid"] = f"VIO-{i:03d}"
    e["deadline"] = date(2026, 4, 25) if e["severity"] == "严重" else date(2026, 4, 29)

N_VIOL_EVENTS = len(viol_events)
N_VIOL_ROWS = sum(1 for r in snapshots if r["record_v"] == "违规")
N_CLEAN_ROWS = N_ROWS - N_VIOL_ROWS
N_SPREAD_BAD = sum(1 for s in SKUS if sku_price_agg[s[0]]["spread_v"] == "跨渠道价差超宽")
N_DETAIL_EVENTS = sum(r["violation_count"] for r in snapshots)
assert N_DETAIL_EVENTS + N_SPREAD_BAD == N_VIOL_EVENTS
RULE_COUNTS = Counter(e["rule"] for e in viol_events)
SEV_COUNTS = Counter(e["severity"] for e in viol_events)
ACTIVITY_COUNTS = Counter(r["activity"] for r in snapshots)
RECORD_RULE_DETAIL_COUNTS = Counter(v for r in snapshots for v in r["violations"])

TOTAL_CHANNEL_PRICE = q2(sum(r["channel_price"] for r in snapshots))
TOTAL_PROMO = q2(sum(r["promo_price"] for r in snapshots))
TOTAL_FULL = q2(sum(r["full_get"] for r in snapshots))
TOTAL_COUPON = q2(sum(r["coup_get"] for r in snapshots))
TOTAL_EFF = q2(sum(r["eff_price"] for r in snapshots))
TOTAL_MARGIN_AMT = q2(sum(r["margin_amt"] for r in snapshots))
DISCOUNT_RECON_DIFF = q2(TOTAL_PROMO - TOTAL_EFF - TOTAL_FULL - TOTAL_COUPON)
assert DISCOUNT_RECON_DIFF == Decimal("0.00")
assert sum(v for k, v in RULE_COUNTS.items() if k != "跨渠道价差超宽") == N_DETAIL_EVENTS

# 边界判例断言：恰压线按低档/合规
bd_tm = next(r for r in snapshots if r["sku"] == "BB-BD001" and r["channel"] == "TM")
assert bd_tm["margin_rate"] == Decimal("0.180000") and bd_tm["margin_v"] == "达标"
dp2_jd = next(r for r in snapshots if r["sku"] == "BB-DP002" and r["channel"] == "JD")
assert dp2_jd["dev_rate"] == Decimal("0.030000") and dp2_jd["consistency"] == "一致"
ap3_tm = next(r for r in snapshots if r["sku"] == "BB-AP003" and r["channel"] == "TM")
assert ap3_tm["promo_ratio"] == Decimal("0.700000") and ap3_tm["promo_v"] == "合规"
assert sku_price_agg["BB-WC001"]["spread_rate"] == Decimal("0.040000")
assert sku_price_agg["BB-WC001"]["spread_v"] == "一致"

print("rows", N_ROWS, "viol_rows", N_VIOL_ROWS, "events", N_VIOL_EVENTS, "rule_counts", dict(RULE_COUNTS))

# ============================================================
# 四、附件01 商品价格核验任务总账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "核验任务"
task_rows = [
    ["核验对象", f"{ENTITY}（{LEGAL_ENTITY}）{N_SKUS}个SKU×{N_CHANNELS}个渠道共{N_ROWS}条价格快照", "核验基准日", SNAPSHOT_DATE],
    ["快照期间", f"{PERIOD_START.isoformat()}至{PERIOD_END.isoformat()}，以{SNAPSHOT_DATE.isoformat()}收盘口径为准", "报告日期", REPORT_DATE],
    ["核验范围", "渠道价盘一致性、最低毛利红线、促销价与日常价关系、价保/满减/优惠券叠加规则", "金额精度", "Decimal+ROUND_HALF_UP保留2位"],
    ["价盘口径", "渠道挂牌价相对标准日常价绝对偏离≤3%；SKU跨渠道最高最低价差率≤4%", "比率精度", "比例保留6位小数"],
    ["毛利口径", "净毛利额=单件到手价×(1-渠道扣点率)-单位成本；净毛利率=净毛利额÷单件到手价", "红线", "净毛利率低于18%判违规，恰等于判达标"],
    ["交付要求", "输出公式化Excel核验底稿、违规清单、闭合校验与整改建议", "闭合要求", "计数与优惠金额勾稽差必须为0"],
]
write_table(ws, 1, ["项目", "内容", "项目", "内容"], task_rows,
            fmts={4: DATE_FMT}, widths=[14, 72, 14, 34],
            title=f"{ENTITY} · 附件01 商品价格规则核验任务总账",
            notes=["口径：本附件只提供核验范围、任务口径与渠道基础参数；SKU成本价目见附件02，快照明细见附件03，活动规则见附件04，判定矩阵见附件05。"])
ws2 = wb.create_sheet("渠道参数")
ch_rows = []
for c in CHANNELS:
    ch_rows.append([c[0], c[1], c[3], c[2], PP_MIN_DAYS, "纳入本次核验"])
write_table(ws2, 1, ["渠道编码", "渠道名称", "渠道类型", "渠道扣点率", "价保最低天数", "核验状态"],
            ch_rows, fmts={4: PCT2_FMT, 5: INT_FMT}, widths=[10, 18, 16, 12, 12, 14],
            title=f"{ENTITY} · 附件01 渠道基础参数（{N_CHANNELS}个渠道）",
            notes=["口径：渠道扣点率用于净毛利额计算；价保最低天数为平台服务合规底线，低于该天数判价保天数不足。"])
wb.save(os.path.join(ATT, "附件01_商品价格核验任务总账.xlsx"))
print("att01 done")

# ============================================================
# 五、附件02 SKU成本与日常价目表
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "SKU价目"
sku_rows = []
for s in SKUS:
    gross0 = q6((s[4] - s[3]) / s[4])
    sku_rows.append([s[0], s[1], s[2], s[3], s[4], MARGIN_REDLINE, gross0, "启用价盘核验"])
write_table(ws, 1, ["SKU编码", "SKU名称", "品类", "单位成本元", "标准日常价元", "最低净毛利红线", "标准价毛利率", "核验状态"],
            sku_rows, fmts={4: NUM2_FMT, 5: NUM2_FMT, 6: PCT6_FMT, 7: PCT6_FMT},
            widths=[12, 28, 12, 12, 13, 14, 13, 14],
            title=f"{ENTITY} · 附件02 SKU成本与标准日常价目（{N_SKUS}个SKU）",
            notes=["口径：单位成本为采购与入库成本口径；标准日常价为全渠道价盘锚点；标准价毛利率仅作价目参照，核验以到手价、渠道扣点后的净毛利率为准。"])
ws2 = wb.create_sheet("品类口径")
cat_rows = []
for cat in sorted(set(s[2] for s in SKUS)):
    members = [s for s in SKUS if s[2] == cat]
    cat_rows.append([cat, len(members), "、".join(s[0] for s in members)])
write_table(ws2, 1, ["品类", "SKU数", "SKU编码清单"], cat_rows,
            fmts={2: INT_FMT}, widths=[14, 8, 90],
            title=f"{ENTITY} · 附件02 品类与SKU归属口径",
            notes=["口径：品类只用于归集展示，不改变统一最低净毛利红线；所有SKU均纳入本次价格规则核验。"])
wb.save(os.path.join(ATT, "附件02_SKU成本与日常价目表.xlsx"))
print("att02 done")

# ============================================================
# 六、附件03 渠道价格快照明细（120行输入事实）
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "价格快照明细"
snap_rows = []
for r in snapshots:
    snap_rows.append([
        r["snap"], r["channel"], r["channel_name"], r["sku"], r["sku_name"], r["cat"],
        r["channel_price"], r["activity"], r["activity_type"], r["promo_price"],
        r["full_th"], r["full_amt"], r["coup_th"], r["coup_amt"],
        r["pp_flag"], r["pp_days"], r["pp_bench"], r["snapshot_date"],
    ])
write_table(ws, 1,
            ["快照编号", "渠道编码", "渠道名称", "SKU编码", "SKU名称", "品类", "渠道挂牌价元",
             "活动ID", "活动类型", "促销价元", "满减门槛元", "满减金额元", "优惠券门槛元",
             "优惠券金额元", "价保标识", "价保天数", "价保基准价元", "快照日期"],
            snap_rows,
            fmts={7: NUM2_FMT, 10: NUM2_FMT, 11: NUM2_FMT, 12: NUM2_FMT, 13: NUM2_FMT,
                  14: NUM2_FMT, 16: INT_FMT, 17: NUM2_FMT, 18: DATE_FMT},
            widths=[11, 10, 16, 12, 28, 12, 13, 14, 12, 12, 12, 12, 13, 13, 9, 9, 13, 12],
            title=f"{ENTITY} · 附件03 渠道价格快照明细（{N_ROWS}条）",
            notes=["口径：满减金额与优惠券金额为单件商品口径；是否实际享受取决于促销价是否达到对应门槛。本表不提供到手价、判定结果或违规结论。"])
ws2 = wb.create_sheet("字段口径")
field_rows = [
    ["快照编号", "渠道×SKU价格快照唯一编号，按SKU再渠道排序"],
    ["渠道挂牌价", "快照日渠道页面日常挂牌价，是价盘一致性与促销折扣率的分母"],
    ["促销价", "活动页展示的单件基础价；日常销售时等于渠道挂牌价"],
    ["满减门槛/金额", "单件促销价达到门槛时按金额扣减；为核验用单件折算口径"],
    ["优惠券门槛/金额", "单件促销价达到门槛时按金额扣减；为核验用单件折算口径"],
    ["价保标识", "是=该快照承诺价保服务；否=不适用价保规则"],
    ["价保天数", "消费者可享受价保服务天数；低于7天判不足"],
    ["价保基准价", "价保承诺对应的基准价格；无预算穿透该价格判违规"],
]
write_table(ws2, 1, ["字段", "口径说明"], field_rows, widths=[18, 108],
            title=f"{ENTITY} · 附件03 价格快照字段口径")
wb.save(os.path.join(ATT, "附件03_渠道价格快照明细.xlsx"))
print("att03 done")

# ============================================================
# 七、附件04 促销与优惠规则台账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "活动规则"
act_rows = []
for a in ACTIVITIES:
    act_rows.append(list(a))
write_table(ws, 1, ["活动ID", "活动类型", "允许满减", "允许优惠券", "允许双重叠加", "价保补偿预算", "生效开始", "生效结束", "规则说明"],
            act_rows, fmts={7: DATE_FMT, 8: DATE_FMT}, widths=[14, 12, 10, 11, 13, 13, 12, 12, 70],
            title=f"{ENTITY} · 附件04 促销与优惠叠加规则台账（{N_ACTIVITIES}类活动）",
            notes=["口径：允许满减/优惠券/双重叠加为活动规则开关；价保补偿预算=是时，穿透价保基准只列示补偿影响，不判违规。"])
ws2 = wb.create_sheet("叠加规则说明")
stack_rows = [
    ["满减享受", "单件促销价≥满减门槛且满减金额>0时，满减金额计入单件到手价扣减"],
    ["优惠券享受", "单件促销价≥优惠券门槛且优惠券金额>0时，优惠券金额计入单件到手价扣减"],
    ["单件到手价", "促销价-满减折算金额-优惠券折算金额，按ROUND_HALF_UP保留2位且不为负"],
    ["违规叠加", "实际发生满减或优惠券扣减，但活动规则对应开关为否"],
    ["违规双重叠加", "满减与优惠券同时实际生效，且活动规则不允许双重叠加"],
    ["价保穿透", "价保标识=是且到手价低于价保基准价；活动无价保补偿预算时判违规"],
]
write_table(ws2, 1, ["规则主题", "规则口径"], stack_rows, widths=[18, 108],
            title=f"{ENTITY} · 附件04 优惠叠加计算口径")
wb.save(os.path.join(ATT, "附件04_促销与优惠规则台账.xlsx"))
print("att04 done")

# ============================================================
# 八、附件05 价格规则判定矩阵
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "判定矩阵"
matrix_rows = []
for rule in ["价盘偏离", "跨渠道价差超宽", "低于毛利红线", "促销价未低于日常价", "促销折扣过深",
             "价保天数不足", "穿透价保基准", "满减违规叠加", "优惠券违规叠加", "违规双重叠加"]:
    meta = RULE_META[rule]
    matrix_rows.append([meta[0], rule, meta[1], meta[3], meta[2], meta[4], meta[5]])
write_table(ws, 1, ["规则编码", "违规类型", "核验维度", "阈值与边界口径", "严重度", "默认整改动作", "责任岗位"],
            matrix_rows, widths=[10, 18, 18, 66, 10, 54, 16],
            title=f"{ENTITY} · 附件05 商品价格规则判定矩阵",
            notes=["口径：恰等于价盘、价差、毛利或促销折扣边界时按合规/达标处理；只有严格超过阈值才判违规。"])
ws2 = wb.create_sheet("闭合校验口径")
closure_rows = [
    ["快照计数闭合", "明细层快照数必须等于渠道层、SKU层、活动层快照数"],
    ["违规计数闭合", "快照级违规项数加SKU级跨渠道价差违规数必须等于违规清单事件数"],
    ["规则计数闭合", "促销关系、价保、叠加等分组违规项数必须与明细层同口径计数一致"],
    ["金额勾稽", "促销价合计-单件到手价合计-满减折算合计-优惠券折算合计必须等于0.00元"],
    ["容差", "计数容差为0；金额勾稽差容差为0.00元；比例保留6位小数"],
]
write_table(ws2, 1, ["校验主题", "闭合口径"], closure_rows, widths=[18, 108],
            title=f"{ENTITY} · 附件05 价格核验闭合校验口径")
wb.save(os.path.join(ATT, "附件05_价格规则判定矩阵.xlsx"))
print("att05 done")

# ============================================================
# 九、交付物：价格规则核验底稿（真实公式+OOXML缓存）
# ============================================================
FORMULA_CACHE.clear()
wb = openpyxl.Workbook()
ws_sum = wb.active
ws_sum.title = "核验结论总览"
ws_det = wb.create_sheet("价格核验明细")
ws_price = wb.create_sheet("渠道价盘核验")
ws_margin = wb.create_sheet("毛利红线核验")
ws_promo = wb.create_sheet("促销与叠加核验")
ws_viol = wb.create_sheet("违规清单")
ws_rule = wb.create_sheet("规则参数快照")
ws_close = wb.create_sheet("统计闭合校验")
ws_rep = wb.create_sheet("核验报告与建议")

DET_FIRST, DET_LAST = 4, 4 + N_ROWS - 1              # 4..123
SKU_FIRST, SKU_LAST = 4, 4 + N_SKUS - 1              # 4..23
CH_FIRST, CH_LAST = 29, 29 + N_CHANNELS - 1          # 29..34
ACT_FIRST, ACT_LAST = 4, 4 + N_ACTIVITIES - 1        # 4..9
VIO_FIRST, VIO_LAST = 4, 4 + N_VIOL_EVENTS - 1       # 4..68 when 65 events
CLOSE_FIRST = 4
DET = "'价格核验明细'"
PRC = "'渠道价盘核验'"
MGN = "'毛利红线核验'"
PRM = "'促销与叠加核验'"
VIO = "'违规清单'"
RUL = "'规则参数快照'"
CLS = "'统计闭合校验'"
DR = lambda col: f"{DET}!${col}${DET_FIRST}:${col}${DET_LAST}"

# ---- Sheet7 规则参数快照 ----
ws_rule.cell(row=1, column=1, value=f"{ENTITY} · 促销与优惠规则参数快照").font = TITLE_FONT
ws_rule.merge_cells(start_row=1, start_column=1, end_row=1, end_column=9)
rule_headers = ["活动ID", "活动类型", "允许满减", "允许优惠券", "允许双重叠加", "价保补偿预算", "生效开始", "生效结束", "规则说明"]
for c, h in enumerate(rule_headers, 1):
    put(ws_rule, 3, c, h, bold=True, fill=HDR_FILL)
for ri, a in enumerate(ACTIVITIES, ACT_FIRST):
    vals = list(a)
    for col, val in enumerate(vals, 1):
        fmt = DATE_FMT if col in (7, 8) else None
        put(ws_rule, ri, col, val, fmt=fmt)
autowidth(ws_rule, [14, 12, 10, 11, 13, 13, 12, 12, 72])
wrap_all(ws_rule)
print("rule snapshot sheet done")

# ---- Sheet2 价格核验明细 ----
det_headers = [
    "快照编号", "渠道编码", "渠道名称", "SKU编码", "SKU名称", "品类", "单位成本元", "标准日常价元",
    "渠道挂牌价元", "活动ID", "活动类型", "促销价元", "满减门槛元", "满减金额元", "优惠券门槛元",
    "优惠券金额元", "价保标识", "价保天数", "价保基准价元", "渠道扣点率", "满减折算元", "优惠券折算元",
    "单件到手价元", "价盘偏离率", "绝对偏离率", "价盘一致性判定", "净毛利额元", "净毛利率",
    "毛利红线判定", "促销折扣率", "促销关系判定", "价保差额元", "价保天数判定", "价保穿透判定",
    "满减叠加判定", "优惠券叠加判定", "双重叠加判定", "违规项数", "记录判定",
]
ws_det.cell(row=1, column=1,
            value=f"{ENTITY} · 商品价格核验明细（{N_ROWS}条快照，{SNAPSHOT_DATE.isoformat()}）").font = TITLE_FONT
ws_det.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(det_headers))
for c, h in enumerate(det_headers, 1):
    put(ws_det, 3, c, h, bold=True, fill=HDR_FILL)

det_fmts = {7: NUM2_FMT, 8: NUM2_FMT, 9: NUM2_FMT, 12: NUM2_FMT, 13: NUM2_FMT, 14: NUM2_FMT,
            15: NUM2_FMT, 16: NUM2_FMT, 18: INT_FMT, 19: NUM2_FMT, 20: PCT2_FMT,
            21: NUM2_FMT, 22: NUM2_FMT, 23: NUM2_FMT, 24: PCT6_FMT, 25: PCT6_FMT,
            27: NUM2_FMT, 28: PCT6_FMT, 30: PCT6_FMT, 32: NUM2_FMT, 38: INT_FMT}
for i, r in enumerate(snapshots, DET_FIRST):
    viol_count_formula = (
        f'=IF(Z{i}="价盘偏离",1,0)+IF(AC{i}="低于毛利红线",1,0)'
        f'+IF(OR(AE{i}="促销价未低于日常价",AE{i}="促销折扣过深"),1,0)'
        f'+IF(AG{i}="价保天数不足",1,0)+IF(AH{i}="穿透价保基准",1,0)'
        f'+IF(AI{i}="满减违规叠加",1,0)+IF(AJ{i}="优惠券违规叠加",1,0)'
        f'+IF(AK{i}="违规双重叠加",1,0)'
    )
    vals = [
        r["snap"], r["channel"], r["channel_name"], r["sku"], r["sku_name"], r["cat"],
        r["cost"], r["std_price"], r["channel_price"], r["activity"], r["activity_type"],
        r["promo_price"], r["full_th"], r["full_amt"], r["coup_th"], r["coup_amt"],
        r["pp_flag"], r["pp_days"], r["pp_bench"], r["commission"],
        (f"=IF(AND(N{i}>0,L{i}>=M{i}),N{i},0)", r["full_get"]),
        (f"=IF(AND(P{i}>0,L{i}>=O{i}),P{i},0)", r["coup_get"]),
        (f"=ROUND(MAX(L{i}-U{i}-V{i},0),2)", r["eff_price"]),
        (f"=ROUND((I{i}-H{i})/MAX(H{i},1),6)", r["dev_rate"]),
        (f"=ABS(X{i})", r["abs_dev"]),
        (f'=IF(Y{i}<={PRICE_TOL},"一致","价盘偏离")', r["consistency"]),
        (f"=ROUND(W{i}*(1-T{i})-G{i},2)", r["margin_amt"]),
        (f"=ROUND(AA{i}/MAX(W{i},1),6)", r["margin_rate"]),
        (f'=IF(AB{i}<{MARGIN_REDLINE},"低于毛利红线","达标")', r["margin_v"]),
        (f"=ROUND(L{i}/MAX(I{i},1),6)", r["promo_ratio"]),
        (f'=IF(K{i}="日常销售","不适用",IF(L{i}>=I{i},"促销价未低于日常价",IF(AD{i}<{PROMO_DEEP},"促销折扣过深","合规")))', r["promo_v"]),
        (f'=IF(Q{i}="是",ROUND(S{i}-W{i},2),0)', r["pp_diff"]),
        (f'=IF(Q{i}<>"是","不适用",IF(R{i}<{PP_MIN_DAYS},"价保天数不足","合规"))', r["pp_days_v"]),
        (f'=IF(Q{i}<>"是","不适用",IF(AF{i}<=0,"合规",IF(INDEX({RUL}!$F${ACT_FIRST}:$F${ACT_LAST},MATCH(J{i},{RUL}!$A${ACT_FIRST}:$A${ACT_LAST},0))="是","有价保预算","穿透价保基准")))', r["pp_pen_v"]),
        (f'=IF(U{i}=0,"未发生",IF(INDEX({RUL}!$C${ACT_FIRST}:$C${ACT_LAST},MATCH(J{i},{RUL}!$A${ACT_FIRST}:$A${ACT_LAST},0))="否","满减违规叠加","合规"))', r["full_v"]),
        (f'=IF(V{i}=0,"未发生",IF(INDEX({RUL}!$D${ACT_FIRST}:$D${ACT_LAST},MATCH(J{i},{RUL}!$A${ACT_FIRST}:$A${ACT_LAST},0))="否","优惠券违规叠加","合规"))', r["coup_v"]),
        (f'=IF(AND(U{i}>0,V{i}>0),IF(INDEX({RUL}!$E${ACT_FIRST}:$E${ACT_LAST},MATCH(J{i},{RUL}!$A${ACT_FIRST}:$A${ACT_LAST},0))="否","违规双重叠加","合规"),"未双重叠加")', r["double_v"]),
        (viol_count_formula, r["violation_count"]),
        (f'=IF(AL{i}>0,"违规","合规")', r["record_v"]),
    ]
    for col, val in enumerate(vals, 1):
        put(ws_det, i, col, val, fmt=det_fmts.get(col))
autowidth(ws_det, [11, 10, 16, 12, 28, 12, 11, 12, 13, 14, 12, 12, 12, 12, 13, 13,
                   9, 9, 13, 11, 11, 12, 13, 11, 11, 13, 12, 11, 13, 11, 16, 11, 13,
                   13, 14, 15, 14, 9, 9])
wrap_all(ws_det)
print("detail sheet done")

# ---- Sheet3 渠道价盘核验：SKU跨渠道带宽 + 渠道层汇总 ----
ws_price.cell(row=1, column=1, value=f"{ENTITY} · 渠道价盘一致性核验").font = TITLE_FONT
ws_price.merge_cells(start_row=1, start_column=1, end_row=1, end_column=10)
sku_price_headers = ["SKU编码", "SKU名称", "标准日常价元", "最低挂牌价元", "最高挂牌价元",
                     "跨渠道价差元", "价差率", "价差带宽判定", "价盘偏离记录数", "核验记录数"]
for c, h in enumerate(sku_price_headers, 1):
    put(ws_price, 3, c, h, bold=True, fill=HDR_FILL)
for si, sku in enumerate(SKUS):
    ri = SKU_FIRST + si
    a = sku_price_agg[sku[0]]
    ds = DET_FIRST + si * N_CHANNELS
    de = ds + N_CHANNELS - 1
    vals = [
        sku[0], sku[1], sku[4],
        (f"=MIN({DET}!$I${ds}:$I${de})", a["min_price"]),
        (f"=MAX({DET}!$I${ds}:$I${de})", a["max_price"]),
        (f"=ROUND(E{ri}-D{ri},2)", a["spread_amt"]),
        (f"=ROUND(F{ri}/MAX(C{ri},1),6)", a["spread_rate"]),
        (f'=IF(G{ri}<={SPREAD_TOL},"一致","跨渠道价差超宽")', a["spread_v"]),
        (f'=COUNTIFS({DR("D")},A{ri},{DR("Z")},"价盘偏离")', a["dev_cnt"]),
        (f"=COUNTIF({DR('D')},A{ri})", a["record_cnt"]),
    ]
    fmts = {3: NUM2_FMT, 4: NUM2_FMT, 5: NUM2_FMT, 6: NUM2_FMT, 7: PCT6_FMT, 9: INT_FMT, 10: INT_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_price, ri, col, val, fmt=fmts.get(col))
sptr = SKU_LAST + 1
put(ws_price, sptr, 1, "合计/均值", bold=True)
put(ws_price, sptr, 3, (f"=SUM(C{SKU_FIRST}:C{SKU_LAST})", q2(sum(s[4] for s in SKUS))), fmt=NUM2_FMT, bold=True)
put(ws_price, sptr, 6, (f"=SUM(F{SKU_FIRST}:F{SKU_LAST})", q2(sum(sku_price_agg[s[0]]["spread_amt"] for s in SKUS))), fmt=NUM2_FMT, bold=True)
put(ws_price, sptr, 7, (f"=ROUND(AVERAGE(G{SKU_FIRST}:G{SKU_LAST}),6)",
                        q6(sum(sku_price_agg[s[0]]["spread_rate"] for s in SKUS) / D(N_SKUS))), fmt=PCT6_FMT, bold=True)
put(ws_price, sptr, 8, (f'=COUNTIF(H{SKU_FIRST}:H{SKU_LAST},"跨渠道价差超宽")', N_SPREAD_BAD), fmt=INT_FMT, bold=True)
put(ws_price, sptr, 9, (f"=SUM(I{SKU_FIRST}:I{SKU_LAST})", RULE_COUNTS.get("价盘偏离", 0)), fmt=INT_FMT, bold=True)
put(ws_price, sptr, 10, (f"=SUM(J{SKU_FIRST}:J{SKU_LAST})", N_ROWS), fmt=INT_FMT, bold=True)

ws_price.cell(row=27, column=1, value="渠道层价盘与违规汇总").font = TITLE_FONT
ws_price.merge_cells(start_row=27, start_column=1, end_row=27, end_column=9)
ch_headers = ["渠道编码", "渠道名称", "快照数", "价盘一致数", "价盘偏离数", "偏离率", "平均绝对偏离率", "违规快照数", "违规快照占比"]
for c, h in enumerate(ch_headers, 1):
    put(ws_price, 28, c, h, bold=True, fill=HDR_FILL)
for ci, ch in enumerate(CHANNELS):
    ri = CH_FIRST + ci
    a = channel_agg[ch[0]]
    vals = [
        ch[0], ch[1],
        (f"=COUNTIF({DR('B')},A{ri})", a["count"]),
        (f'=COUNTIFS({DR("B")},A{ri},{DR("Z")},"一致")', a["consistent"]),
        (f'=COUNTIFS({DR("B")},A{ri},{DR("Z")},"价盘偏离")', a["deviation"]),
        (f"=ROUND(E{ri}/MAX(C{ri},1),6)", a["deviation_rate"]),
        (f"=ROUND(SUMIFS({DR('Y')},{DR('B')},A{ri})/MAX(C{ri},1),6)", a["avg_abs_dev"]),
        (f'=COUNTIFS({DR("B")},A{ri},{DR("AM")},"违规")', a["violating"]),
        (f"=ROUND(H{ri}/MAX(C{ri},1),6)", a["violating_rate"]),
    ]
    fmts = {3: INT_FMT, 4: INT_FMT, 5: INT_FMT, 6: PCT6_FMT, 7: PCT6_FMT, 8: INT_FMT, 9: PCT6_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_price, ri, col, val, fmt=fmts.get(col))
chr_ = CH_LAST + 1
put(ws_price, chr_, 1, "合计", bold=True)
for col, formula, cache, fmt in [
    (3, f"=SUM(C{CH_FIRST}:C{CH_LAST})", N_ROWS, INT_FMT),
    (4, f"=SUM(D{CH_FIRST}:D{CH_LAST})", N_ROWS - RULE_COUNTS.get("价盘偏离", 0), INT_FMT),
    (5, f"=SUM(E{CH_FIRST}:E{CH_LAST})", RULE_COUNTS.get("价盘偏离", 0), INT_FMT),
    (6, f"=ROUND(E{chr_}/MAX(C{chr_},1),6)", q6(D(RULE_COUNTS.get("价盘偏离", 0)) / D(N_ROWS)), PCT6_FMT),
    (7, f"=ROUND(SUM(G{CH_FIRST}:G{CH_LAST})/{N_CHANNELS},6)",
     q6(sum(channel_agg[c[0]]["avg_abs_dev"] for c in CHANNELS) / D(N_CHANNELS)), PCT6_FMT),
    (8, f"=SUM(H{CH_FIRST}:H{CH_LAST})", N_VIOL_ROWS, INT_FMT),
    (9, f"=ROUND(H{chr_}/MAX(C{chr_},1),6)", q6(D(N_VIOL_ROWS) / D(N_ROWS)), PCT6_FMT),
]:
    put(ws_price, chr_, col, (formula, cache), fmt=fmt, bold=True)
autowidth(ws_price, [12, 28, 13, 13, 13, 13, 11, 15, 14, 12])
wrap_all(ws_price)
print("channel price sheet done")

# ---- Sheet4 毛利红线核验 ----
ws_margin.cell(row=1, column=1, value=f"{ENTITY} · 最低毛利红线核验（红线{pct_text(MARGIN_REDLINE)}）").font = TITLE_FONT
ws_margin.merge_cells(start_row=1, start_column=1, end_row=1, end_column=12)
margin_headers = ["SKU编码", "SKU名称", "品类", "单位成本元", "最低到手价元", "最高到手价元",
                  "最低净毛利率", "低于红线渠道数", "核验渠道数", "红线违规率", "判定", "最低毛利率渠道"]
for c, h in enumerate(margin_headers, 1):
    put(ws_margin, 3, c, h, bold=True, fill=HDR_FILL)
for si, sku in enumerate(SKUS):
    ri = SKU_FIRST + si
    a = sku_margin_agg[sku[0]]
    ds = DET_FIRST + si * N_CHANNELS
    de = ds + N_CHANNELS - 1
    vals = [
        sku[0], sku[1], sku[2], sku[3],
        (f"=MIN({DET}!$W${ds}:$W${de})", a["min_eff"]),
        (f"=MAX({DET}!$W${ds}:$W${de})", a["max_eff"]),
        (f"=MIN({DET}!$AB${ds}:$AB${de})", a["min_rate"]),
        (f'=COUNTIFS({DR("D")},A{ri},{DR("AC")},"低于毛利红线")', a["bad_cnt"]),
        (f"=COUNTIF({DR('D')},A{ri})", a["record_cnt"]),
        (f"=ROUND(H{ri}/MAX(I{ri},1),6)", q6(D(a["bad_cnt"]) / D(a["record_cnt"]))),
        (f'=IF(H{ri}>0,"存在红线违规","达标")', a["verdict"]),
        (f"=INDEX({DET}!$C${ds}:$C${de},MATCH(MIN({DET}!$AB${ds}:$AB${de}),{DET}!$AB${ds}:$AB${de},0))", a["min_channel"]),
    ]
    fmts = {4: NUM2_FMT, 5: NUM2_FMT, 6: NUM2_FMT, 7: PCT6_FMT, 8: INT_FMT, 9: INT_FMT, 10: PCT6_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_margin, ri, col, val, fmt=fmts.get(col))
mtr = SKU_LAST + 1
put(ws_margin, mtr, 1, "合计/最低", bold=True)
put(ws_margin, mtr, 5, (f"=MIN(E{SKU_FIRST}:E{SKU_LAST})", min(r["eff_price"] for r in snapshots)), fmt=NUM2_FMT, bold=True)
put(ws_margin, mtr, 6, (f"=MAX(F{SKU_FIRST}:F{SKU_LAST})", max(r["eff_price"] for r in snapshots)), fmt=NUM2_FMT, bold=True)
put(ws_margin, mtr, 7, (f"=MIN(G{SKU_FIRST}:G{SKU_LAST})", min(r["margin_rate"] for r in snapshots)), fmt=PCT6_FMT, bold=True)
put(ws_margin, mtr, 8, (f"=SUM(H{SKU_FIRST}:H{SKU_LAST})", RULE_COUNTS.get("低于毛利红线", 0)), fmt=INT_FMT, bold=True)
put(ws_margin, mtr, 9, (f"=SUM(I{SKU_FIRST}:I{SKU_LAST})", N_ROWS), fmt=INT_FMT, bold=True)
put(ws_margin, mtr, 10, (f"=ROUND(H{mtr}/MAX(I{mtr},1),6)", q6(D(RULE_COUNTS.get("低于毛利红线", 0)) / D(N_ROWS))), fmt=PCT6_FMT, bold=True)
put(ws_margin, mtr, 11, (f'=COUNTIF(K{SKU_FIRST}:K{SKU_LAST},"存在红线违规")',
                         sum(1 for s in SKUS if sku_margin_agg[s[0]]["bad_cnt"] > 0)), fmt=INT_FMT, bold=True)
autowidth(ws_margin, [12, 28, 12, 12, 13, 13, 13, 14, 12, 12, 14, 16])
wrap_all(ws_margin)
print("margin sheet done")

# ---- Sheet5 促销与叠加核验 ----
ws_promo.cell(row=1, column=1, value=f"{ENTITY} · 促销关系与优惠叠加规则核验").font = TITLE_FONT
ws_promo.merge_cells(start_row=1, start_column=1, end_row=1, end_column=13)
promo_headers = ["活动ID", "活动类型", "快照数", "促销价未低于日常价", "促销折扣过深", "价保天数不足",
                 "穿透价保基准", "满减违规叠加", "优惠券违规叠加", "违规双重叠加", "违规项合计", "违规快照数", "规则结论"]
for c, h in enumerate(promo_headers, 1):
    put(ws_promo, 3, c, h, bold=True, fill=HDR_FILL)
for ai, act in enumerate(ACTIVITIES):
    ri = ACT_FIRST + ai
    aid = act[0]
    a = activity_agg[aid]
    vals = [
        aid, act[1],
        (f"=COUNTIF({DR('J')},A{ri})", a["count"]),
        (f'=COUNTIFS({DR("J")},A{ri},{DR("AE")},"促销价未低于日常价")', a["promo_not_lower"]),
        (f'=COUNTIFS({DR("J")},A{ri},{DR("AE")},"促销折扣过深")', a["promo_deep"]),
        (f'=COUNTIFS({DR("J")},A{ri},{DR("AG")},"价保天数不足")', a["pp_days_bad"]),
        (f'=COUNTIFS({DR("J")},A{ri},{DR("AH")},"穿透价保基准")', a["pp_pen_bad"]),
        (f'=COUNTIFS({DR("J")},A{ri},{DR("AI")},"满减违规叠加")', a["full_bad"]),
        (f'=COUNTIFS({DR("J")},A{ri},{DR("AJ")},"优惠券违规叠加")', a["coup_bad"]),
        (f'=COUNTIFS({DR("J")},A{ri},{DR("AK")},"违规双重叠加")', a["double_bad"]),
        (f"=SUM(D{ri}:J{ri})", a["event_count"]),
        (f'=COUNTIFS({DR("J")},A{ri},{DR("AM")},"违规")', a["violating"]),
        (f'=IF(K{ri}>0,"存在违规","合规")', "存在违规" if a["event_count"] else "合规"),
    ]
    for col, val in enumerate(vals, 1):
        fmt = INT_FMT if col in (3, 4, 5, 6, 7, 8, 9, 10, 11, 12) else None
        put(ws_promo, ri, col, val, fmt=fmt)
pttr = ACT_LAST + 1
put(ws_promo, pttr, 1, "合计", bold=True)
promo_totals = [
    (3, N_ROWS), (4, RULE_COUNTS.get("促销价未低于日常价", 0)), (5, RULE_COUNTS.get("促销折扣过深", 0)),
    (6, RULE_COUNTS.get("价保天数不足", 0)), (7, RULE_COUNTS.get("穿透价保基准", 0)),
    (8, RULE_COUNTS.get("满减违规叠加", 0)), (9, RULE_COUNTS.get("优惠券违规叠加", 0)),
    (10, RULE_COUNTS.get("违规双重叠加", 0)), (11, N_DETAIL_EVENTS - RULE_COUNTS.get("价盘偏离", 0) - RULE_COUNTS.get("低于毛利红线", 0)),
    (12, N_VIOL_ROWS),
]
for col, cache in promo_totals:
    put(ws_promo, pttr, col, (f"=SUM({get_column_letter(col)}{ACT_FIRST}:{get_column_letter(col)}{ACT_LAST})", cache), fmt=INT_FMT, bold=True)
put(ws_promo, pttr, 13, (f'=IF(K{pttr}>0,"存在违规","合规")', "存在违规" if N_DETAIL_EVENTS else "合规"), bold=True)
autowidth(ws_promo, [14, 12, 9, 18, 14, 13, 14, 14, 15, 14, 11, 11, 12])
wrap_all(ws_promo)
print("promo sheet done")

# ---- Sheet6 违规清单 ----
ws_viol.cell(row=1, column=1, value=f"{ENTITY} · 商品价格规则违规清单（{N_VIOL_EVENTS}项）").font = TITLE_FONT
ws_viol.merge_cells(start_row=1, start_column=1, end_row=1, end_column=15)
viol_headers = ["违规编号", "对象类型", "快照/范围", "渠道", "SKU编码", "规则编码", "违规类型", "严重度",
                "触发值", "阈值与边界口径", "单件影响金额元", "整改建议", "责任岗位", "整改期限", "来源位置"]
for c, h in enumerate(viol_headers, 1):
    put(ws_viol, 3, c, h, bold=True, fill=HDR_FILL)
ratio_trigger_rules = {"价盘偏离", "跨渠道价差超宽", "低于毛利红线", "促销价未低于日常价", "促销折扣过深"}
for ri, e in enumerate(viol_events, VIO_FIRST):
    if e["obj_type"] == "快照":
        dr = e["detail_row"]
        c_val = (f"={DET}!A{dr}", e["snap"])
        d_val = (f"={DET}!C{dr}", e["channel"])
        e_val = (f"={DET}!D{dr}", e["sku"])
        if e["rule"] == "违规双重叠加":
            trig_val = (f"=ROUND({DET}!U{dr}+{DET}!V{dr},2)", e["trigger"])
            imp_val = (f"=ROUND({DET}!U{dr}+{DET}!V{dr},2)", e["impact"])
        elif e["rule"] == "价盘偏离":
            trig_val = (f"={DET}!Y{dr}", e["trigger"])
            imp_val = (f"=ROUND(ABS({DET}!I{dr}-{DET}!H{dr}),2)", e["impact"])
        elif e["rule"] == "低于毛利红线":
            trig_val = (f"={DET}!AB{dr}", e["trigger"])
            imp_val = (f"=ROUND({MARGIN_REDLINE}*{DET}!W{dr}-{DET}!AA{dr},2)", e["impact"])
        elif e["rule"] == "促销价未低于日常价":
            trig_val = (f"={DET}!AD{dr}", e["trigger"])
            imp_val = (f"=ROUND({DET}!L{dr}-{DET}!I{dr},2)", e["impact"])
        elif e["rule"] == "促销折扣过深":
            trig_val = (f"={DET}!AD{dr}", e["trigger"])
            imp_val = (f"=ROUND({PROMO_DEEP}*{DET}!I{dr}-{DET}!L{dr},2)", e["impact"])
        elif e["rule"] == "价保天数不足":
            trig_val = (f"={DET}!R{dr}", e["trigger"])
            imp_val = (f"={DET}!AF{dr}*0", e["impact"])
        elif e["rule"] == "穿透价保基准":
            trig_val = (f"={DET}!AF{dr}", e["trigger"])
            imp_val = (f"={DET}!AF{dr}", e["impact"])
        elif e["rule"] == "满减违规叠加":
            trig_val = (f"={DET}!U{dr}", e["trigger"])
            imp_val = (f"={DET}!U{dr}", e["impact"])
        else:
            trig_val = (f"={DET}!V{dr}", e["trigger"])
            imp_val = (f"={DET}!V{dr}", e["impact"])
    else:
        cr = e["cross_row"]
        c_val = "全渠道"
        d_val = "全渠道"
        e_val = (f"={PRC}!A{cr}", e["sku"])
        trig_val = (f"={PRC}!G{cr}", e["trigger"])
        imp_val = (f"={PRC}!F{cr}", e["impact"])
    vals = [
        e["vid"], e["obj_type"], c_val, d_val, e_val, e["rule_code"], e["rule"], e["severity"],
        trig_val, e["threshold"], imp_val, e["advice"], e["owner"], e["deadline"], e["source"],
    ]
    for col, val in enumerate(vals, 1):
        fmt = None
        if col == 9:
            if e["rule"] in ratio_trigger_rules:
                fmt = PCT6_FMT
            elif e["rule"] == "价保天数不足":
                fmt = INT_FMT
            else:
                fmt = NUM2_FMT
        elif col == 11:
            fmt = NUM2_FMT
        elif col == 14:
            fmt = DATE_FMT
        put(ws_viol, ri, col, val, fmt=fmt)
vtr = VIO_LAST + 1
put(ws_viol, vtr, 1, "合计", bold=True)
put(ws_viol, vtr, 2, (f"=COUNTA(A{VIO_FIRST}:A{VIO_LAST})", N_VIOL_EVENTS), fmt=INT_FMT, bold=True)
put(ws_viol, vtr, 8, (f'=COUNTIF(H{VIO_FIRST}:H{VIO_LAST},"严重")', SEV_COUNTS.get("严重", 0)), fmt=INT_FMT, bold=True)
put(ws_viol, vtr, 11, (f"=SUM(K{VIO_FIRST}:K{VIO_LAST})", q2(sum(e["impact"] for e in viol_events))), fmt=NUM2_FMT, bold=True)
autowidth(ws_viol, [11, 9, 13, 14, 12, 10, 18, 9, 12, 56, 14, 54, 14, 12, 28])
wrap_all(ws_viol)
print("violation sheet done")

# ---- Sheet8 统计闭合校验 ----
ws_close.cell(row=1, column=1, value=f"{ENTITY} · 价格规则核验统计闭合校验").font = TITLE_FONT
ws_close.merge_cells(start_row=1, start_column=1, end_row=1, end_column=6)
close_headers = ["校验项目", "左口径值", "右口径值", "绝对差", "判定", "口径说明"]
for c, h in enumerate(close_headers, 1):
    put(ws_close, 3, c, h, bold=True, fill=HDR_FILL)

PROMO_BAD_TOTAL = RULE_COUNTS.get("促销价未低于日常价", 0) + RULE_COUNTS.get("促销折扣过深", 0)
PP_BAD_TOTAL = RULE_COUNTS.get("价保天数不足", 0) + RULE_COUNTS.get("穿透价保基准", 0)
STACK_BAD_TOTAL = (RULE_COUNTS.get("满减违规叠加", 0) + RULE_COUNTS.get("优惠券违规叠加", 0)
                   + RULE_COUNTS.get("违规双重叠加", 0))
CHANNEL_DEV_COUNT = RULE_COUNTS.get("价盘偏离", 0)
MARGIN_BAD_COUNT = RULE_COUNTS.get("低于毛利红线", 0)
TOTAL_DISCOUNT = q2(TOTAL_FULL + TOTAL_COUPON)
SKU_TOTAL_ROW = SKU_LAST + 1
CH_TOTAL_ROW = CH_LAST + 1
ACT_TOTAL_ROW = ACT_LAST + 1

closure_defs = [
    ("快照记录数：明细层=渠道层",
     f"=COUNTA({DR('A')})", f"={PRC}!C{CH_TOTAL_ROW}", N_ROWS, N_ROWS,
     "120条快照在明细层与渠道汇总层必须一致"),
    ("快照记录数：明细层=SKU层",
     f"=COUNTA({DR('A')})", f"={PRC}!J{SKU_TOTAL_ROW}", N_ROWS, N_ROWS,
     "120条快照在明细层与SKU价盘层必须一致"),
    ("快照记录数：明细层=活动层",
     f"=COUNTA({DR('A')})", f"={PRM}!C{ACT_TOTAL_ROW}", N_ROWS, N_ROWS,
     "120条快照在明细层与活动规则层必须一致"),
    ("价盘偏离项数",
     f'=COUNTIF({DR("Z")},"价盘偏离")', f"={PRC}!E{CH_TOTAL_ROW}", CHANNEL_DEV_COUNT, CHANNEL_DEV_COUNT,
     "明细层价盘偏离计数=渠道层偏离合计"),
    ("毛利红线违规项数",
     f'=COUNTIF({DR("AC")},"低于毛利红线")', f"={MGN}!H{SKU_TOTAL_ROW}", MARGIN_BAD_COUNT, MARGIN_BAD_COUNT,
     "明细层毛利红线违规计数=SKU层低于红线渠道数合计"),
    ("促销关系违规项数",
     f'=COUNTIF({DR("AE")},"促销价未低于日常价")+COUNTIF({DR("AE")},"促销折扣过深")',
     f"={PRM}!D{ACT_TOTAL_ROW}+{PRM}!E{ACT_TOTAL_ROW}", PROMO_BAD_TOTAL, PROMO_BAD_TOTAL,
     "促销价未低于日常价与促销折扣过深两类合并核对"),
    ("价保违规项数",
     f'=COUNTIF({DR("AG")},"价保天数不足")+COUNTIF({DR("AH")},"穿透价保基准")',
     f"={PRM}!F{ACT_TOTAL_ROW}+{PRM}!G{ACT_TOTAL_ROW}", PP_BAD_TOTAL, PP_BAD_TOTAL,
     "价保天数不足与无预算穿透两类合并核对"),
    ("优惠叠加违规项数",
     f'=COUNTIF({DR("AI")},"满减违规叠加")+COUNTIF({DR("AJ")},"优惠券违规叠加")+COUNTIF({DR("AK")},"违规双重叠加")',
     f"={PRM}!H{ACT_TOTAL_ROW}+{PRM}!I{ACT_TOTAL_ROW}+{PRM}!J{ACT_TOTAL_ROW}", STACK_BAD_TOTAL, STACK_BAD_TOTAL,
     "满减、优惠券、双重叠加三类合并核对"),
    ("违规事件总数",
     f'=SUM({DR("AL")})+COUNTIF({PRC}!H{SKU_FIRST}:H{SKU_LAST},"跨渠道价差超宽")',
     f"=COUNTA({VIO}!A{VIO_FIRST}:A{VIO_LAST})", N_VIOL_EVENTS, N_VIOL_EVENTS,
     "快照级违规项数+SKU级跨渠道价差违规数=违规清单事件数"),
    ("优惠金额勾稽",
     f"=ROUND(SUM({DR('L')})-SUM({DR('W')}),2)", f"=ROUND(SUM({DR('U')})+SUM({DR('V')}),2)",
     TOTAL_DISCOUNT, TOTAL_DISCOUNT,
     "促销价合计减到手价合计，必须等于满减折算加优惠券折算合计"),
]
CLOSE_LAST = CLOSE_FIRST + len(closure_defs) - 1
for idx, (name, lf, rf, lc, rc, note) in enumerate(closure_defs):
    ri = CLOSE_FIRST + idx
    is_money = name == "优惠金额勾稽"
    put(ws_close, ri, 1, name)
    put(ws_close, ri, 2, (lf, lc), fmt=NUM2_FMT if is_money else INT_FMT)
    put(ws_close, ri, 3, (rf, rc), fmt=NUM2_FMT if is_money else INT_FMT)
    diff_formula = f"=ROUND(ABS(B{ri}-C{ri}),2)" if is_money else f"=ABS(B{ri}-C{ri})"
    put(ws_close, ri, 4, (diff_formula, Decimal("0")), fmt=NUM2_FMT if is_money else INT_FMT)
    put(ws_close, ri, 5, (f'=IF(D{ri}=0,"闭合","不闭合")', "闭合"))
    put(ws_close, ri, 6, note)
autowidth(ws_close, [30, 20, 20, 12, 10, 86])
wrap_all(ws_close)
print("closure sheet done")

# ---- Sheet1 核验结论总览 ----
ws = ws_sum
ws.cell(row=1, column=1, value=f"{ENTITY} · 商品价格规则核验结论总览（{SNAPSHOT_DATE.isoformat()}）").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=4)
for c, h in enumerate(["指标", "数值", "单位", "口径"], 1):
    put(ws, 3, c, h, bold=True, fill=HDR_FILL)
summary_rows = [
    ("核验渠道数", (f"=COUNTA({PRC}!$A${CH_FIRST}:$A${CH_LAST})", N_CHANNELS), "个", "天猫/京东/抖音/拼多多/微信/O2O"),
    ("核验SKU数", (f"=COUNTA({PRC}!$A${SKU_FIRST}:$A${SKU_LAST})", N_SKUS), "个", "附件02 SKU价目"),
    ("价格快照记录数", (f"=COUNTA({DR('A')})", N_ROWS), "条", "SKU×渠道价格快照"),
    ("活动规则数", (f"=COUNTA({RUL}!$A${ACT_FIRST}:$A${ACT_LAST})", N_ACTIVITIES), "类", "附件04活动规则台账"),
    ("促销价合计", (f"=SUM({DR('L')})", TOTAL_PROMO), "元", "单件样本口径合计"),
    ("满减折算合计", (f"=SUM({DR('U')})", TOTAL_FULL), "元", "达到门槛后实际计入"),
    ("优惠券折算合计", (f"=SUM({DR('V')})", TOTAL_COUPON), "元", "达到门槛后实际计入"),
    ("单件到手价合计", (f"=SUM({DR('W')})", TOTAL_EFF), "元", "促销价-满减-优惠券"),
    ("价盘一致记录数", (f'=COUNTIF({DR("Z")},"一致")', N_ROWS - CHANNEL_DEV_COUNT), "条", "绝对偏离率≤3%"),
    ("价盘偏离记录数", (f'=COUNTIF({DR("Z")},"价盘偏离")', CHANNEL_DEV_COUNT), "条", "绝对偏离率>3%"),
    ("跨渠道价差超宽SKU数", (f'=COUNTIF({PRC}!H{SKU_FIRST}:H{SKU_LAST},"跨渠道价差超宽")', N_SPREAD_BAD), "个", "价差率>4%"),
    ("毛利达标记录数", (f'=COUNTIF({DR("AC")},"达标")', N_ROWS - MARGIN_BAD_COUNT), "条", "净毛利率≥18%"),
    ("低于毛利红线记录数", (f'=COUNTIF({DR("AC")},"低于毛利红线")', MARGIN_BAD_COUNT), "条", "净毛利率<18%"),
    ("促销关系违规项数", (f'=COUNTIF({DR("AE")},"促销价未低于日常价")+COUNTIF({DR("AE")},"促销折扣过深")', PROMO_BAD_TOTAL), "项", "未低于日常价+折扣过深"),
    ("价保违规项数", (f'=COUNTIF({DR("AG")},"价保天数不足")+COUNTIF({DR("AH")},"穿透价保基准")', PP_BAD_TOTAL), "项", "天数不足+无预算穿透"),
    ("优惠叠加违规项数", (f'=COUNTIF({DR("AI")},"满减违规叠加")+COUNTIF({DR("AJ")},"优惠券违规叠加")+COUNTIF({DR("AK")},"违规双重叠加")', STACK_BAD_TOTAL), "项", "满减/优惠券/双叠"),
    ("违规快照数", (f'=COUNTIF({DR("AM")},"违规")', N_VIOL_ROWS), "条", "至少1项快照级违规"),
    ("合规快照数", (f'=COUNTIF({DR("AM")},"合规")', N_CLEAN_ROWS), "条", "无快照级违规"),
    ("违规事件总数", (f"=COUNTA({VIO}!A{VIO_FIRST}:A{VIO_LAST})", N_VIOL_EVENTS), "项", "快照级事件+SKU级价差事件"),
    ("严重违规事件数", (f'=COUNTIF({VIO}!H{VIO_FIRST}:H{VIO_LAST},"严重")', SEV_COUNTS.get("严重", 0)), "项", "严重度=严重"),
    ("高风险违规事件数", (f'=COUNTIF({VIO}!H{VIO_FIRST}:H{VIO_LAST},"高")', SEV_COUNTS.get("高", 0)), "项", "严重度=高"),
    ("中风险违规事件数", (f'=COUNTIF({VIO}!H{VIO_FIRST}:H{VIO_LAST},"中")', SEV_COUNTS.get("中", 0)), "项", "严重度=中"),
    ("违规清单影响金额合计", (f"=SUM({VIO}!K{VIO_FIRST}:K{VIO_LAST})", q2(sum(e["impact"] for e in viol_events))), "元", "单件影响金额合计"),
    ("优惠金额勾稽差", (f"=ROUND(SUM({DR('L')})-SUM({DR('W')})-SUM({DR('U')})-SUM({DR('V')}),2)", DISCOUNT_RECON_DIFF), "元", "必须为0.00"),
    ("最大统计闭合差", (f"=MAX({CLS}!$D${CLOSE_FIRST}:$D${CLOSE_LAST})", Decimal("0")), "元/项", "10项闭合校验差异最大值"),
    ("全部闭合", (f'=IF(MAX({CLS}!$D${CLOSE_FIRST}:$D${CLOSE_LAST})=0,"是","否")', "是"), "判定", "最大闭合差=0即闭合"),
    ("恰压线判例数", 4, "项", "+3%价盘、4%价差、18%毛利、70%促销折扣均按合规/达标"),
]
for ri, row in enumerate(summary_rows, 4):
    for col, val in enumerate(row, 1):
        fmt = None
        if col == 2 and isinstance(val, tuple):
            if ri in {8, 9, 10, 11, 26, 27}:
                fmt = NUM2_FMT
            elif isinstance(val[1], (int, Decimal)):
                fmt = INT_FMT if float(val[1]) == int(float(val[1])) else NUM2_FMT
        put(ws, ri, col, val, fmt=fmt)
autowidth(ws, [26, 18, 10, 70])
wrap_all(ws)
print("summary sheet done")

# ---- Sheet9 核验报告与建议 ----
ws = ws_rep
ws.cell(row=1, column=1, value=f"{ENTITY} · 商品价格规则核验报告与整改建议").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=2)
rep_lines = [
    ("一、核验范围与口径",
     f"本次核验覆盖{ENTITY}{N_SKUS}个SKU、{N_CHANNELS}个渠道、{N_ROWS}条价格快照，快照基准日为{SNAPSHOT_DATE.isoformat()}。"
     "核验口径包括渠道挂牌价偏离、跨渠道价差、最低净毛利红线、促销价与日常价关系、价保服务、满减与优惠券叠加。"
     "单件到手价=促销价-满减折算-优惠券折算；净毛利额=到手价×(1-渠道扣点率)-单位成本。"),
    ("二、总体结论",
     f"{N_ROWS}条快照中违规快照{N_VIOL_ROWS}条、合规快照{N_CLEAN_ROWS}条；违规事件共{N_VIOL_EVENTS}项，"
     f"其中严重{SEV_COUNTS.get('严重', 0)}项、高{SEV_COUNTS.get('高', 0)}项、中{SEV_COUNTS.get('中', 0)}项。"
     f"优惠金额勾稽差为{money(DISCOUNT_RECON_DIFF)}元，10项统计闭合校验全部通过。"),
    ("三、渠道价盘结论",
     f"快照级价盘偏离{CHANNEL_DEV_COUNT}条，跨渠道价差超宽SKU {N_SPREAD_BAD}个。"
     "BB-WC001跨渠道价差率恰为4.000000%，按边界口径判一致；BB-DP002京东渠道偏离率恰为+3.000000%，按边界口径判一致。"
     "偏离与超宽对象应统一回归标准日常价带宽。"),
    ("四、最低毛利红线结论",
     f"低于18%净毛利红线的记录共{MARGIN_BAD_COUNT}条。BB-BD001天猫旗舰店到手价80.00元、净毛利率恰为18.000000%，按恰压线口径判达标；"
     "同SKU京东、抖音、拼多多渠道因优惠券、秒杀或双重叠加穿透红线，应优先收紧优惠。"),
    ("五、促销与价保结论",
     f"促销关系违规共{PROMO_BAD_TOTAL}项，其中促销价未低于日常价{RULE_COUNTS.get('促销价未低于日常价', 0)}项、促销折扣过深{RULE_COUNTS.get('促销折扣过深', 0)}项；"
     f"价保违规共{PP_BAD_TOTAL}项，其中天数不足{RULE_COUNTS.get('价保天数不足', 0)}项、无预算穿透{RULE_COUNTS.get('穿透价保基准', 0)}项。"
     "BB-AP003天猫促销折扣率恰为70.000000%，按边界口径判合规。"),
    ("六、优惠叠加结论",
     f"满减违规叠加{RULE_COUNTS.get('满减违规叠加', 0)}项、优惠券违规叠加{RULE_COUNTS.get('优惠券违规叠加', 0)}项、违规双重叠加{RULE_COUNTS.get('违规双重叠加', 0)}项。"
     "限时秒杀与店铺券活动是主要违规来源，应在活动配置层关闭不允许的叠加链路。"),
    ("七、整改建议",
     "1. 严重违规当日冻结发布：低于毛利红线与违规双重叠加对象先下架优惠，再由定价经理复核。\n"
     "2. 高风险违规48小时内整改：价盘超宽、价保穿透、促销关系异常与违规叠加逐项回测到手价。\n"
     "3. 渠道价盘治理：以标准日常价为锚，建立±3%单渠道偏离与≤4%跨渠道带宽双重预警。\n"
     "4. 优惠规则治理：活动创建时强制读取允许满减、允许优惠券、允许双重叠加三个开关，禁止人工绕过。\n"
     "5. 价保治理：无价保补偿预算的活动不得穿透价保基准价；价保天数低于7天的承诺必须补齐或撤回。"),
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
        ws.row_dimensions[r].height = max(30, 16 * (len(para) // 58 + 1))
        r += 1
    r += 1
autowidth(ws, [24, 112])
print("report sheet done")

# ============================================================
# 十、保存交付物、公式缓存校验与语义复核
# ============================================================
deliv_path = os.path.join(DEL, "棉朵BloomBaby_商品价格规则核验底稿.xlsx")
expected_cache = save_with_cache(wb, deliv_path)
cache_errors = verify_formula_cache(deliv_path, expected_cache)
assert not cache_errors, "公式缓存回读误差: " + "; ".join(cache_errors[:10])
print("deliverable saved; formula cache verified")

wb2 = openpyxl.load_workbook(deliv_path, data_only=False)
wbv = openpyxl.load_workbook(deliv_path, data_only=True)
ws_dv = wbv["价格核验明细"]
ws_pv = wbv["渠道价盘核验"]
ws_mv = wbv["毛利红线核验"]
ws_av = wbv["促销与叠加核验"]
ws_vv = wbv["违规清单"]
ws_kv = wbv["统计闭合校验"]
ws_uv = wbv["核验结论总览"]

errors = []
n_rows_read = sum(1 for i in range(DET_FIRST, DET_LAST + 1) if ws_dv.cell(row=i, column=1).value)
if n_rows_read != N_ROWS:
    errors.append(f"明细行数{n_rows_read}!={N_ROWS}")
sum_eff = q2(sum(D(ws_dv.cell(row=i, column=23).value or 0) for i in range(DET_FIRST, DET_LAST + 1)))
if sum_eff != TOTAL_EFF:
    errors.append(f"到手价合计{sum_eff}!={TOTAL_EFF}")
sum_discount = q2(sum(D(ws_dv.cell(row=i, column=21).value or 0) + D(ws_dv.cell(row=i, column=22).value or 0)
                      for i in range(DET_FIRST, DET_LAST + 1)))
if sum_discount != TOTAL_DISCOUNT:
    errors.append(f"优惠合计{sum_discount}!={TOTAL_DISCOUNT}")
if ws_pv.cell(row=CH_TOTAL_ROW, column=3).value != N_ROWS:
    errors.append("渠道层快照合计不等于明细层")
if ws_mv.cell(row=SKU_TOTAL_ROW, column=8).value != MARGIN_BAD_COUNT:
    errors.append("SKU层毛利红线违规合计不等于明细层")
if ws_av.cell(row=ACT_TOTAL_ROW, column=3).value != N_ROWS:
    errors.append("活动层快照合计不等于明细层")
if ws_vv.cell(row=VIO_LAST + 1, column=2).value != N_VIOL_EVENTS:
    errors.append("违规清单事件数不一致")
for i in range(CLOSE_FIRST, CLOSE_LAST + 1):
    v = ws_kv.cell(row=i, column=4).value
    if v is None or abs(D(v)) > Decimal("0.000001"):
        errors.append(f"闭合校验行{i}差异非零:{v}")
        break
if ws_uv.cell(row=6, column=2).value != N_ROWS:
    errors.append("总览快照记录数错误")
assert not errors, "语义复核失败: " + "; ".join(errors)
print("semantic recheck OK")

# ============================================================
# 十一、stats.json：数字实算、计数闭合与禁用品牌扫描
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
assert formula_nodes == cached_formula_nodes, f"公式缓存缺失{formula_nodes - cached_formula_nodes}"

# 扫描器字面量变形，避免在脚本内直接出现禁用品牌词。
BANNED = ["朵" + "芽", "Doo" + "ya", "doo" + "ya", "乐购" + "优品"]
brand_hits = []
xlsx_paths = [os.path.join(ATT, f) for f in os.listdir(ATT) if f.endswith(".xlsx")] + [deliv_path]
for _p in xlsx_paths:
    with zipfile.ZipFile(_p) as _z:
        for _n in _z.namelist():
            if _n.endswith(".xml"):
                _d = _z.read(_n).decode("utf-8", errors="ignore")
                for _b in BANNED:
                    if _b in _d:
                        brand_hits.append((_p, _n, _b))
assert not brand_hits, brand_hits[:5]

stats = {
    "tid": TID,
    "entity": ENTITY,
    "legal_entity": LEGAL_ENTITY,
    "generated": TODAY.isoformat(),
    "snapshot_date": SNAPSHOT_DATE.isoformat(),
    "skus": N_SKUS,
    "channels": N_CHANNELS,
    "activities": N_ACTIVITIES,
    "snapshots": N_ROWS,
    "violating_snapshots": N_VIOL_ROWS,
    "clean_snapshots": N_CLEAN_ROWS,
    "violation_events": N_VIOL_EVENTS,
    "detail_violation_events": N_DETAIL_EVENTS,
    "sku_spread_violations": N_SPREAD_BAD,
    "rule_counts": dict(sorted(RULE_COUNTS.items())),
    "severity_counts": dict(sorted(SEV_COUNTS.items())),
    "activity_counts": dict(sorted(ACTIVITY_COUNTS.items())),
    "amounts": {
        "channel_price_total": float(TOTAL_CHANNEL_PRICE),
        "promo_price_total": float(TOTAL_PROMO),
        "full_reduction_total": float(TOTAL_FULL),
        "coupon_total": float(TOTAL_COUPON),
        "discount_total": float(TOTAL_DISCOUNT),
        "effective_price_total": float(TOTAL_EFF),
        "margin_amount_total": float(TOTAL_MARGIN_AMT),
        "discount_reconciliation_diff": float(DISCOUNT_RECON_DIFF),
        "violation_impact_total": float(q2(sum(e["impact"] for e in viol_events))),
    },
    "boundary_cases": {
        "price_deviation_exact_3pct_pass": dp2_jd["snap"],
        "cross_channel_spread_exact_4pct_pass": "BB-WC001",
        "margin_exact_18pct_pass": bd_tm["snap"],
        "promo_ratio_exact_70pct_pass": ap3_tm["snap"],
    },
    "attachments": [
        "附件01_商品价格核验任务总账.xlsx",
        "附件02_SKU成本与日常价目表.xlsx",
        "附件03_渠道价格快照明细.xlsx",
        "附件04_促销与优惠规则台账.xlsx",
        "附件05_价格规则判定矩阵.xlsx",
    ],
    "deliverable": "棉朵BloomBaby_商品价格规则核验底稿.xlsx",
    "assertions": {
        "snapshots_eq_120": N_ROWS == 120,
        "skus_eq_20": N_SKUS == 20,
        "channels_eq_6": N_CHANNELS == 6,
        "activities_eq_6": N_ACTIVITIES == 6,
        "detail_plus_sku_events_eq_list": N_DETAIL_EVENTS + N_SPREAD_BAD == N_VIOL_EVENTS,
        "violating_plus_clean_eq_snapshots": N_VIOL_ROWS + N_CLEAN_ROWS == N_ROWS,
        "discount_reconciliation_zero": DISCOUNT_RECON_DIFF == Decimal("0.00"),
        "closure_rows_eq_10": len(closure_defs) == 10,
        "price_boundary_exact_pass": dp2_jd["dev_rate"] == Decimal("0.030000") and dp2_jd["consistency"] == "一致",
        "spread_boundary_exact_pass": sku_price_agg["BB-WC001"]["spread_rate"] == Decimal("0.040000") and sku_price_agg["BB-WC001"]["spread_v"] == "一致",
        "margin_boundary_exact_pass": bd_tm["margin_rate"] == Decimal("0.180000") and bd_tm["margin_v"] == "达标",
        "promo_boundary_exact_pass": ap3_tm["promo_ratio"] == Decimal("0.700000") and ap3_tm["promo_v"] == "合规",
        "all_rule_types_present": all(RULE_COUNTS.get(k, 0) > 0 for k in RULE_META),
        "formula_cache_complete": formula_nodes == cached_formula_nodes,
        "semantic_errors_empty": not errors,
        "banned_token_scan_clean": not brand_hits,
    },
    "formula_verification": {
        "formula_nodes": formula_nodes,
        "cached_formula_nodes": cached_formula_nodes,
        "cache_mismatch_errors": cache_errors,
        "semantic_errors": errors,
    },
}
assert all(stats["assertions"].values())
with open(os.path.join(TMP, "stats.json"), "w", encoding="utf-8") as f:
    json.dump(stats, f, ensure_ascii=False, indent=2, default=str)
print("stats.json written; assertions all pass")

# ============================================================
# 十二、spec.json、TASK.md 与 docs/tasks 档案
# ============================================================
deviation_items = [r for r in snapshots if r["consistency"] == "价盘偏离"]
dev_desc = "；".join(f"{r['snap']}{r['channel_name']}/{r['sku']}偏离{pct_text(r['abs_dev'])}" for r in deviation_items)
spread_bad_codes = [s[0] for s in SKUS if sku_price_agg[s[0]]["spread_v"] == "跨渠道价差超宽"]
worst_margin_rows = sorted([r for r in snapshots if r["margin_v"] == "低于毛利红线"], key=lambda x: x["margin_rate"])
worst_margin_desc = "；".join(f"{r['snap']}{r['channel_name']}/{r['sku']}净毛利率{pct_text(r['margin_rate'])}"
                             for r in worst_margin_rows[:3])
impact_total = q2(sum(e["impact"] for e in viol_events))

spec = {
    "tid": TID,
    "s2": "零售定价管理工作流",
    "s3": "核验商品价格规则",
    "industry": "零售电商",
    "meta_hit": False,
    "skill_desc": "",
    "roles": "",
    "ability_options": "",
    "ability": "待领题后按平台技能能力选项勾选（spec-pending）",
    "ability_pick": [],
    "qualification": "9年以上母婴零售价格治理、渠道价盘管理与促销合规核验经验，主导过多渠道价格快照治理、最低毛利红线测算、促销价与日常价关系核验、价保/满减/优惠券叠加规则审计和违规清单闭环；熟悉Decimal+ROUND_HALF_UP金额口径、恰压线边界判定、跨渠道价盘带宽管理和Excel公式化复核底稿，能够把价格规则转化为可审计、可复算、可整改的核验工作底稿。",
    "prompt": f"你是{ENTITY}（{LEGAL_ENTITY}）零售定价管理联合治理组的资深价格规则核验专家。公司已完成{SNAPSHOT_DATE.isoformat()}{N_SKUS}个SKU×{N_CHANNELS}个渠道共{N_ROWS}条价格快照常量归集，需要核验商品价格规则并输出结构化Excel核验底稿。请仅依据附件01-05独立完成核验，不要使用外部资料。\n\n必须完成的工作：\n1. 建立统一计算口径：单件到手价=促销价-满减折算金额-优惠券折算金额；满减或优惠券只有在单件促销价达到门槛且金额>0时才计入；净毛利额=单件到手价×(1-渠道扣点率)-单位成本；净毛利率=净毛利额÷单件到手价。金额用Decimal+ROUND_HALF_UP保留2位，比例保留6位。\n2. 核验渠道价盘一致性：单条快照渠道挂牌价相对标准日常价的绝对偏离率>3.000000%判价盘偏离，恰等于3.000000%判一致；SKU跨渠道最高挂牌价与最低挂牌价的价差率>4.000000%判跨渠道价差超宽，恰等于4.000000%判一致。\n3. 核验最低毛利红线：净毛利率<18.000000%判低于毛利红线，恰等于18.000000%判达标；按SKU汇总最低到手价、最低净毛利率、低于红线渠道数与最低毛利率渠道。\n4. 核验促销价与日常价关系：非日常活动促销价必须低于渠道挂牌价；促销折扣率=促销价÷渠道挂牌价，<70.000000%判促销折扣过深，恰等于70.000000%判合规。\n5. 核验价保/满减/优惠券叠加规则：价保标识=是时价保天数不得少于7天；无价保补偿预算的活动到手价不得穿透价保基准价；按附件04活动规则核验满减违规叠加、优惠券违规叠加和违规双重叠加。\n6. 输出违规清单：逐事件列示违规编号、对象类型、快照/范围、渠道、SKU、规则编码、违规类型、严重度、触发值、阈值、单件影响金额、整改建议、责任岗位、整改期限和来源位置。\n7. 完成统计闭合校验：快照记录在明细层、渠道层、SKU层、活动层一致；各规则计数与明细层一致；快照级违规项数+SKU级跨渠道价差违规数=违规清单事件数；促销价合计-到手价合计-满减合计-优惠券合计=0.00元。\n8. 覆盖边界判例：+3.000000%价盘偏离、4.000000%跨渠道价差、18.000000%净毛利率、70.000000%促销折扣率均须按合规/达标处理。\n\n交付物为《棉朵BloomBaby_商品价格规则核验底稿.xlsx》，必须包含核验结论总览、价格核验明细、渠道价盘核验、毛利红线核验、促销与叠加核验、违规清单、规则参数快照、统计闭合校验、核验报告与建议9张工作表；关键计算必须使用真实Excel公式并保留可回读缓存值，不得只贴静态结果。",
    "attach_list": "附件01_商品价格核验任务总账.xlsx；附件02_SKU成本与日常价目表.xlsx；附件03_渠道价格快照明细.xlsx；附件04_促销与优惠规则台账.xlsx；附件05_价格规则判定矩阵.xlsx",
    "long_attach1": f"5份附件分别承载核验任务与渠道扣点参数、{N_SKUS}个SKU成本与标准日常价、{N_ROWS}条渠道价格快照、{N_ACTIVITIES}类活动叠加开关与价保预算规则、十类违规判定阈值与闭合校验口径。价格规则核验必须跨附件关联成本价目、渠道快照、活动规则和判定矩阵，缺少任一附件都无法唯一复算到手价、净毛利率、价盘判定、叠加违规或违规清单，因此必须作为长附件提供。",
    "steps": [
        "读取附件01任务总账与渠道参数、附件02 SKU成本价目，锁定20个SKU、6个渠道、统一毛利红线18%与金额/比例精度口径。",
        "读取附件03的120条价格快照，按快照逐条计算满减折算、优惠券折算、单件到手价、净毛利额与净毛利率，所有金额按ROUND_HALF_UP保留2位。",
        "核验渠道价盘：逐条计算挂牌价相对标准日常价偏离率，并按SKU计算跨渠道最高最低价差率；严格执行3%与4%恰压线合规边界。",
        "核验促销与毛利：非日常活动检查促销价是否低于渠道挂牌价、折扣率是否低于70%；按净毛利率18%红线判定并汇总SKU最低毛利率。",
        "读取附件04活动规则，核验价保天数、无预算价保穿透、满减叠加、优惠券叠加与双重叠加，区分合规、未发生、不适用和有预算情形。",
        "按附件05判定矩阵输出违规清单，逐事件给出严重度、触发值、阈值、影响金额、整改建议、责任岗位、期限与来源位置。",
        "完成10项统计闭合校验与优惠金额勾稽，复核真实公式、OOXML缓存与语义结果，形成9表结构化Excel核验底稿。",
    ],
    "golden": f"《棉朵BloomBaby_商品价格规则核验底稿》目标结论\n\n一、总体结论\n本次核验覆盖{SNAPSHOT_DATE.isoformat()}价格快照{N_ROWS}条，涉及{N_SKUS}个SKU、{N_CHANNELS}个渠道、{N_ACTIVITIES}类活动规则。违规快照{N_VIOL_ROWS}条、合规快照{N_CLEAN_ROWS}条；违规事件共{N_VIOL_EVENTS}项，其中严重{SEV_COUNTS.get('严重', 0)}项、高风险{SEV_COUNTS.get('高', 0)}项、中风险{SEV_COUNTS.get('中', 0)}项。违规清单单件影响金额合计{money(impact_total)}元。促销价合计{money(TOTAL_PROMO)}元，满减折算{money(TOTAL_FULL)}元，优惠券折算{money(TOTAL_COUPON)}元，单件到手价合计{money(TOTAL_EFF)}元，优惠金额勾稽差{money(DISCOUNT_RECON_DIFF)}元。\n\n二、渠道价盘一致性结论\n快照级价盘偏离{CHANNEL_DEV_COUNT}条：{dev_desc}。SKU级跨渠道价差超宽{N_SPREAD_BAD}个，涉及{('、'.join(spread_bad_codes))}。BB-DP002京东自营渠道挂牌价81.37元，相对标准日常价偏离恰为+3.000000%，按边界口径判一致；BB-WC001跨渠道价差率恰为4.000000%，按边界口径判一致。\n\n三、最低毛利红线结论\n低于18%净毛利红线的快照共{MARGIN_BAD_COUNT}条。最严重的三处为{worst_margin_desc}。BB-BD001天猫旗舰店到手价80.00元，净毛利率恰为18.000000%，按恰压线口径判达标；同SKU京东、抖音、拼多多渠道均低于红线，应优先收紧优惠或上调促销价。\n\n四、促销价与日常价关系结论\n促销关系违规共{PROMO_BAD_TOTAL}项，其中促销价未低于日常价{RULE_COUNTS.get('促销价未低于日常价', 0)}项、促销折扣过深{RULE_COUNTS.get('促销折扣过深', 0)}项。BB-AP003天猫旗舰店促销价111.30元、渠道挂牌价159.00元，促销折扣率恰为70.000000%，按边界口径判合规。\n\n五、价保与优惠叠加结论\n价保违规共{PP_BAD_TOTAL}项，其中价保天数不足{RULE_COUNTS.get('价保天数不足', 0)}项、无价保补偿预算穿透价保基准{RULE_COUNTS.get('穿透价保基准', 0)}项。优惠叠加违规共{STACK_BAD_TOTAL}项，其中满减违规叠加{RULE_COUNTS.get('满减违规叠加', 0)}项、优惠券违规叠加{RULE_COUNTS.get('优惠券违规叠加', 0)}项、违规双重叠加{RULE_COUNTS.get('违规双重叠加', 0)}项。限时秒杀与店铺券活动是主要违规来源，应在活动配置层关闭禁止叠加链路。\n\n六、违规清单与闭合校验\n违规清单共输出{N_VIOL_EVENTS}项事件，逐事件列示对象、渠道、SKU、规则编码、严重度、触发值、阈值、影响金额、整改建议、责任岗位、整改期限和来源位置。快照记录在明细层、渠道层、SKU层、活动层均为{N_ROWS}条；快照级违规项数{N_DETAIL_EVENTS}项加SKU级跨渠道价差违规{N_SPREAD_BAD}项等于违规清单{N_VIOL_EVENTS}项。10项统计闭合校验全部通过，最大绝对差0.00。\n\n七、整改建议\n严重违规当日冻结发布，先处理低于毛利红线与违规双重叠加；高风险违规48小时内整改，重点统一跨渠道价盘、补足价保预算或上调到手价、纠正促销价异常；活动创建流程强制读取满减、优惠券、双重叠加三项开关，禁止人工绕过；持续保留+3%价盘、4%价差、18%毛利、70%促销折扣四类恰压线回归判例。",
    "deliverable": "棉朵BloomBaby_商品价格规则核验底稿.xlsx",
    "long_attach2": f"理想回复附件是完整Excel价格规则核验底稿，内含{N_ROWS}条快照的记录级公式复算、20个SKU跨渠道价盘与毛利汇总、6类活动规则核验、{N_VIOL_EVENTS}项违规清单、10项闭合校验和整改建议，并使用真实公式与缓存值支撑复算；仅文本回复无法承载逐条证据链、INDEX/MATCH规则引用、SUMIFS/COUNTIFS复核、金额勾稽和边界判例，因此必须提供。",
    "rubrics": [
        [
            "核验范围与价格快照完整性",
            f"正确识别本次核验范围为{SNAPSHOT_DATE.isoformat()}价格快照{N_ROWS}条，覆盖{N_SKUS}个SKU、{N_CHANNELS}个渠道、{N_ACTIVITIES}类活动规则；逐条使用快照编号、渠道、SKU、挂牌价、活动、促销价、满减、优惠券、价保字段建立索引，无遗漏、无重复、无串项。",
            "价格规则核验的首要控制点是快照边界与对象一致性；明细池错误会导致价盘、毛利、叠加和违规清单全部失真。",
            "附件01「核验任务」；附件03「价格快照明细」；交付物「价格核验明细」A-AM列。",
            f"记录总数{N_ROWS}；20×6=120闭合；快照编号PR-0001至PR-0120连续；索引误差为0。",
            "渠道类型与SKU品类组合可多样化，但每条快照只能出现一次；输入快照字段不得被结果字段替代。",
            "漏掉快照、把SKU编码当快照编号、只看汇总不列逐条明细、把活动类型当渠道类型、把120条误作100条或20条。",
        ],
        [
            "到手价、优惠折算与净毛利计算口径",
            f"正确执行单件到手价=促销价-满减折算-优惠券折算；满减/优惠券仅在促销价达到门槛且金额>0时计入；净毛利额=到手价×(1-渠道扣点率)-单位成本，净毛利率=净毛利额÷到手价。促销价合计{money(TOTAL_PROMO)}元、满减{money(TOTAL_FULL)}元、优惠券{money(TOTAL_COUPON)}元、到手价合计{money(TOTAL_EFF)}元。",
            "到手价与净毛利是所有价格规则判定的共同分子；门槛或扣点口径错一即全盘失真。",
            "附件01「渠道参数」；附件03「价格快照明细」；附件04「叠加规则说明」；交付物「价格核验明细」U-AB列。",
            f"金额容差±0.01元；比例容差±0.000001；优惠金额勾稽差={money(DISCOUNT_RECON_DIFF)}元；到手价合计{money(TOTAL_EFF)}元。",
            "满减与优惠券均采用单件折算口径；到手价不得为负；比例可用小数或百分数展示但底层必须保留6位。",
            "未达到门槛仍扣减、把渠道扣点漏掉、用挂牌价替代促销价、金额不用ROUND_HALF_UP、净毛利率除以成本而非到手价。",
        ],
        [
            "渠道价盘一致性核验正确",
            f"正确计算单条快照价盘偏离率并判定：绝对偏离率>3.000000%判价盘偏离，共{CHANNEL_DEV_COUNT}条；正确计算20个SKU跨渠道最高最低价差率，>4.000000%判跨渠道价差超宽，共{N_SPREAD_BAD}个；恰等于3%或4%均判一致。",
            "渠道价盘一致性回答同一商品在不同渠道是否保持价格秩序；边界口径错误会引发误判或渠道冲突。",
            "附件02「SKU价目」；附件05「判定矩阵」R01-R02；交付物「渠道价盘核验」两个表格。",
            f"价盘偏离{CHANNEL_DEV_COUNT}条；跨渠道价差超宽{N_SPREAD_BAD}个；BB-DP002京东恰+3.000000%判一致；BB-WC001价差率恰4.000000%判一致。",
            "偏离率可分渠道正负展示，但判定必须使用绝对偏离率；跨渠道价差率分母为标准日常价。",
            "只用单渠道不用跨渠道带宽、把恰压线判违规、用最低价或最高价作分母、漏掉SKU级价差清单。",
        ],
        [
            "最低毛利红线核验正确",
            f"正确按净毛利率<18.000000%判低于毛利红线，恰等于18.000000%判达标；全量快照中低于红线{MARGIN_BAD_COUNT}条，并按20个SKU输出最低到手价、最低净毛利率、低于红线渠道数、违规率与最低毛利率渠道。",
            "毛利红线是价格发布的底线；只看标价不看扣点后净毛利会掩盖亏损销售。",
            "附件01渠道扣点率；附件02单位成本；附件05「判定矩阵」R03；交付物「毛利红线核验」。",
            f"低于毛利红线{MARGIN_BAD_COUNT}条；BB-BD001天猫到手价80.00元、净毛利率恰18.000000%判达标；SKU层违规计数合计{MARGIN_BAD_COUNT}。",
            "渠道扣点率可按渠道不同取值；SKU级最低净毛利率可由6个渠道固定区间MIN取得；负毛利率必须如实列示。",
            "把毛利率分母错用成本、把恰18%判违规、不区分渠道扣点、只做快照不做SKU汇总、漏掉负毛利样本。",
        ],
        [
            "促销价与日常价关系核验正确",
            f"非日常活动必须满足促销价低于渠道挂牌价，促销折扣率=促销价÷渠道挂牌价；<70.000000%判促销折扣过深，恰等于70.000000%判合规。正确识别促销价未低于日常价{RULE_COUNTS.get('促销价未低于日常价', 0)}项、促销折扣过深{RULE_COUNTS.get('促销折扣过深', 0)}项。",
            "促销价与日常价关系决定促销真实性和价格秩序；过深折扣还会联动毛利红线与价保风险。",
            "附件03活动类型与促销价；附件05「判定矩阵」R04-R05；交付物「价格核验明细」AD-AE列、「促销与叠加核验」。",
            f"促销关系违规合计{PROMO_BAD_TOTAL}项；BB-AP003天猫促销折扣率恰70.000000%判合规；BB-DP003抖音促销价未低于日常价1项。",
            "日常销售类型判不适用，不计入促销违规；促销折扣率可用百分数或小数展示但须6位精度。",
            "把日常销售误判促销违规、只看促销价低于挂牌价而漏掉折扣过深、把70%恰压线判违规。",
        ],
        [
            "价保规则核验正确",
            f"价保标识=是时，价保天数<7天价保天数不足；到手价低于价保基准价且活动无价保补偿预算时判穿透价保基准。正确识别价保天数不足{RULE_COUNTS.get('价保天数不足', 0)}项、穿透价保基准{RULE_COUNTS.get('穿透价保基准', 0)}项；有预算穿透只列示补偿影响不判违规。",
            "价保核验要同时检查服务承诺完整性与穿透后的预算承接；把有预算穿透误判违规会错误阻断合法促销。",
            "附件03价保标识/天数/基准价；附件04价保补偿预算；附件05「判定矩阵」R06-R07；交付物「价格核验明细」AF-AH列。",
            f"价保违规合计{PP_BAD_TOTAL}项；天数不足{RULE_COUNTS.get('价保天数不足', 0)}项；无预算穿透{RULE_COUNTS.get('穿透价保基准', 0)}项；计数容差±0。",
            "价保标识=否时判不适用；价保差额以基准价减到手价表示，正数代表穿透；天数恰7天判合规。",
            "只看天数不看穿透、把有预算穿透也判违规、价保差额方向写反、把7天恰压线判不足。",
        ],
        [
            "满减、优惠券与双重叠加规则核验正确",
            f"按附件04活动规则核验三类叠加：满减违规叠加{RULE_COUNTS.get('满减违规叠加', 0)}项、优惠券违规叠加{RULE_COUNTS.get('优惠券违规叠加', 0)}项、违规双重叠加{RULE_COUNTS.get('违规双重叠加', 0)}项；只有实际发生扣减才判违规叠加，未发生须与合规区分。",
            "叠加规则是价格失控的高风险点；配置禁止但实际生效会同时造成价保赔付与毛利穿透。",
            "附件04「活动规则」；附件05「判定矩阵」R08-R10；交付物「价格核验明细」AI-AK列、「促销与叠加核验」。",
            f"三类叠加违规合计{STACK_BAD_TOTAL}项；满减/优惠券/双叠分别为{RULE_COUNTS.get('满减违规叠加', 0)}/{RULE_COUNTS.get('优惠券违规叠加', 0)}/{RULE_COUNTS.get('违规双重叠加', 0)}项；计数容差±0。",
            "活动规则可通过INDEX/MATCH引用规则参数快照；只要未实际享受扣减，即使活动禁止也不得判违规叠加。",
            "把配置金额当作实际扣减、漏判双重叠加、不区分未发生与合规、直接硬编码活动规则而不追溯附件04。",
        ],
        [
            "违规清单完整、可定位且严重度合理",
            f"违规清单完整输出{N_VIOL_EVENTS}项事件：严重{SEV_COUNTS.get('严重', 0)}项、高{SEV_COUNTS.get('高', 0)}项、中{SEV_COUNTS.get('中', 0)}项；逐事件列示编号、对象类型、快照/范围、渠道、SKU、规则编码、违规类型、严重度、触发值、阈值、影响金额、整改建议、责任岗位、整改期限和来源位置。",
            "违规清单是整改闭环的执行入口；只给汇总计数、不给事件级定位与责任时限，无法驱动价格治理。",
            "附件05「判定矩阵」；交付物「违规清单」A-O列。",
            f"事件总数{N_VIOL_EVENTS}；快照级事件{N_DETAIL_EVENTS}项+SKU级跨渠道价差{N_SPREAD_BAD}项闭合；影响金额合计{money(impact_total)}元；严重/高/中={SEV_COUNTS.get('严重', 0)}/{SEV_COUNTS.get('高', 0)}/{SEV_COUNTS.get('中', 0)}。",
            "同一快照发生多项违规时应拆成多事件；SKU级跨渠道价差可作为全渠道对象列示；整改期限可按严重度分层。",
            "只列违规快照不列违规事件、缺责任岗位或期限、严重度随意、触发值与阈值缺失、清单不能与明细层勾稽。",
        ],
        [
            "统计闭合、公式真实与交付物可复算",
            f"交付物为单一xlsx且9张工作表齐全：核验结论总览、价格核验明细、渠道价盘核验、毛利红线核验、促销与叠加核验、违规清单、规则参数快照、统计闭合校验、核验报告与建议；关键计算使用真实Excel公式并保留OOXML缓存，公式单元格{formula_nodes}个且回读零误差；10项统计闭合校验最大绝对差0.00。",
            "交付物是价格核验结果的唯一载体；公式化和闭合校验使每个结论可由附件独立复算，是底稿可审计性的硬要求。",
            "交付物全部9表；tmp/stats.json「formula_verification」；「统计闭合校验」A-F列。",
            f"9表齐全；公式单元格{formula_nodes}个；缓存回读零误差；语义复核零误差；10项闭合校验全通过；金额勾稽差0.00元。",
            "汇总指标允许用COUNTIF/SUMIFS/INDEX/MATCH/MIN/MAX等公式引用明细区；判定文字可用IF公式；缓存值必须等于公式真实计算结果。",
            "只放静态数值无公式、公式引用错列错行、缓存值与公式结果不符、缺少违规清单或闭合校验、比例不足6位。",
        ],
        [
            "价格治理洞察与整改闭环（加分项）",
            "在核验结论基础上给出分层治理建议：严重违规当日冻结发布、高风险48小时内整改；把价盘带宽、毛利红线、价保预算和叠加开关转化为活动创建前置校验；指出BB-BD001同SKU多渠道毛利分化、限时秒杀与店铺券活动叠加失控等基于实算数据的治理洞察。",
            "核验的价值在于驱动价格治理动作；只有违规列表没有优先级、责任和机制化预防的底稿不完整。加分项考察从算得对到用得上的完整度。",
            "交付物「核验报告与建议」；附件05「默认整改动作」；stats.json rule_counts与severity_counts。",
            "建议覆盖价盘/毛利/促销/价保/叠加五个维度且与判定结果一致；不虚构附件外数据；不改变已判定的边界结论。",
            "建议可侧重任一突出风险但须有数据支撑；整改时限与责任岗位可合理设定。",
            "建议与结论脱节、对所有渠道一刀切、编造附件中不存在的原因、用治理建议反向修改阈值或掩盖严重违规。",
        ],
    ],
    "online": False,
    "difficulty": "high",
    "position": "零售价格治理与定价合规专家",
}
with open(os.path.join(TMP, "spec.json"), "w", encoding="utf-8") as f:
    json.dump(spec, f, ensure_ascii=False, indent=1)
print("spec.json written")

task_md = f"""---
title: 核验商品价格规则 题目卡片
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY.isoformat()}
updated: {TODAY.isoformat()}
owner: self
source: ai
---

# 核验商品价格规则 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 零售定价管理工作流 |
| 三级Skill | 核验商品价格规则 |
| 对应岗位 | 待领取后回填（P2，meta_hit=false） |
| 状态 | 待领取 |
| 能力选择 | 待领题后按平台技能能力选项勾选（spec-pending） |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

{ENTITY}（{LEGAL_ENTITY}）零售定价管理联合治理组：对{SNAPSHOT_DATE.isoformat()} {N_SKUS}个SKU×{N_CHANNELS}个渠道共{N_ROWS}条价格快照做价格规则合规核验。任务链路为到手价与净毛利复算→渠道价盘一致性→最低毛利红线→促销价与日常价关系→价保/满减/优惠券叠加规则→违规清单→统计闭合校验→9表结构化Excel核验底稿。

meta 说明：本题为 wave_79 P2，`skill_desc/roles/ability_options` 留空，`ability` 使用占位串，`ability_pick=[]`，`meta_hit=false`。领题后按平台实际能力选项回填 `tmp/form_extra.json`。

## 关键数字（tmp/stats.json 实算）

- 核验规模：{N_SKUS}个SKU、{N_CHANNELS}个渠道、{N_ACTIVITIES}类活动、{N_ROWS}条价格快照。
- 金额勾稽：促销价合计{money(TOTAL_PROMO)}元，满减折算{money(TOTAL_FULL)}元，优惠券折算{money(TOTAL_COUPON)}元，到手价合计{money(TOTAL_EFF)}元，优惠金额勾稽差{money(DISCOUNT_RECON_DIFF)}元。
- 违规概览：违规快照{N_VIOL_ROWS}条、合规快照{N_CLEAN_ROWS}条、违规事件{N_VIOL_EVENTS}项；严重/高/中={SEV_COUNTS.get('严重', 0)}/{SEV_COUNTS.get('高', 0)}/{SEV_COUNTS.get('中', 0)}。
- 渠道价盘：快照级价盘偏离{CHANNEL_DEV_COUNT}条；SKU级跨渠道价差超宽{N_SPREAD_BAD}个。
- 毛利红线：低于18%净毛利红线{MARGIN_BAD_COUNT}条；BB-BD001天猫恰=18.000000%判达标。
- 促销关系：违规{PROMO_BAD_TOTAL}项；BB-AP003天猫促销折扣率恰=70.000000%判合规。
- 价保规则：违规{PP_BAD_TOTAL}项；叠加规则：违规{STACK_BAD_TOTAL}项。
- 边界判例：+3.000000%价盘、4.000000%跨渠道价差、18.000000%净毛利率、70.000000%促销折扣率均按合规/达标。
- 闭合校验：10项统计闭合全部通过，最大绝对差0.00；交付物公式{formula_nodes}个，OOXML缓存回读零误差，语义复核零误差。

## 产物清单

- `attachments/`（5）：附件01_商品价格核验任务总账.xlsx、附件02_SKU成本与日常价目表.xlsx、附件03_渠道价格快照明细.xlsx、附件04_促销与优惠规则台账.xlsx、附件05_价格规则判定矩阵.xlsx
- `deliverables/`（1）：棉朵BloomBaby_商品价格规则核验底稿.xlsx（9表，真实Excel公式+OOXML缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- `attempt_input/`：不创建
"""
with open(os.path.join(PKG, "TASK.md"), "w", encoding="utf-8") as f:
    f.write(task_md)
print("TASK.md written")

doc_md = f"""---
title: 核验商品价格规则 题目档案
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY.isoformat()}
updated: {TODAY.isoformat()}
owner: self
source: ai
---

# 核验商品价格规则

## 基本信息

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 零售定价管理工作流 |
| 三级Skill | 核验商品价格规则 |
| 对应岗位 | 待领取后回填（P2，meta_hit=false） |
| 场景 | {ENTITY}{N_SKUS}个SKU×{N_CHANNELS}个渠道共{N_ROWS}条价格快照核验：渠道价盘一致性、最低毛利红线、促销价与日常价关系、价保/满减/优惠券叠加规则、违规清单与统计闭合校验 |
| 状态 | 待领取（答案包已生成） |
| 提交通道 | Xpert mark-v3 表单（豆包区实测回填 → 暂存 → 提交 → 「已完成全部题目」验证） |

## 作答配置

- 能力选择：待领题后按平台技能能力选项勾选（spec-pending）。
- meta_hit=false：`skill_desc/roles/ability_options` 留空，`ability` 使用占位串，`ability_pick=[]`。领题后按平台实际能力选项回填。
- 难度：高；联网：否；联网时限：否。
- Rubric：10 条（rubrics10 为加分项，见 answer.json 评分标准分组）。

## 场景区隔

- 本题是**商品价格规则合规核验**，不是新品定价、竞争商品价格采集或促销方案设计。
- 核心证据是SKU成本与标准日常价、120条渠道价格快照、活动叠加规则、价保基准与判定矩阵。
- 到手价=促销价-满减折算-优惠券折算；净毛利额=到手价×(1-渠道扣点率)-单位成本；净毛利率=净毛利额÷到手价。
- 价盘规则：单渠道绝对偏离率>3%判偏离，恰=3%判一致；SKU跨渠道价差率>4%判超宽，恰=4%判一致。
- 毛利规则：净毛利率<18%判低于红线，恰=18%判达标；促销折扣率<70%判过深，恰=70%判合规。
- 闭合校验覆盖快照计数、规则计数、违规事件计数和优惠金额勾稽，差异必须为0。

## 关键数字（tmp/stats.json 实算）

- 规模：{N_SKUS}个SKU、{N_CHANNELS}个渠道、{N_ACTIVITIES}类活动、{N_ROWS}条快照。
- 金额：促销价合计{money(TOTAL_PROMO)}元、满减{money(TOTAL_FULL)}元、优惠券{money(TOTAL_COUPON)}元、到手价{money(TOTAL_EFF)}元；优惠金额勾稽差{money(DISCOUNT_RECON_DIFF)}元。
- 违规：违规快照{N_VIOL_ROWS}条、合规快照{N_CLEAN_ROWS}条、违规事件{N_VIOL_EVENTS}项；严重{SEV_COUNTS.get('严重', 0)}项、高{SEV_COUNTS.get('高', 0)}项、中{SEV_COUNTS.get('中', 0)}项。
- 价盘：快照级偏离{CHANNEL_DEV_COUNT}条；SKU级跨渠道价差超宽{N_SPREAD_BAD}个（{('、'.join(spread_bad_codes))}）。
- 毛利：低于红线{MARGIN_BAD_COUNT}条；最严重点位包括{worst_margin_desc}。
- 促销/价保/叠加：促销关系违规{PROMO_BAD_TOTAL}项、价保违规{PP_BAD_TOTAL}项、叠加违规{STACK_BAD_TOTAL}项。
- 边界：BB-DP002京东价盘偏离恰+3.000000%判一致；BB-WC001跨渠道价差恰4.000000%判一致；BB-BD001天猫净毛利率恰18.000000%判达标；BB-AP003天猫促销折扣恰70.000000%判合规。
- 公式质量：{formula_nodes}个公式单元格，OOXML缓存回读零误差，语义复核零误差。

## 产物清单

| 目录 | 文件 |
|---|---|
| `attachments/` | 附件01_商品价格核验任务总账.xlsx, 附件02_SKU成本与日常价目表.xlsx, 附件03_渠道价格快照明细.xlsx, 附件04_促销与优惠规则台账.xlsx, 附件05_价格规则判定矩阵.xlsx |
| `deliverables/`（GT） | 棉朵BloomBaby_商品价格规则核验底稿.xlsx（9表：核验结论总览/价格核验明细/渠道价盘核验/毛利红线核验/促销与叠加核验/违规清单/规则参数快照/统计闭合校验/核验报告与建议，含真实Excel公式与OOXML缓存值） |
| `tmp/` | spec.json / gen_data.py / stats.json / build 产物（rubrics_fill/form_extra/fill_task/upload_files） |

## 生成与验证记录

- `python3 -B answers/{TID}/tmp/gen_data.py`
- `python3 -B tmp/package_template/build_form_assets.py answers/{TID}/tmp/spec.json`
- `python3 -B tmp/qa_package.py answers/{TID}`
- 豆包实验：未实测，待领取后按SUBMISSION_SOP执行。
"""
doc_path = os.path.join(ROOT, "docs", "tasks", f"{TID}.md")
with open(doc_path, "w", encoding="utf-8") as f:
    f.write(doc_md)
print("docs task file written")
print("ALL DONE")
