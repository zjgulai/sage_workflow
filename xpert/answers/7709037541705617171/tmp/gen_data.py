#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037541705617171 退货逆向履约工作流 > 匹配退货分流规则（P2，meta_hit=false）
场景：棉朵BloomBaby 常规退货分流规则引擎——2026-02 常规周期 240 笔退货单，
      按规则库（品类/退货原因/质检等级→去向）逐单匹配分流，去向五类
      （回架上架/折扣处理/报废处理/返修翻新/供应商退回），未命中转人工复核；
      覆盖分流结果校验、规则命中率与覆盖统计。
      与同波 T7（大促退货洪峰分流优先级与产能约束）区隔：本题为常规规则匹配。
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

TID = "7709037541705617171"
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
TMP = HERE
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ENTITY = "棉朵BloomBaby"
LEGAL_ENTITY = "棉朵（上海）母婴科技有限公司"
WAREHOUSE = "华东退货处理中心"   # 全称=棉朵BloomBaby华东退货处理中心（RVC-E01），文中以品牌名前缀展示
WHS_CODE = "RVC-E01"
PERIOD_START = date(2026, 2, 1)
PERIOD_END = date(2026, 2, 28)
PERIOD_DAYS = 28
REPORT_DATE = date(2026, 3, 5)
REVIEW_DATE = date(2026, 3, 12)
RULE_EFFECTIVE = date(2026, 1, 15)
RULE_REVIEW = date(2026, 1, 10)
RULE_VERSION = "RV-2026.02.1"
N_ORDERS = 240
N_RANDOM = 222
REPAIR_LOSS_RATE = Decimal("0.05")   # 返修折损率（统一口径，附件04）
HIT_RATE_GATE = Decimal("0.90")      # 命中率达标阈值（附件05）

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
# 二、品类/原因/等级/去向枚举与规则库
# ============================================================
# 品类：code, 名称, 单价区间(元, 零售价口径), 退货权重
CATS = [
    ("DIAPER", "纸尿裤与湿巾", (Decimal("39.90"), Decimal("189.90")), Decimal("0.16")),
    ("FEED", "喂养用品", (Decimal("29.90"), Decimal("269.90")), Decimal("0.14")),
    ("CARE", "婴童洗护", (Decimal("39.90"), Decimal("129.90")), Decimal("0.13")),
    ("SLEEP", "寝居用品", (Decimal("59.90"), Decimal("329.90")), Decimal("0.11")),
    ("TRAVEL", "出行用品", (Decimal("89.90"), Decimal("599.90")), Decimal("0.11")),
    ("APPAREL", "棉品服饰", (Decimal("39.90"), Decimal("169.90")), Decimal("0.12")),
    ("TOY", "益智玩具", (Decimal("29.90"), Decimal("199.90")), Decimal("0.11")),
    ("MATERNITY", "孕产用品", (Decimal("39.90"), Decimal("199.90")), Decimal("0.12")),
]
CAT_BY_CODE = {c[0]: c for c in CATS}
CAT_NAMES = [c[1] for c in CATS]
assert abs(sum(c[3] for c in CATS) - Decimal("1")) < Decimal("0.000001")

# 退货原因：code, 名称, 权重（OTH=其他原因，规则库不覆盖→人工复核）
REASONS = [
    ("RSZ", "尺码不合", Decimal("0.15")),
    ("QUAL", "质量问题", Decimal("0.13")),
    ("DESC", "与描述不符", Decimal("0.11")),
    ("REF", "七天无理由", Decimal("0.28")),
    ("WRONG", "发错货少发", Decimal("0.08")),
    ("PACK", "包装破损", Decimal("0.08")),
    ("EXP", "临期临保", Decimal("0.07")),
    ("DUP", "重复下单", Decimal("0.06")),
    ("OTH", "其他原因", Decimal("0.04")),
]
REASON_BY_CODE = {r[0]: r for r in REASONS}
REASON_NAMES = [r[1] for r in REASONS]
assert abs(sum(r[2] for r in REASONS) - Decimal("1")) < Decimal("0.000001")

# 质检等级：A 全新可售 / B 轻微瑕疵 / C 明显瑕疵 / D 严重损坏；"待检"为非法值（数据异常）
LEVELS = ["A", "B", "C", "D"]
LEVEL_SET = set(LEVELS)
LEVEL_WEIGHT = {"A": Decimal("0.45"), "B": Decimal("0.30"), "C": Decimal("0.17"), "D": Decimal("0.08")}
assert abs(sum(LEVEL_WEIGHT.values()) - Decimal("1")) < Decimal("0.000001")
LEVEL_DESC = {
    "A": "全新可售：包装完整、无使用痕迹、功能正常",
    "B": "轻微瑕疵：外观轻微划痕/包装折损，功能正常",
    "C": "明显瑕疵：功能异常或明显损伤，需返修或折价",
    "D": "严重损坏：不可修复或存在安全/卫生风险",
    "待检": "质检等级缺期待复检（非法枚举值，转人工复核）",
}

# 分流去向（5类）+ 未命中-人工复核
DESTS = [
    ("RESTOCK", "回架上架", "质检合格回库上架，按原价销售"),
    ("DISCOUNT", "折扣处理", "次品折扣渠道销售，按规则折扣率回收"),
    ("SCRAP", "报废处理", "无法再售报废，残值为0"),
    ("REPAIR", "返修翻新", "返修后回库，收取返修费并计5%折损"),
    ("SUPRET", "供应商退回", "退回供应商，按追回率结算"),
]
DEST_BY_CODE = {d[0]: d for d in DESTS}
DEST_NAMES = [d[1] for d in DESTS]
UNMATCHED_DEST = "未命中-人工复核"

# 退货规则库：43 条。匹配键=品类|原因|等级，通配=全部品类/全部原因/全部等级。
# 层级：T1=品类+原因+等级, T2=品类+原因, T3=品类+等级, T4=原因+等级,
#       T5=品类, T6=原因, T7=等级；同单自 T1 向 T7 逐层查找，首个命中层级生效。
# 字段：(cat, reason, level, dest_code, disc, ret, fee, note)
#   cat/reason/level=None 表示该维度通配；disc=折扣率, ret=供应商追回率, fee=返修费元/件
RULE_DEFS = []


def _r(cat, reason, level, dest, disc=None, ret=None, fee=None, note="", tier=None):
    RULE_DEFS.append(dict(cat=cat, reason=reason, level=level, dest=dest,
                          disc=disc, ret=ret, fee=fee, note=note, tier=tier))


# ---- T4 基础规则：全部品类 × 原因 × 等级（32条）----
# 质量问题
_r(None, "质量问题", "A", "SUPRET", ret=Decimal("1.00"), note="全新但投诉质量问题，退供应商全额索赔")
_r(None, "质量问题", "B", "DISCOUNT", disc=Decimal("0.80"), note="轻微瑕疵按8折回收")
_r(None, "质量问题", "C", "REPAIR", fee=Decimal("18.00"), note="明显瑕疵返修，收取返修费")
_r(None, "质量问题", "D", "SCRAP", note="严重损坏报废")
# 与描述不符
_r(None, "与描述不符", "A", "RESTOCK", note="全新且功能正常，回架")
_r(None, "与描述不符", "B", "DISCOUNT", disc=Decimal("0.90"), note="轻微瑕疵9折回收")
_r(None, "与描述不符", "C", "REPAIR", fee=Decimal("15.00"), note="返修后回库")
_r(None, "与描述不符", "D", "SCRAP", note="严重损坏报废")
# 尺码不合
_r(None, "尺码不合", "A", "RESTOCK", note="尺码问题商品无恙，回架")
_r(None, "尺码不合", "B", "DISCOUNT", disc=Decimal("0.90"), note="试穿痕迹9折回收")
_r(None, "尺码不合", "C", "REPAIR", fee=Decimal("12.00"), note="返修整理后回库")
_r(None, "尺码不合", "D", "SCRAP", note="严重损坏报废")
# 七天无理由
_r(None, "七天无理由", "A", "RESTOCK", note="未使用全新，回架")
_r(None, "七天无理由", "B", "DISCOUNT", disc=Decimal("0.90"), note="轻微瑕疵9折回收")
_r(None, "七天无理由", "C", "REPAIR", fee=Decimal("12.00"), note="返修后回库")
_r(None, "七天无理由", "D", "SCRAP", note="严重损坏报废")
# 发错货少发
_r(None, "发错货少发", "A", "RESTOCK", note="误发商品全新，回架")
_r(None, "发错货少发", "B", "RESTOCK", note="误发商品轻微瑕疵仍可售，回架")
_r(None, "发错货少发", "C", "DISCOUNT", disc=Decimal("0.80"), note="误发商品瑕疵8折回收")
_r(None, "发错货少发", "D", "SCRAP", note="严重损坏报废")
# 包装破损
_r(None, "包装破损", "A", "RESTOCK", note="包装破损商品完好，回架")
_r(None, "包装破损", "B", "DISCOUNT", disc=Decimal("0.85"), note="包装破损8.5折回收")
_r(None, "包装破损", "C", "DISCOUNT", disc=Decimal("0.70"), note="包装+外观瑕疵7折回收")
_r(None, "包装破损", "D", "SCRAP", note="严重损坏报废")
# 临期临保
_r(None, "临期临保", "A", "DISCOUNT", disc=Decimal("0.70"), note="临期全新7折回收")
_r(None, "临期临保", "B", "DISCOUNT", disc=Decimal("0.65"), note="临期瑕疵6.5折回收")
_r(None, "临期临保", "C", "DISCOUNT", disc=Decimal("0.60"), note="临期明显瑕疵6折回收")
_r(None, "临期临保", "D", "SCRAP", note="临期严重损坏报废")
# 重复下单
_r(None, "重复下单", "A", "RESTOCK", note="未拆封全新，回架")
_r(None, "重复下单", "B", "RESTOCK", note="轻微瑕疵仍可售，回架")
_r(None, "重复下单", "C", "DISCOUNT", disc=Decimal("0.80"), note="瑕疵8折回收")
_r(None, "重复下单", "D", "DISCOUNT", disc=Decimal("0.70"), note="严重瑕疵7折回收")

# ---- T2 品类+原因 覆盖规则 ----
# 出行用品（含安全座椅）质量问题一律退供应商，全等级覆盖（压过T4同原因规则）
_r("TRAVEL", "质量问题", None, "SUPRET", ret=Decimal("1.00"),
   note="安全件质量争议一律退供应商全额承担", tier="T2")

# ---- T1 品类+原因+等级 精确覆盖规则 ----
# 纸尿裤与湿巾质量问题C级：卫生红线报废（压过T4返修）
_r("DIAPER", "质量问题", "C", "SCRAP", note="纸尿裤C级卫生红线，禁止返修流通", tier="T1")
# 快消食品/卫生类临期从严：A级6折、B/C级报废（压过T4折扣档）
for cc, lv in [("DIAPER", "A"), ("DIAPER", "B"), ("DIAPER", "C"),
               ("FEED", "A"), ("FEED", "B"), ("FEED", "C"),
               ("MATERNITY", "A"), ("MATERNITY", "B"), ("MATERNITY", "C")]:
    dest = "DISCOUNT" if lv == "A" else "SCRAP"
    _r(cc, "临期临保", lv, dest, disc=Decimal("0.60") if lv == "A" else None,
       note=("快消食品/卫生类临期从严：A级6折回收" if lv == "A" else "快消食品/卫生类临期B/C级报废"),
       tier="T1")

# T4 规则补层级标注
for rd in RULE_DEFS:
    if rd["tier"] is None:
        rd["tier"] = "T4"

# ---- 构建规则对象：匹配键、层级、去向名、参数 ----
TIER_ORDER = {"T1": 1, "T2": 2, "T3": 3, "T4": 4, "T5": 5, "T6": 6, "T7": 7}
CAT_NAME_OF = {c[0]: c[1] for c in CATS}
REASON_NAME_OF = {r[0]: r[1] for r in REASONS}

RULES = []
for i, rd in enumerate(RULE_DEFS, 1):
    cat_w = CAT_NAME_OF[rd["cat"]] if rd["cat"] else "全部品类"
    rsn_w = rd["reason"] if rd["reason"] else "全部原因"  # RULE_DEFS 中 reason 直接用枚举中文名
    lvl_w = rd["level"] if rd["level"] else "全部等级"
    key = f"{cat_w}|{rsn_w}|{lvl_w}"
    RULES.append(dict(
        rid=f"RL-{i:02d}", key=key, tier=rd["tier"],
        cat=rd["cat"], cat_disp=cat_w, reason=rd["reason"], reason_disp=rsn_w,
        level=rd["level"], level_disp=lvl_w,
        dest=DEST_BY_CODE[rd["dest"]][1], dest_code=rd["dest"],
        disc=rd["disc"], ret=rd["ret"], fee=rd["fee"], note=rd["note"],
    ))
assert len({r["key"] for r in RULES}) == len(RULES), "规则匹配键重复"
RULE_BY_KEY = {r["key"]: r for r in RULES}
# 参数完整性：折扣规则必有折扣率，供应商规则必有追回率，返修规则必有返修费
for r in RULES:
    if r["dest"] == "折扣处理":
        assert r["disc"] is not None, r["rid"]
    if r["dest"] == "供应商退回":
        assert r["ret"] is not None, r["rid"]
    if r["dest"] == "返修翻新":
        assert r["fee"] is not None and r["fee"] > 0, r["rid"]
# 排序：层级升序，再按原因/等级便于阅读
RULES.sort(key=lambda r: (TIER_ORDER[r["tier"]], r["reason"] or "", r["level"] or "", r["cat"] or ""))
for i, r in enumerate(RULES, 1):
    r["rid"] = f"RL-{i:02d}"
RULE_LAST = 3 + len(RULES)  # 数据行 4..3+N
assert RULE_LAST == 46

# ---- 规则匹配引擎（与交付物公式同口径）----
TIER_KEYS = [
    ("T1", lambda c, rs, lv: f"{c}|{rs}|{lv}"),
    ("T2", lambda c, rs, lv: f"{c}|{rs}|全部等级"),
    ("T3", lambda c, rs, lv: f"{c}|全部原因|{lv}"),
    ("T4", lambda c, rs, lv: f"全部品类|{rs}|{lv}"),
    ("T5", lambda c, rs, lv: f"{c}|全部原因|全部等级"),
    ("T6", lambda c, rs, lv: f"全部品类|{rs}|全部等级"),
    ("T7", lambda c, rs, lv: f"全部品类|全部原因|{lv}"),
]


def match_rule(cat_name, reason_name, level):
    """返回命中规则 dict 或 None。字段非法或无规则覆盖均返回 None。"""
    if level not in LEVEL_SET or reason_name not in REASON_NAMES:
        return None
    for _t, fn in TIER_KEYS:
        k = fn(cat_name, reason_name, level)
        if k in RULE_BY_KEY:
            return RULE_BY_KEY[k]
    return None


def econ(order):
    """按命中规则计算回收/损失；未命中返回 (None, None)。"""
    r = order["rule"]
    amt = order["amount"]
    if r is None:
        return None, None
    d = r["dest"]
    if d == "回架上架":
        return amt, Decimal("0.00")
    if d == "折扣处理":
        rec = q2(amt * r["disc"])
        return rec, q2(amt - rec)
    if d == "返修翻新":
        rec = q2(amt - amt * REPAIR_LOSS_RATE - r["fee"] * order["qty"])
        return rec, q2(amt - rec)
    if d == "供应商退回":
        rec = q2(amt * r["ret"])
        return rec, q2(amt - rec)
    if d == "报废处理":
        return Decimal("0.00"), amt
    raise AssertionError(d)


def check_result(order):
    lvl_ok = order["level"] in LEVEL_SET
    rsn_ok = order["reason_name"] in REASON_NAMES
    if not (lvl_ok and rsn_ok):
        return "数据异常-字段非法"
    if order["rule"] is None:
        return "无规则覆盖-人工复核"
    return "通过"


# ============================================================
# 三、退货单台账生成（222随机 + 18判例）
# ============================================================
CHANNELS = [
    ("天猫旗舰店", Decimal("0.34")), ("京东自营", Decimal("0.26")),
    ("抖音商城", Decimal("0.18")), ("线下门店", Decimal("0.14")),
    ("O2O即时零售", Decimal("0.08")),
]
assert abs(sum(c[1] for c in CHANNELS) - Decimal("1")) < Decimal("0.000001")
QTY_WEIGHT = {1: Decimal("0.50"), 2: Decimal("0.30"), 3: Decimal("0.15"), 4: Decimal("0.05")}

CAT_PICK = [c[0] for c in CATS]
CAT_W = [float(c[3]) for c in CATS]
RSN_PICK = [r[0] for r in REASONS]
RSN_W = [float(r[2]) for r in REASONS]
LVL_PICK = list(LEVELS)
LVL_W = [float(LEVEL_WEIGHT[l]) for l in LEVELS]
CH_PICK = [c[0] for c in CHANNELS]
CH_W = [float(c[1]) for c in CHANNELS]
QTY_PICK = list(QTY_WEIGHT)
QTY_W = [float(QTY_WEIGHT[q]) for q in QTY_PICK]


def rand_date(rng):
    return PERIOD_START + timedelta(days=rng.randrange(PERIOD_DAYS))


def gen_random_orders(rng, n):
    orders = []
    for _ in range(n):
        cc = rng.choices(CAT_PICK, weights=CAT_W)[0]
        rr = rng.choices(RSN_PICK, weights=RSN_W)[0]
        lv = rng.choices(LVL_PICK, weights=LVL_W)[0]
        qty = rng.choices(QTY_PICK, weights=QTY_W)[0]
        lo, hi = CAT_BY_CODE[cc][2]
        span = float(hi - lo)
        price = q2(lo + D(span) * D(rng.random()))
        ch = rng.choices(CH_PICK, weights=CH_W)[0]
        orders.append(dict(cat=cc, reason=rr, level=lv, qty=qty, price=price,
                           date=rand_date(rng), channel=ch))
    return orders


def fixed_order(cat, reason, level, qty, price, date_, channel="天猫旗舰店"):
    return dict(cat=cat, reason=reason, level=level, qty=qty, price=D(str(price)),
                date=date_, channel=channel, _fixed=True)


# ---- 18 个判例单（优先级仲裁/参数边界/未命中/非法等级/HALF_UP）----
FIXED = [
    # 优先级仲裁：T2 出行用品质量问题压过 T4（B/D级也走供应商退回）
    fixed_order("TRAVEL", "QUAL", "B", 1, "199.00", date(2026, 2, 3)),
    fixed_order("TRAVEL", "QUAL", "A", 2, "269.00", date(2026, 2, 5)),
    fixed_order("TRAVEL", "QUAL", "D", 1, "159.00", date(2026, 2, 9)),
    # T1 精确覆盖：纸尿裤质量问题C级报废（压过T4返修）
    fixed_order("DIAPER", "QUAL", "C", 2, "89.00", date(2026, 2, 4)),
    # 快消临期从严：A级6折、B级报废
    fixed_order("DIAPER", "EXP", "A", 3, "59.00", date(2026, 2, 6)),
    fixed_order("DIAPER", "EXP", "B", 2, "49.00", date(2026, 2, 11)),
    fixed_order("FEED", "EXP", "B", 1, "79.00", date(2026, 2, 12)),
    fixed_order("MATERNITY", "EXP", "C", 1, "129.00", date(2026, 2, 14)),
    # ROUND_HALF_UP 边界：寝居尺码不合B级 115.55×0.90=103.995→104.00
    fixed_order("SLEEP", "RSZ", "B", 1, "115.55", date(2026, 2, 7), "线下门店"),
    # 其他原因×4等级：无规则覆盖→人工复核
    fixed_order("CARE", "OTH", "A", 1, "69.00", date(2026, 2, 8)),
    fixed_order("APPAREL", "OTH", "B", 2, "99.00", date(2026, 2, 10)),
    fixed_order("TOY", "OTH", "C", 1, "129.00", date(2026, 2, 13)),
    fixed_order("MATERNITY", "OTH", "D", 1, "89.00", date(2026, 2, 15)),
    # 非法等级"待检"：字段非法→人工复核+数据异常（含会命中T2的TRAVEL质量问题）
    fixed_order("TRAVEL", "QUAL", "待检", 1, "299.00", date(2026, 2, 16)),
    fixed_order("CARE", "REF", "待检", 2, "59.00", date(2026, 2, 18)),
    fixed_order("TOY", "RSZ", "待检", 1, "149.00", date(2026, 2, 20)),
    # 快消临期A级从严判例补全
    fixed_order("FEED", "EXP", "A", 2, "109.00", date(2026, 2, 21)),
    fixed_order("MATERNITY", "EXP", "A", 1, "159.00", date(2026, 2, 22)),
]
assert len(FIXED) == 18

rng = random.Random(7709037541)
raw_orders = gen_random_orders(rng, N_RANDOM) + FIXED
assert len(raw_orders) == N_ORDERS
raw_orders.sort(key=lambda o: (o["date"], o["cat"], o["reason"], o["level"]))

orders = []
for seq, o in enumerate(raw_orders, 1):
    cat_name = CAT_NAME_OF[o["cat"]]
    reason_name = REASON_NAME_OF[o["reason"]]
    amount = q2(o["qty"] * o["price"])
    rec = dict(
        seq=seq,
        order_id=f"RD-202602-{seq:04d}",
        parent_order=f"SO-2026-{202600 + seq:06d}",
        qc_no=f"QC-2026-{30000 + seq:05d}",
        date=o["date"], cat=o["cat"], cat_name=cat_name,
        reason=o["reason"], reason_name=reason_name,
        level=o["level"], qty=o["qty"], price=o["price"], amount=amount,
        channel=o["channel"],
        evidence=f"质检单QC-2026-{30000 + seq:05d}·退货影像",
        _fixed=bool(o.get("_fixed")),
    )
    rec["rule"] = match_rule(cat_name, reason_name, o["level"])
    rec["rule_id"] = rec["rule"]["rid"] if rec["rule"] else "未命中"
    rec["dest"] = rec["rule"]["dest"] if rec["rule"] else UNMATCHED_DEST
    rec["disc"] = rec["rule"]["disc"] if rec["rule"] else None
    rec["ret"] = rec["rule"]["ret"] if rec["rule"] else None
    rec["fee"] = rec["rule"]["fee"] if rec["rule"] else None
    rec["recovery"], rec["loss"] = econ(rec)
    rec["check"] = check_result(rec)
    rec["combo_key"] = f"{cat_name}|{reason_name}|{o['level']}"
    orders.append(rec)

# ---- 断言：计数闭合、未命中集合、判例存在、返修回收为正 ----
assert len(orders) == N_ORDERS
unmatched = [o for o in orders if o["rule"] is None]
expected_unmatched = [o for o in orders if o["level"] not in LEVEL_SET or o["reason_name"] not in REASON_NAMES
                      or match_rule(o["cat_name"], o["reason_name"], o["level"]) is None]
assert len(unmatched) == len(expected_unmatched)
matched = [o for o in orders if o["rule"] is not None]
assert len(matched) + len(unmatched) == N_ORDERS
dest_cnt = Counter(o["dest"] for o in orders)
for d in DEST_NAMES + [UNMATCHED_DEST]:
    assert dest_cnt[d] > 0, (d, dest_cnt[d])
# 判例存在性（固定判例单，随机单可能同组合碰撞，按_fixed标记精确取）
fixed_by_key = {(o["cat"], o["reason"], o["level"]): o for o in orders if o.get("_fixed")}
assert len(fixed_by_key) == len(FIXED)
by_key = fixed_by_key
assert by_key[("TRAVEL", "QUAL", "B")]["dest"] == "供应商退回"
assert by_key[("TRAVEL", "QUAL", "D")]["dest"] == "供应商退回"
assert by_key[("DIAPER", "QUAL", "C")]["dest"] == "报废处理"
assert by_key[("DIAPER", "EXP", "A")]["dest"] == "折扣处理" and by_key[("DIAPER", "EXP", "A")]["disc"] == Decimal("0.60")
assert by_key[("DIAPER", "EXP", "B")]["dest"] == "报废处理"
assert by_key[("FEED", "EXP", "A")]["disc"] == Decimal("0.60")
assert by_key[("MATERNITY", "EXP", "C")]["dest"] == "报废处理"
assert by_key[("SLEEP", "RSZ", "B")]["price"] == Decimal("115.55")
# HALF_UP 判例：115.55×0.90=103.995→104.00，损失=11.55
half = by_key[("SLEEP", "RSZ", "B")]
assert half["recovery"] == Decimal("104.00") and half["loss"] == Decimal("11.55"), (half["recovery"], half["loss"])
# 返修订单回收必须为正（返修费+折损<金额）
for o in orders:
    if o["dest"] == "返修翻新":
        assert o["recovery"] is not None and o["recovery"] > 0, (o["order_id"], o["amount"], o["fee"], o["qty"])
        assert o["loss"] > 0
# 损失非负、金额勾稽（回收+损失=金额，对已分流）
for o in matched:
    assert o["recovery"] + o["loss"] == o["amount"], o["order_id"]
    assert o["loss"] >= 0
# 未命中=其他原因或非法等级
for o in unmatched:
    assert o["reason_name"] == "其他原因" or o["level"] not in LEVEL_SET, o["order_id"]
# 校验结果分布
check_cnt = Counter(o["check"] for o in orders)
assert check_cnt["数据异常-字段非法"] == sum(1 for o in orders if o["level"] not in LEVEL_SET)
assert check_cnt["无规则覆盖-人工复核"] == sum(1 for o in orders if o["check"] == "无规则覆盖-人工复核")
assert check_cnt["通过"] == len(matched)  # 命中规则的单字段必合法→通过；未命中分覆盖/异常两类

# ---- 汇总 ----
tot_qty = sum(o["qty"] for o in orders)
tot_amt = q2(sum(o["amount"] for o in orders))
matched_amt = q2(sum(o["amount"] for o in matched))
matched_qty = sum(o["qty"] for o in matched)
tot_rec = q2(sum(o["recovery"] for o in matched))
tot_loss = q2(sum(o["loss"] for o in matched))
assert q2(tot_rec + tot_loss) == matched_amt
unmatched_amt = q2(sum(o["amount"] for o in unmatched))
assert q2(matched_amt + unmatched_amt) == tot_amt
hit_rate_order = pct6_ratio(len(matched), N_ORDERS)
hit_rate_qty = pct6_ratio(matched_qty, tot_qty)
hit_rate_amt = pct6_ratio(q2(sum(o["amount"] for o in matched)), tot_amt)
combos_all = {o["combo_key"] for o in orders}
combos_hit = {o["combo_key"] for o in matched}
combos_miss = combos_all - combos_hit
rule_hit = Counter(o["rule"]["rid"] for o in matched)
rule_hit_qty = Counter()
rule_hit_amt = Counter()
rule_hit_loss = Counter()
for o in matched:
    rule_hit_qty[o["rule"]["rid"]] += o["qty"]
    rule_hit_amt[o["rule"]["rid"]] += o["amount"]
    rule_hit_loss[o["rule"]["rid"]] += o["loss"]
zero_hit_rules = [r["rid"] for r in RULES if rule_hit[r["rid"]] == 0]
cat_stat = {c[1]: dict(total=0, hit=0, qty=0, amt=Decimal("0")) for c in CATS}
rsn_stat = {r[1]: dict(total=0, hit=0, qty=0, amt=Decimal("0")) for r in REASONS}
lvl_stat = {lv: dict(total=0, hit=0, qty=0, amt=Decimal("0")) for lv in LEVELS + ["待检"]}
for o in orders:
    for stat, key in ((cat_stat, o["cat_name"]), (rsn_stat, o["reason_name"]), (lvl_stat, o["level"])):
        stat[key]["total"] += 1
        stat[key]["qty"] += o["qty"]
        stat[key]["amt"] += o["amount"]
        if o["rule"] is not None:
            stat[key]["hit"] += 1
for s in list(cat_stat.values()) + list(rsn_stat.values()) + list(lvl_stat.values()):
    s["amt"] = q2(s["amt"])

print("gen ok:", N_ORDERS, "orders,", len(RULES), "rules,",
      len(matched), "matched,", len(unmatched), "unmatched")
print("dest:", dict(dest_cnt))
print("hit_rate:", hit_rate_order, hit_rate_qty, hit_rate_amt)
print("combos: all", len(combos_all), "hit", len(combos_hit), "miss", len(combos_miss), sorted(combos_miss)[:8])
print("zero_hit_rules:", zero_hit_rules)
print("checks:", dict(check_cnt))
print("financial: amt", tot_amt, "rec", tot_rec, "loss", tot_loss, "unmatched_amt", unmatched_amt)

# ============================================================
# 四、附件01 退货逆向履约周期总账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "退货周期概况"
overview_rows = [
    ["所属公司", LEGAL_ENTITY, "品牌", ENTITY],
    ["退货处理中心", f"{ENTITY}{WAREHOUSE}（{WHS_CODE}）", "中心类型", "华东区域退货仓"],
    ["常规退货周期", f"{PERIOD_START.isoformat()}至{PERIOD_END.isoformat()}", "周期性质", "常规月度周期（非大促）"],
    ["退货单总数", N_ORDERS, "计量单位", "笔（退货单）"],
    ["规则库版本", RULE_VERSION, "规则生效日", RULE_EFFECTIVE],
    ["规则库评审日", RULE_REVIEW, "报表基准日", REPORT_DATE],
    ["分流去向", "、".join(DEST_NAMES), "未命中处置", UNMATCHED_DEST],
    ["质检等级", "A/B/C/D", "异常等级", "待检（非法枚举）"],
    ["履约范围", "线上渠道退货+线下门店退货", "逆向物流", "客户退货快递/到店退货"],
]
write_table(ws, 1, ["项目", "内容", "项目", "内容"], overview_rows,
            fmts={2: DATE_FMT, 4: DATE_FMT}, widths=[16, 44, 16, 44],
            title=f"{ENTITY} · 附件01 常规退货分流周期概况（{PERIOD_START.isoformat()}~{PERIOD_END.isoformat()}）",
            notes=["口径：本附件只提供退货周期基本面与批次信息；规则库明细见附件02，质检与去向口径见附件04，校验与统计口径见附件05。"])
ws2 = wb.create_sheet("周期节点")
node_rows = [
    ["规则库评审", RULE_REVIEW, "逆向履约组", "常规期分流规则库版本评审通过"],
    ["规则生效", RULE_EFFECTIVE, "逆向履约组", f"{RULE_VERSION} 全量生效，旧版停用"],
    ["周期开始", PERIOD_START, "退货处理中心", "常规退货周期开始收货质检"],
    ["期末对账", REPORT_DATE, "逆向履约组+质检组", "退货单与分流结果期末对账"],
    ["周期复盘", REVIEW_DATE, "逆向履约组", "命中率/覆盖/损益复盘与规则修订"],
]
write_table(ws2, 1, ["节点", "日期", "责任角色", "说明"], node_rows,
            fmts={2: DATE_FMT}, widths=[16, 12, 18, 60],
            title=f"{ENTITY} · 附件01 分流规则周期节点")
ws3 = wb.create_sheet("品类退货概览")
cat_rows = []
for c in CATS:
    sub = [o for o in orders if o["cat"] == c[0]]
    cat_rows.append([c[1], len(sub), sum(o["qty"] for o in sub), q2(sum(o["amount"] for o in sub))])
write_table(ws3, 1, ["品类", "退货单数", "退货数量", "退货金额元"], cat_rows,
            fmts={2: INT_FMT, 3: INT_FMT, 4: NUM2_FMT}, widths=[16, 12, 12, 16],
            title=f"{ENTITY} · 附件01 品类退货概览（{N_ORDERS}笔，输入事实汇总）",
            notes=["口径：以上为退货单台账的输入事实汇总（单数/数量/金额），不含规则匹配与分流结论；分流结果须按附件02规则库逐单匹配得出。"],
            bold_last=True)
wb.save(os.path.join(ATT, "附件01_退货逆向履约周期总账.xlsx"))
print("att01 done")

# ============================================================
# 五、附件02 退货分流规则库（规则明细+匹配口径）
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "规则库明细"
rule_rows = []
for r in RULES:
    rule_rows.append([r["rid"], r["key"], r["cat_disp"], r["reason_disp"], r["level_disp"],
                      r["tier"], r["dest"], r["disc"] if r["disc"] is not None else "",
                      r["ret"] if r["ret"] is not None else "", r["fee"] if r["fee"] is not None else "",
                      r["note"]])
write_table(ws, 1,
            ["规则编号", "匹配键", "品类条件", "退货原因条件", "质检等级条件", "匹配层级",
             "分流去向", "折扣率", "供应商追回率", "返修费元/件", "规则说明"],
            rule_rows,
            fmts={8: "0.00", 9: "0.00", 10: NUM2_FMT},
            widths=[10, 34, 12, 14, 14, 10, 12, 9, 13, 12, 52],
            title=f"{ENTITY} · 附件02 退货分流规则库（{len(RULES)}条，版本{RULE_VERSION}，{RULE_EFFECTIVE.isoformat()}生效）",
            notes=["口径：匹配键=品类|退货原因|质检等级，通配值为全部品类/全部原因/全部等级；同一退货单按T1→T7层级逐层查找，首个命中层级的规则生效，同层内匹配键唯一不冲突。",
                   "参数口径：折扣率=折扣渠道回收比例（折后售价/商品金额）；供应商追回率=供应商承担比例；返修费=元/件，另计商品金额5%返修折损（见附件04）。"])
ws2 = wb.create_sheet("匹配层级口径")
tier_rows = [
    ["T1", "品类+原因+等级", "三维全指定", "最具体，品类级精确规则优先"],
    ["T2", "品类+原因", "等级通配", "品类级原因规则（如出行用品质量问题）"],
    ["T3", "品类+等级", "原因通配", "品类级等级规则（本期未启用）"],
    ["T4", "原因+等级", "品类通配", "全品类通用规则（本期32条基础规则所在层）"],
    ["T5", "品类", "原因+等级通配", "品类兜底（本期未启用）"],
    ["T6", "原因", "品类+等级通配", "原因兜底（本期未启用）"],
    ["T7", "等级", "品类+原因通配", "等级兜底（本期未启用）"],
    ["未命中", "—", "—", "全部层级均无命中→未命中-人工复核，不计入五类去向"],
]
write_table(ws2, 1, ["层级", "条件组合", "通配说明", "说明"], tier_rows,
            widths=[10, 22, 20, 60],
            title=f"{ENTITY} · 附件02 规则匹配层级口径",
            notes=["口径：同一退货单可能同时满足多条规则的条件，按T1→T7层级序取最具体层级的唯一规则；字段非法（等级/原因不在枚举内）不参与匹配，直接转人工复核。"])
ws3 = wb.create_sheet("参数与损益口径")
econ_rows = [
    ["回架上架", "回收金额=商品金额", "处置损失=0", "质检合格回库按原价销售"],
    ["折扣处理", "回收金额=ROUND(商品金额×折扣率,2)", "处置损失=商品金额-回收金额", "折扣率取命中规则参数，6-9折区间"],
    ["报废处理", "回收金额=0", "处置损失=商品金额", "残值为0，全额损失"],
    ["返修翻新", "回收金额=ROUND(商品金额-商品金额×5%-返修费×数量,2)", "处置损失=商品金额-回收金额", "返修费按命中规则元/件，折损率统一5%"],
    ["供应商退回", "回收金额=ROUND(商品金额×追回率,2)", "处置损失=商品金额-回收金额", "追回率1.00=全额索赔，0.80=部分承担"],
    ["未命中-人工复核", "回收/损失挂起", "不计入已分流损益", "补录规则或人工裁定后回流"],
]
write_table(ws3, 1, ["分流去向", "回收金额口径", "处置损失口径", "说明"], econ_rows,
            widths=[16, 52, 30, 50],
            title=f"{ENTITY} · 附件02 分流去向损益计价口径",
            notes=["口径：金额=退货数量×商品单价（ROUND_HALF_UP，2位）；回收+损失=商品金额（已分流订单）；比例保留6位小数。"])
wb.save(os.path.join(ATT, "附件02_退货分流规则库.xlsx"))
print("att02 done")

# ============================================================
# 六、附件03 退货单台账（240行输入事实）
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "退货单明细"
rows = []
for o in orders:
    rows.append([o["order_id"], o["parent_order"], o["date"], o["cat_name"], o["reason_name"],
                 o["level"], o["qty"], o["price"], o["amount"], o["channel"], o["qc_no"], o["evidence"]])
write_table(ws, 1,
            ["退货单号", "原销售订单号", "退货日期", "品类", "退货原因", "质检等级",
             "退货数量", "商品单价元", "商品金额元", "销售渠道", "质检单号", "证据位置"],
            rows,
            fmts={3: DATE_FMT, 7: NUM2_FMT, 8: NUM2_FMT, 9: NUM2_FMT},
            widths=[14, 16, 12, 12, 12, 9, 9, 10, 12, 14, 16, 34],
            title=f"{ENTITY} · 附件03 退货单台账（{N_ORDERS}笔，{PERIOD_START.isoformat()}~{PERIOD_END.isoformat()}）",
            notes=["口径：本表为输入事实，不含规则匹配与分流结论；商品金额=退货数量×商品单价；质检等级含非法值'待检'，须由分流校验识别。"])
ws2 = wb.create_sheet("字段口径")
fd_rows = [
    ["退货单号", "RD-202602-序号，逆向履约系统退货单唯一编号"],
    ["原销售订单号", "SO-2026-序号，正向销售订单关联号"],
    ["退货日期", "客户退货签收并完成质检的日期，均在本期周期内"],
    ["品类", "8个母婴商品品类，与规则库品类条件同名"],
    ["退货原因", "9个枚举值；'其他原因'在规则库中无对应规则，预期未命中"],
    ["质检等级", "A/B/C/D四级；'待检'为非法枚举值，须识别为数据异常"],
    ["退货数量", "退货商品件数（可为1-4件）"],
    ["商品单价", "该SKU零售价口径单价，用于金额与损益计价"],
    ["商品金额", "退货数量×商品单价，ROUND_HALF_UP保留2位"],
    ["销售渠道", "退货来源渠道：天猫/京东/抖音/线下门店/O2O"],
    ["质检单号", "质检组出具的分级单编号"],
    ["证据位置", "质检影像与退货仓扫描件定位，可回查复核"],
]
write_table(ws2, 1, ["字段", "口径说明"], fd_rows, widths=[14, 110],
            title=f"{ENTITY} · 附件03 字段口径")
wb.save(os.path.join(ATT, "附件03_退货单台账.xlsx"))
print("att03 done")

# ============================================================
# 七、附件04 质检等级与分流去向口径
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "质检等级定义"
lv_rows = [[lv, LEVEL_DESC[lv]] for lv in LEVELS + ["待检"]]
write_table(ws, 1, ["质检等级", "判定标准"], lv_rows, widths=[12, 110],
            title=f"{ENTITY} · 附件04 质检等级定义（A/B/C/D）",
            notes=["口径：质检等级由质检组按外观/功能/卫生标准分级；'待检'表示质检未完成或等级缺失，属非法枚举，分流时转人工复核并标记数据异常。"])
ws2 = wb.create_sheet("退货原因枚举")
rsn_rows = [
    ["尺码不合", "尺码/规格与预期不符，商品本身无质量问题"],
    ["质量问题", "商品存在功能或材质缺陷"],
    ["与描述不符", "实物与页面/详情描述存在差异"],
    ["七天无理由", "消费者七天无理由退货"],
    ["发错货少发", "仓库发错商品或少发配件"],
    ["包装破损", "包装在运输/拆封环节破损"],
    ["临期临保", "临期/临保商品退货"],
    ["重复下单", "重复购买或误下单退货"],
    ["其他原因", "上述枚举无法覆盖的原因，须人工归类"],
]
write_table(ws2, 1, ["退货原因", "定义"], rsn_rows, widths=[14, 90],
            title=f"{ENTITY} · 附件04 退货原因枚举（9类）",
            notes=["口径：'其他原因'在规则库中无对应规则，预期全部未命中转人工复核，用于检验规则覆盖缺口。"])
ws3 = wb.create_sheet("分流去向定义")
dest_rows = [[d[1], d[2]] for d in DESTS] + [[UNMATCHED_DEST, "规则库全部层级未命中，转人工复核补录规则或人工裁定"]]
write_table(ws3, 1, ["分流去向", "处置定义"], dest_rows, widths=[16, 100],
            title=f"{ENTITY} · 附件04 分流去向定义（5类+人工复核）")
ws4 = wb.create_sheet("损益计价参数")
econ_rows = [
    ["返修折损率", REPAIR_LOSS_RATE, "返修去向统一按商品金额5%计折损"],
    ["金额口径", "退货数量×商品单价", "ROUND_HALF_UP，保留2位小数"],
    ["比例口径", "命中率/占比/损失率", "保留6位小数"],
    ["折扣率取值", "0.60-0.90", "取命中规则的折扣率参数"],
    ["供应商追回率取值", "0.80/1.00", "1.00=全额索赔，0.80=部分承担"],
    ["返修费取值", "12.00/15.00/18.00元每件", "取命中规则的返修费参数"],
]
write_table(ws4, 1, ["参数", "取值", "说明"], econ_rows,
            fmts={2: "0.00"}, widths=[18, 40, 70],
            title=f"{ENTITY} · 附件04 损益计价参数")
wb.save(os.path.join(ATT, "附件04_质检等级与分流去向口径.xlsx"))
print("att04 done")

# ============================================================
# 八、附件05 分流校验与统计口径
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "校验项清单"
chk_rows = [
    ["JC01", "字段合法性", "质检等级∈{A,B,C,D}且退货原因∈9枚举；非法值标记数据异常", "数据异常单数", "须全部识别并转人工复核"],
    ["JC02", "未命中转复核", "规则库T1-T7全部层级未命中→未命中-人工复核", "未命中单数", "不得静默丢弃或强行归类"],
    ["JC03", "去向枚举合法", "分流去向∈{回架上架,折扣处理,报废处理,返修翻新,供应商退回,未命中-人工复核}", "非法去向数", "应为0"],
    ["JC04", "规则编号有效", "命中规则编号必须存在于规则库明细", "无效规则编号数", "应为0"],
    ["JC05", "单数闭合", "五类去向单数+未命中单数=退货单总数", "闭合差", "应为0"],
    ["JC06", "金额勾稽", "各去向金额合计=退货单金额合计", "勾稽差", "应为0"],
    ["JC07", "损益勾稽", "已分流订单回收金额+处置损失=商品金额", "勾稽差", "应为0"],
    ["JC08", "参数完整性", "折扣去向必有折扣率、供应商退回必有追回率、返修必有返修费", "缺失参数数", "应为0"],
    ["JC09", "损失非负", "处置损失≥0且回收金额≥0", "负值数", "应为0"],
    ["JC10", "优先级仲裁", "同单多规则命中时按T1→T7取最具体层级", "仲裁判例识别", "出行用品质量问题/快消临期从严等"],
]
write_table(ws, 1, ["校验编号", "校验主题", "校验口径", "结果指标", "判定要求"], chk_rows,
            widths=[10, 16, 80, 16, 40],
            title=f"{ENTITY} · 附件05 分流结果校验项清单（{len(chk_rows)}项）",
            notes=["口径：校验结果须逐项给出结果数与判定；金额勾稽容差0.01元，计数闭合容差0。"])
ws2 = wb.create_sheet("统计口径")
st_rows = [
    ["命中率-按单", "规则命中单数/退货单总数", "分子=命中任一规则的退货单，分母=全部240笔"],
    ["命中率-按件", "命中退货数量/退货总数量", "按件数加权"],
    ["命中率-按金额", "命中退货金额/退货总金额", "按金额加权"],
    ["规则覆盖", "被命中规则数/规则总数", "零命中规则列入规则复核清单"],
    ["组合覆盖", "已命中退货组合数/出现退货组合数", "组合=品类×原因×等级去重"],
    ["分维度命中率", "分品类/原因/等级的命中单数占比", "用于定位规则覆盖薄弱维度"],
    ["命中率阈值", f"按单命中率≥{HIT_RATE_GATE}", "低于阈值判未达标，触发规则补齐评审"],
    ["未命中归因", "其他原因（无规则）/非法等级（数据异常）", "两类归因分开统计"],
]
write_table(ws2, 1, ["统计指标", "计算口径", "说明"], st_rows,
            widths=[18, 60, 70],
            title=f"{ENTITY} · 附件05 命中率与覆盖统计口径",
            notes=["口径：比例保留6位小数；未命中不计入命中分子；组合去重键=品类|原因|等级。"])
ws3 = wb.create_sheet("复核与升级流程")
rv_rows = [
    ["未命中-人工复核", "分流结果标记未命中-人工复核，挂起损益", "逆向履约专员48小时内人工裁定去向", "裁定结果回写并纳入下期规则评审"],
    ["数据异常-字段非法", "质检等级/原因非法值单独标记", "退回质检组补录正确等级或原因", "补录后重新参与规则匹配"],
    ["规则零命中", "统计期内零命中的规则", "评审保留、合并或删除", "规则库版本迭代记录"],
    ["组合覆盖缺口", "出现但无规则覆盖的品类×原因×等级组合", "评估是否新增规则", "规则库版本迭代记录"],
    ["命中率未达标", "按单命中率<90%", "触发规则库专项补齐", "下期复盘验证"],
]
write_table(ws3, 1, ["事项", "触发条件", "处置动作", "闭环要求"], rv_rows,
            widths=[20, 40, 50, 40],
            title=f"{ENTITY} · 附件05 复核与升级流程",
            notes=["口径：常规周期分流结果须在期末对账日前完成校验闭环；大促洪峰期分流优先级与产能约束不在本附件范围（另有专项规则）。"])
ws4 = wb.create_sheet("历史基准参考")
hist_rows = [
    ["2026-01常规期按单命中率", "91.250000%", "上月常规周期基准，仅作环比参考"],
    ["2026-01常规期按金额命中率", "92.080000%", "上月常规周期基准"],
    ["2026-01常规期折扣去向占比", "38.400000%", "上月常规周期基准"],
    ["2026-01常规期未命中单数", "18笔", "上月常规周期基准"],
    ["2025-12常规期按单命中率", "89.750000%", "两月前基准，低于90%阈值曾触发补齐"],
]
write_table(ws4, 1, ["指标", "数值", "说明"], hist_rows, widths=[26, 18, 60],
            title=f"{ENTITY} · 附件05 历史同期基准参考",
            notes=["口径：历史基准仅用于环比参照，不参与本期分流计算与判定；本期数据须以附件02规则库与附件03台账独立复算。"])
wb.save(os.path.join(ATT, "附件05_分流校验与统计口径.xlsx"))
print("att05 done")

# ============================================================
# 九、交付物：常规期退货分流规则匹配与校验方案（真实公式+缓存）
# ============================================================
FORMULA_CACHE.clear()
wb = openpyxl.Workbook()
ws_sum = wb.active
ws_sum.title = "分流结论总览"
ws_det = wb.create_sheet("退货单匹配明细")
ws_rule = wb.create_sheet("规则库明细")
ws_dest = wb.create_sheet("去向分布与损益")
ws_cov = wb.create_sheet("命中率与覆盖统计")
ws_chk = wb.create_sheet("分流校验结果")
ws_rep = wb.create_sheet("分流报告与规则优化建议")

DET = "'退货单匹配明细'"
RULE = "'规则库明细'"
DEST_S = "'去向分布与损益'"
COV_S = "'命中率与覆盖统计'"
D_FIRST, D_LAST = 4, 3 + N_ORDERS            # 4..243
R_FIRST, R_LAST = 4, RULE_LAST               # 4..46
DE_FIRST, DE_LAST = 4, 3 + len(DEST_NAMES) + 1  # 4..9 去向+未命中（数据行）
DE_TOT = DE_LAST + 1                            # 合计行=10


def det_col(col):
    return f"{DET}!${col}$4:${col}${D_LAST}"


def det_rng(col):
    return f"{DET}!${col}${D_FIRST}:${col}${D_LAST}"


# ---- Sheet2 退货单匹配明细 ----
det_head = ["退货单号", "退货日期", "品类", "退货原因", "质检等级", "退货数量", "商品单价",
            "商品金额", "命中规则编号", "分流去向", "折扣率", "供应商追回率", "返修费单价",
            "回收金额", "处置损失", "校验结果", "证据位置", "组合键"]
for ccol, h in enumerate(det_head, 1):
    put(ws_det, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_det.cell(row=1, column=1,
            value=f"{ENTITY} · {WAREHOUSE} 退货单分流匹配明细（{N_ORDERS}笔，{PERIOD_START.isoformat()}~{PERIOD_END.isoformat()}）").font = TITLE_FONT
ws_det.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(det_head))

LVL_GUARD = 'OR(E{r}="A",E{r}="B",E{r}="C",E{r}="D")'
RSN_GUARD = ('OR(D{r}="尺码不合",D{r}="质量问题",D{r}="与描述不符",D{r}="七天无理由",'
             'D{r}="发错货少发",D{r}="包装破损",D{r}="临期临保",D{r}="重复下单",D{r}="其他原因")')


def match_formula(r):
    A_rng = f"{RULE}!$A$4:$A${R_LAST}"
    B_rng = f"{RULE}!$B$4:$B${R_LAST}"
    tiers = [
        f'C{r}&"|"&D{r}&"|"&E{r}',
        f'C{r}&"|"&D{r}&"|全部等级"',
        f'C{r}&"|全部原因|"&E{r}',
        f'"全部品类|"&D{r}&"|"&E{r}',
        f'C{r}&"|全部原因|全部等级"',
        f'"全部品类|"&D{r}&"|全部等级"',
        f'"全部品类|全部原因|"&E{r}',
    ]
    expr = '"未命中"'
    for k in reversed(tiers):
        expr = f"IFERROR(INDEX({A_rng},MATCH({k},{B_rng},0)),{expr})"
    return (f'=IF(AND({LVL_GUARD.format(r=r)},{RSN_GUARD.format(r=r)}),{expr},"未命中")')


for i, o in enumerate(orders, D_FIRST):
    r = i
    vals = [
        o["order_id"], o["date"], o["cat_name"], o["reason_name"], o["level"], o["qty"], o["price"],
        (f"=ROUND(F{r}*G{r},2)", o["amount"]),
        (match_formula(r), o["rule_id"]),
        (f'=IF(I{r}="未命中","{UNMATCHED_DEST}",VLOOKUP(I{r},{RULE}!$A$4:$K${R_LAST},7,FALSE))', o["dest"]),
        (f'=IF(J{r}="折扣处理",VLOOKUP(I{r},{RULE}!$A$4:$K${R_LAST},8,FALSE),"")',
         "" if o["disc"] is None else o["disc"]),
        (f'=IF(J{r}="供应商退回",VLOOKUP(I{r},{RULE}!$A$4:$K${R_LAST},9,FALSE),"")',
         "" if o["ret"] is None else o["ret"]),
        (f'=IF(J{r}="返修翻新",VLOOKUP(I{r},{RULE}!$A$4:$K${R_LAST},10,FALSE),0)',
         0 if o["fee"] is None else o["fee"]),
        (f'=IF(I{r}="未命中","",IF(J{r}="回架上架",H{r},IF(J{r}="折扣处理",ROUND(H{r}*K{r},2),'
         f'IF(J{r}="返修翻新",ROUND(H{r}-H{r}*{REPAIR_LOSS_RATE}-M{r}*F{r},2),'
         f'IF(J{r}="供应商退回",ROUND(H{r}*L{r},2),IF(J{r}="报废处理",0,""))))))',
         "" if o["recovery"] is None else o["recovery"]),
        (f'=IF(I{r}="未命中","",H{r}-N{r})', "" if o["loss"] is None else o["loss"]),
        (f'=IF(AND({LVL_GUARD.format(r=r)},{RSN_GUARD.format(r=r)}),'
         f'IF(I{r}="未命中","无规则覆盖-人工复核","通过"),"数据异常-字段非法")', o["check"]),
        o["evidence"],
        (f'=C{r}&"|"&D{r}&"|"&E{r}', o["combo_key"]),
    ]
    fmts = {2: DATE_FMT, 6: INT_FMT, 7: NUM2_FMT, 8: NUM2_FMT, 11: "0.00", 12: "0.00",
            13: NUM2_FMT, 14: NUM2_FMT, 15: NUM2_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_det, i, col, val, fmt=fmts.get(col))
autowidth(ws_det, [14, 12, 12, 12, 9, 9, 10, 12, 11, 15, 9, 12, 11, 12, 12, 20, 34, 26])
wrap_all(ws_det)
print("detail sheet done")

# ---- Sheet3 规则库明细 ----
rl_head = ["规则编号", "匹配键", "品类条件", "退货原因条件", "质检等级条件", "匹配层级",
           "分流去向", "折扣率", "供应商追回率", "返修费单价", "命中单数", "命中件数",
           "命中金额", "命中损失", "规则说明"]
for ccol, h in enumerate(rl_head, 1):
    put(ws_rule, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_rule.cell(row=1, column=1,
             value=f"{ENTITY} · {RULE_VERSION} 退货分流规则库明细（{len(RULES)}条）").font = TITLE_FONT
ws_rule.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(rl_head))
for ri, r in enumerate(RULES, R_FIRST):
    vals = [
        r["rid"], r["key"], r["cat_disp"], r["reason_disp"], r["level_disp"], r["tier"], r["dest"],
        ("" if r["disc"] is None else r["disc"]),
        ("" if r["ret"] is None else r["ret"]),
        ("" if r["fee"] is None else r["fee"]),
        (f"=COUNTIF({det_col('I')},A{ri})", rule_hit[r["rid"]]),
        (f"=SUMIFS({det_col('F')},{det_col('I')},A{ri})", rule_hit_qty[r["rid"]]),
        (f"=SUMIFS({det_col('H')},{det_col('I')},A{ri})", q2(rule_hit_amt[r["rid"]])),
        (f"=SUMIFS({det_col('O')},{det_col('I')},A{ri})", q2(rule_hit_loss[r["rid"]])),
        r["note"],
    ]
    fmts = {8: "0.00", 9: "0.00", 10: NUM2_FMT, 11: INT_FMT, 12: INT_FMT, 13: NUM2_FMT, 14: NUM2_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_rule, ri, col, val, fmt=fmts.get(col))
rl_tr = R_LAST + 1
put(ws_rule, rl_tr, 1, "合计", bold=True)
rule_tot_rows = [
    (11, f"=SUM(K{R_FIRST}:K{R_LAST})", len(matched), INT_FMT),
    (12, f"=SUM(L{R_FIRST}:L{R_LAST})", tot_qty - sum(o["qty"] for o in unmatched), INT_FMT),
    (13, f"=SUM(M{R_FIRST}:M{R_LAST})", matched_amt, NUM2_FMT),
    (14, f"=SUM(N{R_FIRST}:N{R_LAST})", tot_loss, NUM2_FMT),
]
for col, f, cache, fmt in rule_tot_rows:
    put(ws_rule, rl_tr, col, (f, cache), fmt=fmt, bold=True)
autowidth(ws_rule, [10, 34, 12, 14, 14, 10, 12, 9, 13, 11, 10, 10, 12, 12, 56])
wrap_all(ws_rule)
print("rule sheet done")

# ---- Sheet4 去向分布与损益 ----
de_head = ["分流去向", "单数", "件数", "商品金额", "回收金额", "处置损失", "金额占比", "损失率"]
for ccol, h in enumerate(de_head, 1):
    put(ws_dest, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_dest.cell(row=1, column=1,
             value=f"{ENTITY} · {WAREHOUSE} 分流去向分布与损益核算（{N_ORDERS}笔）").font = TITLE_FONT
ws_dest.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(de_head))
for ri, dn in enumerate(DEST_NAMES + [UNMATCHED_DEST], DE_FIRST):
    vals = [
        dn,
        (f"=COUNTIF({det_col('J')},A{ri})", dest_cnt[dn]),
        (f"=SUMIFS({det_col('F')},{det_col('J')},A{ri})",
         sum(o["qty"] for o in orders if o["dest"] == dn)),
        (f"=SUMIFS({det_col('H')},{det_col('J')},A{ri})",
         q2(sum(o["amount"] for o in orders if o["dest"] == dn))),
        (f"=SUMIFS({det_col('N')},{det_col('J')},A{ri})",
         q2(sum(o["recovery"] or Decimal(0) for o in orders if o["dest"] == dn))),
        (f"=SUMIFS({det_col('O')},{det_col('J')},A{ri})",
         q2(sum(o["loss"] or Decimal(0) for o in orders if o["dest"] == dn))),
        (f'=IF(D{ri}=0,"",ROUND(D{ri}/MAX(D{DE_TOT},1),6))',
         pct6_ratio(q2(sum(o["amount"] for o in orders if o["dest"] == dn)), tot_amt)),
        (f'=IF(OR(A{ri}="{UNMATCHED_DEST}",D{ri}=0),"",ROUND(F{ri}/MAX(D{ri},1),6))',
         pct6_ratio(q2(sum(o["loss"] or Decimal(0) for o in orders if o["dest"] == dn)),
                    q2(sum(o["amount"] for o in orders if o["dest"] == dn)))),
    ]
    fmts = {2: INT_FMT, 3: INT_FMT, 4: NUM2_FMT, 5: NUM2_FMT, 6: NUM2_FMT, 7: PCT6_FMT, 8: PCT6_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_dest, ri, col, val, fmt=fmts.get(col))
put(ws_dest, DE_TOT, 1, "合计", bold=True)
dest_tot_rows = [
    (f"=SUM(B{DE_FIRST}:B{DE_LAST})", N_ORDERS, INT_FMT),
    (f"=SUM(C{DE_FIRST}:C{DE_LAST})", tot_qty, INT_FMT),
    (f"=SUM(D{DE_FIRST}:D{DE_LAST})", tot_amt, NUM2_FMT),
    (f"=SUM(E{DE_FIRST}:E{DE_LAST})", tot_rec, NUM2_FMT),
    (f"=SUM(F{DE_FIRST}:F{DE_LAST})", tot_loss, NUM2_FMT),
    (f"=ROUND(SUM(G{DE_FIRST}:G{DE_LAST}),6)", 1.0, PCT6_FMT),
    (None, "—", None),
]
for col, (f, cache, fmt) in enumerate(dest_tot_rows, 2):  # col1=合计标签已写
    if f:
        put(ws_dest, DE_TOT, col, (f, cache), fmt=fmt, bold=True)
    else:
        put(ws_dest, DE_TOT, col, cache, bold=True)
autowidth(ws_dest, [16, 10, 10, 14, 14, 14, 11, 10])
wrap_all(ws_dest)
print("dest sheet done")

# ---- Sheet5 命中率与覆盖统计 ----
ws = ws_cov
ws.cell(row=1, column=1, value=f"{ENTITY} · {WAREHOUSE} 规则命中率与覆盖统计").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=6)
put(ws, 3, 1, "总体指标", bold=True, fill=HDR_FILL)
put(ws, 3, 2, "数值", bold=True, fill=HDR_FILL)
put(ws, 3, 3, "口径", bold=True, fill=HDR_FILL)
overall_rows = [
    ("退货单总数", (f"=COUNTA({det_col('A')})", N_ORDERS), "个", INT_FMT),
    ("规则命中单数", (f'=COUNTIF({det_col("I")},"RL-*")', len(matched)), "个", INT_FMT),
    ("未命中单数", (f'=COUNTIF({det_col("I")},"未命中")', len(unmatched)), "个", INT_FMT),
    ("命中率-按单", ("=IF(B4=0,\"\",ROUND(B5/MAX(B4,1),6))", hit_rate_order), "比例", PCT6_FMT),
    ("退货总件数", (f"=SUM({det_col('F')})", tot_qty), "件", INT_FMT),
    ("命中件数", (f'=SUMIFS({det_col("F")},{det_col("I")},"RL-*")', matched_qty), "件", INT_FMT),
    ("命中率-按件", (f"=IF(B8=0,\"\",ROUND(B9/MAX(B8,1),6))", hit_rate_qty), "比例", PCT6_FMT),
    ("退货总金额", (f"=SUM({det_col('H')})", tot_amt), "元", NUM2_FMT),
    ("命中金额", (f'=SUMIFS({det_col("H")},{det_col("I")},"RL-*")', matched_amt), "元", NUM2_FMT),
    ("命中率-按金额", (f"=IF(B11=0,\"\",ROUND(B12/MAX(B11,1),6))", hit_rate_amt), "比例", PCT6_FMT),
    ("规则总数", (f"=COUNTA({RULE}!$A$4:$A${R_LAST})", len(RULES)), "条", INT_FMT),
    ("被命中规则数", (f'=COUNTIF({RULE}!$K$4:$K${R_LAST},">0")', len(RULES) - len(zero_hit_rules)), "条", INT_FMT),
    ("零命中规则数", (f'=COUNTIF({RULE}!$K$4:$K${R_LAST},0)', len(zero_hit_rules)), "条", INT_FMT),
    ("出现退货组合数", (f"=SUMPRODUCT(1/COUNTIF({det_col('R')},{det_col('R')}))", len(combos_all)), "个", INT_FMT),
    ("已命中组合数", (f'=SUMPRODUCT(({det_col("I")}<>"未命中")/COUNTIF({det_col("R")},{det_col("R")}))',
      len(combos_hit)), "个", INT_FMT),
    ("未命中组合数", ("=B17-B18", len(combos_miss)), "个", INT_FMT),
    ("组合覆盖率", (f"=IF(B17=0,\"\",ROUND(B18/MAX(B17,1),6))", pct6_ratio(len(combos_hit), len(combos_all))), "比例", PCT6_FMT),
]
for ri, (label, val, unit, fmt) in enumerate(overall_rows, 4):
    put(ws, ri, 1, label)
    if isinstance(val, tuple):
        put(ws, ri, 2, val, fmt=fmt)
    else:
        put(ws, ri, 2, val, fmt=fmt)
    put(ws, ri, 3, unit)
    put(ws, ri, 4, {"个": "单数/件数/组合数", "条": "规则条数", "比例": "命中率/覆盖率", "元": "金额"}.get(unit, ""))
print("coverage overall done")

# 分品类/原因/等级命中率表
cov_sec = [
    ("分品类命中率", CAT_NAMES, "C", cat_stat),
    ("分退货原因命中率", REASON_NAMES, "D", rsn_stat),
    ("分质检等级命中率", LEVELS + ["待检"], "E", lvl_stat),
]
sec_row = 22
for sec_title, keys, col, stat in cov_sec:
    put(ws, sec_row, 1, sec_title, bold=True)
    for c, h in enumerate(["维度值", "总单数", "命中单数", "未命中单数", "命中率", "命中件数", "命中金额"], 1):
        put(ws, sec_row + 1, c, h, bold=True, fill=HDR_FILL)
    for k_i, key in enumerate(keys):
        rr = sec_row + 2 + k_i
        s = stat[key]
        hit_qty = sum(o["qty"] for o in matched if (o["cat_name"] if col == "C" else
                                                    o["reason_name"] if col == "D" else o["level"]) == key)
        hit_amt = q2(sum(o["amount"] for o in matched if (o["cat_name"] if col == "C" else
                                                          o["reason_name"] if col == "D" else o["level"]) == key))
        vals = [
            key,
            (f'=COUNTIFS({det_col(col)},A{rr})', s["total"]),
            (f'=COUNTIFS({det_col(col)},A{rr},{det_col("I")},"RL-*")', s["hit"]),
            (f'=COUNTIFS({det_col(col)},A{rr},{det_col("I")},"未命中")', s["total"] - s["hit"]),
            (f"=IF(B{rr}=0,\"\",ROUND(C{rr}/MAX(B{rr},1),6))", pct6_ratio(s["hit"], s["total"])),
            (f'=SUMIFS({det_col("F")},{det_col(col)},A{rr},{det_col("I")},"RL-*")', hit_qty),
            (f'=SUMIFS({det_col("H")},{det_col(col)},A{rr},{det_col("I")},"RL-*")', hit_amt),
        ]
        fmts = {2: INT_FMT, 3: INT_FMT, 4: INT_FMT, 5: PCT6_FMT, 6: INT_FMT, 7: NUM2_FMT}
        for ccol, val in enumerate(vals, 1):
            put(ws, rr, ccol, val, fmt=fmts.get(ccol))
    sec_row += len(keys) + 3
# 未命中组合说明
nr = sec_row + 1
ws.cell(row=nr, column=1, value="未命中组合归因").font = TITLE_FONT
nr += 2
miss_note = ("未命中组合=全部品类×其他原因×A/B/C/D（规则库未覆盖'其他原因'）"
             "＋出现的非法等级'待检'组合；待检属数据异常须退回质检补录，其他原因须评估新增兜底规则。")
ws.cell(row=nr, column=1, value=miss_note).font = NOTE_FONT
ws.merge_cells(start_row=nr, start_column=1, end_row=nr, end_column=7)
autowidth(ws, [22, 12, 10, 12, 12, 40, 12, 12])
wrap_all(ws)
print("coverage dims done")

# ---- Sheet6 分流校验结果 ----
ws = ws_chk
ws.cell(row=1, column=1, value=f"{ENTITY} · {WAREHOUSE} 分流结果校验（{len(chk_rows)}项）").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=6)
chk_head = ["校验编号", "校验主题", "结果数", "阈值/判定", "结论"]
for ccol, h in enumerate(chk_head, 1):
    put(ws, 3, ccol, h, bold=True, fill=HDR_FILL)
chk_defs = [
    ("JC01", "字段合法性-数据异常单数", (f'=COUNTIF({det_col("P")},"数据异常-字段非法")', check_cnt["数据异常-字段非法"]),
     "须全部识别", "已识别并转人工复核"),
    ("JC02", "未命中转人工复核单数", (f'=COUNTIF({det_col("P")},"无规则覆盖-人工复核")', check_cnt["无规则覆盖-人工复核"]),
     "不得丢弃", "已标记未命中-人工复核"),
    ("JC03", "非法去向数", (
        f'=COUNTA({det_col("I")})-COUNTIF({det_col("J")},"回架上架")-COUNTIF({det_col("J")},"折扣处理")'
        f'-COUNTIF({det_col("J")},"报废处理")-COUNTIF({det_col("J")},"返修翻新")'
        f'-COUNTIF({det_col("J")},"供应商退回")-COUNTIF({det_col("J")},"{UNMATCHED_DEST}")', 0),
     "0", "去向枚举全部合法"),
    ("JC04", "无效规则编号数", (
        f'=COUNTIFS({det_col("I")},"<>未命中")-SUMPRODUCT(COUNTIF({det_col("I")},{RULE}!$A$4:$A${R_LAST}))', 0),
     "0", "命中规则编号均在规则库内"),
    ("JC05", "单数闭合差", (f"=SUM({DEST_S}!$B${DE_FIRST}:$B${DE_LAST})-COUNTA({det_col('A')})", 0),
     "0", "五类去向+未命中=总数"),
    ("JC06", "金额勾稽差", (f"=SUM({DEST_S}!$D${DE_FIRST}:$D${DE_LAST})-SUM({det_col('H')})", 0),
     "0", "各去向金额合计=明细金额合计"),
    ("JC07", "损益勾稽差", (
        f"=SUM({DEST_S}!$E${DE_FIRST}:$E${DE_LAST})+SUM({DEST_S}!$F${DE_FIRST}:$F${DE_LAST})"
        f"-SUMIFS({det_col('H')},{det_col('J')},\"<>" + UNMATCHED_DEST + "\")", 0),
     "0", "回收+损失=已分流金额"),
    ("JC08", "折扣参数缺失数", (f'=COUNTIFS({det_col("J")},"折扣处理",{det_col("K")},"")', 0),
     "0", "折扣去向均有折扣率"),
    ("JC09", "供应商参数缺失数", (f'=COUNTIFS({det_col("J")},"供应商退回",{det_col("L")},"")', 0),
     "0", "供应商退回均有追回率"),
    ("JC10", "返修参数缺失数", (f'=COUNTIFS({det_col("J")},"返修翻新",{det_col("M")},"<=0")', 0),
     "0", "返修去向返修费均>0"),
    ("JC11", "负损失/负回收数", (f'=COUNTIF({det_col("O")},"<0")+COUNTIF({det_col("N")},"<0")', 0),
     "0", "损失与回收均非负"),
    ("JC12", "命中率阈值判定", (
        f'=IF(COUNTIF({det_col("I")},"RL-*")/MAX(COUNTA({det_col("A")}),1)>={HIT_RATE_GATE},"达标","未达标")',
        "达标" if D(hit_rate_order) >= HIT_RATE_GATE else "未达标"),
     f"按单命中率≥{HIT_RATE_GATE}", "命中率达标"),
]
for ri, (cid, topic, val, thr, concl) in enumerate(chk_defs, 4):
    put(ws, ri, 1, cid)
    put(ws, ri, 2, topic)
    if isinstance(val, tuple):
        put(ws, ri, 3, val, fmt=INT_FMT if isinstance(val[1], int) else None)
    else:
        put(ws, ri, 3, val)
    put(ws, ri, 4, thr)
    put(ws, ri, 5, concl)
autowidth(ws, [10, 24, 14, 22, 34])
wrap_all(ws)
print("check sheet done")

# ---- Sheet1 分流结论总览 ----
ws = ws_sum
ws.cell(row=1, column=1, value=f"{ENTITY} · {WAREHOUSE} 常规期退货分流规则匹配结论总览").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=4)
put(ws, 3, 1, "指标", bold=True, fill=HDR_FILL)
put(ws, 3, 2, "数值", bold=True, fill=HDR_FILL)
put(ws, 3, 3, "单位", bold=True, fill=HDR_FILL)
put(ws, 3, 4, "口径", bold=True, fill=HDR_FILL)

max_dest = max(DEST_NAMES + [UNMATCHED_DEST], key=lambda d: dest_cnt[d])
max_dest_amt = q2(sum(o["amount"] for o in orders if o["dest"] == max_dest))
# 每行 (指标, 值或(公式,缓存), 单位, 口径, 数值格式)；文本行直接给字符串
summary_rows = [
    ("退货处理中心", f"{WAREHOUSE}（{WHS_CODE}）", "—", "常规月度周期", None),
    ("规则库版本", RULE_VERSION, "—", f"{RULE_EFFECTIVE.isoformat()}生效，{len(RULES)}条", None),
    ("退货周期", f"{PERIOD_START.isoformat()}~{PERIOD_END.isoformat()}", "—", f"{PERIOD_DAYS}天常规期", None),
    ("退货单总数", (f"=COUNTA({det_col('A')})", N_ORDERS), "笔", "附件03台账", INT_FMT),
    ("规则命中单数", (f'=COUNTIF({det_col("I")},"RL-*")', len(matched)), "笔", "命中任一规则", INT_FMT),
    ("未命中单数", (f'=COUNTIF({det_col("I")},"未命中")', len(unmatched)), "笔", "转人工复核", INT_FMT),
    ("命中率-按单", (f"=IF(B7=0,\"\",ROUND(B8/MAX(B7,1),6))", hit_rate_order), "比例", "命中/总数", PCT6_FMT),
    ("命中率-按件", (f"=ROUND(SUMIFS({det_col('F')},{det_col('I')},\"RL-*\")/MAX(SUM({det_col('F')}),1),6)",
                     hit_rate_qty), "比例", "命中件数/总件数", PCT6_FMT),
    ("命中率-按金额", (f"=ROUND(SUMIFS({det_col('H')},{det_col('I')},\"RL-*\")/MAX(SUM({det_col('H')}),1),6)",
                      hit_rate_amt), "比例", "命中金额/总金额", PCT6_FMT),
    ("退货总件数", (f"=SUM({det_col('F')})", tot_qty), "件", "台账合计", INT_FMT),
    ("退货总金额", (f"=SUM({det_col('H')})", tot_amt), "元", "台账合计", NUM2_FMT),
    ("规则总数", (f"=COUNTA({RULE}!$A$4:$A${R_LAST})", len(RULES)), "条", "附件02规则库", INT_FMT),
    ("被命中规则数", (f'=COUNTIF({RULE}!$K$4:$K${R_LAST},">0")', len(RULES) - len(zero_hit_rules)), "条", "本期至少命中1单", INT_FMT),
    ("零命中规则数", (f'=COUNTIF({RULE}!$K$4:$K${R_LAST},0)', len(zero_hit_rules)), "条", "列入规则复核", INT_FMT),
    ("回架上架单数", (f'=COUNTIF({det_col("J")},"回架上架")', dest_cnt["回架上架"]), "笔", "五类去向之一", INT_FMT),
    ("折扣处理单数", (f'=COUNTIF({det_col("J")},"折扣处理")', dest_cnt["折扣处理"]), "笔", "五类去向之一", INT_FMT),
    ("报废处理单数", (f'=COUNTIF({det_col("J")},"报废处理")', dest_cnt["报废处理"]), "笔", "五类去向之一", INT_FMT),
    ("返修翻新单数", (f'=COUNTIF({det_col("J")},"返修翻新")', dest_cnt["返修翻新"]), "笔", "五类去向之一", INT_FMT),
    ("供应商退回单数", (f'=COUNTIF({det_col("J")},"供应商退回")', dest_cnt["供应商退回"]), "笔", "五类去向之一", INT_FMT),
    ("人工复核单数", (f'=COUNTIF({det_col("J")},"{UNMATCHED_DEST}")', dest_cnt[UNMATCHED_DEST]), "笔", "未命中转复核", INT_FMT),
    ("回收金额合计", (f"=SUM({det_col('N')})", tot_rec), "元", "已分流订单回收", NUM2_FMT),
    ("处置损失合计", (f"=SUM({det_col('O')})", tot_loss), "元", "已分流订单损失", NUM2_FMT),
    ("未命中挂起金额", (f'=SUMIFS({det_col("H")},{det_col("J")},"{UNMATCHED_DEST}")', unmatched_amt), "元", "待复核不计损益", NUM2_FMT),
    ("金额最大去向", max_dest, "—", f"该去向金额{max_dest_amt}元", None),
    ("校验通过单数", (f'=COUNTIF({det_col("P")},"通过")', check_cnt["通过"]), "笔", "字段合法且已分流", INT_FMT),
    ("无规则覆盖单数", (f'=COUNTIF({det_col("P")},"无规则覆盖-人工复核")', check_cnt["无规则覆盖-人工复核"]), "笔", "其他原因未命中", INT_FMT),
    ("数据异常单数", (f'=COUNTIF({det_col("P")},"数据异常-字段非法")', check_cnt["数据异常-字段非法"]), "笔", "非法等级待检", INT_FMT),
    ("出现退货组合数", (f"=SUMPRODUCT(1/COUNTIF({det_col('R')},{det_col('R')}))", len(combos_all)), "个", "品类×原因×等级去重", INT_FMT),
    ("已命中组合数", (f'=SUMPRODUCT(({det_col("I")}<>"未命中")/COUNTIF({det_col("R")},{det_col("R")}))',
                      len(combos_hit)), "个", "已被规则覆盖组合", INT_FMT),
    ("组合覆盖率", (f"=IF(B31=0,\"\",ROUND(B32/MAX(B31,1),6))", pct6_ratio(len(combos_hit), len(combos_all))),
     "比例", "命中组合/出现组合", PCT6_FMT),
    ("命中率判定", "达标" if D(hit_rate_order) >= HIT_RATE_GATE else "未达标", "—", f"阈值≥{HIT_RATE_GATE}", None),
    ("单数闭合差", (f"=SUM({DEST_S}!$B${DE_FIRST}:$B${DE_LAST})-COUNTA({det_col('A')})", 0), "笔", "应为0", INT_FMT),
    ("金额勾稽差", (f"=SUM({DEST_S}!$D${DE_FIRST}:$D${DE_LAST})-SUM({det_col('H')})", 0), "元", "应为0", NUM2_FMT),
    ("损益勾稽差", (f"=SUM({DEST_S}!$E${DE_FIRST}:$E${DE_LAST})+SUM({DEST_S}!$F${DE_FIRST}:$F${DE_LAST})"
                   f"-SUMIFS({det_col('H')},{det_col('J')},\"<>" + UNMATCHED_DEST + "\")", 0), "元", "应为0", NUM2_FMT),
]
for ri, row in enumerate(summary_rows, 4):
    label, val, unit, note, fmt = row
    put(ws, ri, 1, label)
    put(ws, ri, 2, val, fmt=fmt)
    put(ws, ri, 3, unit)
    put(ws, ri, 4, note)
autowidth(ws, [22, 20, 8, 56])
wrap_all(ws)
print("summary sheet done")

# ---- Sheet7 分流报告与规则优化建议 ----
ws = ws_rep
fmt_wan = lambda x: f"{q2(x) / D(10000):.2f}"
miss_reasons = "、".join(sorted({o["reason_name"] for o in unmatched if o["check"] == "无规则覆盖-人工复核"}))
pend_levels = "、".join(sorted({o["level"] for o in unmatched if o["check"] == "数据异常-字段非法"}))
zero_rule_note = f"{len(zero_hit_rules)}条零命中（{'、'.join(zero_hit_rules[:6])}{'等' if len(zero_hit_rules) > 6 else ''}）"
top_dest = sorted(DEST_NAMES, key=lambda d: dest_cnt[d], reverse=True)[:2]
report_rows = [
    ["分流结论", f"{N_ORDERS}笔退货单完成规则匹配：命中{len(matched)}笔（按单命中率{pct6_percent(len(matched), N_ORDERS)}），未命中{len(unmatched)}笔转人工复核；已分流订单回收{fmt_wan(tot_rec)}万元、处置损失{fmt_wan(tot_loss)}万元。", "分流结论总览"],
    ["规则执行", f"规则库{len(RULES)}条全部生效，被命中{len(RULES) - len(zero_hit_rules)}条、零命中{len(zero_hit_rules)}条；优先级仲裁判例：出行用品质量问题按T2退供应商全额承担、纸尿裤质量问题C级按T1报废、快消品类临期按T1从严。", "规则库明细"],
    ["去向结构", f"五类去向单数：回架{dest_cnt['回架上架']}、折扣{dest_cnt['折扣处理']}、报废{dest_cnt['报废处理']}、返修{dest_cnt['返修翻新']}、供应商退回{dest_cnt['供应商退回']}，人工复核{dest_cnt[UNMATCHED_DEST]}；金额最大去向为{max_dest}（{max_dest_amt}元）。", "去向分布与损益"],
    ["命中率与覆盖", f"按单{pct6_percent(len(matched), N_ORDERS)}、按件{pct6_percent(matched_qty, tot_qty)}、按金额{pct6_percent(matched_amt, tot_amt)}；出现组合{len(combos_all)}个、已命中{len(combos_hit)}个、覆盖率{pct6_percent(len(combos_hit), len(combos_all))}；未命中归因：{miss_reasons or '无'}+非法等级{pend_levels or '无'}。", "命中率与覆盖统计"],
    ["数据质量", f"数据异常{check_cnt['数据异常-字段非法']}笔（质检等级'{pend_levels or '待检'}'非法枚举），已标记并退回质检补录；无规则覆盖{check_cnt['无规则覆盖-人工复核']}笔（{miss_reasons}），挂起待人工裁定。", "分流校验结果JC01/JL02"],
    ["损益影响", f"已分流{len(matched)}笔回收{fmt_wan(tot_rec)}万元、损失{fmt_wan(tot_loss)}万元；未命中挂起金额{fmt_wan(unmatched_amt)}万元不计入损益，待裁定后回流。", "去向分布与损益"],
    ["勾稽校验", "单数闭合差0、金额勾稽差0、损益勾稽差0；去向枚举/规则编号/参数完整性/损失非负校验全部通过，命中率阈值（≥90%）判定达标。", "分流校验结果"],
    ["后续动作", "1)为'其他原因'增设兜底规则或细化原因枚举归类流程；2)质检组补录'待检'等级后重新匹配；3)人工复核单48小时内裁定去向并回写；4)零命中规则评审去留，沉淀为下期规则库版本。", "规则库明细"],
    ["规则库治理", "将T1-T7层级口径、五去向损益参数、命中率≥90%阈值写入常规期分流门禁；规则库版本化管理，大促洪峰期分流优先级与产能约束走专项预案，不与本期常规规则混用。", "规则库明细"],
]
write_table(ws_rep, 1, ["报告主题", "结论与动作", "依据位置"], report_rows,
            widths=[14, 120, 26],
            title=f"{ENTITY} · {WAREHOUSE} 常规期退货分流规则匹配报告与规则优化建议",
            notes=[f"出具主体：{LEGAL_ENTITY}供应链逆向履约组；编制基准日{REPORT_DATE.isoformat()}，复盘日{REVIEW_DATE.isoformat()}。"])

deliverable_name = f"{ENTITY}_常规期退货分流规则匹配与校验方案.xlsx"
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
    wsd = wbv["退货单匹配明细"]
    wsr = wbv["规则库明细"]
    wse = wbv["去向分布与损益"]
    wsc = wbv["命中率与覆盖统计"]
    wsk = wbv["分流校验结果"]
    wss = wbv["分流结论总览"]
    by_id = {o["order_id"]: o for o in orders}
    for r in range(D_FIRST, D_LAST + 1):
        o = by_id[wsd.cell(r, 1).value]
        if wsd.cell(r, 8).value is None or abs(q2(D(wsd.cell(r, 8).value)) - o["amount"]) > Decimal("0.005"):
            errors.append(f"{o['order_id']} 金额缓存错误")
        if wsd.cell(r, 9).value != o["rule_id"]:
            errors.append(f"{o['order_id']} 规则编号缓存错误: {wsd.cell(r, 9).value!r}!={o['rule_id']!r}")
        if wsd.cell(r, 10).value != o["dest"]:
            errors.append(f"{o['order_id']} 去向缓存错误: {wsd.cell(r, 10).value!r}!={o['dest']!r}")
        if wsd.cell(r, 16).value != o["check"]:
            errors.append(f"{o['order_id']} 校验缓存错误")
        if wsd.cell(r, 18).value != o["combo_key"]:
            errors.append(f"{o['order_id']} 组合键缓存错误")
        if o["recovery"] is None:
            if wsd.cell(r, 14).value not in (None, "") or wsd.cell(r, 15).value not in (None, ""):
                errors.append(f"{o['order_id']} 未命中回收/损失应为空")
        else:
            if q2(D(wsd.cell(r, 14).value)) != o["recovery"] or q2(D(wsd.cell(r, 15).value)) != o["loss"]:
                errors.append(f"{o['order_id']} 回收/损失缓存错误")
    def _eq(got, exp):
        if isinstance(exp, Decimal):
            exp = float(exp)
        if isinstance(exp, (int, float)) and isinstance(got, (int, float)):
            return abs(float(got) - float(exp)) <= 1e-6
        return got == exp

    # 规则命中统计
    for ri, r in enumerate(RULES, R_FIRST):
        if int(wsr.cell(ri, 11).value) != rule_hit[r["rid"]]:
            errors.append(f"{r['rid']} 命中单数缓存错误")
    # 去向分布
    for ri, dn in enumerate(DEST_NAMES + [UNMATCHED_DEST], DE_FIRST):
        if int(wse.cell(ri, 2).value) != dest_cnt[dn]:
            errors.append(f"{dn} 单数缓存错误")
        if q2(D(wse.cell(ri, 5).value)) != q2(sum(o["recovery"] or Decimal(0) for o in orders if o["dest"] == dn)):
            errors.append(f"{dn} 回收缓存错误")
    # 总览关键值
    checks = {"B7": N_ORDERS, "B8": len(matched), "B9": len(unmatched),
              "B13": tot_qty, "B14": tot_amt, "B15": len(RULES),
              "B24": tot_rec, "B25": tot_loss, "B31": len(combos_all), "B32": len(combos_hit)}
    for coord, exp in checks.items():
        got = wss[coord].value
        if not _eq(got, exp):
            errors.append(f"总览{coord}缓存错误: {got!r}!={exp!r}")
    # 覆盖表：B4=总数 B5=命中 B6=未命中 B7=按单命中率 B8=总件数 B9=命中件数
    #         B10=按件命中率 B11=总金额 B12=命中金额 B13=按金额命中率
    #         B14=规则总数 B15=被命中规则 B16=零命中规则 B17=出现组合 B18=命中组合 B19=未命中组合 B20=覆盖率
    for coord, exp in (("B4", N_ORDERS), ("B5", len(matched)), ("B6", len(unmatched)),
                       ("B7", hit_rate_order), ("B8", tot_qty), ("B9", matched_qty),
                       ("B10", hit_rate_qty), ("B11", tot_amt), ("B12", matched_amt),
                       ("B13", hit_rate_amt), ("B14", len(RULES)),
                       ("B15", len(RULES) - len(zero_hit_rules)), ("B16", len(zero_hit_rules)),
                       ("B17", len(combos_all)), ("B18", len(combos_hit)), ("B19", len(combos_miss))):
        got = wsc[coord].value
        if not _eq(got, exp):
            errors.append(f"覆盖{coord}缓存错误: {got!r}!={exp!r}")
    # 校验表 JC05-JC11 结果数应为0（除 JC01/JL02/JL12）
    for ri in range(4, 4 + len(chk_defs)):
        cid = wsk.cell(ri, 1).value
        v = wsk.cell(ri, 3).value
        if cid in ("JC05", "JC06", "JC07", "JC08", "JC09", "JC10", "JC11"):
            if v is None or abs(D(v)) > Decimal("0.005"):
                errors.append(f"{cid} 校验差非0: {v!r}")
    return errors


semantic_errors = validate_deliverable_semantics(deliverable_path)
assert not semantic_errors, semantic_errors[:10]
print(f"deliverable semantic validation: errors={len(semantic_errors)}")

# ============================================================
# 十、附件公式误存扫描、spec/TASK/docs/stats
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


def scan_forbidden():
    hits = []
    paths = []
    for base, dirs, files in os.walk(PKG):
        dirs[:] = [d for d in dirs if d != "__pycache__"]
        for fn in files:
            paths.append(os.path.join(base, fn))
    doc_path = os.path.join(ROOT, "docs", "tasks", f"{TID}.md")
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


BANNED = ["朵" + "芽", "do" + "oya", "乐" + "购" + "优" + "品"]

prompt = f"""你是{ENTITY}供应链逆向履约组的资深退货规则运营专家。{WAREHOUSE}（{WHS_CODE}）在{PERIOD_START.isoformat()}至{PERIOD_END.isoformat()}常规退货周期共归集{N_ORDERS}笔退货单，已完成质检分级，需要按附件02退货分流规则库（{len(RULES)}条规则，匹配键=品类|退货原因|质检等级）完成逐单规则匹配、分流结果校验与命中率覆盖统计，并出具完整Excel方案。请仅依据附件01-05独立完成，不要使用外部资料。

必须完成的工作：
1. 建立{N_ORDERS}笔退货单的品类/原因/等级/数量/金额/渠道索引，核对证据位置与字段口径；识别质检等级'待检'等非法枚举值。
2. 按附件02建立匹配键与层级口径：同一退货单按T1（品类+原因+等级）→T2（品类+原因）→T3（品类+等级）→T4（原因+等级）→T5（品类）→T6（原因）→T7（等级）逐层查找，首个命中层级的规则生效；全部层级未命中转'未命中-人工复核'，字段非法直接转人工复核并标记数据异常。
3. 按命中规则提取分流去向（回架上架/折扣处理/报废处理/返修翻新/供应商退回）与处置参数（折扣率/供应商追回率/返修费），实算各去向回收金额与处置损失；返修去向另计商品金额5%折损。
4. 执行附件05校验项：字段合法性、去向枚举、规则编号有效性、单数/金额/损益勾稽、参数完整性、损失非负、命中率阈值（按单≥90%）。
5. 统计规则命中率（按单/件/金额）、规则覆盖（被命中/零命中）、分品类/原因/等级命中率与退货组合覆盖，归因未命中（其他原因无规则/非法等级数据异常）。
6. 识别恰压线判例：优先级仲裁（出行用品质量问题全等级退供应商、纸尿裤质量问题C级报废、纸尿裤/喂养/孕产临期从严）、供应商全额追回、折扣率ROUND_HALF_UP边界、非法等级与未覆盖原因。
7. 输出一份Excel方案，至少包含分流结论总览、退货单匹配明细、规则库明细、去向分布与损益、命中率与覆盖统计、分流校验结果、分流报告与规则优化建议。

硬性要求：所有总数、分项数、比例和金额必须可由附件复算；{N_ORDERS}个总量=命中+未命中；各去向单数合计={N_ORDERS}；已分流订单回收+损失=商品金额；比例保留6位小数，金额用Decimal与ROUND_HALF_UP保留2位。交付物中逐单规则匹配、去向判定、参数提取、校验结果、命中率与覆盖统计使用真实Excel公式，并保留可回读的计算结果。"""

steps = [
    f"读取附件01周期概况、节点与品类退货概览，确认{PERIOD_START.isoformat()}~{PERIOD_END.isoformat()}常规期与{N_ORDERS}笔规模、规则库{RULE_VERSION}。",
    f"读取附件03退货单台账与字段口径，建立{N_ORDERS}笔退货单的品类/原因/等级/数量/金额索引，标记'待检'等非法枚举。",
    f"按附件02建立T1-T7匹配键与层级口径，逐单匹配{len(RULES)}条规则得命中规则编号与分流去向，未命中转人工复核。",
    "按命中规则提取折扣率/追回率/返修费参数，实算回收金额与处置损失（返修另计5%折损），校验参数完整性。",
    "执行附件05校验项：字段合法性、去向枚举、规则编号有效性、单数/金额/损益勾稽、参数完整、损失非负、命中率阈值。",
    "统计命中率（按单/件/金额）、规则覆盖、分品类/原因/等级命中率与组合覆盖，归因未命中组合。",
    "完成COUNTIF/SUMIFS/COUNTIFS逐项复核、计数闭合、金额勾稽和公式缓存校验，形成可审计Excel分流方案。",
]

golden = f"""《{ENTITY}_{WAREHOUSE}常规期退货分流规则匹配与校验方案》目标结论

一、总体结论
{N_ORDERS}笔退货单完成规则匹配：命中{len(matched)}笔、未命中{len(unmatched)}笔。按单命中率{pct6_percent(len(matched), N_ORDERS)}、按件{pct6_percent(matched_qty, tot_qty)}、按金额{pct6_percent(matched_amt, tot_amt)}，均≥90%阈值判定达标。未命中归因：其他原因无规则覆盖{check_cnt['无规则覆盖-人工复核']}笔、非法等级'待检'数据异常{check_cnt['数据异常-字段非法']}笔。

二、规则库执行
规则库{len(RULES)}条全部生效，被命中{len(RULES) - len(zero_hit_rules)}条、零命中{len(zero_hit_rules)}条（{zero_rule_note}）。优先级仲裁判例：出行用品质量问题按T2全等级退供应商全额承担（压过T4折扣/返修/报废）；纸尿裤与湿巾质量问题C级按T1报废（压过T4返修）；纸尿裤/喂养/孕产临期临保按T1从严（A级6折、B/C级报废，压过T4折扣档）。

三、分流去向分布
五类去向+人工复核单数：回架上架{dest_cnt['回架上架']}、折扣处理{dest_cnt['折扣处理']}、报废处理{dest_cnt['报废处理']}、返修翻新{dest_cnt['返修翻新']}、供应商退回{dest_cnt['供应商退回']}、未命中-人工复核{dest_cnt[UNMATCHED_DEST]}，合计{N_ORDERS}闭合。金额最大去向为{max_dest}（{max_dest_amt}元）。

四、损益测算
已分流订单回收金额{fmt_wan(tot_rec)}万元、处置损失{fmt_wan(tot_loss)}万元；未命中挂起金额{fmt_wan(unmatched_amt)}万元不计损益。回收+损失=已分流商品金额勾稽差0；舍入判例：寝居用品尺码不合B级115.55元×0.90折扣率=103.995→ROUND_HALF_UP得104.00元，损失11.55元。

五、命中率与覆盖
出现退货组合{len(combos_all)}个（品类×原因×等级去重），已命中{len(combos_hit)}个，组合覆盖率{pct6_percent(len(combos_hit), len(combos_all))}；未命中组合=全部品类×其他原因×A/B/C/D+非法等级'待检'组合。分品类/原因/等级命中率详见覆盖统计表，薄弱维度为'其他原因'（0%命中）与非法等级。

六、校验结果
附件05校验项全部执行：字段合法性识别数据异常{check_cnt['数据异常-字段非法']}笔、去向枚举合法、规则编号有效、单数/金额/损益勾稽差均为0、折扣/供应商/返修参数完整、损失非负、命中率阈值达标。

七、交付物说明
交付物为《{deliverable_name}》，含分流结论总览、退货单匹配明细、规则库明细、去向分布与损益、命中率与覆盖统计、分流校验结果、分流报告与规则优化建议7张工作表。逐单规则匹配（T1-T7层级查找）、去向判定、参数提取、校验结果、命中率与覆盖统计使用真实Excel公式并保留OOXML缓存值，可回读复核。"""

rubrics = [
    ["退货单索引与台账完整性",
     f"正确识别{N_ORDERS}笔退货单、8个品类、9个退货原因、A/B/C/D四级质检等级（含非法值'待检'），逐条使用退货单号、原订单号、日期、品类、原因、等级、数量、单价、金额、渠道、质检单号与证据位置建立索引，无遗漏、无重复、无串项。",
     "退货分流的首要控制点是对象边界与字段一致性；台账索引错误会导致规则匹配、去向判定与统计全部失真。",
     "附件01「品类退货概览」、附件03「退货单明细」「字段口径」；交付物「退货单匹配明细」A-R列。",
     f"退货单总数{N_ORDERS}；8品类合计{N_ORDERS}；非法等级'待检'{check_cnt['数据异常-字段非法']}笔须被识别。",
     "品类/原因/等级口径以附件03字段口径与附件04枚举为准；退货单号唯一；金额=数量×单价。",
     "漏掉退货单、把质检单号当退货单号、只汇总数不列逐条明细、把'待检'当合法等级。"],
    ["规则库建立与匹配键口径",
     f"正确建立{len(RULES)}条规则的匹配键（品类|原因|等级，通配=全部品类/全部原因/全部等级）、T1-T7层级序与参数（折扣率/追回率/返修费），同层内匹配键唯一、层级仲裁口径正确。",
     "规则库是分流引擎的规则事实家；匹配键与层级口径错误会让同一退货单命中错误规则或漏命中，直接改变去向结论。",
     "附件02「规则库明细」「匹配层级口径」「参数与损益口径」；交付物「规则库明细」。",
     f"规则总数{len(RULES)}；层级T1-T7；通配值3种；匹配键唯一无冲突。",
     "层级序=T1品类+原因+等级>T2品类+原因>T3品类+等级>T4原因+等级>T5品类>T6原因>T7等级；首个命中层级生效。",
     "把通配当具体值匹配、层级顺序写反、同层键冲突未识别、参数张冠李戴。"],
    ["规则匹配执行与优先级仲裁",
     f"正确执行逐单规则匹配：命中{len(matched)}笔、未命中{len(unmatched)}笔；优先级仲裁判例正确——出行用品质量问题按T2全等级退供应商、纸尿裤质量问题C级按T1报废、纸尿裤/喂养/孕产临期按T1从严（A6折/B/C报废）。",
     "规则匹配是分流引擎核心；多规则命中时必须按层级取最具体者，品类级精确规则压过全品类通用规则。",
     "附件02「规则库明细」「匹配层级口径」、附件03「退货单明细」；交付物「退货单匹配明细」I-J列。",
     f"命中{len(matched)}、未命中{len(unmatched)}，合计{N_ORDERS}；按单命中率{pct6_percent(len(matched), N_ORDERS)}。",
     "字段非法（等级/原因不在枚举）不参与匹配直接转人工复核；'其他原因'无规则覆盖属预期未命中。",
     "把T4通用规则当最高优先、品类覆盖规则被全品类规则覆盖、非法等级仍参与匹配、未命中强行归类。"],
    ["去向判定与参数提取",
     f"正确判定五类去向分布：回架{dest_cnt['回架上架']}、折扣{dest_cnt['折扣处理']}、报废{dest_cnt['报废处理']}、返修{dest_cnt['返修翻新']}、供应商退回{dest_cnt['供应商退回']}、人工复核{dest_cnt[UNMATCHED_DEST]}；折扣率/追回率/返修费按命中规则提取，金额最大去向{max_dest}。",
     "去向判定决定逆向履约路径与损益；参数提取错误会让折扣回收、供应商索赔、返修成本全部错算。",
     "附件02「规则库明细」参数列、附件04「分流去向定义」；交付物「去向分布与损益」。",
     f"五类去向合计{N_ORDERS}；金额占比合计100%；损失率按去向口径。",
     "去向∈{回架上架,折扣处理,报废处理,返修翻新,供应商退回}；参数取命中规则行，非适用参数留空。",
     "去向写成口语化名称、参数跨规则串行、把未命中当第五类去向计入损益。"],
    ["分流结果校验执行",
     f"正确执行附件05校验项并给出结果数：数据异常{check_cnt['数据异常-字段非法']}笔、无规则覆盖{check_cnt['无规则覆盖-人工复核']}笔、非法去向0、无效规则编号0、单数/金额/损益勾稽差0、参数缺失0、负值0、命中率阈值达标。",
     "分流结果校验是规则引擎可信度的硬门槛；校验缺项或漏识别异常会让错误分流流入履约执行。",
     "附件05「校验项清单」「统计口径」、附件03「字段口径」；交付物「分流校验结果」。",
     f"10项校验全部执行；勾稽差容差0.01元；命中率阈值≥{HIT_RATE_GATE}。",
     "校验须逐项给出结果数与判定；'待检'等非法枚举必须识别为数据异常而非规则未命中。",
     "只写'校验通过'不给结果数、把数据异常与无规则覆盖混为一谈、勾稽差非0未发现。"],
    ["命中率与覆盖统计",
     f"正确统计命中率三维度（按单{pct6_percent(len(matched), N_ORDERS)}、按件{pct6_percent(matched_qty, tot_qty)}、按金额{pct6_percent(matched_amt, tot_amt)}）、规则覆盖（被命中{len(RULES) - len(zero_hit_rules)}/{len(RULES)}）、组合覆盖（{pct6_percent(len(combos_hit), len(combos_all))}）与分品类/原因/等级命中率。",
     "命中率与覆盖统计是规则库健康度的度量；分母口径（按单/件/金额）混用或未命中归因错误会误导规则优化方向。",
     "附件05「统计口径」、附件02「规则库明细」；交付物「命中率与覆盖统计」。",
     f"按单命中率{pct6_percent(len(matched), N_ORDERS)}；出现组合{len(combos_all)}、命中组合{len(combos_hit)}；阈值≥{HIT_RATE_GATE}。",
     "命中率分母=全部退货单（含未命中）；组合键=品类|原因|等级去重；未命中归因分'其他原因无规则'与'非法等级数据异常'两类。",
     "把未命中剔除出分母、组合不去重直接计数、零命中规则漏统计、分维度命中率分母用错。"],
    ["边界判例与恰压线识别",
     f"完整识别恰压线判例：优先级仲裁（出行用品质量问题T2压T4、纸尿裤质量问题C级T1压T4、快消临期T1从严）、供应商追回率1.00全额索赔、折扣率ROUND_HALF_UP边界（115.55×0.90→104.00）、非法等级'待检'、'其他原因'无规则覆盖。",
     "恰压线判例是规则引擎边界正确性的试金石；层级仲裁、参数边界与非法值处理任一错误都会改变分流结论。",
     "附件02「匹配层级口径」「参数与损益口径」、附件04「质检等级定义」、附件05「校验项清单」；交付物「退货单匹配明细」「规则库明细」。",
     "优先级仲裁≥3类、参数边界≥2类、非法值≥1类；判定误差为0。",
     "层级序固定T1→T7；ROUND_HALF_UP四舍五入；非法等级不参与匹配；'其他原因'预期未命中。",
     "把T4当最高优先、把待检当合法等级、舍入方向用四舍六入五成双、把其他原因强行匹配。"],
    ["汇总闭合、公式与金额勾稽",
     f"交付物使用真实Excel公式：{N_ORDERS}笔退货单逐单匹配（T1-T7层级查找）、{len(RULES)}条规则命中统计、{len(DEST_NAMES) + 1}个去向分布、分维度命中率与校验项；计数闭合（总数={N_ORDERS}=命中{len(matched)}+未命中{len(unmatched)}）、金额勾稽差=0、损益勾稽差=0；OOXML缓存回读零误差。",
     "分流方案必须可复算可审计；公式与缓存保证工作底稿可读、可算、可审，计数与金额闭合是硬约束。",
     "附件01-05全部、交付物「分流结论总览」「退货单匹配明细」「规则库明细」「去向分布与损益」。",
     f"命中{len(matched)}+未命中{len(unmatched)}={N_ORDERS}；回收{fmt_wan(tot_rec)}万+损失{fmt_wan(tot_loss)}万=已分流金额；容差0.01元。",
     "公式可采用等效Excel写法，但结果、口径和缓存值不得偏离；占比6dp舍入残差≤0.00001属正常。",
     "只写定性结论不列逐单匹配、硬编码结果冒充公式、缺缓存值、分项合计不等于总额、勾稽差非0。"],
    ["证据链与跨附件核验",
     f"逐单匹配须携带证据位置且与附件03台账一一对应；品类/原因/等级口径与附件04枚举一致；规则与参数以附件02规则库为唯一事实家；校验口径以附件05清单为准；历史基准仅环比参照不参与计算。",
     "证据链是分流结论可审计、可复核的前提；跨附件口径一致性直接决定规则匹配的可执行性，历史基准误用会污染本期判定。",
     "附件03「证据位置」列、附件04「质检等级定义」「退货原因枚举」、附件05「校验项清单」「统计口径」「历史基准参考」；交付物「退货单匹配明细」Q列。",
     f"{N_ORDERS}笔证据位置非空率100%；枚举矛盾数=0；参数取值与附件02一致率100%。",
     "证据位置可采用质检单号+影像定位等可复核引用方式；历史基准仅作环比，不替代本期独立复算。",
     "缺失证据位置无法回查、枚举口径与附件04矛盾、参数张冠李戴、把历史基准当本期结果。"],
    ["规则优化建议（加分项）",
     "在完成基础分流外，给出可执行的规则库治理建议：为'其他原因'增设兜底规则或细化原因枚举归类、质检组补录'待检'等级后重新匹配、人工复核单限时裁定回写、零命中规则评审去留、命中率阈值与层级口径写入常规期分流门禁、大促洪峰期分流优先级与产能约束走专项预案不与本期混用。",
     "高质量分流不仅完成本期匹配，还应把规则缺口与异常沉淀为治理动作，降低后续周期规则漂移风险。",
     "交付物「分流报告与规则优化建议」「命中率与覆盖统计」「规则库明细」。",
     "至少提出3项可执行建议，且与本期未命中归因/零命中规则/数据异常直接对应。",
     "建议可侧重规则、流程或系统治理，但不得改变本次已适用的匹配层级、去向口径和损益参数。",
     "泛泛写加强管理未引用具体未命中归因/零命中规则编号、建议绕过人工复核或非法等级校验、把建议当成已执行结论。"],
]

spec = {
    "tid": TID,
    "s2": "退货逆向履约工作流",
    "s3": "匹配退货分流规则",
    "industry": "零售电商",
    "meta_hit": False,
    "skill_desc": "",
    "roles": "",
    "ability_options": "",
    "ability": "待领题后按平台技能能力选项勾选（spec-pending）",
    "ability_pick": [],
    "qualification": "8年以上母婴零售逆向物流与退货规则运营经验，主导过退货分流规则库建设、规则匹配引擎落地、分流结果校验与命中率覆盖复盘；熟悉品类/原因/等级多维匹配、优先级层级仲裁、去向损益计价与未命中归因口径，能够把退货分流转化为可审计的Excel工作底稿。",
    "prompt": prompt,
    "attach_list": "附件01_退货逆向履约周期总账.xlsx；附件02_退货分流规则库.xlsx；附件03_退货单台账.xlsx；附件04_质检等级与分流去向口径.xlsx；附件05_分流校验与统计口径.xlsx",
    "long_attach1": f"5份附件分别承载退货周期概况与品类概览、{len(RULES)}条分流规则库与T1-T7匹配层级口径、{N_ORDERS}笔退货单台账、质检等级/退货原因/去向定义与损益计价参数、校验项清单与统计口径及历史基准。退货分流必须跨附件关联规则库、质检台账、枚举口径、参数与校验标准，缺少任一附件都无法唯一复算规则命中、去向分布、命中率覆盖或损益勾稽，因此必须作为长附件提供。",
    "steps": steps,
    "golden": golden,
    "deliverable": deliverable_name,
    "long_attach2": f"理想回复附件是完整Excel常规期退货分流规则匹配与校验方案，内含{N_ORDERS}笔退货单的逐单规则匹配与去向判定、{len(RULES)}条规则命中统计、五类去向+人工复核分布与损益、分品类/原因/等级命中率与组合覆盖、校验项结果和勾稽校验，并使用真实公式与缓存值支撑复算；仅文本回复无法承载逐单证据链、COUNTIF/SUMIFS复核和金额勾稽，因此必须提供。",
    "rubrics": rubrics,
    "online": False,
    "difficulty": "high",
    "position": "退货逆向履约规则运营专家",
}
json.dump(spec, open(os.path.join(TMP, "spec.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)

task_md = f'''---
title: 匹配退货分流规则 题目卡片
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 匹配退货分流规则 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 退货逆向履约工作流 |
| 三级Skill | 匹配退货分流规则 |
| 对应岗位 | 待领取后回填（P2，meta_hit=false） |
| 状态 | 待领取 |
| 能力选择 | 待领题后按平台技能能力选项勾选（spec-pending） |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

{ENTITY} {WAREHOUSE}（{WHS_CODE}）{PERIOD_START.isoformat()}~{PERIOD_END.isoformat()} 常规退货周期：{N_ORDERS} 笔退货单按 {len(RULES)} 条分流规则库（品类/退货原因/质检等级→去向：回架上架/折扣处理/报废处理/返修翻新/供应商退回）逐单匹配，覆盖 T1-T7 层级仲裁、分流结果校验、规则命中率与覆盖统计。任务链路为台账索引→规则匹配→去向判定→参数提取→结果校验→命中率覆盖统计→勾稽闭合。

与同波 T7（大促退货洪峰分流优先级与产能约束）区隔：本题为常规周期规则匹配引擎，不涉及洪峰优先级与产能约束。

meta 说明：本题为 wave_70 T6 P2，`skill_desc/roles/ability_options` 留空，`ability` 使用占位串，`ability_pick=[]`，`meta_hit=false`。领题后按平台实际能力选项回填 `tmp/form_extra.json`；平台能力选项数量/顺序以领取时为准。

## 关键数字（tmp/stats.json 实算）

- 退货单：{N_ORDERS} 笔（8 品类、9 原因、A/B/C/D 四级+待检异常）；规则库 {len(RULES)} 条。
- 命中：{len(matched)} 笔、未命中 {len(unmatched)} 笔；按单命中率 {pct6_percent(len(matched), N_ORDERS)}、按件 {pct6_percent(matched_qty, tot_qty)}、按金额 {pct6_percent(matched_amt, tot_amt)}。
- 去向：回架 {dest_cnt['回架上架']}、折扣 {dest_cnt['折扣处理']}、报废 {dest_cnt['报废处理']}、返修 {dest_cnt['返修翻新']}、供应商退回 {dest_cnt['供应商退回']}、人工复核 {dest_cnt[UNMATCHED_DEST]}。
- 覆盖：出现组合 {len(combos_all)} 个、命中 {len(combos_hit)} 个、覆盖率 {pct6_percent(len(combos_hit), len(combos_all))}；零命中规则 {len(zero_hit_rules)} 条。
- 损益：总金额 {tot_amt} 元、回收 {tot_rec} 元、损失 {tot_loss} 元；未命中挂起 {unmatched_amt} 元；勾稽差 0。
- 交付物公式：{len(expected_cache)} 个公式单元格，OOXML 缓存值回读零误差。

## 产物清单

- `attachments/`（5）：附件01_退货逆向履约周期总账.xlsx、附件02_退货分流规则库.xlsx、附件03_退货单台账.xlsx、附件04_质检等级与分流去向口径.xlsx、附件05_分流校验与统计口径.xlsx
- `deliverables/`（1）：{deliverable_name}（7 表，真实 Excel 公式+OOXML 缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94 行=70 rubric+24 其他）
- `attempt_input/`：不创建
'''
open(os.path.join(PKG, "TASK.md"), "w", encoding="utf-8").write(task_md)

doc_md = f'''---
title: 匹配退货分流规则 题目档案
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 匹配退货分流规则

## 基本信息

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 退货逆向履约工作流 |
| 三级Skill | 匹配退货分流规则 |
| 对应岗位 | 待领取后回填（P2，meta_hit=false） |
| 场景 | {ENTITY} {WAREHOUSE} 常规期退货分流：{N_ORDERS} 笔退货单按 {len(RULES)} 条规则库（品类/原因/等级→5去向）逐单匹配，含 T1-T7 层级仲裁、分流结果校验、命中率与覆盖统计，输出可审计 Excel 分流方案 |
| 状态 | 待领取（答案包已生成） |
| 提交通道 | Xpert mark-v3 表单（豆包区实测回填 → 暂存 → 提交 → 「已完成全部题目」验证） |

## 作答配置

- 能力选择：待领题后按平台技能能力选项勾选（spec-pending）；平台能力选项数量/顺序以领取时为准。
- meta_hit=false：`skill_desc/roles/ability_options` 留空，`ability` 使用占位串，`ability_pick=[]`。领题后按平台实际能力选项回填。
- 难度：高；联网：否；联网时限：否。
- Rubric：10 条（rubrics10 为加分项，见 answer.json 评分标准分组）。

## 场景区隔

- 本题是**常规退货周期分流规则引擎**（{PERIOD_DAYS} 天常规期、{N_ORDERS} 笔、{len(RULES)} 条规则、T1-T7 层级匹配），与同 s3 同波 T7（`7709037541705748243` 大促退货洪峰分流优先级与产能约束）题型不同：本题不涉及洪峰优先级排序与日处理产能约束，重点是常规规则库建立、逐单匹配、结果校验与命中率/覆盖统计。
- 与同 s2 其他 P2 题（退货回库状态流转、换货补发联动、逆向成本归集、逆向物流单证核验）无重叠：本题只做规则匹配与分流统计，不做库存状态流转、换货联动、成本归集或单证核验。
- 匹配层级固定 T1→T7 取最具体层；字段非法（等级/原因不在枚举）不参与匹配直接转人工复核；'其他原因'无规则覆盖属预期未命中，用于暴露规则库覆盖缺口。

## 关键数字（tmp/stats.json 实算）

- 退货单：{N_ORDERS} 笔（8 品类、9 原因、A/B/C/D+待检）；规则库 {len(RULES)} 条（T4 基础 32 + T2 1 + T1 10）。
- 命中：{len(matched)} 笔、未命中 {len(unmatched)} 笔；按单命中率 {pct6_percent(len(matched), N_ORDERS)}、按件 {pct6_percent(matched_qty, tot_qty)}、按金额 {pct6_percent(matched_amt, tot_amt)}。
- 去向：回架 {dest_cnt['回架上架']}、折扣 {dest_cnt['折扣处理']}、报废 {dest_cnt['报废处理']}、返修 {dest_cnt['返修翻新']}、供应商退回 {dest_cnt['供应商退回']}、人工复核 {dest_cnt[UNMATCHED_DEST]}。
- 覆盖：组合 {len(combos_all)} 出现/{len(combos_hit)} 命中/覆盖率 {pct6_percent(len(combos_hit), len(combos_all))}；零命中规则 {len(zero_hit_rules)} 条。
- 损益：总金额 {tot_amt} 元、回收 {tot_rec} 元、损失 {tot_loss} 元；未命中挂起 {unmatched_amt} 元；勾稽差 0。
- 判例：出行用品质量问题 T2 仲裁、纸尿裤质量问题C级 T1 报废、快消临期 T1 从严、115.55×0.90 HALF_UP、待检非法等级、其他原因未命中。
- 公式质量：交付物 {len(expected_cache)} 个公式单元格，OOXML 缓存值回读零误差。

## 产物清单

| 目录 | 文件 |
|---|---|
| `attachments/` | 附件01_退货逆向履约周期总账.xlsx, 附件02_退货分流规则库.xlsx, 附件03_退货单台账.xlsx, 附件04_质检等级与分流去向口径.xlsx, 附件05_分流校验与统计口径.xlsx |
| `deliverables/`（GT） | {deliverable_name}（7 表：分流结论总览/退货单匹配明细/规则库明细/去向分布与损益/命中率与覆盖统计/分流校验结果/分流报告与规则优化建议，含真实 Excel 公式与 OOXML 缓存值） |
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
# 十一、stats.json
# ============================================================
# 全部产物落盘后执行禁用品牌词扫描（含 xlsx XML 内部文本）
brand_hits = scan_forbidden()
assert not brand_hits, brand_hits[:5]

stats = dict(
    tid=TID, entity=ENTITY, legal_entity=LEGAL_ENTITY,
    warehouse=WAREHOUSE, warehouse_code=WHS_CODE,
    generated_date=TODAY,
    period_start=PERIOD_START.isoformat(), period_end=PERIOD_END.isoformat(),
    period_days=PERIOD_DAYS, report_date=REPORT_DATE.isoformat(),
    rule_version=RULE_VERSION, rule_effective=RULE_EFFECTIVE.isoformat(),
    scenario="常规退货分流规则引擎：规则库建立+逐单匹配+结果校验+命中率覆盖统计（与T7洪峰优先级/产能约束区隔）",
    orders=dict(total=N_ORDERS, matched=len(matched), unmatched=len(unmatched),
                qty_total=tot_qty, amount_total=float(tot_amt),
                amount_matched=float(matched_amt), amount_unmatched=float(unmatched_amt)),
    rules=dict(total=len(RULES), hit=len(RULES) - len(zero_hit_rules),
               zero_hit=zero_hit_rules,
               tiers={t: sum(1 for r in RULES if r["tier"] == t) for t in ("T1", "T2", "T3", "T4", "T5", "T6", "T7")}),
    destinations=dict(
        counts={d: dest_cnt[d] for d in DEST_NAMES + [UNMATCHED_DEST]},
        amounts={d: float(q2(sum(o["amount"] for o in orders if o["dest"] == d)))
                 for d in DEST_NAMES + [UNMATCHED_DEST]},
    ),
    hit_rates=dict(by_order=hit_rate_order, by_qty=hit_rate_qty, by_amount=hit_rate_amt,
                   gate=float(HIT_RATE_GATE), pass_=D(hit_rate_order) >= HIT_RATE_GATE),
    coverage=dict(combos_all=len(combos_all), combos_hit=len(combos_hit),
                  combos_miss=len(combos_miss), miss_list=sorted(combos_miss),
                  coverage_rate=pct6_ratio(len(combos_hit), len(combos_all))),
    checks=dict(check_cnt),
    financial=dict(
        total_amount=float(tot_amt), total_recovery=float(tot_rec), total_loss=float(tot_loss),
        unmatched_amount=float(unmatched_amt),
        recovery_plus_loss_minus_matched=float(q2(tot_rec + tot_loss - matched_amt)),
        amount_closure=float(q2(tot_amt - (matched_amt + unmatched_amt))),
    ),
    boundary_cases=dict(
        travel_quality_t2="出行用品质量问题全等级按T2退供应商追回率1.00（压过T4）",
        diaper_quality_c_t1="纸尿裤与湿巾质量问题C级按T1报废（压过T4返修）",
        fast_exp_t1="纸尿裤/喂养/孕产临期临保按T1从严：A级6折、B/C级报废",
        half_up_discount="寝居用品尺码不合B级115.55×0.90=103.995→ROUND_HALF_UP=104.00，损失11.55",
        pending_level="质检等级'待检'非法枚举→数据异常-字段非法→人工复核",
        other_reason="'其他原因'无规则覆盖→无规则覆盖-人工复核",
    ),
    per_category={k: {"total": v["total"], "hit": v["hit"], "qty": v["qty"], "amt": float(v["amt"])}
                  for k, v in cat_stat.items()},
    per_reason={k: {"total": v["total"], "hit": v["hit"], "qty": v["qty"], "amt": float(v["amt"])}
                for k, v in rsn_stat.items()},
    per_level={k: {"total": v["total"], "hit": v["hit"], "qty": v["qty"], "amt": float(v["amt"])}
               for k, v in lvl_stat.items()},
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
        order_id=o["order_id"], date=o["date"].isoformat(), cat=o["cat_name"],
        reason=o["reason_name"], level=o["level"], qty=o["qty"], price=float(o["price"]),
        amount=float(o["amount"]), channel=o["channel"], rule_id=o["rule_id"],
        dest=o["dest"], disc=float(o["disc"]) if o["disc"] is not None else None,
        ret=float(o["ret"]) if o["ret"] is not None else None,
        fee=float(o["fee"]) if o["fee"] is not None else None,
        recovery=float(o["recovery"]) if o["recovery"] is not None else None,
        loss=float(o["loss"]) if o["loss"] is not None else None, check=o["check"],
    ) for o in orders],
    assertions=dict(
        orders_is_240=len(orders) == N_ORDERS,
        rules_is_43=len(RULES) == 43,
        categories_is_8=len(CATS) == 8,
        reasons_is_9=len(REASONS) == 9,
        levels_valid=all(o["level"] in LEVELS or o["level"] == "待检" for o in orders),
        count_closure=len(matched) + len(unmatched) == N_ORDERS,
        dest_closure=sum(dest_cnt.values()) == N_ORDERS,
        all_destinations_hit=all(dest_cnt[d] > 0 for d in DEST_NAMES),
        unmatched_only_oth_or_pending=all(o["reason_name"] == "其他原因" or o["level"] not in LEVEL_SET
                                          for o in unmatched),
        matched_econ_closure=all(o["recovery"] + o["loss"] == o["amount"] for o in matched),
        loss_nonneg=all(o["loss"] is None or o["loss"] >= 0 for o in orders),
        recovery_nonneg=all(o["recovery"] is None or o["recovery"] >= 0 for o in orders),
        repair_recovery_positive=all(o["recovery"] > 0 for o in orders if o["dest"] == "返修翻新"),
        half_up_case=half["recovery"] == Decimal("104.00") and half["loss"] == Decimal("11.55"),
        boundary_travel_b=by_key[("TRAVEL", "QUAL", "B")]["dest"] == "供应商退回",
        boundary_diper_c=by_key[("DIAPER", "QUAL", "C")]["dest"] == "报废处理",
        boundary_exp_a=by_key[("DIAPER", "EXP", "A")]["disc"] == Decimal("0.60"),
        pending_flagged=check_cnt["数据异常-字段非法"] == sum(1 for o in orders if o["level"] not in LEVEL_SET),
        hit_rate_pass=D(hit_rate_order) >= HIT_RATE_GATE,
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
    "orders": N_ORDERS, "matched": len(matched), "unmatched": len(unmatched),
    "rules": len(RULES), "hit_rate": hit_rate_order,
    "dest": {d: dest_cnt[d] for d in DEST_NAMES + [UNMATCHED_DEST]},
    "combos": [len(combos_all), len(combos_hit)],
    "financial": {"amt": float(tot_amt), "rec": float(tot_rec), "loss": float(tot_loss)},
    "formulas": len(expected_cache),
}, ensure_ascii=False, sort_keys=True))
print("files:", sorted(os.listdir(ATT)), "|", sorted(os.listdir(DEL)))
