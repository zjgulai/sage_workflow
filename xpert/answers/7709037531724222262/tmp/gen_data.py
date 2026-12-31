#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037531724222262 搜索与站内流量运营工作流 > 筛选商品目标关键词（P1，meta_hit=true）
场景：棉朵BloomBaby TikTok Shop US 黑五网一搜索广告，婴幼儿辅食零食冷启动 8 SKU、240 条候选词。
产出：attachments/ 5 份输入 xlsx + deliverables/ 1 份 GT xlsx（真实公式+OOXML缓存）+ tmp/stats.json。
输入附件只写原始事实、规则、约束与证据；不预置逐行筛选结论、归属 SKU、目标/排除标签。
"""
import hashlib
import json
import os
import re
import sys
import zipfile
import xml.etree.ElementTree as ET
from collections import Counter, defaultdict
from datetime import date
from decimal import Decimal, ROUND_HALF_UP

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))
from xlsx_common import autowidth  # noqa: E402

TID = "7709037531724222262"
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
TMP = HERE
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ENTITY = "棉朵BloomBaby"
LEGAL_ENTITY = "棉朵（上海）母婴科技有限公司"
WINDOW_START = date(2025, 11, 1)
WINDOW_END = date(2025, 11, 10)
DECISION_DATE = date(2025, 11, 15)
CAMPAIGN_START = date(2025, 11, 28)
CAMPAIGN_END = date(2025, 12, 1)
CAMPAIGN_DAYS = 4
TOTAL_CAP = 40
SKU_CAP = 6
MIN_VOLUME = 300
MAX_COMPETITION = 80
MIN_RELEVANCE = 60
RESERVE_RATIO = Decimal("0.75")
SAMPLE_FALLBACK_LIMIT = 3000

HDR_FILL = PatternFill("solid", fgColor="1F4E78")
HDR_FONT = Font(color="FFFFFF", bold=True, size=10)
TITLE_FONT = Font(bold=True, size=12, color="1F4E78")
NOTE_FONT = Font(italic=True, size=9, color="595595")
THIN = Border(left=Side(style="thin", color="D9D9D9"), right=Side(style="thin", color="D9D9D9"),
              top=Side(style="thin", color="D9D9D9"), bottom=Side(style="thin", color="D9D9D9"))
FORMULA_CACHE = {}

DATE_FMT = "yyyy-mm-dd"
NUM2_FMT = "#,##0.00"
NUM4_FMT = "0.0000"
PCT6_FMT = "0.000000%"
INT_FMT = "#,##0"


def D(x):
    return x if isinstance(x, Decimal) else Decimal(str(x))


def q2(x):
    return D(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def q4(x):
    return D(x).quantize(Decimal("0.0001"), rounding=ROUND_HALF_UP)


def q6(x):
    return D(x).quantize(Decimal("0.000001"), rounding=ROUND_HALF_UP)


def fnum(x):
    return float(x) if isinstance(x, Decimal) else x


def decmul(*args):
    out = Decimal("1")
    for a in args:
        out *= D(a)
    return out


def put(ws, row, col, val, fmt=None, bold=False, fill=None):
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


def write_table(ws, start_row, headers, rows, fmts=None, widths=None, title=None, notes=None):
    r = start_row
    if title:
        ws.cell(row=r, column=1, value=title).font = TITLE_FONT
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=len(headers))
        r += 3
    header_row = r
    for c, h in enumerate(headers, 1):
        put(ws, header_row, c, h, bold=True, fill=HDR_FILL)
    ws.row_dimensions[header_row].height = 30
    first_data_row = header_row + 1
    for ri, row in enumerate(rows):
        rr = first_data_row + ri
        for c, v in enumerate(row, 1):
            put(ws, rr, c, v, fmt=(fmts or {}).get(c))
    last_data_row = first_data_row + len(rows) - 1 if rows else header_row
    if widths:
        autowidth(ws, widths)
    if notes:
        nr = last_data_row + 2
        for n in notes:
            ws.cell(row=nr, column=1, value=n).font = NOTE_FONT
            ws.merge_cells(start_row=nr, start_column=1, end_row=nr, end_column=len(headers))
            nr += 1
    ws.freeze_panes = ws.cell(first_data_row, 1).coordinate
    return header_row, first_data_row, last_data_row


def save_with_cache(wb, path):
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
    wbf = openpyxl.load_workbook(path, data_only=False)
    wbv = openpyxl.load_workbook(path, data_only=True)
    errors = []
    formulas = {}
    cached = {}
    for wsx in wbf.worksheets:
        for row in wsx.iter_rows():
            for cell in row:
                if isinstance(cell.value, str) and cell.value.startswith("="):
                    formulas[(wsx.title, cell.coordinate)] = cell.value
    for wsx in wbv.worksheets:
        for row in wsx.iter_rows():
            for cell in row:
                key = (wsx.title, cell.coordinate)
                if key in expected:
                    cached[key] = cell.value
    for key, exp in expected.items():
        if key not in formulas:
            errors.append(f"{key[0]}!{key[1]} 公式丢失")
            continue
        val = cached.get(key)
        if isinstance(exp, (int, float)) and isinstance(val, (int, float)):
            if abs(float(val) - float(exp)) > 1e-7:
                errors.append(f"{key[0]}!{key[1]} cache={val!r} expected={exp!r}")
        elif val != exp:
            errors.append(f"{key[0]}!{key[1]} cache={val!r} expected={exp!r}")
    wbf.close()
    wbv.close()
    return errors


# ============================================================
# 一、SKU、类目基准、季节与合规事实
# ============================================================
SKUS = [
    dict(sku="SKU-FS-001", product="有机原味米粉（6月龄+）", family="cereal", age_min=6,
         price=D("12.99"), cost=D("6.20"), units=D("2.60"), budget=D("260.00"),
         cat3="infant_cereal", cat2="baby_staple", certifications="USDA Organic",
         ingredients={"rice", "organic", "plain", "whole grain"},
         forms={"cereal", "rice cereal", "infant cereal", "baby cereal", "powder"},
         usecases={"first food", "first foods", "breakfast", "spoon feeding", "stage 1", "multi pack", "bulk"}),
    dict(sku="SKU-FS-002", product="高铁香蕉米粉（6月龄+）", family="cereal", age_min=6,
         price=D("13.49"), cost=D("6.45"), units=D("2.50"), budget=D("240.00"),
         cat3="infant_cereal", cat2="baby_staple", certifications="高铁营养强化",
         ingredients={"rice", "banana", "iron", "whole grain"},
         forms={"cereal", "rice cereal", "infant cereal", "baby cereal", "powder"},
         usecases={"first food", "first foods", "breakfast", "spoon feeding", "iron rich", "stage 1", "multi pack"}),
    dict(sku="SKU-FS-003", product="草莓果蔬溶豆（8月龄+）", family="melts", age_min=8,
         price=D("8.99"), cost=D("3.85"), units=D("3.20"), budget=D("230.00"),
         cat3="fruit_veggie_melts", cat2="baby_snacks", certifications="无添加蔗糖",
         ingredients={"strawberry", "fruit", "vegetable", "veggie"},
         forms={"melts", "fruit melts", "snacks", "freeze dried"},
         usecases={"finger food", "finger foods", "baby led weaning", "self feeding", "travel", "daycare", "multi pack", "no mess"}),
    dict(sku="SKU-FS-004", product="蓝莓酸奶溶豆（10月龄+）", family="melts", age_min=10,
         price=D("9.49"), cost=D("4.20"), units=D("3.00"), budget=D("210.00"),
         cat3="yogurt_melts", cat2="baby_snacks", certifications="含活性乳酸菌",
         ingredients={"blueberry", "yogurt", "dairy", "probiotic"},
         forms={"melts", "yogurt melts", "yogurt bites", "snacks", "freeze dried"},
         usecases={"finger food", "finger foods", "finger feeding", "baby led weaning", "self feeding", "probiotic", "multi pack"}),
    dict(sku="SKU-FS-005", product="原味磨牙米饼（6月龄+）", family="teething", age_min=6,
         price=D("7.99"), cost=D("3.10"), units=D("3.40"), budget=D("190.00"),
         cat3="teething_biscuits", cat2="baby_snacks", certifications="无添加盐",
         ingredients={"rice", "plain"},
         forms={"teething biscuits", "teething crackers", "teething wafers", "rice rusks", "biscuits", "crackers", "rice cakes", "snacks"},
         usecases={"teething relief", "finger food", "finger foods", "self feeding", "travel", "multi pack", "weaning"}),
    dict(sku="SKU-FS-006", product="苹果胡萝卜泡芙条（8月龄+）", family="puffs", age_min=8,
         price=D("8.49"), cost=D("3.55"), units=D("3.30"), budget=D("240.00"),
         cat3="baby_puffs", cat2="baby_snacks", certifications="非油炸",
         ingredients={"apple", "carrot", "corn", "vegetable", "veggie"},
         forms={"puffs", "puff snacks", "snacks", "finger food"},
         usecases={"finger food", "finger foods", "baby led weaning", "self feeding", "travel", "daycare", "multi pack", "value pack"}),
    dict(sku="SKU-FS-007", product="鸡肉胡萝卜肉泥（7月龄+）", family="meat_puree", age_min=7,
         price=D("10.99"), cost=D("5.25"), units=D("2.70"), budget=D("170.00"),
         cat3="meat_puree", cat2="baby_staple", certifications="无添加盐",
         ingredients={"chicken", "carrot", "meat", "protein"},
         forms={"puree", "pouch", "dinner"},
         usecases={"spoon feeding", "high protein", "stage 2", "lunchbox", "multi pack"}),
    dict(sku="SKU-FS-008", product="梨西梅混合果泥（6月龄+）", family="fruit_puree", age_min=6,
         price=D("9.99"), cost=D("4.60"), units=D("2.90"), budget=D("200.00"),
         cat3="fruit_puree", cat2="baby_staple", certifications="USDA Organic；无添加蔗糖",
         ingredients={"pear", "prune", "fruit", "organic"},
         forms={"puree", "fruit puree", "pouch"},
         usecases={"spoon feeding", "constipation", "stage 1", "on the go", "travel", "multi pack"}),
]
SKU_BY_ID = {s["sku"]: s for s in SKUS}
for s in SKUS:
    s["margin_unit"] = q2(s["price"] - s["cost"])
    s["margin_order"] = q2((s["price"] - s["cost"]) * s["units"])

CAT3_BENCH = {
    "infant_cereal": dict(cvr=D("0.042000"), sample=5200, label="婴幼儿谷物米粉"),
    "fruit_veggie_melts": dict(cvr=D("0.049000"), sample=2600, label="果蔬溶豆"),
    "yogurt_melts": dict(cvr=D("0.051000"), sample=1800, label="酸奶溶豆"),
    "teething_biscuits": dict(cvr=D("0.046000"), sample=2800, label="磨牙饼干"),
    "baby_puffs": dict(cvr=D("0.048000"), sample=9600, label="婴幼儿泡芙"),
    "meat_puree": dict(cvr=D("0.038000"), sample=2400, label="肉类辅食泥"),
    "fruit_puree": dict(cvr=D("0.045000"), sample=7400, label="水果辅食泥"),
}
CAT2_BENCH = {
    "baby_staple": dict(cvr=D("0.036000"), sample=46000, label="婴幼儿主食辅食"),
    "baby_snacks": dict(cvr=D("0.040000"), sample=24000, label="婴幼儿零食"),
}
SEASON = {
    "brand": dict(conv=D("1.10"), demand=D("1.05"), label="自有品牌词"),
    "staple": dict(conv=D("1.15"), demand=D("1.18"), label="主食辅食词"),
    "snacks": dict(conv=D("1.30"), demand=D("1.35"), label="零食词"),
    "usecase": dict(conv=D("1.25"), demand=D("1.25"), label="场景词"),
    "seasonal_deal": dict(conv=D("1.45"), demand=D("1.60"), label="黑五网一交易词"),
    "competitor": dict(conv=D("1.00"), demand=D("1.20"), label="竞品词"),
    "nonintent": dict(conv=D("0.90"), demand=D("1.00"), label="信息/非购买词"),
}
INTENT_SCORE = {"high": D("100"), "medium": D("70"), "low": D("40")}

# ============================================================
# 二、候选关键词池（240条）
# ============================================================
FAMILY_SKUS = {
    "cereal": ["SKU-FS-001", "SKU-FS-002"],
    "melts": ["SKU-FS-003", "SKU-FS-004"],
    "teething": ["SKU-FS-005"],
    "puffs": ["SKU-FS-006"],
    "meat_puree": ["SKU-FS-007"],
    "fruit_puree": ["SKU-FS-008"],
    "snacks_all": ["SKU-FS-003", "SKU-FS-004", "SKU-FS-005", "SKU-FS-006"],
    "all": [s["sku"] for s in SKUS],
}
INGREDIENT_VOCAB = ["whole grain", "rice", "organic", "banana", "iron", "strawberry", "blueberry",
                    "yogurt", "fruit", "vegetable", "veggie", "apple", "carrot", "chicken", "meat",
                    "pear", "prune", "corn", "wheat", "protein", "plain", "dairy"]
FORM_VOCAB = ["rice cereal", "infant cereal", "baby cereal", "yogurt melts", "fruit melts", "yogurt bites",
              "teething biscuits", "teething crackers", "teething wafers", "rice rusks", "rice cakes",
              "puff snacks", "cereal", "melts", "biscuits", "crackers", "puffs", "fruit puree",
              "puree", "snacks", "pouch", "powder", "freeze dried", "dinner", "finger food"]
USECASE_VOCAB = ["baby led weaning", "first foods", "first food", "finger feeding", "finger food", "finger foods",
                 "spoon feeding", "teething relief", "self feeding", "high protein", "iron rich", "on the go",
                 "multi pack", "value pack", "stage 1", "stage 2", "travel", "daycare", "airplane", "car",
                 "breakfast", "constipation", "lunchbox", "probiotic", "before bed", "bulk", "no mess",
                 "picky toddlers", "portable", "stroller", "soft", "weaning"]
CONFLICT_VOCAB = ["dairy free", "vegan", "vegetarian", "grain free", "organic"]
CONFLICT_SKUS = {
    "dairy free": {"SKU-FS-004"},
    "vegan": {"SKU-FS-007"},
    "vegetarian": {"SKU-FS-007"},
    "grain free": {"SKU-FS-001", "SKU-FS-002", "SKU-FS-005", "SKU-FS-006"},
    "organic": {"SKU-FS-002", "SKU-FS-003", "SKU-FS-004", "SKU-FS-005", "SKU-FS-006", "SKU-FS-007"},
}


def contains_phrase(text, phrase):
    return re.search(r"(?<![a-z])" + re.escape(phrase) + r"(?![a-z])", text) is not None


def vocab_hits(text, vocab):
    return sorted({p for p in vocab if contains_phrase(text, p)}, key=len, reverse=True)


def expand_families(items):
    out = []
    for item in items:
        out.extend(FAMILY_SKUS.get(item, [item]))
    return sorted(set(out))


def ptype_map(exact=(), adjacent=()):
    m = {}
    for sku in expand_families(adjacent):
        m[sku] = 1
    for sku in expand_families(exact):
        m[sku] = 2
    return m


def auto_metrics(keyword, group):
    h = int(hashlib.sha256(keyword.encode("utf-8")).hexdigest()[:10], 16)
    if group == "own_brand":
        volume = 320 + h % 2600
        cpc = Decimal(22 + (h // 11) % 30) / 100
        comp = 28 + (h // 17) % 34
        ctr = Decimal(24 + (h // 23) % 30) / 1000
    elif group == "competitor":
        volume = 520 + h % 12800
        cpc = Decimal(48 + (h // 11) % 62) / 100
        comp = 58 + (h // 17) % 36
        ctr = Decimal(20 + (h // 23) % 28) / 1000
    elif group == "head_category":
        volume = 1150 + h % 15800
        cpc = Decimal(35 + (h // 11) % 55) / 100
        comp = 50 + (h // 17) % 37
        ctr = Decimal(23 + (h // 23) % 31) / 1000
    elif group == "usecase":
        volume = 420 + h % 6100
        cpc = Decimal(28 + (h // 11) % 55) / 100
        comp = 38 + (h // 17) % 43
        ctr = Decimal(20 + (h // 23) % 33) / 1000
    elif group == "seasonal_deal":
        volume = 780 + h % 10600
        cpc = Decimal(38 + (h // 11) % 67) / 100
        comp = 48 + (h // 17) % 43
        ctr = Decimal(25 + (h // 23) % 36) / 1000
    elif group == "nonintent":
        volume = 380 + h % 7600
        cpc = Decimal(18 + (h // 11) % 44) / 100
        comp = 25 + (h // 17) % 48
        ctr = Decimal(12 + (h // 23) % 22) / 1000
    else:
        volume = 260 + h % 2500
        cpc = Decimal(26 + (h // 11) % 58) / 100
        comp = 36 + (h // 17) % 46
        ctr = Decimal(19 + (h // 23) % 33) / 1000
    return dict(volume=volume, ctr=q6(ctr), cpc=q2(cpc), competition=comp)


KEYWORDS = []


def add_kw(text, group, seasonal, exact, adjacent=(), intent="high", brand="none",
           overlap=False, overlap_tokens=(), volume=None, ctr=None, cpc=None, competition=None):
    low = text.lower()
    age = None
    m = re.search(r"(\d+)\s*month", low)
    if m:
        age = int(m.group(1))
    elif "stage 1" in low:
        age = 6
    elif "stage 2" in low:
        age = 7
    elif "toddler" in low:
        age = 12
    met = auto_metrics(low, group)
    if volume is not None:
        met["volume"] = volume
    if ctr is not None:
        met["ctr"] = q6(ctr)
    if cpc is not None:
        met["cpc"] = q2(cpc)
    if competition is not None:
        met["competition"] = competition
    KEYWORDS.append(dict(
        kw_id=f"KW-{len(KEYWORDS)+1:03d}", keyword=text, group=group, seasonal=seasonal,
        intent=intent, brand=brand, overlap=overlap, overlap_tokens=list(overlap_tokens), ptype=ptype_map(exact, adjacent),
        ingredients=set(vocab_hits(low, INGREDIENT_VOCAB)), forms=set(vocab_hits(low, FORM_VOCAB)),
        usecases=set(vocab_hits(low, USECASE_VOCAB)), conflicts=set(vocab_hits(low, CONFLICT_VOCAB)),
        age=age, **met))


# 自有品牌词16条
own_seed = [
    ("bloombaby", 2600, "0.041", "0.31", 38),
    ("bloom baby", 2300, "0.039", "0.29", 36),
    ("bloombaby baby food", 1480, "0.044", "0.35", 42),
    ("bloombaby baby snacks", 1320, "0.046", "0.36", 44),
    ("bloombaby rice cereal", 980, "0.052", "0.38", 46),
    ("bloombaby infant cereal", 760, "0.049", "0.36", 43),
    ("bloombaby yogurt melts", 690, "0.051", "0.34", 41),
    ("bloombaby teething biscuits", 520, "0.048", "0.32", 39),
    ("bloombaby baby puffs", 730, "0.050", "0.34", 40),
    ("bloombaby chicken puree", 420, "0.046", "0.30", 35),
    ("bloombaby fruit puree", 510, "0.047", "0.31", 36),
    ("bloombaby organic rice cereal", 390, "0.053", "0.37", 43),
    ("bloombaby banana cereal", 360, "0.050", "0.35", 40),
    ("bloombaby strawberry melts", 330, "0.049", "0.33", 38),
    ("bloombaby black friday", 860, "0.055", "0.42", 49),
    ("buy bloom baby snacks", 310, "0.027", "0.24", 31),
]
for text, vol, ctrv, cpcv, comp in own_seed:
    fam = "all"
    if "cereal" in text:
        fam = "cereal"
    elif "melts" in text:
        fam = "melts"
    elif "teething" in text:
        fam = "teething"
    elif "puffs" in text:
        fam = "puffs"
    elif "chicken" in text:
        fam = "meat_puree"
    elif "fruit puree" in text:
        fam = "fruit_puree"
    elif "snacks" in text:
        fam = "snacks_all"
    add_kw(text, "own_brand", "brand", [fam], intent="high", brand="own",
           volume=vol, ctr=D(ctrv), cpc=D(cpcv), competition=comp)

# 竞品商标词24条
competitor_seed = [
    "gerber baby food", "gerber rice cereal", "gerber puffs", "gerber yogurt melts",
    "happy baby puffs", "happy baby organics", "happy baby teething biscuits", "earths best baby food",
    "earths best organic cereal", "beechnut baby food", "beechnut melts", "little spoon baby food",
    "serenity kids meat puree", "ellas kitchen fruit puree", "plum organics baby food", "gerber alternative",
    "happy baby alternative", "gerber vs bloombaby", "happy baby vs bloom baby", "baby cereal gerber",
    "puffs happy baby", "organic baby food earths best", "meat puree serenity kids", "fruit puree ellas kitchen",
]
OVERLAP_VOCAB = ["cereal", "puffs", "melts", "teething", "baby food", "puree", "alternative"]
for text in competitor_seed:
    overlap_tokens = [tok for tok in OVERLAP_VOCAB if tok in text]
    overlap = bool(overlap_tokens)
    if not overlap:
        exact = []
    elif "cereal" in text:
        exact = ["cereal"]
    elif "teething" in text:
        exact = ["teething"]
    elif "puffs" in text:
        exact = ["puffs"]
    elif "melts" in text:
        exact = ["melts"]
    elif "meat puree" in text:
        exact = ["meat_puree"]
    elif "fruit puree" in text:
        exact = ["fruit_puree"]
    elif "puree" in text:
        exact = ["meat_puree", "fruit_puree"]
    else:
        exact = ["all"]
    add_kw(text, "competitor", "competitor", exact, intent="medium", brand="competitor",
           overlap=overlap, overlap_tokens=overlap_tokens)

# 头部类目词28条
head_seed = [
    ("baby food", "staple", ["all"], [], 16800, "0.031", "0.58", 78),
    ("baby snacks", "snacks", ["snacks_all"], ["cereal", "meat_puree", "fruit_puree"], 15200, "0.034", "0.62", 80),
    ("infant cereal", "staple", ["cereal"], [], 9400, "0.035", "0.51", 72),
    ("baby cereal", "staple", ["cereal"], [], 8800, "0.034", "0.49", 70),
    ("rice cereal", "staple", ["cereal"], [], 7600, "0.036", "0.48", 68),
    ("organic baby food", "staple", ["all"], [], 11200, "0.030", "0.66", 82),
    ("baby puree", "staple", ["meat_puree", "fruit_puree"], ["cereal"], 9800, "0.033", "0.52", 74),
    ("fruit puree", "staple", ["fruit_puree"], [], 6200, "0.036", "0.47", 66),
    ("meat puree", "staple", ["meat_puree"], [], 3900, "0.032", "0.39", 58),
    ("chicken baby food", "staple", ["meat_puree"], [], 4300, "0.034", "0.37", 56),
    ("baby yogurt melts", "snacks", ["melts"], [], 5200, "0.039", "0.46", 64),
    ("yogurt melts", "snacks", ["melts"], [], 5800, "0.040", "0.48", 66),
    ("fruit melts", "snacks", ["melts"], [], 3100, "0.037", "0.42", 58),
    ("freeze dried baby snacks", "snacks", ["melts"], ["puffs"], 2900, "0.036", "0.44", 60),
    ("teething biscuits", "snacks", ["teething"], [], 6100, "0.038", "0.43", 62),
    ("baby rice cakes", "snacks", ["teething"], ["puffs"], 3400, "0.034", "0.40", 59),
    ("teething crackers", "snacks", ["teething"], [], 2700, "0.035", "0.39", 57),
    ("baby puffs", "snacks", ["puffs"], [], 8400, "0.041", "0.50", 70),
    ("puffs for babies", "snacks", ["puffs"], [], 4600, "0.040", "0.47", 65),
    ("toddler snacks", "snacks", ["snacks_all"], [], 12100, "0.029", "0.64", 81),
    ("first finger foods", "usecase", ["snacks_all"], [], 5300, "0.037", "0.45", 63),
    ("stage 1 baby food", "staple", ["cereal", "fruit_puree"], ["meat_puree"], 4700, "0.035", "0.44", 62),
    ("stage 2 baby food", "staple", ["meat_puree", "fruit_puree"], ["cereal"], 4200, "0.034", "0.42", 60),
    ("high iron baby cereal", "staple", ["cereal"], [], 3900, "0.039", "0.45", 63),
    ("baby breakfast cereal", "usecase", ["cereal"], [], 2800, "0.036", "0.41", 58),
    ("dairy free baby snacks", "snacks", ["snacks_all"], [], 3600, "0.034", "0.49", 67),
    ("vegetarian baby food", "staple", ["cereal", "melts", "teething", "puffs", "fruit_puree"], ["meat_puree"], 4100, "0.031", "0.50", 68),
    ("baby finger food", "usecase", ["snacks_all"], [], 6900, "0.038", "0.52", 72),
]
for text, seas, exact, adj, vol, ctrv, cpcv, comp in head_seed:
    add_kw(text, "head_category", seas, exact, adj, intent="high",
           volume=vol, ctr=D(ctrv), cpc=D(cpcv), competition=comp)

# 长尾产品词96条
long_lists = [
    ("cereal", "staple", ["cereal"], [
        "organic rice cereal for babies", "iron fortified rice cereal", "banana rice cereal baby",
        "plain rice cereal 6 month", "organic infant cereal rice", "high iron rice cereal baby",
        "rice cereal for baby breakfast", "stage 1 rice cereal", "baby cereal 6 month rice",
        "baby cereal with iron", "plain infant cereal no added sugar", "whole grain rice cereal baby",
        "rice cereal bulk pack", "baby cereal powder rice", "organic baby cereal stage 1",
        "banana flavored infant cereal", "rice cereal for babies 6 months", "iron rice cereal for infants",
        "gluten free baby rice cereal", "single grain rice cereal", "baby rice cereal no added salt",
        "rice cereal first food", "rice cereal spoon feeding", "rice cereal multi pack",
    ]),
    ("melts", "snacks", ["melts"], [
        "strawberry yogurt melts baby", "blueberry yogurt melts", "fruit yogurt melts for babies",
        "freeze dried yogurt melts", "yogurt melts 10 month", "probiotic yogurt melts baby",
        "strawberry fruit melts baby", "dairy free fruit melts", "fruit and veggie melts",
        "baby yogurt bites blueberry", "melt in mouth baby snacks", "yogurt melts no added sugar",
        "berry yogurt melts toddler", "freeze dried fruit melts", "yogurt melts for finger feeding",
        "strawberry dairy free melts", "baby fruit melts organic", "yogurt melts multi pack",
    ]),
    ("teething", "snacks", ["teething"], [
        "teething biscuits for babies", "baby teething crackers 6 month", "rice teething biscuits",
        "teething wafers for infants", "hard teething biscuits baby", "teething snacks for 6 month old",
        "baby rice rusks teething", "plain teething biscuits", "wheat teething biscuits baby",
        "teething biscuit sticks", "organic teething wafers", "baby teething snacks no added sugar",
        "rice cakes for teething babies", "teething biscuits multi pack",
    ]),
    ("puffs", "snacks", ["puffs"], [
        "apple carrot baby puffs", "baby puffs 8 month", "veggie puffs for babies",
        "apple puffs baby snacks", "carrot puffs for infants", "baby puff snacks finger food",
        "puffs for baby led weaning", "corn puffs baby snacks", "baby puffs no added sugar",
        "apple cinnamon baby puffs", "vegetable puffs toddler", "puffs for self feeding baby",
        "baby puffs value pack", "soft puffs for babies", "grain puffs baby finger food",
        "baby puffs multi pack",
    ]),
    ("meat_puree", "staple", ["meat_puree"], [
        "chicken carrot baby puree", "chicken baby food puree", "meat puree for babies",
        "high protein baby puree chicken", "chicken vegetable baby food", "stage 2 meat baby food",
        "baby chicken dinner puree", "meat baby food 7 month", "chicken puree pouch baby",
        "baby food chicken carrots", "protein puree for infants", "chicken baby food multi pack",
    ]),
    ("fruit_puree", "staple", ["fruit_puree"], [
        "pear prune baby puree", "fruit puree for baby constipation", "pear baby food puree",
        "prune puree for infants", "mixed fruit puree baby", "stage 1 fruit puree",
        "pear prune puree pouch", "fruit baby food 6 month", "organic fruit puree baby",
        "baby fruit puree no added sugar", "fruit puree pouches for babies", "pear puree multi pack",
    ]),
]
for fam, seas, exact, items in long_lists:
    for text in items:
        add_kw(text, "longtail_product", seas, exact, intent="high")

# 场景词36条
usecase_seed = [
    ("baby led weaning snacks", ["snacks_all"], [], "high"),
    ("first finger foods for baby", ["snacks_all"], [], "high"),
    ("travel snacks for baby", ["snacks_all"], [], "medium"),
    ("daycare snacks for toddlers", ["snacks_all"], [], "medium"),
    ("airplane snacks for baby", ["snacks_all"], [], "medium"),
    ("car snacks for baby", ["snacks_all"], [], "medium"),
    ("healthy snacks for infants", ["snacks_all"], [], "medium"),
    ("teething relief snacks", ["teething"], ["puffs", "melts"], "high"),
    ("snacks for 6 month old baby", ["teething"], ["melts", "puffs"], "high"),
    ("snacks for 8 month old baby", ["melts", "teething", "puffs"], [], "high"),
    ("snacks for 10 month old baby", ["snacks_all"], [], "high"),
    ("breakfast ideas for baby cereal", ["cereal"], [], "medium"),
    ("quick breakfast for toddlers", ["cereal", "snacks_all"], [], "medium"),
    ("spoon feeding baby food", ["cereal", "meat_puree", "fruit_puree"], [], "medium"),
    ("meat protein baby food", ["meat_puree"], [], "high"),
    ("fruit puree for constipation", ["fruit_puree"], [], "high"),
    ("snacks for picky toddlers", ["snacks_all"], [], "medium"),
    ("baby snacks no mess", ["snacks_all"], [], "medium"),
    ("daycare friendly baby food", ["snacks_all", "fruit_puree"], [], "medium"),
    ("on the go baby puree", ["fruit_puree", "meat_puree"], [], "medium"),
    ("portable baby snacks", ["snacks_all"], [], "medium"),
    ("baby snacks for stroller", ["snacks_all"], [], "medium"),
    ("finger foods for 8 month old", ["melts", "puffs", "teething"], [], "high"),
    ("finger foods for 10 month old", ["snacks_all"], [], "high"),
    ("self feeding baby snacks", ["snacks_all"], [], "high"),
    ("baby food for lunchbox", ["meat_puree", "fruit_puree", "snacks_all"], [], "medium"),
    ("high protein baby puree", ["meat_puree"], [], "high"),
    ("iron rich foods for babies", ["cereal"], ["meat_puree"], "high"),
    ("probiotic snacks for babies", ["melts"], [], "high"),
    ("dairy snacks for baby", ["melts"], [], "medium"),
    ("dairy free snacks for toddlers", ["melts", "teething", "puffs"], [], "high"),
    ("baby snacks for travel bag", ["snacks_all"], [], "medium"),
    ("baby cereal before bed", ["cereal"], [], "medium"),
    ("baby food pouch for travel", ["meat_puree", "fruit_puree"], [], "medium"),
    ("soft finger foods baby", ["melts", "puffs"], [], "high"),
    ("weaning snacks 6 months", ["teething"], ["melts", "puffs"], "high"),
]
for text, exact, adj, intent in usecase_seed:
    add_kw(text, "usecase", "usecase", exact, adj, intent=intent)

# 黑五网一交易词20条
seasonal_seed = [
    ("black friday baby food deals", ["all"], []),
    ("cyber monday baby snacks sale", ["snacks_all"], []),
    ("black friday baby cereal deals", ["cereal"], []),
    ("baby food bulk buy black friday", ["all"], []),
    ("baby snacks multi pack deal", ["snacks_all"], []),
    ("cyber monday organic baby food", ["all"], []),
    ("baby food coupons black friday", ["all"], []),
    ("toddler snacks black friday sale", ["snacks_all"], []),
    ("infant cereal cyber monday deal", ["cereal"], []),
    ("baby puree bundle discount", ["meat_puree", "fruit_puree"], []),
    ("teething biscuits bulk deal", ["teething"], []),
    ("cyber monday baby puffs value pack", ["puffs"], []),
    ("black friday yogurt melts multi pack", ["melts"], []),
    ("baby snacks stocking stuffers", ["snacks_all"], []),
    ("black friday toddler food deals", ["all"], []),
    ("cyber monday baby pantry sale", ["all"], []),
    ("baby food subscription deal", ["all"], []),
    ("holiday baby snacks pack", ["snacks_all"], []),
    ("black friday infant snacks", ["snacks_all"], []),
    ("cyber monday rice cereal deal", ["cereal"], []),
]
for text, exact, adj in seasonal_seed:
    add_kw(text, "seasonal_deal", "seasonal_deal", exact, adj, intent="high")

# 信息/非购买词20条
nonintent_seed = [
    "homemade baby food recipes", "how to make baby cereal", "baby food maker",
    "baby food storage containers", "baby food jar crafts", "baby food feeding schedule",
    "baby food allergy symptoms", "baby food recipes 6 month", "baby food pouches reusable",
    "how long baby food lasts", "baby food warming bowl", "baby snacks diy",
    "baby led weaning cookbook", "baby food nutrition chart", "baby food maker machine",
    "best spoons for baby food", "baby food freezer trays", "baby food stains removal",
    "when to start baby cereal", "baby food intolerance signs",
]
accessory_purchase_terms = {"baby food maker", "baby food storage containers", "baby food pouches reusable",
                            "baby food warming bowl", "baby food maker machine", "best spoons for baby food"}
for text in nonintent_seed:
    add_kw(text, "nonintent", "nonintent", [], intent="medium" if text in accessory_purchase_terms else "low")

assert len(KEYWORDS) == 240, len(KEYWORDS)
assert len({k["keyword"] for k in KEYWORDS}) == 240
assert Counter(k["group"] for k in KEYWORDS) == Counter({
    "own_brand": 16, "competitor": 24, "head_category": 28,
    "longtail_product": 96, "usecase": 36, "seasonal_deal": 20, "nonintent": 20})

# ============================================================
# 三、相关性证据、冷启动转化、CPC与投放测算
# ============================================================
def confidence_discount(sample):
    if sample >= 8000:
        return D("0.90")
    if sample >= 3000:
        return D("0.85")
    return D("0.75")


def sku_conversion(sku):
    c3 = CAT3_BENCH[sku["cat3"]]
    c2 = CAT2_BENCH[sku["cat2"]]
    use3 = c3["sample"] >= SAMPLE_FALLBACK_LIMIT
    base_cvr = c3["cvr"] if use3 else c2["cvr"]
    discount = confidence_discount(c3["sample"] if use3 else c2["sample"])
    # TK-02：三级样本不足回退二级时，不论二级样本量多大，聚合回退折扣固定0.75。
    if not use3:
        discount = D("0.75")
    return dict(use3=use3, discount=discount, base_cvr=q6(base_cvr * discount),
                path=("三级类目" if use3 else "二级类目回退"))


def evidence_for(kw, sku):
    age_match = 1
    if kw["age"] is not None:
        age_match = 2 if kw["age"] >= sku["age_min"] else 0
    conflict = bool(kw["conflicts"] & {c for c, skus in CONFLICT_SKUS.items() if sku["sku"] in skus})
    return dict(
        product_type=kw["ptype"].get(sku["sku"], 0), age=age_match,
        ingredient_hits=len(kw["ingredients"] & sku["ingredients"]),
        form_hits=1 if kw["forms"] & sku["forms"] else 0,
        usecase_hits=len(kw["usecases"] & sku["usecases"]),
        brand_flag=1 if kw["brand"] == "own" else 0,
        conflict_flag=1 if conflict else 0,
    )


def relevance_score(ev):
    score = Decimal("0")
    score += D(48 if ev["product_type"] == 2 else 30 if ev["product_type"] == 1 else 0)
    score += D(15 if ev["age"] == 2 else 12 if ev["age"] == 1 else 0)
    score += D(min(ev["ingredient_hits"], 2) * 7)
    score += D(min(ev["form_hits"], 1) * 8)
    score += D(min(ev["usecase_hits"], 2) * 6)
    score += D(ev["brand_flag"] * 10)
    score -= D(ev["conflict_flag"] * 35)
    return max(Decimal("0"), min(Decimal("100"), score))


def projected_metrics(kw, sku, seasonal_cvr):
    seas = SEASON[kw["seasonal"]]
    impressions = q2(D(kw["volume"]) / D(10) * D(CAMPAIGN_DAYS) * seas["demand"])
    clicks = q2(impressions * kw["ctr"])
    cost = q2(clicks * kw["cpc"])
    conversions = q2(clicks * seasonal_cvr)
    gross = q2(conversions * sku["margin_order"])
    net = q2(gross - cost)
    return dict(impressions=impressions, clicks=clicks, cost=cost,
                conversions=conversions, gross=gross, net=net)


CONV = {s["sku"]: sku_conversion(s) for s in SKUS}
PAIRS = []
for kw in KEYWORDS:
    for sku in SKUS:
        ev = evidence_for(kw, sku)
        rel = relevance_score(ev)
        conv = CONV[sku["sku"]]
        seas = SEASON[kw["seasonal"]]
        seasonal_cvr = q6(conv["base_cvr"] * seas["conv"])
        pre_cpc = q2(sku["margin_order"] * conv["base_cvr"] * RESERVE_RATIO)
        max_cpc = q2(sku["margin_order"] * seasonal_cvr * RESERVE_RATIO)
        feasible = kw["cpc"] <= max_cpc
        rescue = kw["cpc"] > pre_cpc and kw["cpc"] <= max_cpc
        pm = projected_metrics(kw, sku, seasonal_cvr)
        headroom = max(Decimal("0"), (max_cpc - kw["cpc"]) / max_cpc * D(100)) if max_cpc else Decimal("0")
        demand_score = min(D("100"), D(kw["volume"]) / D(100))
        score = q4(D("0.50") * rel + D("0.20") * demand_score + D("0.20") * headroom + D("0.10") * INTENT_SCORE[kw["intent"]])
        keyword_hard_ok = kw["volume"] >= MIN_VOLUME and kw["competition"] <= MAX_COMPETITION and kw["intent"] != "low"
        eligible = (keyword_hard_ok and rel >= MIN_RELEVANCE and feasible and kw["brand"] != "competitor")
        PAIRS.append(dict(kw=kw, sku=sku, ev=ev, relevance=rel, base_cvr=conv["base_cvr"],
                          seasonal_cvr=seasonal_cvr, pre_cpc=pre_cpc, max_cpc=max_cpc,
                          cpc_feasible=feasible, seasonal_rescue=rescue,
                          headroom=q4(headroom), demand_score=q4(demand_score), score=score,
                          eligible=eligible, **pm))

PAIRS_BY_KW = defaultdict(list)
for p in PAIRS:
    PAIRS_BY_KW[p["kw"]["kw_id"]].append(p)

# Greedy assignment：候选对按综合得分降序，关键词唯一占用；预算/容量不足时沿后续候选对递补。
eligible_pairs = sorted([p for p in PAIRS if p["eligible"]],
                        key=lambda p: (-float(p["score"]), -float(p["relevance"]), p["kw"]["kw_id"], p["sku"]["sku"]))
assigned = {}
sku_used = Counter()
sku_cost = defaultdict(lambda: Decimal("0.00"))
blocked_pairs = []
for p in eligible_pairs:
    kwid = p["kw"]["kw_id"]
    sku_id = p["sku"]["sku"]
    if kwid in assigned or len(assigned) >= TOTAL_CAP:
        continue
    if sku_used[sku_id] >= SKU_CAP:
        blocked_pairs.append((p, "SKU容量已满"))
        continue
    if sku_cost[sku_id] + p["cost"] > p["sku"]["budget"]:
        blocked_pairs.append((p, "预算余量不足"))
        continue
    assigned[kwid] = p
    sku_used[sku_id] += 1
    sku_cost[sku_id] = q2(sku_cost[sku_id] + p["cost"])


def match_type(p):
    if p["kw"]["group"] in {"own_brand", "longtail_product", "seasonal_deal"} or p["kw"]["competition"] >= 75:
        return "精准匹配"
    return "短语匹配"


for p in assigned.values():
    p["match_type"] = match_type(p)

# 状态判定：优先级 TK-05 固定，备选池表示合格但未占用。
STATUS_ORDER = [
    "NEGATIVE_EXACT_COMPLIANCE", "EXCLUDED_POLICY_MONITOR", "EXCLUDED_NON_INTENT",
    "EXCLUDED_LOW_VOLUME", "EXCLUDED_HIGH_COMPETITION", "EXCLUDED_LOW_RELEVANCE",
    "EXCLUDED_CPC_INFEASIBLE", "TARGET", "RESERVE_POOL",
]
STATUS_CN = {
    "NEGATIVE_EXACT_COMPLIANCE": "合规精准否定",
    "EXCLUDED_POLICY_MONITOR": "合规排除观察",
    "EXCLUDED_NON_INTENT": "非购买意图排除",
    "EXCLUDED_LOW_VOLUME": "低搜索量排除",
    "EXCLUDED_HIGH_COMPETITION": "高竞争排除",
    "EXCLUDED_LOW_RELEVANCE": "低相关排除",
    "EXCLUDED_CPC_INFEASIBLE": "CPC不可行排除",
    "TARGET": "目标关键词",
    "RESERVE_POOL": "备选池",
}
keyword_status = {}
for kw in KEYWORDS:
    ps = PAIRS_BY_KW[kw["kw_id"]]
    if kw["brand"] == "competitor":
        st = "NEGATIVE_EXACT_COMPLIANCE" if kw["overlap"] and kw["volume"] >= 500 else "EXCLUDED_POLICY_MONITOR"
    elif kw["intent"] == "low":
        st = "EXCLUDED_NON_INTENT"
    elif kw["volume"] < MIN_VOLUME:
        st = "EXCLUDED_LOW_VOLUME"
    elif kw["competition"] > MAX_COMPETITION:
        st = "EXCLUDED_HIGH_COMPETITION"
    elif max(p["relevance"] for p in ps) < MIN_RELEVANCE:
        st = "EXCLUDED_LOW_RELEVANCE"
    elif not any(p["cpc_feasible"] and p["relevance"] >= MIN_RELEVANCE for p in ps):
        st = "EXCLUDED_CPC_INFEASIBLE"
    elif kw["kw_id"] in assigned:
        st = "TARGET"
    else:
        st = "RESERVE_POOL"
    keyword_status[kw["kw_id"]] = st

status_counts = Counter(keyword_status.values())
target_rows = sorted(assigned.values(), key=lambda p: (p["sku"]["sku"], -float(p["score"]), p["kw"]["kw_id"]))
target_by_score = sorted(assigned.values(), key=lambda p: (-float(p["score"]), p["kw"]["kw_id"]))
exact_count = sum(1 for p in assigned.values() if p["match_type"] == "精准匹配")
phrase_count = sum(1 for p in assigned.values() if p["match_type"] == "短语匹配")
seasonal_rescue_count = sum(1 for p in assigned.values() if p["seasonal_rescue"])
reserve_count = status_counts["RESERVE_POOL"]
contested_kw_ids = [kw["kw_id"] for kw in KEYWORDS if sum(1 for p in PAIRS_BY_KW[kw["kw_id"]] if p["eligible"]) >= 2]
blocked_count = len(blocked_pairs)

# ============================================================
# 四、附件01 冷启动SKU事实与预算约束
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "SKU事实"
rows = []
for s in SKUS:
    rows.append([s["sku"], s["product"], s["cat2"], s["cat3"], s["price"], s["cost"], s["units"],
                 s["age_min"], s["certifications"], s["budget"], SKU_CAP,
                 "、".join(sorted(s["ingredients"])), "、".join(sorted(s["forms"])), "、".join(sorted(s["usecases"]))])
write_table(ws, 1, ["SKU", "商品事实", "二级类目", "三级类目", "售价USD", "成本USD", "预计件数/单",
                    "适用月龄下限", "认证/属性事实", "4天预算上限USD", "关键词容量上限", "原料/成分词法证据",
                    "形态词法证据", "场景词法证据"], rows,
            fmts={5: NUM2_FMT, 6: NUM2_FMT, 7: NUM2_FMT, 10: NUM2_FMT},
            widths=[14, 28, 16, 18, 10, 10, 12, 12, 20, 14, 12, 38, 40, 44],
            title=f"{ENTITY} · 附件01 冷启动SKU事实（8个SKU）",
            notes=["说明：价格为TikTok Shop US计划零售价；成本为到手履约前单位成本；预计件数/单来自类目冷启动货架组合测算。预算为2025-11-28~2025-12-01共4天搜索广告上限。"])
ws2 = wb.create_sheet("投放约束")
write_table(ws2, 1, ["约束项", "取值", "说明"], [
    ["候选池总量", 240, "附件03全部候选关键词"],
    ["SKU数量", 8, "本附件SKU事实表全部行"],
    ["数据窗口", "2025-11-01~2025-11-10", "候选词指标快照窗口，共10天"],
    ["决策基准日", "2025-11-15", "全部预算、季节与有效期判断基准"],
    ["投放窗口", "2025-11-28~2025-12-01", "黑五网一档期，共4天"],
    ["总关键词上限", TOTAL_CAP, "目标关键词总容量"],
    ["单SKU关键词上限", SKU_CAP, "同一SKU最多承载目标关键词数"],
    ["毛利保留比例", "75%", "最高可承受CPC仅使用每单毛利的一部分"],
], widths=[22, 28, 64], title=f"{ENTITY} · 投放窗口与容量约束")
wb.save(os.path.join(ATT, "附件01_冷启动SKU事实与预算约束.xlsx"))

# ============================================================
# 五、附件02 关键词筛选规则TK01-09
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "筛选规则TK01-09"
rules = [
    ["TK-01", "范围与状态词汇", "状态词汇互斥：TARGET=目标关键词；RESERVE_POOL=合格但因排序/预算/容量未占用；EXCLUDED_LOW_RELEVANCE=低相关排除；EXCLUDED_LOW_VOLUME=低搜索量排除；EXCLUDED_HIGH_COMPETITION=高竞争排除；EXCLUDED_CPC_INFEASIBLE=CPC不可行排除；EXCLUDED_NON_INTENT=非购买意图排除；NEGATIVE_EXACT_COMPLIANCE=合规精准否定；EXCLUDED_POLICY_MONITOR=合规排除观察。分母为附件03全部240条候选词。聚合时4天曝光、点击、成本、转化、毛利、净贡献均先按关键词行或SKU×关键词行用ROUND_HALF_UP保留2位，再求和。"],
    ["TK-02", "冷启动转化率替代", "SKU无近90天自有转化数据。先取三级类目基准转化率；三级类目样本量<3000时回退二级类目基准。直接使用三级类目时样本量>=8000置信折扣0.90、3000~7999为0.85；回退二级类目时聚合折扣固定0.75。有效基准转化率=所选类目基准转化率×置信折扣，保留6位小数。"],
    ["TK-03", "相关性评分", "对附件04每个SKU×关键词证据组合评分：产品类型精确48/相邻30/不匹配0；月龄证据显式兼容15/无冲突12/显式不兼容0；原料命中每个7分最多2个；形态命中8分最多1个；场景命中每个6分最多2个；自有品牌词加10分；显式冲突扣35分。显式冲突指关键词含附件05受限限定词且该限定与附件01 SKU认证或成分事实不一致；结果截断到0~100。"],
    ["TK-04", "CPC可行性顺序", "必须先完成TK-02有效基准转化率，再乘附件05关键词归属黑五季节转化率系数得到季节转化率；最高可承受CPC=每单毛利×季节转化率×75%，ROUND_HALF_UP保留2位。建议CPC小于等于最高可承受CPC才可行。季前上限用未季节化基准转化率同式计算，仅用于识别边界，不得先用作淘汰。季节救回边界词定义为建议CPC大于季前上限且小于等于季节修正最高CPC的目标词。投放测算口径：预计曝光=10日搜索量/10×4×关键词季节需求系数；预计点击=预计曝光×CTR；预计成本=预计点击×建议CPC；预计转化=预计点击×季节转化率；预计毛利=预计转化×每单毛利；净贡献=预计毛利-预计成本。"],
    ["TK-05", "硬过滤与排除优先级", "排除原因优先级固定：竞品合规→非购买意图→搜索量<300→竞争度>80→最高相关性<60→全部相关组合CPC不可行。通过上述条件且非竞品的SKU×关键词组合进入候选对。百分比按6位小数比较，金额按2位小数比较。"],
    ["TK-06", "综合得分", "候选对综合得分=0.50×相关性得分+0.20×需求得分+0.20×CPC余量得分+0.10×意图得分。需求得分=min(100,10日搜索量/100)；CPC余量得分=max(0,(最高可承受CPC-建议CPC)/最高可承受CPC×100)；意图得分high=100、medium=70、low=40；得分保留4位小数。"],
    ["TK-07", "争词归属与容量", "候选对按综合得分降序、再按相关性降序、再按关键词ID升序、最后按SKU ID升序处理。同一关键词只能归属一个SKU；若当前SKU容量已满或预计成本加已占用成本超过预算，则跳过该组合并沿后续候选对递补。目标总量最多40条，单SKU最多6条。受阻候选对计数口径：仅统计上述顺序处理中因容量或预算跳过的组合；关键词已占用或总上限已满后不再处理的组合不计入。"],
    ["TK-08", "匹配类型", "自有品牌词、长尾产品词、黑五网一交易词默认精准匹配；头部类目词和场景词默认短语匹配；任一关键词竞争度>=75时改用精准匹配以控制流量噪声。竞品词不得作为目标词。"],
    ["TK-09", "品牌与竞品合规", "自有品牌词可按常规目标词流程筛选。竞品商标词不得投放为目标词；附件03类目重叠词法证据非空且10日搜索量>=500的竞品词加入精准否定，其余竞品词仅排除观察。须量化精准否定造成的4天流量放弃，口径为搜索量/10×4×季节需求系数、再乘CTR与建议CPC估算潜在点击和成本上限。"],
]
write_table(ws, 1, ["规则编号", "规则名称", "规则内容"], rules,
            widths=[10, 20, 120], title=f"{ENTITY} · TikTok搜索广告关键词筛选规则 TK-01~09",
            notes=["说明：本规则只定义判定口径，不对任何候选关键词逐行给出结论。金额使用Decimal+ROUND_HALF_UP；百分比保留6位小数。"])
wb.save(os.path.join(ATT, "附件02_关键词筛选规则TK01-09.xlsx"))

# ============================================================
# 六、附件03 候选关键词原始指标快照
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "候选关键词指标"
rows = []
for k in KEYWORDS:
    rows.append([k["kw_id"], k["keyword"], k["group"], k["seasonal"], k["intent"], k["volume"],
                 k["ctr"], k["cpc"], k["competition"],
                 "、".join(sorted(k["ingredients"])) or "—",
                 "、".join(sorted(k["forms"])) or "—",
                 "、".join(sorted(k["usecases"])) or "—",
                 k["age"] if k["age"] is not None else "未显式",
                 "、".join(sorted(k["conflicts"])) or "—",
                 "、".join(k["overlap_tokens"]) if k["brand"] == "competitor" and k["overlap_tokens"] else "—"])
write_table(ws, 1, ["关键词ID", "关键词", "词组来源", "季节簇", "购买意图", "10日搜索量", "CTR",
                    "建议CPC USD", "竞争度指数", "原料词法证据", "形态词法证据", "场景词法证据",
                    "月龄证据", "冲突词法证据", "类目重叠词法证据"], rows,
            fmts={6: INT_FMT, 7: PCT6_FMT, 8: NUM2_FMT, 9: INT_FMT},
            widths=[11, 34, 16, 14, 10, 12, 12, 13, 11, 38, 38, 44, 10, 22, 24],
            title=f"{ENTITY} · 附件03 TikTok候选关键词原始指标快照（240条，2025-11-01~2025-11-10）",
            notes=["说明：搜索量为TikTok Shop US 10日搜索需求快照；CTR为搜索广告位历史点击率预测；建议CPC和竞争度指数来自平台 keyword planner 2025-11-10导出。词法证据和类目重叠证据为原始解析结果，不代表筛选结论。"])
wb.save(os.path.join(ATT, "附件03_候选关键词原始指标快照.xlsx"))

# ============================================================
# 七、附件04 SKU关键词相关性证据矩阵
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "相关性证据矩阵"
rows = []
for k in KEYWORDS:
    for s in SKUS:
        ev = evidence_for(k, s)
        rows.append([k["kw_id"], k["keyword"], s["sku"], ev["product_type"], ev["age"],
                     ev["ingredient_hits"], ev["form_hits"], ev["usecase_hits"], ev["brand_flag"], ev["conflict_flag"],
                     "、".join(sorted(k["ingredients"] & s["ingredients"])) or "—",
                     "、".join(sorted(k["forms"] & s["forms"])) or "—",
                     "、".join(sorted(k["usecases"] & s["usecases"])) or "—"])
write_table(ws, 1, ["关键词ID", "关键词", "SKU", "产品类型匹配证据", "月龄证据", "原料命中数",
                    "形态命中数", "场景命中数", "自有品牌词证据", "显式冲突证据", "原料命中明细",
                    "形态命中明细", "场景命中明细"], rows,
            widths=[11, 34, 14, 15, 10, 11, 11, 11, 13, 12, 38, 34, 42],
            title=f"{ENTITY} · 附件04 SKU×关键词相关性证据矩阵（240×8=1920行）",
            notes=["证据编码：产品类型2=精确、1=相邻、0=不匹配；月龄2=显式兼容、1=无冲突、0=显式不兼容；命中数为原始证据计数；显式冲突1=关键词含与该SKU事实冲突的限定词。本表不提供相关性得分或筛选结论。"])
wb.save(os.path.join(ATT, "附件04_SKU关键词相关性证据矩阵.xlsx"))

# ============================================================
# 八、附件05 类目基准季节系数与合规证据
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "类目基准转化"
rows = []
for code, x in CAT3_BENCH.items():
    rows.append(["三级", code, x["label"], x["cvr"], x["sample"], "2025-10平台类目洞察"])
for code, x in CAT2_BENCH.items():
    rows.append(["二级", code, x["label"], x["cvr"], x["sample"], "2025-10平台类目洞察"])
write_table(ws, 1, ["层级", "类目编码", "类目名称", "基准转化率", "样本量", "证据来源"], rows,
            fmts={4: PCT6_FMT, 5: INT_FMT}, widths=[10, 22, 24, 14, 12, 28],
            title=f"{ENTITY} · 附件05 类目基准转化率与样本量")
ws2 = wb.create_sheet("季节系数")
write_table(ws2, 1, ["季节簇", "转化率系数", "需求系数", "证据说明"],
            [[code, x["conv"], x["demand"], x["label"] + "；由2024黑五网一同期搜索转化 uplift 与2025平台预测联合校准"]
             for code, x in SEASON.items()],
            fmts={2: "0.00", 3: "0.00"}, widths=[18, 12, 12, 80],
            title=f"{ENTITY} · 黑五网一季节系数证据")
ws3 = wb.create_sheet("商标合规证据")
competitor_tokens = sorted({tok for k in KEYWORDS if k["brand"] == "competitor"
                            for tok in ["gerber", "happy baby", "earths best", "beechnut", "little spoon",
                                        "serenity kids", "ellas kitchen", "plum organics"] if tok in k["keyword"]})
write_table(ws3, 1, ["词典类型", "词项", "证据属性", "处置事实"],
            [["自有品牌", "bloombaby", "注册商标/品牌名", "可作为品牌证据，不自动构成目标结论"],
             ["自有品牌", "bloom baby", "品牌名空格变体", "可作为品牌证据，不自动构成目标结论"]] +
            [["竞品商标", x, "第三方商标", "触发合规规则适用，需按TK-09判断"] for x in competitor_tokens] +
            [["受限限定", "organic", "认证限定", "须与SKU有机认证事实一致性核对"],
             ["受限限定", "dairy free", "成分限定", "须与SKU事实一致性核对"],
             ["受限限定", "vegan", "成分限定", "须与SKU事实一致性核对"],
             ["受限限定", "vegetarian", "成分限定", "须与SKU事实一致性核对"],
             ["受限限定", "grain free", "成分限定", "须与SKU事实一致性核对"]],
            widths=[16, 24, 24, 70], title=f"{ENTITY} · 商标与受限限定证据")
ws4 = wb.create_sheet("政策摘录")
write_table(ws4, 1, ["政策主题", "原始约束", "适用范围"], [
    ["竞品商标", "未经商标权人授权，广告目标关键词不得显式购买第三方商标词；可通过精准否定降低误触发展示。", "全部搜索广告"],
    ["自有品牌", "自有品牌及其常见空格变体可按普通关键词进入相关性、效率与预算筛选。", "全部搜索广告"],
    ["成分限定", "关键词含成分/饮食限定时，需与商品事实一致；不一致时降低相关性，不自动等同于平台违规。", "婴幼儿辅食零食"],
    ["数据保留", "黑五网一投放前筛选底稿须保留基准日、数据窗口、季节系数、判定顺序与预算占用。", "本次投放"],
], widths=[18, 90, 24], title=f"{ENTITY} · TikTok搜索广告合规政策摘录")
wb.save(os.path.join(ATT, "附件05_类目基准季节系数与合规证据.xlsx"))

# ============================================================
# 九、GT 交付物：黑五网一搜索广告目标关键词筛选清单
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "口径与状态词汇"
write_table(ws, 1, ["项目", "口径/定义"], [
    ["任务范围", "TikTok Shop US黑五网一搜索广告；婴幼儿辅食零食8个冷启动SKU；候选关键词240条"],
    ["数据窗口", "2025-11-01~2025-11-10，共10天"],
    ["决策基准日", "2025-11-15"],
    ["投放窗口", "2025-11-28~2025-12-01，共4天"],
    ["统计分母", "附件03全部240条候选词；SKU×关键词证据组合1920个"],
    ["状态词汇", "目标关键词/备选池/低相关排除/低搜索量排除/高竞争排除/CPC不可行排除/非购买意图排除/合规精准否定/合规排除观察，互斥"],
    ["筛选闭合", f"目标关键词{status_counts['TARGET']}、备选池{status_counts['RESERVE_POOL']}、CPC不可行排除{status_counts['EXCLUDED_CPC_INFEASIBLE']}、非购买意图排除{status_counts['EXCLUDED_NON_INTENT']}、高竞争排除{status_counts['EXCLUDED_HIGH_COMPETITION']}、低相关排除{status_counts['EXCLUDED_LOW_RELEVANCE']}、低搜索量排除{status_counts['EXCLUDED_LOW_VOLUME']}、合规精准否定{status_counts['NEGATIVE_EXACT_COMPLIANCE']}、合规排除观察{status_counts['EXCLUDED_POLICY_MONITOR']}，合计240"],
    ["目标结构", f"精准匹配{exact_count}条、短语匹配{phrase_count}条；黑五季节救回{seasonal_rescue_count}条；目标词综合得分范围{min(p['score'] for p in target_by_score)}~{max(p['score'] for p in target_by_score)}"],
    ["聚合与排序", "候选对按综合得分降序、相关性降序、关键词ID升序、SKU ID升序；同一关键词只归属一个SKU；总量<=40、单SKU<=6；受阻候选对只计顺序处理中因容量/预算跳过的组合；流量与财务预测按行保留2位后汇总"],
    ["容差", "金额ROUND_HALF_UP保留2位；百分比ROUND_HALF_UP保留6位；综合得分保留4位；计数容差0"],
    ["季节救回", "建议CPC大于季前CPC上限且小于等于季节修正最高CPC的目标词；季前上限只作边界对照，不用于先行淘汰"],
    ["投放测算", "预计曝光=10日搜索量/10×4×季节需求系数；预计点击=预计曝光×CTR；预计成本=预计点击×建议CPC；预计转化=预计点击×季节CVR；预计毛利=预计转化×每单毛利；净贡献=预计毛利-预计成本；各行保留2位后汇总"],
], widths=[22, 110], title=f"{ENTITY} · 黑五网一搜索广告目标关键词筛选清单 · 口径")

ws = wb.create_sheet("SKU转化与CPC上限")
sku_rows = []
for i, s in enumerate(SKUS, 1):
    rr = 4 + i
    conv = CONV[s["sku"]]
    c3 = CAT3_BENCH[s["cat3"]]
    c2 = CAT2_BENCH[s["cat2"]]
    margin_formula = f"=ROUND((C{rr}-D{rr})*E{rr},2)"
    disc_val = conv["discount"]
    disc_formula = f"=IF(I{rr}>=3000,IF(I{rr}>=8000,0.9,0.85),0.75)"
    cvr_formula = f"=ROUND(IF(I{rr}>=3000,H{rr}*M{rr},K{rr}*M{rr}),6)"
    pre_formula = f"=ROUND(F{rr}*N{rr}*0.75,2)"
    sku_rows.append([s["sku"], s["product"], s["price"], s["cost"], s["units"],
                     (margin_formula, s["margin_order"]), s["cat3"], c3["cvr"], c3["sample"],
                     s["cat2"], c2["cvr"], c2["sample"],
                     (disc_formula, disc_val), (cvr_formula, conv["base_cvr"]),
                     (pre_formula, q2(s["margin_order"] * conv["base_cvr"] * RESERVE_RATIO)),
                     conv["path"], s["budget"]])
write_table(ws, 1, ["SKU", "商品", "售价", "成本", "件数/单", "每单毛利", "三级类目", "三级CVR", "三级样本",
                    "二级类目", "二级CVR", "二级样本", "置信折扣", "有效基准CVR", "季前CPC上限", "替代路径", "预算"],
            sku_rows, fmts={3: NUM2_FMT, 4: NUM2_FMT, 5: NUM2_FMT, 6: NUM2_FMT, 8: PCT6_FMT,
                            11: PCT6_FMT, 13: "0.00", 14: PCT6_FMT, 15: NUM2_FMT, 17: NUM2_FMT},
            widths=[14, 28, 10, 10, 10, 11, 18, 12, 11, 16, 12, 11, 10, 13, 13, 16, 11],
            title=f"{ENTITY} · SKU冷启动转化替代与季前CPC上限",
            notes=["说明：季前CPC上限仅作边界对照；目标词可行性须继续乘关键词季节簇转化率系数。"])

ws = wb.create_sheet("候选词筛选明细")
detail_rows = []
for k in KEYWORDS:
    ps = PAIRS_BY_KW[k["kw_id"]]
    maxrel = max(p["relevance"] for p in ps)
    elig = sum(1 for p in ps if p["eligible"])
    ass = assigned.get(k["kw_id"])
    rr = 4 + len(detail_rows) + 1
    imp = q2(D(k["volume"]) / D(10) * D(CAMPAIGN_DAYS) * SEASON[k["seasonal"]]["demand"])
    clk = q2(imp * k["ctr"])
    detail_rows.append([k["kw_id"], k["keyword"], k["group"], k["intent"], k["volume"], k["ctr"], k["cpc"], k["competition"],
                        (f"=ROUND(E{rr}/10*4*{SEASON[k['seasonal']]['demand']},2)", imp),
                        (f"=ROUND(I{rr}*F{rr},2)", clk),
                        maxrel, elig, STATUS_CN[keyword_status[k["kw_id"]]], ass["sku"]["sku"] if ass else "—"])
write_table(ws, 1, ["关键词ID", "关键词", "词组来源", "意图", "10日搜索量", "CTR", "建议CPC", "竞争度",
                    "4天需求曝光", "4天潜在点击", "最高相关性", "合格SKU数", "最终状态", "归属SKU"],
            detail_rows, fmts={5: INT_FMT, 6: PCT6_FMT, 7: NUM2_FMT, 8: INT_FMT, 9: NUM2_FMT, 10: NUM2_FMT},
            widths=[11, 34, 16, 10, 12, 12, 11, 10, 13, 13, 12, 11, 18, 14],
            title=f"{ENTITY} · 240条候选关键词筛选明细")

ws = wb.create_sheet("目标关键词清单")
target_sheet_rows = []
for idx, p in enumerate(target_by_score, 1):
    rr = 4 + idx
    k = p["kw"]
    s = p["sku"]
    seas = SEASON[k["seasonal"]]
    seasonal_cvr = p["seasonal_cvr"]
    maxcpc = p["max_cpc"]
    precpc = p["pre_cpc"]
    imp = p["impressions"]
    clk = p["clicks"]
    cost = p["cost"]
    convs = p["conversions"]
    gross = p["gross"]
    net = p["net"]
    demand_score = p["demand_score"]
    headroom = p["headroom"]
    score = p["score"]
    rescue_txt = "是" if p["seasonal_rescue"] else "否"
    target_sheet_rows.append([
        k["kw_id"], k["keyword"], s["sku"], s["product"], p["match_type"], p["relevance"],
        p["base_cvr"], seas["conv"], (f"=ROUND(G{rr}*H{rr},6)", seasonal_cvr),
        s["margin_order"], RESERVE_RATIO, (f"=ROUND(J{rr}*I{rr}*K{rr},2)", maxcpc),
        (f"=ROUND(J{rr}*G{rr}*K{rr},2)", precpc), k["cpc"],
        (f"=IF(AND(N{rr}>M{rr},N{rr}<=L{rr}),\"是\",\"否\")", rescue_txt),
        k["volume"], k["ctr"], seas["demand"],
        (f"=ROUND(P{rr}/10*4*R{rr},2)", imp), (f"=ROUND(S{rr}*Q{rr},2)", clk),
        (f"=ROUND(T{rr}*N{rr},2)", cost), (f"=ROUND(T{rr}*I{rr},2)", convs),
        (f"=ROUND(V{rr}*J{rr},2)", gross), (f"=ROUND(W{rr}-U{rr},2)", net),
        (f"=MIN(100,P{rr}/100)", demand_score), (f"=MAX(0,(L{rr}-N{rr})/L{rr}*100)", headroom),
        INTENT_SCORE[k["intent"]],
        (f"=ROUND(0.5*F{rr}+0.2*Y{rr}+0.2*Z{rr}+0.1*AA{rr},4)", score),
        "目标关键词"
    ])
write_table(ws, 1, ["关键词ID", "关键词", "归属SKU", "商品", "匹配类型", "相关性", "基准CVR", "季节系数",
                    "季节CVR", "每单毛利", "保留比例", "最高CPC", "季前CPC", "建议CPC", "季节救回",
                    "10日搜索量", "CTR", "需求系数", "预计曝光", "预计点击", "预计成本", "预计转化",
                    "预计毛利", "净贡献", "需求得分", "CPC余量分", "意图分", "综合得分", "状态"],
            target_sheet_rows,
            fmts={7: PCT6_FMT, 8: "0.00", 9: PCT6_FMT, 10: NUM2_FMT, 11: "0.00", 12: NUM2_FMT,
                  13: NUM2_FMT, 14: NUM2_FMT, 16: INT_FMT, 17: PCT6_FMT, 18: "0.00", 19: NUM2_FMT,
                  20: NUM2_FMT, 21: NUM2_FMT, 22: NUM2_FMT, 23: NUM2_FMT, 24: NUM2_FMT,
                  25: NUM4_FMT, 26: NUM4_FMT, 27: NUM2_FMT, 28: NUM4_FMT},
            widths=[11, 34, 14, 28, 11, 10, 12, 10, 12, 11, 10, 10, 10, 10, 10, 12, 12, 10,
                    12, 12, 11, 11, 11, 11, 11, 12, 9, 11, 12],
            title=f"{ENTITY} · 目标关键词清单（{len(target_sheet_rows)}条，唯一归属）")

# 争词仲裁：取合格SKU数>=2且搜索量最高的12个关键词
arbitration_keys = sorted(contested_kw_ids, key=lambda x: (-next(p["kw"]["volume"] for p in PAIRS_BY_KW[x]), x))[:12]
if "KW-001" in contested_kw_ids and "KW-001" not in arbitration_keys:
    arbitration_keys.append("KW-001")  # 自有品牌核心词的预算/容量递补补充样本
ws = wb.create_sheet("争词归属仲裁")
arb_rows = []
for kwid in arbitration_keys:
    ps = sorted([p for p in PAIRS_BY_KW[kwid] if p["eligible"]], key=lambda p: (-float(p["score"]), -float(p["relevance"]), p["sku"]["sku"]))
    if not ps:
        continue
    chosen = assigned.get(kwid)
    blocked = [x for x in blocked_pairs if x[0]["kw"]["kw_id"] == kwid]
    ranking = "；".join(f"{p['sku']['sku']} 相关性{p['relevance']} 得分{p['score']} 成本{p['cost']}" for p in ps[:4])
    reason = "未被占用" if chosen is None else ("首选直接占用" if not blocked else "高顺位组合受阻后递补")
    arb_rows.append([kwid, ps[0]["kw"]["keyword"], ps[0]["kw"]["volume"], len(ps), ranking,
                     chosen["sku"]["sku"] if chosen else "—", reason,
                     "；".join(f"{x[0]['sku']['sku']}:{x[1]}" for x in blocked) or "—",
                     len(ps) - (1 if chosen else 0)])
write_table(ws, 1, ["关键词ID", "关键词", "10日搜索量", "合格SKU数", "候选对排序证据", "归属SKU", "归属路径", "受阻组合", "备选组合数"],
            arb_rows, widths=[11, 32, 12, 11, 100, 14, 24, 38, 12],
            title=f"{ENTITY} · 高流量多SKU争词归属仲裁（前{len(arb_rows)}个）",
            notes=[f"口径：{len(contested_kw_ids)}个关键词存在至少2个合格SKU候选对；按TK-07口径的顺序处理中{blocked_count}个候选对因预算或容量受阻。前12行按10日搜索量展示高流量样本，另补充1行自有品牌核心词仲裁样本。"])

ws = wb.create_sheet("合规否定与流量放弃")
neg_rows = []
for k in [x for x in KEYWORDS if x["brand"] == "competitor"]:
    rr = 4 + len(neg_rows) + 1
    st = keyword_status[k["kw_id"]]
    seas = SEASON[k["seasonal"]]
    imp = q2(D(k["volume"]) / D(10) * D(CAMPAIGN_DAYS) * seas["demand"])
    clk = q2(imp * k["ctr"])
    cost = q2(clk * k["cpc"])
    neg_rows.append([k["kw_id"], k["keyword"], k["volume"], k["ctr"], k["cpc"],
                     (f"=ROUND(C{rr}/10*4*{seas['demand']},2)", imp),
                     (f"=ROUND(F{rr}*D{rr},2)", clk), (f"=ROUND(G{rr}*E{rr},2)", cost),
                     STATUS_CN[st], "产品重叠且量级达门槛" if st == "NEGATIVE_EXACT_COMPLIANCE" else "未达精准否定门槛"])
first_neg_row = 5
last_neg_row = 4 + len(neg_rows)
exact_negative_rows = [k for k in KEYWORDS if keyword_status[k["kw_id"]] == "NEGATIVE_EXACT_COMPLIANCE"]
sum_imp = q2(sum(q2(D(k["volume"]) / D(10) * D(CAMPAIGN_DAYS) * SEASON[k["seasonal"]]["demand"]) for k in exact_negative_rows))
sum_clk = q2(sum(q2(q2(D(k["volume"]) / D(10) * D(CAMPAIGN_DAYS) * SEASON[k["seasonal"]]["demand"]) * k["ctr"]) for k in exact_negative_rows))
sum_cost = q2(sum(q2(q2(q2(D(k["volume"]) / D(10) * D(CAMPAIGN_DAYS) * SEASON[k["seasonal"]]["demand"]) * k["ctr"]) * k["cpc"]) for k in exact_negative_rows))
neg_rows.append(["合计", "合规精准否定21条", "—", "—", "—",
                 (f"=ROUND(SUMIF($I${first_neg_row}:$I${last_neg_row},\"合规精准否定\",$F${first_neg_row}:$F${last_neg_row}),2)", sum_imp),
                 (f"=ROUND(SUMIF($I${first_neg_row}:$I${last_neg_row},\"合规精准否定\",$G${first_neg_row}:$G${last_neg_row}),2)", sum_clk),
                 (f"=ROUND(SUMIF($I${first_neg_row}:$I${last_neg_row},\"合规精准否定\",$H${first_neg_row}:$H${last_neg_row}),2)", sum_cost),
                 "流量放弃合计", "合规排除观察3条不计入"])
write_table(ws, 1, ["关键词ID", "竞品关键词", "10日搜索量", "CTR", "建议CPC", "放弃曝光", "放弃点击", "潜在成本上限", "处置", "门槛证据"],
            neg_rows, fmts={3: INT_FMT, 4: PCT6_FMT, 5: NUM2_FMT, 6: NUM2_FMT, 7: NUM2_FMT, 8: NUM2_FMT},
            widths=[11, 34, 12, 12, 11, 12, 12, 14, 18, 36],
            title=f"{ENTITY} · 竞品商标合规否定与流量放弃")

ws = wb.create_sheet("SKU汇总校验")
target_start = 5
target_end = 4 + len(target_sheet_rows)
sum_rows = []
for i, s in enumerate(SKUS, 1):
    rr = 4 + i
    cnt = int(sku_used[s["sku"]])
    costv = q2(sku_cost[s["sku"]])
    convs = q2(sum(p["conversions"] for p in assigned.values() if p["sku"]["sku"] == s["sku"]))
    gross = q2(sum(p["gross"] for p in assigned.values() if p["sku"]["sku"] == s["sku"]))
    net = q2(gross - costv)
    remain = q2(s["budget"] - costv)
    count_formula = f"=COUNTIF('目标关键词清单'!$C${target_start}:$C${target_end},A{rr})"
    cost_formula = f"=ROUND(SUMIF('目标关键词清单'!$C${target_start}:$C${target_end},A{rr},'目标关键词清单'!$U${target_start}:$U${target_end}),2)"
    conv_formula = f"=ROUND(SUMIF('目标关键词清单'!$C${target_start}:$C${target_end},A{rr},'目标关键词清单'!$V${target_start}:$V${target_end}),2)"
    gross_formula = f"=ROUND(SUMIF('目标关键词清单'!$C${target_start}:$C${target_end},A{rr},'目标关键词清单'!$W${target_start}:$W${target_end}),2)"
    net_formula = f"=ROUND(F{rr}-E{rr},2)"
    remain_formula = f"=ROUND(D{rr}-E{rr},2)"
    cap_formula = f"=IF(AND(B{rr}<=6,E{rr}<=D{rr}),\"PASS\",\"FAIL\")"
    sum_rows.append([s["sku"], (count_formula, cnt), cnt, s["budget"],
                     (cost_formula, costv), (conv_formula, convs), (gross_formula, gross),
                     (net_formula, net), (remain_formula, remain), (cap_formula, "PASS")])
# 修正C列：写容量而非重复计数
for row in sum_rows:
    row[2] = SKU_CAP
summary_end = 4 + len(sum_rows)
total_rr = summary_end + 1
total_count = len(target_sheet_rows)
total_budget = q2(sum(s["budget"] for s in SKUS))
total_cost = q2(sum(sku_cost.values()))
total_conv = q2(sum(p["conversions"] for p in assigned.values()))
total_gross = q2(sum(p["gross"] for p in assigned.values()))
total_net = q2(total_gross - total_cost)
sum_rows.append(["合计", (f"=SUM(B5:B{summary_end})", total_count), "—", (f"=SUM(D5:D{summary_end})", total_budget),
                 (f"=SUM(E5:E{summary_end})", total_cost), (f"=SUM(F5:F{summary_end})", total_conv),
                 (f"=SUM(G5:G{summary_end})", total_gross), (f"=ROUND(G{total_rr}-E{total_rr},2)", total_net),
                 (f"=ROUND(D{total_rr}-E{total_rr},2)", q2(total_budget - total_cost)),
                 (f"=IF(B{total_rr}<=40,\"PASS\",\"FAIL\")", "PASS")])
write_table(ws, 1, ["SKU", "目标词数", "容量上限", "预算", "预计成本", "预计转化", "预计毛利", "净贡献", "预算余量", "校验"],
            sum_rows, fmts={4: NUM2_FMT, 5: NUM2_FMT, 6: NUM2_FMT, 7: NUM2_FMT, 8: NUM2_FMT, 9: NUM2_FMT},
            widths=[14, 11, 10, 11, 11, 11, 11, 11, 11, 10],
            title=f"{ENTITY} · SKU预算容量汇总与勾稽校验",
            notes=[f"校验：目标词总数{total_count}<=40；单SKU均<=6；预计成本合计{total_cost}<=预算合计{total_budget}；关键词唯一占用。"])

deliv_path = os.path.join(DEL, "黑五网一搜索广告目标关键词筛选清单.xlsx")
expected_cache = save_with_cache(wb, deliv_path)
cache_errors = verify_formula_cache(deliv_path, expected_cache)
assert not cache_errors, "公式缓存回读误差: " + "; ".join(cache_errors[:10])

# ============================================================
# 十、stats.json
# ============================================================
negative_rows = [k for k in KEYWORDS if keyword_status[k["kw_id"]] == "NEGATIVE_EXACT_COMPLIANCE"]
monitor_rows = [k for k in KEYWORDS if keyword_status[k["kw_id"]] == "EXCLUDED_POLICY_MONITOR"]
forgone_imp = q2(sum(q2(D(k["volume"]) / D(10) * D(CAMPAIGN_DAYS) * SEASON[k["seasonal"]]["demand"]) for k in negative_rows))
forgone_clk = q2(sum(q2(q2(D(k["volume"]) / D(10) * D(CAMPAIGN_DAYS) * SEASON[k["seasonal"]]["demand"]) * k["ctr"]) for k in negative_rows))
forgone_cost = q2(sum(q2(q2(q2(D(k["volume"]) / D(10) * D(CAMPAIGN_DAYS) * SEASON[k["seasonal"]]["demand"]) * k["ctr"]) * k["cpc"]) for k in negative_rows))
stats = dict(
    task=dict(tid=TID, scenario="TikTok Shop US黑五网一搜索广告冷启动关键词筛选", sku_count=len(SKUS),
              keyword_total=len(KEYWORDS), pair_total=len(PAIRS), decision_date=str(DECISION_DATE),
              data_window=f"{WINDOW_START}~{WINDOW_END}", campaign_window=f"{CAMPAIGN_START}~{CAMPAIGN_END}",
              campaign_days=CAMPAIGN_DAYS),
    rules=dict(total_cap=TOTAL_CAP, sku_cap=SKU_CAP, min_volume=MIN_VOLUME, max_competition=MAX_COMPETITION,
               min_relevance=MIN_RELEVANCE, reserve_ratio=str(RESERVE_RATIO), sample_fallback_limit=SAMPLE_FALLBACK_LIMIT),
    keyword_groups=dict(Counter(k["group"] for k in KEYWORDS)),
    conversion={s["sku"]: dict(product=s["product"], path=CONV[s["sku"]]["path"], base_cvr=str(CONV[s["sku"]]["base_cvr"]),
                               discount=str(CONV[s["sku"]]["discount"]), margin_order=str(s["margin_order"]),
                               pre_cpc=str(q2(s["margin_order"] * CONV[s["sku"]]["base_cvr"] * RESERVE_RATIO)))
                for s in SKUS},
    selection=dict(target_total=len(target_sheet_rows), exact_count=exact_count, phrase_count=phrase_count,
                   assigned_by_sku=dict(sku_used), reserve_count=reserve_count,
                   contested_keywords=len(contested_kw_ids), blocked_pairs=blocked_count,
                   seasonal_rescue_count=seasonal_rescue_count,
                   total_budget=str(total_budget), total_cost=str(total_cost), total_conversions=str(total_conv),
                   total_gross=str(total_gross), total_net=str(total_net),
                   status_counts={STATUS_CN[k]: v for k, v in sorted(status_counts.items())}),
    negative=dict(exact_negative_count=len(negative_rows), monitor_count=len(monitor_rows),
                  forgone_impressions=str(forgone_imp), forgone_clicks=str(forgone_clk), forgone_cost_cap=str(forgone_cost)),
    formulas=dict(count=len(expected_cache), cache_verified=True, cache_errors=0),
    top_targets=[[p["kw"]["kw_id"], p["kw"]["keyword"], p["sku"]["sku"], str(p["score"]), p["match_type"]]
                 for p in target_by_score[:10]],
)
json.dump(stats, open(os.path.join(TMP, "stats.json"), "w"), ensure_ascii=False, indent=1)

print("\nFILES WRITTEN")
for f in sorted(os.listdir(ATT)):
    print(" att:", f)
for f in sorted(os.listdir(DEL)):
    print(" del:", f)
print(" stats:", os.path.join(TMP, "stats.json"))
print(" KEY: target", len(target_sheet_rows), "exact", exact_count, "phrase", phrase_count,
      "reserve", reserve_count, "negative", len(negative_rows), "cost", total_cost,
      "rescue", seasonal_rescue_count, "formulas", len(expected_cache))
print(" STATUS:", {STATUS_CN[k]: v for k, v in sorted(status_counts.items())})
