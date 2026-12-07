#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037467140329270 商品内容与合规审核工作流 > 编写商品标题文案（P2，meta_hit=false）
场景：棉朵BloomBaby Shopify 欧美站婴儿床品标题 A/B 多市场生成。
      8 个 SKU × US/UK/DE 3 个市场 × A/B 2 个版本，完成字符、关键词、禁用词、
      品牌重复、本地化与件数一致性校验，输出违规修正对照、搜索词覆盖和量化判分。
产出：attachments/ 5 份 xlsx + deliverables/ 1 份含真实 Excel 公式与 OOXML 缓存值的 xlsx + tmp/stats.json
"""
import json
import os
import re
import sys
import unicodedata
import zipfile
import xml.etree.ElementTree as ET
from collections import Counter, defaultdict
from decimal import Decimal, ROUND_HALF_UP

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))
from xlsx_common import autowidth, wrap_all  # noqa: E402

TID = "7709037467140329270"
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
TMP = HERE
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ENTITY = "棉朵BloomBaby"
BRAND = "BloomBaby"
LEGAL_ENTITY = "棉朵（上海）母婴科技有限公司"
SCENARIO_DATE = "2026-06-15"

# ============================================================
# 一、样式、公式缓存与通用写表工具
# ============================================================
HDR_FILL = PatternFill("solid", fgColor="1F4E78")
HDR_FONT = Font(color="FFFFFF", bold=True, size=10)
TITLE_FONT = Font(bold=True, size=12, color="1F4E78")
NOTE_FONT = Font(italic=True, size=9, color="595959")
SECT_FONT = Font(bold=True, size=11, color="1F4E78")
THIN = Border(left=Side(style="thin", color="D9D9D9"), right=Side(style="thin", color="D9D9D9"),
              top=Side(style="thin", color="D9D9D9"), bottom=Side(style="thin", color="D9D9D9"))
FORMULA_CACHE = {}

DATE_FMT = "yyyy-mm-dd"
INT_FMT = "#,##0"
NUM2_FMT = "0.00"
PCT6_FMT = "0.000000%"


def put(ws, row, col, val, fmt=None, bold=False, fill=None):
    """写单元格；val=(公式, 缓存值) 时记录 OOXML 缓存。"""
    cell = ws.cell(row=row, column=col)
    if isinstance(val, tuple) and len(val) == 2 and isinstance(val[0], str) and val[0].startswith("="):
        cell.value = val[0]
        FORMULA_CACHE[(ws.title, f"{get_column_letter(col)}{row}")] = val[1]
    else:
        cell.value = val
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


def dec_ratio(a, b):
    return Decimal(a) / Decimal(b) if b else Decimal(0)


def q6(a, b):
    return float(dec_ratio(a, b).quantize(Decimal("0.000001"), rounding=ROUND_HALF_UP))


def q2_decimal(x):
    return float(Decimal(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))


def round_volume(core, ratio):
    return int((Decimal(core) * Decimal(str(ratio))).quantize(Decimal("1"), rounding=ROUND_HALF_UP))


def allocate_volume(total, weights):
    """把整数需求权重按权重分配到若干关键词，合计闭合到 total。"""
    scale = sum(weights)
    raw = [Decimal(total) * Decimal(str(w / scale)) for w in weights]
    floors = [int(x.to_integral_value(rounding="ROUND_FLOOR")) for x in raw]
    left = int(total) - sum(floors)
    order = sorted(range(len(weights)), key=lambda i: raw[i] - floors[i], reverse=True)
    out = list(floors)
    for i in order[:left]:
        out[i] += 1
    assert sum(out) == int(total)
    return out

# ============================================================
# 二、市场规则、商品主数据与标题生成规则
# ============================================================
MARKETS = {
    "US": dict(name="美国站", locale="en-US", char_limit=70, dim_unit="in", count_style="hyphen",
               language_note="US English；使用 crib/changing pad/bassinet 等美式词；尺寸用 in"),
    "UK": dict(name="英国站", locale="en-GB", char_limit=70, dim_unit="cm", count_style="space",
               language_note="UK English；使用 cot bed/changing mat/Moses basket 等英式词；尺寸用 cm"),
    "DE": dict(name="德国站", locale="de-DE", char_limit=85, dim_unit="cm", count_style="de",
               language_note="German；使用 Babybett/Spannbettlaken/Wickelauflagenbezug 等德语词；尺寸用 cm"),
}
MARKET_ORDER = ["US", "UK", "DE"]

PRODUCTS = [
    dict(sku="BB-BED-001", cn="婴儿床笠两件套", category="婴儿床品-床笠", qty=2,
         core={"US": "Fitted Crib Sheet", "UK": "Cot Bed Sheet", "DE": "Spannbettlaken Babybett"},
         root={"US": "crib sheet", "UK": "cot bed sheet", "DE": "spannbettlaken babybett"},
         pack={"US": "2-Pack", "UK": "2 Pack", "DE": "2er-Pack"},
         material_en="Cotton Jersey", material_de="Baumwolljersey",
         material_query={"US": "cotton jersey", "UK": "cotton jersey", "DE": "baumwolljersey"},
         dim_us="28x52in", dim_cm="71x132cm",
         color={"US": "Sage", "UK": "Sage", "DE": "Salbei"},
         feature={"US": "Soft", "UK": "Soft", "DE": "weich"},
         base_volume={"US": 2400, "UK": 980, "DE": 720}, dim_intensity=0.30, comfort_intensity=0.18),
    dict(sku="BB-BED-002", cn="婴儿床品三件套", category="婴儿床品-套装", qty=3,
         core={"US": "Crib Bedding Set", "UK": "Cot Bed Bedding Set", "DE": "Babybettwäsche-Set"},
         root={"US": "crib bedding set", "UK": "cot bed bedding set", "DE": "babybettwäsche set"},
         pack={"US": "3-Piece", "UK": "3 Piece", "DE": "3-teilig"},
         material_en="Cotton Percale", material_de="Baumwollperkal",
         material_query={"US": "cotton percale", "UK": "cotton percale", "DE": "baumwollperkal"},
         dim_us="35x47in", dim_cm="90x120cm",
         color={"US": "Ivory", "UK": "Ivory", "DE": "Elfenbein"},
         feature={"US": "Soft", "UK": "Soft", "DE": "weich"},
         base_volume={"US": 1300, "UK": 760, "DE": 540}, dim_intensity=0.18, comfort_intensity=0.24),
    dict(sku="BB-BED-003", cn="棉纱襁褓巾三件套", category="婴儿床品-襁褓巾", qty=3,
         core={"US": "Muslin Swaddle Blanket", "UK": "Muslin Swaddle", "DE": "Musselin-Wickeldecke"},
         root={"US": "muslin swaddle blanket", "UK": "muslin swaddle", "DE": "musselin wickeldecke"},
         pack={"US": "3-Pack", "UK": "3 Pack", "DE": "3er-Pack"},
         material_en="Cotton Muslin", material_de="Baumwollmusselin",
         material_query={"US": "cotton muslin", "UK": "cotton muslin", "DE": "baumwollmusselin"},
         dim_us="47x47in", dim_cm="120x120cm",
         color={"US": "Blush", "UK": "Blush", "DE": "Rosé"},
         feature={"US": "Soft", "UK": "Soft", "DE": "weich"},
         base_volume={"US": 2100, "UK": 890, "DE": 610}, dim_intensity=0.14, comfort_intensity=0.34),
    dict(sku="BB-BED-004", cn="换尿布垫套两件套", category="婴儿床品-护理台套", qty=2,
         core={"US": "Changing Pad Cover", "UK": "Changing Mat Cover", "DE": "Wickelauflagenbezug"},
         root={"US": "changing pad cover", "UK": "changing mat cover", "DE": "wickelauflagenbezug"},
         pack={"US": "2-Pack", "UK": "2 Pack", "DE": "2er-Pack"},
         material_en="Cotton Jersey", material_de="Baumwolljersey",
         material_query={"US": "cotton jersey", "UK": "cotton jersey", "DE": "baumwolljersey"},
         dim_us="32x16in", dim_cm="81x41cm",
         color={"US": "Gray", "UK": "Grey", "DE": "Grau"},
         feature={"US": "Soft", "UK": "Soft", "DE": "weich"},
         base_volume={"US": 1150, "UK": 620, "DE": 500}, dim_intensity=0.32, comfort_intensity=0.14),
    dict(sku="BB-BED-005", cn="幼儿枕套两件套", category="婴儿床品-枕套", qty=2,
         core={"US": "Toddler Pillowcase", "UK": "Toddler Pillowcase", "DE": "Kleinkind-Kissenbezug"},
         root={"US": "toddler pillowcase", "UK": "toddler pillowcase", "DE": "kleinkind kissenbezug"},
         pack={"US": "2-Pack", "UK": "2 Pack", "DE": "2er-Pack"},
         material_en="Cotton Sateen", material_de="Baumwollsatin",
         material_query={"US": "cotton sateen", "UK": "cotton sateen", "DE": "baumwollsatin"},
         dim_us="13x18in", dim_cm="33x46cm",
         color={"US": "Blue", "UK": "Blue", "DE": "Blau"},
         feature={"US": "Soft", "UK": "Soft", "DE": "weich"},
         base_volume={"US": 980, "UK": 520, "DE": 430}, dim_intensity=0.16, comfort_intensity=0.30),
    dict(sku="BB-BED-006", cn="轻薄婴儿棉被", category="婴儿床品-被子", qty=1,
         core={"US": "Baby Quilt", "UK": "Baby Cot Quilt", "DE": "Babydecke"},
         root={"US": "baby quilt", "UK": "baby cot quilt", "DE": "babydecke"},
         pack={"US": "1 Piece", "UK": "1 Piece", "DE": "1 Stück"},
         material_en="Lightweight Cotton", material_de="leichte Baumwolle",
         material_query={"US": "lightweight cotton", "UK": "lightweight cotton", "DE": "leichte baumwolle"},
         dim_us="35x47in", dim_cm="90x120cm",
         color={"US": "Cream", "UK": "Cream", "DE": "Creme"},
         feature={"US": "Soft", "UK": "Soft", "DE": "weich"},
         base_volume={"US": 1450, "UK": 700, "DE": 680}, dim_intensity=0.12, comfort_intensity=0.28),
    dict(sku="BB-BED-007", cn="摇篮床笠两件套", category="婴儿床品-摇篮床笠", qty=2,
         core={"US": "Bassinet Fitted Sheet", "UK": "Moses Basket Sheet", "DE": "Stubenwagen Spannbettlaken"},
         root={"US": "bassinet fitted sheet", "UK": "moses basket sheet", "DE": "stubenwagen spannbettlaken"},
         pack={"US": "2-Pack", "UK": "2 Pack", "DE": "2er-Pack"},
         material_en="Cotton Jersey", material_de="Baumwolljersey",
         material_query={"US": "cotton jersey", "UK": "cotton jersey", "DE": "baumwolljersey"},
         dim_us="30x16in", dim_cm="76x41cm",
         color={"US": "White", "UK": "White", "DE": "Weiß"},
         feature={"US": "Soft", "UK": "Soft", "DE": "weich"},
         base_volume={"US": 1250, "UK": 680, "DE": 470}, dim_intensity=0.34, comfort_intensity=0.16),
    dict(sku="BB-BED-008", cn="婴儿床裙单件", category="婴儿床品-床裙", qty=1,
         core={"US": "Crib Bed Skirt", "UK": "Cot Bed Valance", "DE": "Babybett-Betthusse"},
         root={"US": "crib bed skirt", "UK": "cot bed valance", "DE": "babybett betthusse"},
         pack={"US": "1 Piece", "UK": "1 Piece", "DE": "1 Stück"},
         material_en="Cotton Percale", material_de="Baumwollperkal",
         material_query={"US": "cotton percale", "UK": "cotton percale", "DE": "baumwollperkal"},
         dim_us="52x28in", dim_cm="132x71cm",
         color={"US": "Natural", "UK": "Natural", "DE": "Natur"},
         feature={"US": "Soft", "UK": "Soft", "DE": "weich"},
         base_volume={"US": 720, "UK": 390, "DE": 260}, dim_intensity=0.10, comfort_intensity=0.12),
]

assert len(PRODUCTS) == 8
assert len({p["sku"] for p in PRODUCTS}) == len(PRODUCTS)


def normalize_text(text):
    """搜索词覆盖归一化：小写、NFKC、尺寸去单位、连字符转空格、折叠空白。"""
    s = unicodedata.normalize("NFKC", str(text)).lower()
    s = re.sub(r"(\d+)\s*x\s*(\d+)\s*(?:in|cm)\b", r"\1x\2", s)
    s = s.replace("&", " and ")
    s = re.sub(r"[^a-z0-9äöüßé]+", " ", s)
    return re.sub(r"\s+", " ", s).strip()


def tokens(text):
    return normalize_text(text).split() if normalize_text(text) else []


def term_covered(title, term):
    """词组覆盖口径：关键词全部 token 按多重集合包含即命中，不要求词序连续。"""
    tt = Counter(tokens(title))
    kt = Counter(tokens(term))
    return bool(kt) and all(tt[tok] >= cnt for tok, cnt in kt.items())


def brand_count(title):
    return len(re.findall(r"(?<![a-z])bloombaby(?![a-z])", normalize_text(title)))


def repeated_bigram_count(title):
    tk = tokens(title)
    pairs = list(zip(tk, tk[1:]))
    return sum(cnt - 1 for cnt in Counter(pairs).values() if cnt > 1)


def has_keyword_stuffing(title):
    return repeated_bigram_count(title) > 0


def wrong_pack_qty(title, product):
    tk = tokens(title)
    qtys = []
    for i, tok in enumerate(tk):
        mnum = re.fullmatch(r"(\d+)(?:er)?", tok)
        if mnum and i + 1 < len(tk):
            nxt = tk[i + 1]
            if nxt in {"pack", "piece", "teilig", "stück"}:
                qtys.append(int(mnum.group(1)))
    return any(q != product["qty"] for q in qtys)


def local_values(product, market):
    return dict(
        core=product["core"][market],
        pack=product["pack"][market],
        material=product["material_en"] if market in {"US", "UK"} else product["material_de"],
        dim=product["dim_us"] if market == "US" else product["dim_cm"],
        color=product["color"][market],
        feature=product["feature"][market],
    )


def wrong_locale_values(product, market):
    if market == "US":
        return dict(core=product["core"]["UK"], pack=product["pack"]["UK"],
                    material=product["material_en"], dim=product["dim_cm"], color=product["color"]["UK"])
    if market == "UK":
        return dict(core=product["core"]["US"], pack=product["pack"]["US"],
                    material=product["material_en"], dim=product["dim_us"], color=product["color"]["US"])
    return dict(core=product["core"]["US"], pack=product["pack"]["US"],
                material=product["material_en"], dim=product["dim_us"], color=product["color"]["US"])


def locale_wrong(title, product, market):
    vals = local_values(product, market)
    if not term_covered(title, vals["core"]):
        return True
    if market == "US" and re.search(r"\d+\s*x\s*\d+\s*cm\b", title, flags=re.I):
        return True
    if market in {"UK", "DE"} and re.search(r"\d+\s*x\s*\d+\s*in\b", title, flags=re.I):
        return True
    if market == "DE" and not term_covered(title, product["core"]["DE"]):
        return True
    return False


BANNED_TERMS = [
    "safe sleep", "safest", "hypoallergenic", "doctor recommended",
    "100% non-toxic", "chemical-free", "guaranteed", "best", "certified organic",
]


def banned_hit(title):
    hits = [term for term in BANNED_TERMS if term_covered(title, term)]
    return hits


ISSUE_ORDER = ["banned_claim", "brand_repeat", "over_length", "wrong_locale",
               "keyword_stuffing", "misleading_pack", "punctuation"]
ISSUE_LABEL = {
    "banned_claim": "禁用宣称",
    "brand_repeat": "品牌重复",
    "over_length": "字符超限",
    "wrong_locale": "本地化错误",
    "keyword_stuffing": "关键词堆砌",
    "misleading_pack": "件数误导",
    "punctuation": "标点违规",
}
CORRECTION_TEXT = {
    "banned_claim": "移除或降级未经证实宣称，改用可验证材质、触感或规格词",
    "brand_repeat": "品牌词去重，仅在标题首位保留一次 BloomBaby",
    "over_length": "按 A/B 模板重构词序，控制在目标市场字符上限内",
    "wrong_locale": "替换为目标市场核心词、拼写、件数格式与尺寸单位",
    "keyword_stuffing": "删除连续重复词组和同义堆砌词",
    "misleading_pack": "按商品主数据更正件数、套装数或单件规格",
    "punctuation": "删除感叹号、竖线、星号等促销装饰符号",
}


def detect_issues(title, product, market):
    limit = MARKETS[market]["char_limit"]
    return {
        "banned_claim": bool(banned_hit(title)),
        "brand_repeat": brand_count(title) > 1,
        "over_length": len(title) > limit,
        "wrong_locale": locale_wrong(title, product, market),
        "keyword_stuffing": has_keyword_stuffing(title),
        "misleading_pack": wrong_pack_qty(title, product),
        "punctuation": bool(re.search(r"[!|★]", title)),
    }


def issue_count(issues):
    return sum(1 for v in issues.values() if v)


def title_version(product, market, version):
    v = local_values(product, market)
    if version == "A":
        return f"{BRAND} {v['core']} {v['pack']}, {v['material']}, {v['dim']}, {v['color']}"
    return f"{BRAND} {v['core']}, {v['feature']}, {v['material']}, {v['color']}, {v['pack']}"


def wrong_pack_label(product, market):
    correct = product["pack"][market]
    wrong_qty = 4 if product["qty"] == 2 else 2 if product["qty"] == 3 else 2
    return re.sub(r"^\d+", str(wrong_qty), correct)


def raw_title(product, market, archetype):
    v = local_values(product, market)
    w = wrong_locale_values(product, market)
    root = product["root"][market]
    if archetype == 0:
        return (f"{BRAND} {BRAND} Safe Sleep {v['core']} {v['pack']}, {root} {root}, "
                f"Best {v['material']} {v['dim']} {v['color']}!!!")
    if archetype == 1:
        return (f"{BRAND} {v['core']} {v['pack']} | {root} {root} | {v['material']} {v['dim']} "
                f"{v['color']} nursery baby bedding newborn gift soft breathable lightweight")
    if archetype == 2:
        return (f"{BRAND} Doctor Recommended {w['core']} {w['pack']}, {w['material']}, "
                f"{w['dim']}, {w['color']}")
    if archetype == 3:
        return (f"{BRAND} Hypoallergenic {v['core']} {wrong_pack_label(product, market)}, "
                f"{v['material']}, {v['dim']}, {v['color']}")
    if archetype == 4:
        return (f"{BRAND} {BRAND} 100% Non-Toxic {v['core']} {v['pack']} | "
                f"{v['material']} | {v['dim']} | {v['color']}")
    if archetype == 5:
        return f"{BRAND} Chemical-Free {v['core']} {v['pack']}, {v['material']}, {v['dim']}, {v['color']} ★ Best"
    if archetype == 6:
        return (f"{BRAND} Guaranteed Best {w['core']} {w['pack']}, Certified Organic "
                f"{w['material']}, {w['dim']}, {w['color']}")
    return (f"{BRAND} {v['core']} {v['pack']}, {v['material']}, {v['dim']}, {v['color']}, "
            "Nursery Essentials Baby Bedding Newborn Gift Soft Breathable Lightweight Machine Washable")

# ============================================================
# 三、关键词库存、搜索覆盖与候选标题计算
# ============================================================
PACK_RATIO = {"US": 0.42, "UK": 0.40, "DE": 0.36}
MATERIAL_RATIO = {"US": 0.36, "UK": 0.34, "DE": 0.33}
COLOR_RATIO = {"US": 0.18, "UK": 0.17, "DE": 0.16}
DIM_BONUS = {"US": 0.00, "UK": 0.01, "DE": 0.04}
COMFORT_BONUS = {"US": 0.00, "UK": 0.02, "DE": 0.01}

pairs = []
for pi, product in enumerate(PRODUCTS):
    for mi, market in enumerate(MARKET_ORDER):
        pairs.append(dict(product=product, sku=product["sku"], market=market,
                          pair_id=f"PR-{product['sku']}-{market}", archetype=(pi + mi) % 8))
assert len(pairs) == 24

KEYWORDS_PER_PAIR = 8
COMMON_KEYWORD_TYPES = [
    ("primary", "核心品类词", "must"),
    ("pack", "件数规格词", "must"),
    ("material", "材质词", "must"),
    ("color", "颜色词", "optional"),
]
DIM_PATTERNS = [
    ("dimension_core", "尺寸核心长尾", 0.50),
    ("dimension_material", "尺寸材质长尾", 0.30),
    ("dimension_pack", "尺寸件数长尾", 0.20),
]
COMFORT_PATTERNS = [
    ("comfort_core", "触感核心长尾", 0.50),
    ("comfort_material", "触感材质长尾", 0.30),
    ("comfort_color", "触感颜色长尾", 0.20),
]

keyword_rows = []
for pair in pairs:
    p, m = pair["product"], pair["market"]
    v = local_values(p, m)
    root = p["root"][m]
    core_volume = p["base_volume"][m]
    pack_query = normalize_text(v["pack"])
    dim_query = normalize_text(v["dim"])
    color_query = normalize_text(v["color"])
    feature_query = normalize_text(v["feature"])
    material_query = p["material_query"][m]
    dim_ratio = p["dim_intensity"] + DIM_BONUS[m]
    comfort_ratio = p["comfort_intensity"] + COMFORT_BONUS[m]
    dim_gap = round(dim_ratio - comfort_ratio, 6)
    if dim_gap >= 0.12:
        dim_slots = 3
    elif dim_gap <= -0.12:
        dim_slots = 1
    else:
        dim_slots = 2
    comfort_slots = 4 - dim_slots
    pair["dim_slots"] = dim_slots
    pair["comfort_slots"] = comfort_slots
    specs = [
        ("primary", "核心品类词", "must", root, core_volume),
        ("pack", "件数规格词", "must", f"{root} {pack_query}", round_volume(core_volume, PACK_RATIO[m])),
        ("material", "材质词", "must", f"{material_query} {root}", round_volume(core_volume, MATERIAL_RATIO[m])),
        ("color", "颜色词", "optional", f"{color_query} {root}", round_volume(core_volume, COLOR_RATIO[m])),
    ]
    dim_total = round_volume(core_volume, dim_ratio)
    comfort_total = round_volume(core_volume, comfort_ratio)
    dim_weights = [w for _, _, w in DIM_PATTERNS[:dim_slots]]
    comfort_weights = [w for _, _, w in COMFORT_PATTERNS[:comfort_slots]]
    dim_volumes = allocate_volume(dim_total, dim_weights)
    comfort_volumes = allocate_volume(comfort_total, comfort_weights)
    dim_texts = [
        f"{dim_query} {root}",
        f"{dim_query} {material_query} {root}",
        f"{dim_query} {root} {pack_query}",
    ]
    comfort_texts = [
        f"{feature_query} {root}",
        f"{feature_query} {material_query} {root}",
        f"{feature_query} {color_query} {root}",
    ]
    for z in range(dim_slots):
        kind, label, _weight = DIM_PATTERNS[z]
        specs.append((kind, label, "optional", dim_texts[z], dim_volumes[z]))
    for z in range(comfort_slots):
        kind, label, _weight = COMFORT_PATTERNS[z]
        specs.append((kind, label, "optional", comfort_texts[z], comfort_volumes[z]))
    assert len(specs) == KEYWORDS_PER_PAIR
    for seq, (kind, label, priority, kw, vol) in enumerate(specs, 1):
        keyword_rows.append(dict(
            keyword_id=f"KW-{p['sku']}-{m}-{seq:02d}", sku=p["sku"], market=m,
            pair_id=pair["pair_id"], keyword_type=kind, type_label=label,
            keyword=kw, priority=priority, monthly_volume=vol,
        ))
assert len(keyword_rows) == len(pairs) * KEYWORDS_PER_PAIR


def keyword_hit(title, keyword):
    return term_covered(title, keyword)


candidates = []
coverage_rows = []
for pair in pairs:
    p, m = pair["product"], pair["market"]
    pair_kws = [k for k in keyword_rows if k["pair_id"] == pair["pair_id"]]
    total_volume = sum(k["monthly_volume"] for k in pair_kws)
    for version in ["A", "B"]:
        title = title_version(p, m, version)
        cand_id = f"CA{len(candidates) + 1:03d}"
        cand_kws = []
        for k in pair_kws:
            hit = keyword_hit(title, k["keyword"])
            cov = dict(coverage_id=f"COV{len(coverage_rows) + 1:04d}", candidate_id=cand_id,
                       sku=p["sku"], market=m, version=version, pair_id=pair["pair_id"],
                       keyword_id=k["keyword_id"], keyword=k["keyword"], priority=k["priority"],
                       monthly_volume=k["monthly_volume"], hit=1 if hit else 0)
            coverage_rows.append(cov)
            cand_kws.append(cov)
        hit_count = sum(x["hit"] for x in cand_kws)
        covered_volume = sum(x["monthly_volume"] for x in cand_kws if x["hit"])
        count_ratio = q6(hit_count, len(pair_kws))
        weighted_ratio = q6(covered_volume, total_volume)
        issues = detect_issues(title, p, m)
        hard_violations = issue_count(issues)
        limit = MARKETS[m]["char_limit"]
        char_count = len(title)
        commas = title.count(",")
        repeats = repeated_bigram_count(title)
        locale_checks = [
            term_covered(title, p["core"][m]),
            p["pack"][m] in title,
            (p["material_en"] if m in {"US", "UK"} else p["material_de"]) in title,
            p["color"][m] in title,
        ]
        locale_correct = sum(1 for x in locale_checks if x)
        length_ratio = Decimal(char_count) / Decimal(limit)
        readability_dec = (Decimal(15) - Decimal(8) * length_ratio -
                           Decimal("1.5") * Decimal(max(0, commas - 1)) -
                           Decimal(3) * Decimal(repeats)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
        locale_score = Decimal(locale_correct) / Decimal(4) * Decimal(20)
        coverage_score_dec = (Decimal(str(weighted_ratio)) * Decimal(45)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
        compliance_score = Decimal(20) if hard_violations == 0 and char_count <= limit and brand_count(title) == 1 else Decimal(0)
        total_score = (Decimal(str(coverage_score_dec)) + locale_score + readability_dec + compliance_score).quantize(
            Decimal("0.01"), rounding=ROUND_HALF_UP)
        candidates.append(dict(
            candidate_id=cand_id, pair_id=pair["pair_id"], sku=p["sku"], market=m, version=version,
            title=title, char_limit=limit, char_count=char_count, over_limit=char_count > limit,
            brand_count=brand_count(title), brand_ok=brand_count(title) == 1,
            target_keyword_count=len(pair_kws), hit_keyword_count=hit_count,
            count_coverage_ratio=count_ratio, total_search_volume=total_volume,
            covered_search_volume=covered_volume, weighted_coverage_ratio=weighted_ratio,
            hard_violations=hard_violations, hard_gate="通过" if hard_violations == 0 and char_count <= limit and brand_count(title) == 1 else "不通过",
            locale_correct_count=locale_correct, locale_score=float(locale_score),
            coverage_score=float(coverage_score_dec), comma_count=commas, repeat_bigram_count=repeats,
            readability_score=float(readability_dec), compliance_score=float(compliance_score),
            total_score=float(total_score), issues=issues,
        ))

assert len(candidates) == 48
assert len(coverage_rows) == len(candidates) * KEYWORDS_PER_PAIR
assert all(row["hit"] == 1 for row in coverage_rows if row["priority"] == "must")
assert all(c["hard_gate"] == "通过" for c in candidates)
assert all(c["char_count"] <= c["char_limit"] for c in candidates)
assert all(c["brand_count"] == 1 for c in candidates)
assert all(c["hard_violations"] == 0 for c in candidates)

# 商品-市场粒度 A/B 判分与推荐。
pair_results = []
for pi, pair in enumerate(pairs):
    ca = next(c for c in candidates if c["pair_id"] == pair["pair_id"] and c["version"] == "A")
    cb = next(c for c in candidates if c["pair_id"] == pair["pair_id"] and c["version"] == "B")
    score_diff = float((Decimal(str(ca["total_score"])) - Decimal(str(cb["total_score"]))).quantize(
        Decimal("0.01"), rounding=ROUND_HALF_UP))
    cov_diff = float((Decimal(str(ca["weighted_coverage_ratio"])) - Decimal(str(cb["weighted_coverage_ratio"]))).quantize(
        Decimal("0.000001"), rounding=ROUND_HALF_UP))
    leader = "A" if ca["total_score"] >= cb["total_score"] else "B"
    pair_results.append(dict(pair=pair, ca=ca, cb=cb, score_diff=score_diff,
                             coverage_diff=cov_diff, length_diff=ca["char_count"] - cb["char_count"],
                             leader=leader))

lead_counts = Counter(r["leader"] for r in pair_results)
assert sum(lead_counts.values()) == 24
hit_distribution = Counter(f"{c['version']}:{c['hit_keyword_count']}/{c['target_keyword_count']}" for c in candidates)
slot_distribution = Counter(f"{r['pair']['dim_slots']}D/{r['pair']['comfort_slots']}C" for r in pair_results)

# 原始标题违规与修正闭合。
raw_rows = []
for pair_result in pair_results:
    pair = pair_result["pair"]
    p, m = pair["product"], pair["market"]
    raw = raw_title(p, m, pair["archetype"])
    issues = detect_issues(raw, p, m)
    active = [k for k in ISSUE_ORDER if issues[k]]
    corrected_title = pair_result["ca"]["title"] if pair_result["leader"] == "A" else pair_result["cb"]["title"]
    corrected_issues = detect_issues(corrected_title, p, m)
    assert issue_count(corrected_issues) == 0
    actions = [CORRECTION_TEXT[k] for k in active]
    raw_rows.append(dict(pair_id=pair["pair_id"], sku=p["sku"], market=m, archetype=pair["archetype"],
                         raw_title=raw, corrected_title=corrected_title, issues=issues,
                         pre_count=len(active), correction_count=len(actions), post_count=0,
                         actions="；".join(actions) if actions else "无需修正"))
assert len(raw_rows) == 24
pre_issue_counts = {k: sum(1 for r in raw_rows if r["issues"][k]) for k in ISSUE_ORDER}
pre_violation_total = sum(r["pre_count"] for r in raw_rows)
correction_total = sum(r["correction_count"] for r in raw_rows)
post_violation_total = sum(r["post_count"] for r in raw_rows)
assert pre_violation_total == correction_total
assert post_violation_total == 0
assert sum(pre_issue_counts.values()) == pre_violation_total

# ============================================================
# 四、附件01 商品主数据与标题素材
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "商品主数据"
rows = []
for p in PRODUCTS:
    rows.append([p["sku"], p["cn"], p["category"], p["qty"], p["material_en"], p["material_de"],
                 p["dim_us"], p["dim_cm"], p["color"]["US"], p["color"]["UK"], p["color"]["DE"],
                 p["core"]["US"], p["core"]["UK"], p["core"]["DE"], p["base_volume"]["US"],
                 p["base_volume"]["UK"], p["base_volume"]["DE"]])
write_table(ws, 1,
            ["SKU", "中文商品名", "类目", "件数", "英文材质", "德文材质", "US尺寸", "UK/DE尺寸",
             "US颜色", "UK颜色", "DE颜色", "US核心词", "UK核心词", "DE核心词", "US核心月搜索量",
             "UK核心月搜索量", "DE核心月搜索量"],
            rows,
            fmts={4: INT_FMT, 15: INT_FMT, 16: INT_FMT, 17: INT_FMT},
            widths=[14, 20, 18, 8, 20, 20, 14, 14, 12, 12, 12, 26, 28, 34, 14, 14, 14],
            title=f"{ENTITY} · 附件01 Shopify欧美婴儿床品商品主数据（8 SKU）",
            notes=["口径：件数、材质、尺寸和颜色为标题事实源；核心月搜索量只用于附件03需求权重展开，不代表外部实时数据。"])
ws2 = wb.create_sheet("标题素材")
rows2 = []
for p in PRODUCTS:
    rows2.append([p["sku"], p["cn"], p["feature"]["US"], p["feature"]["DE"],
                  "材质/件数/尺寸/颜色必须来自商品主数据；不得新增认证、功效、安全承诺",
                  "A版搜索优先：品牌+核心词+件数+材质+尺寸+颜色；B版转化优先：品牌+核心词+触感+材质+颜色+件数"])
write_table(ws2, 1,
            ["SKU", "中文商品名", "英文触感词", "德文触感词", "事实约束", "标题生成策略"],
            rows2,
            widths=[14, 20, 14, 14, 58, 78],
            title=f"{ENTITY} · 附件01 标题生成素材与事实约束")
wb.save(os.path.join(ATT, "附件01_商品主数据与标题素材.xlsx"))
print("att01 done")

# ============================================================
# 五、附件02 欧美市场本地化规则
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "市场字符与格式规则"
rows = []
for m in MARKET_ORDER:
    cfg = MARKETS[m]
    rows.append([m, cfg["name"], cfg["locale"], cfg["char_limit"], cfg["dim_unit"], cfg["count_style"],
                 "品牌词仅在标题首位出现1次", "LEN", cfg["language_note"]])
write_table(ws, 1,
            ["市场", "站点", "语言", "字符上限", "尺寸单位", "件数格式", "品牌词规则", "字符口径", "本地化说明"],
            rows,
            fmts={4: INT_FMT},
            widths=[8, 10, 10, 10, 10, 12, 30, 10, 72],
            title=f"{ENTITY} · 附件02 Shopify欧美市场标题字符与格式规则",
            notes=["LEN口径：按 Unicode 字符数计数，空格、标点、字母、数字、德语变音均各计1；不使用 LENB 字节口径。"])
ws2 = wb.create_sheet("核心词本地化映射")
rows2 = []
for p in PRODUCTS:
    rows2.append([p["sku"], p["cn"], p["core"]["US"], p["core"]["UK"], p["core"]["DE"],
                  f"{p['dim_us']} ↔ {p['dim_cm']}", p["pack"]["US"], p["pack"]["UK"], p["pack"]["DE"]])
write_table(ws2, 1,
            ["SKU", "中文商品名", "US核心词", "UK核心词", "DE核心词", "尺寸换算", "US件数", "UK件数", "DE件数"],
            rows2,
            widths=[14, 20, 30, 32, 38, 24, 12, 12, 12],
            title=f"{ENTITY} · 附件02 婴儿床品核心词本地化映射")
ws3 = wb.create_sheet("本地化判例边界")
case_rows = [
    ["LC-01", "US vs UK", "crib sheet / changing pad / bassinet fitted sheet 不得直接用于英国站；英国站使用 cot bed sheet / changing mat / Moses basket sheet", "核心词替换"],
    ["LC-02", "US vs UK", "Gray 为美式拼写，Grey 为英式拼写；本题 BB-BED-004 必须按市场分写", "拼写替换"],
    ["LC-03", "US vs UK/DE", "美国站尺寸用 in；英国站和德国站尺寸用 cm；同一 SKU 不得混用单位", "单位替换"],
    ["LC-04", "DE", "德国站使用德语核心词和德语颜色词，如 Spannbettlaken Babybett、Salbei、Baumwolljersey", "语言替换"],
    ["LC-05", "字符边界", "字符数等于上限时判定通过，超过上限1字符即失败；US/UK上限70，DE上限85", "边界判定"],
]
write_table(ws3, 1,
            ["判例编号", "市场对照", "规则说明", "处理类型"], case_rows,
            widths=[10, 16, 110, 16],
            title=f"{ENTITY} · 附件02 多市场本地化判例边界")
wb.save(os.path.join(ATT, "附件02_欧美市场本地化规则.xlsx"))
print("att02 done")

# ============================================================
# 六、附件03 搜索关键词与需求权重
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "关键词明细"
rows = [[k["keyword_id"], k["sku"], k["market"], k["keyword_type"], k["type_label"], k["keyword"],
         k["priority"], k["monthly_volume"]] for k in keyword_rows]
write_table(ws, 1,
            ["关键词ID", "SKU", "市场", "词类", "词类说明", "搜索词", "优先级", "月搜索量权重"],
            rows,
            fmts={8: INT_FMT},
            widths=[24, 14, 8, 12, 14, 48, 10, 14],
            title=f"{ENTITY} · 附件03 Shopify欧美婴儿床品搜索关键词明细（{len(keyword_rows)}条）",
            notes=["口径：每个商品-市场组合8条目标词；must=核心品类/件数/材质必须覆盖，optional=颜色/尺寸簇/触感簇按搜索权重参与判分。"])
ws2 = wb.create_sheet("市场需求汇总")
summary_rows = []
for m in MARKET_ORDER:
    mks = [k for k in keyword_rows if k["market"] == m]
    summary_rows.append([m, MARKETS[m]["name"], len({k['sku'] for k in mks}), len(mks), sum(k["monthly_volume"] for k in mks),
                         sum(k["monthly_volume"] for k in mks if k["priority"] == "must"),
                         sum(k["monthly_volume"] for k in mks if k["priority"] == "optional")])
write_table(ws2, 1,
            ["市场", "站点", "SKU数", "关键词数", "月搜索量权重合计", "must权重", "optional权重"],
            summary_rows,
            fmts={3: INT_FMT, 4: INT_FMT, 5: INT_FMT, 6: INT_FMT, 7: INT_FMT},
            widths=[8, 10, 10, 10, 18, 14, 14],
            title=f"{ENTITY} · 附件03 市场搜索需求权重汇总")
ws3 = wb.create_sheet("关键词构造口径")
rule_rows = [
    ["KW-01", "核心品类词", "直接使用附件02的目标市场核心词小写形式", "must"],
    ["KW-02", "件数规格词", "核心品类词+目标市场件数格式", "must"],
    ["KW-03", "材质词", "目标市场材质词+核心品类词", "must"],
    ["KW-04", "颜色词", "本地化颜色词+核心品类词", "optional"],
    ["KW-05", "尺寸长尾簇", "尺寸核心/尺寸材质/尺寸件数三类候选；尺寸需求强度明显高于触感时占3槽，接近时占2槽，低于触感时占1槽", "optional"],
    ["KW-06", "舒适触感簇", "触感核心/触感材质/触感颜色三类候选；与尺寸簇合计固定4个optional长尾槽", "optional"],
    ["KW-07", "需求权重拆分", "尺寸簇和触感簇各自总权重按50/30/20归一分配，并用最大余数法保证簇内整数合计闭合", "optional"],
]
write_table(ws3, 1,
            ["规则编号", "词类", "构造口径", "优先级"], rule_rows,
            widths=[10, 16, 96, 12],
            title=f"{ENTITY} · 附件03 关键词构造口径")
wb.save(os.path.join(ATT, "附件03_搜索关键词与需求权重.xlsx"))
print("att03 done")

# ============================================================
# 七、附件04 原始标题与违规语料
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "原始标题草稿"
rows = []
for r in raw_rows:
    rows.append([r["pair_id"], r["sku"], r["market"], r["archetype"] + 1, r["raw_title"],
                 r["pre_count"], "；".join(ISSUE_LABEL[k] for k in ISSUE_ORDER if r["issues"][k])])
write_table(ws, 1,
            ["组合ID", "SKU", "市场", "草稿模式", "原始标题草稿", "违规类别数", "命中违规类别"],
            rows,
            fmts={6: INT_FMT},
            widths=[24, 14, 8, 10, 110, 12, 46],
            title=f"{ENTITY} · 附件04 原始标题草稿（24条）",
            notes=["违规计数口径：同一标题同一违规类别计1次，不按词次重复计数；修正动作与违规类别一一对应。"])
ws2 = wb.create_sheet("禁用词与替代表达")
banned_rows = [
    ["BT-01", "safe sleep / safest", "睡眠安全绝对化或未证实安全承诺", "删除；仅保留材质、尺寸、触感等事实词"],
    ["BT-02", "hypoallergenic", "低敏宣称需要证据支持", "删除或改为 cotton/soft"],
    ["BT-03", "doctor recommended", "专业背书未提供证据", "删除"],
    ["BT-04", "100% non-toxic / chemical-free", "化学成分绝对化宣称", "删除或改为 material composition"],
    ["BT-05", "guaranteed / best", "效果保证或最高级比较", "删除"],
    ["BT-06", "certified organic", "认证宣称未在商品主数据中给出证书编号", "删除，不得自行补造认证"],
]
write_table(ws2, 1,
            ["编号", "禁用或受限表达", "风险原因", "修正策略"], banned_rows,
            widths=[10, 34, 58, 58],
            title=f"{ENTITY} · 附件04 标题禁用词与替代表达")
ws3 = wb.create_sheet("违规类别口径")
viol_rows = [[f"VC-{i + 1:02d}", ISSUE_LABEL[k], CORRECTION_TEXT[k]] for i, k in enumerate(ISSUE_ORDER)]
write_table(ws3, 1,
            ["类别编号", "违规类别", "修正动作口径"], viol_rows,
            widths=[10, 18, 98],
            title=f"{ENTITY} · 附件04 标题违规类别判定口径")
wb.save(os.path.join(ATT, "附件04_原始标题与违规语料.xlsx"))
print("att04 done")

# ============================================================
# 八、附件05 A/B实验计分与覆盖口径
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "AB生成策略"
ab_rows = [
    ["A", "搜索优先", "BloomBaby+核心品类词+件数+材质+尺寸+颜色", "最大化尺寸长尾词覆盖；适合作为搜索控制组"],
    ["B", "转化优先", "BloomBaby+核心品类词+触感词+材质+颜色+件数", "牺牲尺寸长尾词，前置触感利益点；适合作为转化挑战组"],
]
write_table(ws, 1,
            ["版本", "策略", "固定模板", "测试假设"], ab_rows,
            widths=[8, 14, 78, 72],
            title=f"{ENTITY} · 附件05 A/B标题生成策略")
ws2 = wb.create_sheet("量化判分规则")
score_rows = [
    ["SC-01", "硬性合规", 20, "字符不超限、禁用词0、品牌词恰1次、本地化正确、无堆砌、件数正确、无违规标点；任一失败则本题项为0且候选不得上线"],
    ["SC-02", "加权搜索覆盖", 45, "覆盖搜索量权重/目标搜索量权重，先按6位小数 ROUND_HALF_UP，再乘45并保留2位小数"],
    ["SC-03", "本地化正确性", 20, "核心词、件数格式、材质语言、颜色语言四项正确，每项5分"],
    ["SC-04", "可读性", 15, "15-8×字符数/字符上限-1.5×max(0,逗号数-1)-3×重复词组数，保留2位小数"],
    ["SC-05", "总分", 100, "四项相加，保留2位小数；同分时优先A版搜索覆盖策略"],
]
write_table(ws2, 1,
            ["规则编号", "判分维度", "满分", "计算口径"], score_rows,
            fmts={3: INT_FMT},
            widths=[10, 18, 10, 108],
            title=f"{ENTITY} · 附件05 A/B标题量化判分规则")
ws3 = wb.create_sheet("搜索覆盖归一化")
cov_rows = [
    ["NM-01", "大小写", "全部转小写"],
    ["NM-02", "Unicode", "NFKC归一化；德语 ä/ö/ü/ß 与法语配色 é 保留为单字符"],
    ["NM-03", "尺寸", "28 x 52 in、28x52in、71 x 132 cm、71x132cm 统一归一为 28x52 或 71x132"],
    ["NM-04", "标点", "连字符、逗号、竖线等转为空格；2-Pack 与 2 pack 只用于搜索命中归一，不改变 US/UK 件数展示格式验收"],
    ["NM-05", "命中", "关键词全部 token 按多重集合包含即命中，不要求连续词序；重复 token 按次数要求"],
    ["NM-06", "覆盖", "计数覆盖率=命中关键词数/目标关键词数；加权覆盖率=命中关键词月搜索量权重合计/目标关键词月搜索量权重合计"],
]
write_table(ws3, 1,
            ["规则编号", "口径项", "说明"], cov_rows,
            widths=[10, 18, 110],
            title=f"{ENTITY} · 附件05 搜索词覆盖归一化与命中口径")
ws4 = wb.create_sheet("硬性验收阈值")
th_rows = [
    ["TH-01", "字符上限", "LEN(title)≤市场字符上限；等于上限通过"],
    ["TH-02", "禁用词", "禁用词命中类别数必须为0"],
    ["TH-03", "品牌重复", "BloomBaby 出现次数必须恰为1"],
    ["TH-04", "本地化", "必须使用目标市场核心词、尺寸单位、材质语言和颜色语言"],
    ["TH-05", "关键词堆砌", "连续重复词组数必须为0"],
    ["TH-06", "件数一致", "标题件数必须与商品主数据 qty 一致"],
    ["TH-07", "标点", "不得出现感叹号、竖线、星号等促销装饰符号"],
]
write_table(ws4, 1,
            ["阈值编号", "检查项", "通过条件"], th_rows,
            widths=[10, 18, 104],
            title=f"{ENTITY} · 附件05 标题硬性验收阈值")
wb.save(os.path.join(ATT, "附件05_AB实验计分与覆盖口径.xlsx"))
print("att05 done")

# ============================================================
# 九、交付物：标题A/B多市场报告（真实公式+缓存）
# ============================================================
FORMULA_CACHE.clear()
wb = openpyxl.Workbook()
ws_sum = wb.active
ws_sum.title = "标题生成总览"
ws_cand = wb.create_sheet("AB标题候选明细")
ws_cov = wb.create_sheet("搜索词覆盖明细")
ws_vio = wb.create_sheet("违规修正对照")
ws_ab = wb.create_sheet("AB判分与推荐")
ws_loc = wb.create_sheet("本地化差异判例")

# ---- Sheet2 AB标题候选明细 ----
cand_header = ["候选ID", "SKU", "市场", "版本", "候选标题", "字符上限", "字符数", "超限", "品牌次数", "品牌唯一",
               "目标关键词数", "命中关键词数", "关键词计数覆盖率", "搜索量权重合计", "覆盖搜索量权重",
               "加权搜索覆盖率", "硬性违规数", "硬性门禁", "本地化正确项数", "本地化得分", "覆盖得分",
               "逗号数", "重复词组数", "可读性得分", "合规得分", "综合得分", "测试假设"]
for c, h in enumerate(cand_header, 1):
    put(ws_cand, 3, c, h, bold=True, fill=HDR_FILL)
ws_cand.cell(row=1, column=1, value=f"{ENTITY} · Shopify欧美婴儿床品A/B标题候选明细（48条）").font = TITLE_FONT
ws_cand.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(cand_header))
candidate_row_map = {}
for i, cand in enumerate(candidates, 4):
    candidate_row_map[cand["candidate_id"]] = i
    hypothesis = "搜索优先：尺寸长尾覆盖" if cand["version"] == "A" else "转化优先：触感利益点前置"
    vals = [
        cand["candidate_id"], cand["sku"], cand["market"], cand["version"], cand["title"], cand["char_limit"],
        (f"=LEN(E{i})", cand["char_count"]),
        (f"=IF(G{i}>F{i},\"是\",\"否\")", "是" if cand["over_limit"] else "否"),
        (f"=(LEN(E{i})-LEN(SUBSTITUTE(E{i},\"BloomBaby\",\"\")))/LEN(\"BloomBaby\")", cand["brand_count"]),
        (f"=IF(I{i}=1,\"是\",\"否\")", "是" if cand["brand_ok"] else "否"),
        cand["target_keyword_count"], cand["hit_keyword_count"],
        (f"=ROUND(L{i}/K{i},6)", cand["count_coverage_ratio"]),
        cand["total_search_volume"], cand["covered_search_volume"],
        (f"=ROUND(O{i}/N{i},6)", cand["weighted_coverage_ratio"]),
        cand["hard_violations"],
        (f"=IF(AND(H{i}=\"否\",J{i}=\"是\",Q{i}=0),\"通过\",\"不通过\")", cand["hard_gate"]),
        cand["locale_correct_count"],
        (f"=ROUND(S{i}/4*20,2)", cand["locale_score"]),
        (f"=ROUND(P{i}*45,2)", cand["coverage_score"]),
        (f"=LEN(E{i})-LEN(SUBSTITUTE(E{i},\",\",\"\"))", cand["comma_count"]),
        cand["repeat_bigram_count"],
        (f"=ROUND(15-8*(G{i}/F{i})-1.5*MAX(0,V{i}-1)-3*W{i},2)", cand["readability_score"]),
        (f"=IF(R{i}=\"通过\",20,0)", cand["compliance_score"]),
        (f"=ROUND(T{i}+U{i}+X{i}+Y{i},2)", cand["total_score"]),
        hypothesis,
    ]
    fmts = {6: INT_FMT, 7: INT_FMT, 9: INT_FMT, 11: INT_FMT, 12: INT_FMT, 13: PCT6_FMT,
            14: INT_FMT, 15: INT_FMT, 16: PCT6_FMT, 17: INT_FMT, 19: INT_FMT, 20: NUM2_FMT,
            21: NUM2_FMT, 22: INT_FMT, 23: INT_FMT, 24: NUM2_FMT, 25: NUM2_FMT, 26: NUM2_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_cand, i, col, val, fmt=fmts.get(col))
autowidth(ws_cand, [12, 14, 8, 8, 76, 10, 9, 8, 9, 9, 12, 12, 16, 14, 14, 16, 11, 10, 13, 11, 10, 9, 11, 11, 10, 10, 30])
wrap_all(ws_cand)

# ---- Sheet3 搜索词覆盖明细 ----
cov_header = ["覆盖ID", "候选ID", "SKU", "市场", "版本", "关键词ID", "搜索词", "优先级", "月搜索量权重", "命中", "命中权重", "归一化说明"]
for c, h in enumerate(cov_header, 1):
    put(ws_cov, 3, c, h, bold=True, fill=HDR_FILL)
ws_cov.cell(row=1, column=1, value=f"{ENTITY} · Shopify欧美婴儿床品搜索词覆盖明细（{len(coverage_rows)}行）").font = TITLE_FONT
ws_cov.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(cov_header))
for i, row in enumerate(coverage_rows, 4):
    vals = [row["coverage_id"], row["candidate_id"], row["sku"], row["market"], row["version"], row["keyword_id"],
            row["keyword"], "必须覆盖" if row["priority"] == "must" else "加权覆盖", row["monthly_volume"], row["hit"],
            (f"=I{i}*J{i}", row["monthly_volume"] * row["hit"]),
            "token多重集合包含；尺寸去单位；连字符转空格"]
    fmts = {9: INT_FMT, 10: INT_FMT, 11: INT_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_cov, i, col, val, fmt=fmts.get(col))
autowidth(ws_cov, [12, 12, 14, 8, 8, 24, 52, 12, 14, 8, 12, 44])
wrap_all(ws_cov)

# ---- Sheet4 违规修正对照 ----
vio_header = ["组合ID", "SKU", "市场", "原始标题草稿", "修正后推荐标题", "禁用宣称", "品牌重复", "字符超限",
              "本地化错误", "关键词堆砌", "件数误导", "标点违规", "原始违规合计", "修正动作数",
              "修正后违规数", "闭合校验", "修正动作说明"]
for c, h in enumerate(vio_header, 1):
    put(ws_vio, 3, c, h, bold=True, fill=HDR_FILL)
ws_vio.cell(row=1, column=1, value=f"{ENTITY} · 原始标题违规修正前后对照（24组合）").font = TITLE_FONT
ws_vio.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(vio_header))
for i, row in enumerate(raw_rows, 4):
    vals = [row["pair_id"], row["sku"], row["market"], row["raw_title"], row["corrected_title"]]
    vals += [1 if row["issues"][k] else 0 for k in ISSUE_ORDER]
    vals += [(f"=SUM(F{i}:L{i})", row["pre_count"]), row["correction_count"], row["post_count"],
             (f"=IF(AND(M{i}=N{i},O{i}=0),\"闭合\",\"不闭合\")", "闭合"), row["actions"]]
    fmts = {6: INT_FMT, 7: INT_FMT, 8: INT_FMT, 9: INT_FMT, 10: INT_FMT, 11: INT_FMT, 12: INT_FMT,
            13: INT_FMT, 14: INT_FMT, 15: INT_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_vio, i, col, val, fmt=fmts.get(col))
viol_total_row = 28
put(ws_vio, viol_total_row, 1, "合计", bold=True)
put(ws_vio, viol_total_row, 13, (f"=SUM(M4:M27)", pre_violation_total), fmt=INT_FMT, bold=True)
put(ws_vio, viol_total_row, 14, (f"=SUM(N4:N27)", correction_total), fmt=INT_FMT, bold=True)
put(ws_vio, viol_total_row, 15, (f"=SUM(O4:O27)", post_violation_total), fmt=INT_FMT, bold=True)
put(ws_vio, viol_total_row, 16, (f"=IF(AND(M{viol_total_row}=N{viol_total_row},O{viol_total_row}=0),\"闭合\",\"不闭合\")", "闭合"), bold=True)
autowidth(ws_vio, [24, 14, 8, 88, 76, 10, 10, 10, 11, 11, 10, 10, 13, 12, 13, 10, 70])
wrap_all(ws_vio)

# ---- Sheet5 AB判分与推荐 ----
ab_header = ["组合ID", "SKU", "市场", "A候选ID", "A综合得分", "B候选ID", "B综合得分", "分差A-B", "领先版本",
             "A加权覆盖率", "B加权覆盖率", "覆盖差A-B", "A字符数", "B字符数", "字符差A-B", "推荐测试角色", "判分说明"]
for c, h in enumerate(ab_header, 1):
    put(ws_ab, 3, c, h, bold=True, fill=HDR_FILL)
ws_ab.cell(row=1, column=1, value=f"{ENTITY} · A/B标题量化判分与推荐（24组合）").font = TITLE_FONT
ws_ab.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(ab_header))
for i, result in enumerate(pair_results, 4):
    ca, cb = result["ca"], result["cb"]
    ra, rb = candidate_row_map[ca["candidate_id"]], candidate_row_map[cb["candidate_id"]]
    role = "A为搜索控制组，B为转化挑战组" if result["leader"] == "A" else "B为转化控制组，A为搜索挑战组"
    reason = f"分差{result['score_diff']:.2f}；覆盖差{result['coverage_diff']:.6f}；字符差{result['length_diff']}；同分优先A"
    vals = [result["pair"]["pair_id"], ca["sku"], ca["market"], ca["candidate_id"],
            (f"='AB标题候选明细'!Z{ra}", ca["total_score"]), cb["candidate_id"],
            (f"='AB标题候选明细'!Z{rb}", cb["total_score"]),
            (f"=ROUND(E{i}-G{i},2)", result["score_diff"]),
            (f"=IF(E{i}>=G{i},\"A\",\"B\")", result["leader"]),
            (f"='AB标题候选明细'!P{ra}", ca["weighted_coverage_ratio"]),
            (f"='AB标题候选明细'!P{rb}", cb["weighted_coverage_ratio"]),
            (f"=ROUND(J{i}-K{i},6)", result["coverage_diff"]),
            (f"='AB标题候选明细'!G{ra}", ca["char_count"]),
            (f"='AB标题候选明细'!G{rb}", cb["char_count"]),
            (f"=M{i}-N{i}", result["length_diff"]),
            (f"=IF(I{i}=\"A\",\"A为搜索控制组，B为转化挑战组\",\"B为转化控制组，A为搜索挑战组\")", role),
            reason]
    fmts = {5: NUM2_FMT, 7: NUM2_FMT, 8: NUM2_FMT, 10: PCT6_FMT, 11: PCT6_FMT, 12: PCT6_FMT,
            13: INT_FMT, 14: INT_FMT, 15: INT_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_ab, i, col, val, fmt=fmts.get(col))
autowidth(ws_ab, [24, 14, 8, 12, 11, 12, 11, 10, 10, 14, 14, 14, 10, 10, 10, 42, 54])
wrap_all(ws_ab)

# ---- Sheet6 本地化差异判例 ----
loc_header = ["SKU", "US核心词", "UK核心词", "DE核心词", "US推荐标题", "UK推荐标题", "DE推荐标题",
              "US字符数", "UK字符数", "DE字符数", "三市场互异", "本地化判例说明"]
for c, h in enumerate(loc_header, 1):
    put(ws_loc, 3, c, h, bold=True, fill=HDR_FILL)
ws_loc.cell(row=1, column=1, value=f"{ENTITY} · 婴儿床品多市场本地化差异判例（8 SKU）").font = TITLE_FONT
ws_loc.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(loc_header))
loc_rows_data = []
for p in PRODUCTS:
    per_market = {}
    for m in MARKET_ORDER:
        pr = next(r for r in pair_results if r["pair"]["product"] == p and r["pair"]["market"] == m)
        per_market[m] = pr["ca"] if pr["leader"] == "A" else pr["cb"]
    loc_rows_data.append((p, per_market))
for i, (p, pm) in enumerate(loc_rows_data, 4):
    note = f"US={p['core']['US']}；UK={p['core']['UK']}；DE={p['core']['DE']}；US用in，UK/DE用cm"
    vals = [p["sku"], p["core"]["US"], p["core"]["UK"], p["core"]["DE"],
            pm["US"]["title"], pm["UK"]["title"], pm["DE"]["title"],
            (f"=LEN(E{i})", len(pm["US"]["title"])),
            (f"=LEN(F{i})", len(pm["UK"]["title"])),
            (f"=LEN(G{i})", len(pm["DE"]["title"])),
            (f"=IF(AND(E{i}<>F{i},F{i}<>G{i},E{i}<>G{i}),\"是\",\"否\")", "是"),
            note]
    for col, val in enumerate(vals, 1):
        fmt = INT_FMT if col in {8, 9, 10} else None
        put(ws_loc, i, col, val, fmt=fmt)
autowidth(ws_loc, [14, 28, 30, 38, 74, 74, 82, 10, 10, 10, 11, 76])
wrap_all(ws_loc)

# ---- Sheet1 标题生成总览 ----
ws = ws_sum
ws.cell(row=1, column=1, value=f"{ENTITY} · Shopify欧美婴儿床品标题A/B多市场生成报告").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=5)
for c, h in enumerate(["指标", "数值", "单位", "口径", "备注"], 1):
    put(ws, 3, c, h, bold=True, fill=HDR_FILL)

cand_end = 3 + len(candidates)
cov_end = 3 + len(coverage_rows)
pair_end = 3 + len(pair_results)
viol_end = 3 + len(raw_rows)
loc_end = 3 + len(loc_rows_data)
exact_limit_count = sum(1 for c in candidates if c["char_count"] == c["char_limit"])
avg_cov = {}
for version in ["A", "B"]:
    vals = [Decimal(str(c["weighted_coverage_ratio"])) for c in candidates if c["version"] == version]
    avg_cov[version] = float((sum(vals) / Decimal(len(vals))).quantize(Decimal("0.000001"), rounding=ROUND_HALF_UP))
market_summary = {}
for m in MARKET_ORDER:
    market_summary[m] = {}
    for version in ["A", "B"]:
        vals = [Decimal(str(c["weighted_coverage_ratio"])) for c in candidates if c["market"] == m and c["version"] == version]
        market_summary[m][version] = float((sum(vals) / Decimal(len(vals))).quantize(Decimal("0.000001"), rounding=ROUND_HALF_UP))
    market_summary[m]["A_lead"] = sum(1 for r in pair_results if r["pair"]["market"] == m and r["leader"] == "A")
    market_summary[m]["B_lead"] = sum(1 for r in pair_results if r["pair"]["market"] == m and r["leader"] == "B")

summary_rows = [
    ("商品SKU数", (f"=COUNTA('本地化差异判例'!$A$4:$A${loc_end})", len(PRODUCTS)), "个", "附件01商品主数据", "8个婴儿床品SKU"),
    ("市场数", 3, "个", "US/UK/DE", "欧美多市场"),
    ("商品-市场组合数", (f"=COUNTA('AB判分与推荐'!$A$4:$A${pair_end})", len(pair_results)), "组", "SKU×市场", "8×3=24"),
    ("候选标题数", (f"=COUNTA('AB标题候选明细'!$A$4:$A${cand_end})", len(candidates)), "条", "组合×A/B", "24×2=48"),
    ("目标关键词数", (f"=COUNTA('搜索词覆盖明细'!$F$4:$F${cov_end})/2", len(keyword_rows)), "条", f"组合×{KEYWORDS_PER_PAIR}词", f"24×{KEYWORDS_PER_PAIR}={len(keyword_rows)}"),
    ("覆盖判定行数", (f"=COUNTA('搜索词覆盖明细'!$A$4:$A${cov_end})", len(coverage_rows)), "行", f"候选×{KEYWORDS_PER_PAIR}词", f"48×{KEYWORDS_PER_PAIR}={len(coverage_rows)}"),
    ("硬性门禁通过候选", (f"=COUNTIF('AB标题候选明细'!$R$4:$R${cand_end},\"通过\")", sum(1 for c in candidates if c["hard_gate"] == "通过")), "条", "字符/禁用词/品牌/本地化/堆砌/件数/标点", "全部候选必须通过"),
    ("硬性通过率", (f"=ROUND(B10/B7,6)", 1.0), "比例", "通过候选/候选标题数", "6位小数"),
    ("原始违规类别合计", (f"=SUM('违规修正对照'!$M$4:$M${viol_end})", pre_violation_total), "类次", "同一标题同一类别计1次", "修正前"),
    ("修正动作合计", (f"=SUM('违规修正对照'!$N$4:$N${viol_end})", correction_total), "项", "一类违规对应一项动作", "修正动作"),
    ("修正后违规合计", (f"=SUM('违规修正对照'!$O$4:$O${viol_end})", post_violation_total), "类次", "修正后硬性违规", "必须为0"),
    ("违规修正闭合", (f"=IF(AND(B12=B13,B14=0),\"闭合\",\"不闭合\")", "闭合"), "校验", "原始违规=修正动作且修正后0", "闭合才可提交"),
    ("A领先组合", (f"=COUNTIF('AB判分与推荐'!$I$4:$I${pair_end},\"A\")", lead_counts["A"]), "组", "综合得分A≥B", "同分优先A"),
    ("B领先组合", (f"=COUNTIF('AB判分与推荐'!$I$4:$I${pair_end},\"B\")", lead_counts["B"]), "组", "综合得分B>A", "转化挑战"),
    ("领先计数闭合", (f"=IF(B6=B16+B17,\"闭合\",\"不闭合\")", "闭合"), "校验", "组合数=A领先+B领先", "必须闭合"),
    ("A平均加权覆盖率", (f"=ROUND(AVERAGE('AB判分与推荐'!$J$4:$J${pair_end}),6)", avg_cov["A"]), "比例", "A版覆盖搜索量权重/目标权重后取均值", "6位小数"),
    ("B平均加权覆盖率", (f"=ROUND(AVERAGE('AB判分与推荐'!$K$4:$K${pair_end}),6)", avg_cov["B"]), "比例", "B版覆盖搜索量权重/目标权重后取均值", "6位小数"),
    ("字符上限边界候选", (f"=COUNTIFS('AB标题候选明细'!$F$4:$F${cand_end},70,'AB标题候选明细'!$G$4:$G${cand_end},70)+COUNTIFS('AB标题候选明细'!$F$4:$F${cand_end},85,'AB标题候选明细'!$G$4:$G${cand_end},85)", exact_limit_count), "条", "字符数=上限", "等于上限通过"),
    ("规模网格闭合", (f"=IF(AND(B7=B6*2,B9=B7*{KEYWORDS_PER_PAIR},B8=B6*{KEYWORDS_PER_PAIR}),\"闭合\",\"不闭合\")", "闭合"), "校验", f"候选=组合×2；关键词=组合×{KEYWORDS_PER_PAIR}；覆盖行=候选×{KEYWORDS_PER_PAIR}", "必须闭合"),
]
for ri, row in enumerate(summary_rows, 4):
    for col, val in enumerate(row, 1):
        fmt = PCT6_FMT if ri in {11, 19, 20} and col == 2 else INT_FMT if col == 2 and isinstance(val, tuple) and isinstance(val[1], int) else None
        put(ws, ri, col, val, fmt=fmt)

# 市场分版本汇总小表。
r0 = 25
ws.cell(row=r0, column=1, value="市场×版本加权覆盖与领先分布").font = SECT_FONT
for c, h in enumerate(["市场", "A平均加权覆盖率", "B平均加权覆盖率", "A领先", "B领先", "组合闭合"], 1):
    put(ws, r0 + 1, c, h, bold=True, fill=HDR_FILL)
for j, m in enumerate(MARKET_ORDER, r0 + 2):
    ms = market_summary[m]
    put(ws, j, 1, m)
    put(ws, j, 2, (f"=ROUND(AVERAGEIFS('AB标题候选明细'!$P$4:$P${cand_end},'AB标题候选明细'!$C$4:$C${cand_end},A{j},'AB标题候选明细'!$D$4:$D${cand_end},\"A\"),6)", ms["A"]), fmt=PCT6_FMT)
    put(ws, j, 3, (f"=ROUND(AVERAGEIFS('AB标题候选明细'!$P$4:$P${cand_end},'AB标题候选明细'!$C$4:$C${cand_end},A{j},'AB标题候选明细'!$D$4:$D${cand_end},\"B\"),6)", ms["B"]), fmt=PCT6_FMT)
    put(ws, j, 4, (f"=COUNTIFS('AB判分与推荐'!$C$4:$C${pair_end},A{j},'AB判分与推荐'!$I$4:$I${pair_end},\"A\")", ms["A_lead"]), fmt=INT_FMT)
    put(ws, j, 5, (f"=COUNTIFS('AB判分与推荐'!$C$4:$C${pair_end},A{j},'AB判分与推荐'!$I$4:$I${pair_end},\"B\")", ms["B_lead"]), fmt=INT_FMT)
    put(ws, j, 6, (f"=IF(D{j}+E{j}=8,\"闭合\",\"不闭合\")", "闭合"))
# 修正类别分布小表。
r1 = 32
ws.cell(row=r1, column=1, value="原始违规类别分布").font = SECT_FONT
for c, h in enumerate(["违规类别", "原始命中数", "占比"], 1):
    put(ws, r1 + 1, c, h, bold=True, fill=HDR_FILL)
issue_col_map = dict(zip(ISSUE_ORDER, ["F", "G", "H", "I", "J", "K", "L"]))
for offset, key in enumerate(ISSUE_ORDER):
    rr = r1 + 2 + offset
    col_letter = issue_col_map[key]
    cnt = pre_issue_counts[key]
    put(ws, rr, 1, ISSUE_LABEL[key])
    put(ws, rr, 2, (f"=SUM('违规修正对照'!${col_letter}$4:${col_letter}${viol_end})", cnt), fmt=INT_FMT)
    put(ws, rr, 3, (f"=ROUND(B{rr}/$B$12,6)", q6(cnt, pre_violation_total)), fmt=PCT6_FMT)
put(ws, r1 + 9, 1, "合计", bold=True)
put(ws, r1 + 9, 2, (f"=SUM(B{r1 + 2}:B{r1 + 8})", pre_violation_total), fmt=INT_FMT, bold=True)
put(ws, r1 + 9, 3, (f"=SUM(C{r1 + 2}:C{r1 + 8})", 1.0), fmt=PCT6_FMT, bold=True)
autowidth(ws, [28, 16, 16, 54, 48, 16])
wrap_all(ws)

# 报告说明写入总览底部。
note_row = r1 + 12
ws.cell(row=note_row, column=1,
        value=f"出具主体：{LEGAL_ENTITY} 内容运营组；场景日期{SCENARIO_DATE}。字符口径=LEN，不使用LENB；标题只使用事实词，不新增安全、认证、功效承诺。").font = NOTE_FONT
ws.merge_cells(start_row=note_row, start_column=1, end_row=note_row, end_column=6)

deliverable_name = f"{ENTITY}_Shopify欧美婴儿床品标题AB多市场报告.xlsx"
deliverable_path = os.path.join(DEL, deliverable_name)
expected_cache = save_with_cache(wb, deliverable_path)
formula_errors = verify_formula_cache(deliverable_path, expected_cache)
assert not formula_errors, formula_errors[:5]
print(f"deliverable done: formulas={len(expected_cache)} cache_errors={len(formula_errors)}")

# ============================================================
# 十、禁用品牌词扫描、附件公式误存扫描、stats.json
# ============================================================
BAD_TOKENS = ["朵" + "芽", "Doo" + "ya", "乐购" + "优品"]


def scan_text_blob(text, label):
    hits = []
    for token in BAD_TOKENS:
        if token in text:
            hits.append((label, token))
    return hits


def scan_xlsx(path):
    hits = []
    with zipfile.ZipFile(path, "r") as zf:
        for name in zf.namelist():
            if name.endswith((".xml", ".rels")):
                hits.extend(scan_text_blob(zf.read(name).decode("utf-8", "ignore"), f"{os.path.basename(path)}:{name}"))
    return hits


all_xlsx = sorted(os.path.join(ATT, f) for f in os.listdir(ATT) if f.endswith(".xlsx")) + [deliverable_path]
brand_hits = []
for pth in all_xlsx:
    brand_hits.extend(scan_xlsx(pth))
brand_hits.extend(scan_text_blob(open(__file__, encoding="utf-8").read(), "gen_data.py"))
assert not brand_hits, brand_hits[:5]

# 附件不允许出现被 openpyxl 误认为公式的中文说明；交付物公式数必须等于缓存注入数。
for pth in all_xlsx[:-1]:
    wb_check = openpyxl.load_workbook(pth, data_only=False, read_only=True)
    accidental = []
    for wsx in wb_check.worksheets:
        for row in wsx.iter_rows():
            for cell in row:
                if cell.data_type == "f":
                    accidental.append(f"{wsx.title}!{cell.coordinate}")
    assert not accidental, f"{pth} 存在意外公式单元格: {accidental[:5]}"

# 汇总统计。
market_keyword_summary = {}
for m in MARKET_ORDER:
    mks = [k for k in keyword_rows if k["market"] == m]
    market_keyword_summary[m] = dict(
        keywords=len(mks), total_volume=sum(k["monthly_volume"] for k in mks),
        must_volume=sum(k["monthly_volume"] for k in mks if k["priority"] == "must"),
        optional_volume=sum(k["monthly_volume"] for k in mks if k["priority"] == "optional"),
    )

version_summary = {}
for version in ["A", "B"]:
    cs = [c for c in candidates if c["version"] == version]
    version_summary[version] = dict(
        candidates=len(cs),
        avg_weighted_coverage=avg_cov[version],
        avg_score=float((sum(Decimal(str(c["total_score"])) for c in cs) / Decimal(len(cs))).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)),
        avg_chars=float((sum(Decimal(c["char_count"]) for c in cs) / Decimal(len(cs))).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)),
        lead_pairs=lead_counts[version],
    )

stats = dict(
    tid=TID,
    entity=ENTITY,
    legal_entity=LEGAL_ENTITY,
    scenario="Shopify欧美站婴儿床品标题A/B多市场生成",
    scenario_date=SCENARIO_DATE,
    scope=dict(
        products=len(PRODUCTS),
        markets=len(MARKET_ORDER),
        pairs=len(pair_results),
        candidates=len(candidates),
        target_keywords=len(keyword_rows),
        coverage_rows=len(coverage_rows),
        raw_drafts=len(raw_rows),
    ),
    rules=dict(
        char_limits={m: MARKETS[m]["char_limit"] for m in MARKET_ORDER},
        char_counting="LEN按Unicode字符计数；不使用LENB字节口径",
        scoring_weights={"硬性合规": 20, "加权搜索覆盖": 45, "本地化正确性": 20, "可读性": 15},
        keyword_hit="关键词全部token按多重集合包含即命中，不要求连续词序",
        tie_break="同分优先A版搜索覆盖策略",
    ),
    keywords=dict(
        total=len(keyword_rows),
        per_pair=KEYWORDS_PER_PAIR,
        by_market=market_keyword_summary,
        total_volume=sum(k["monthly_volume"] for k in keyword_rows),
        slot_distribution=dict(slot_distribution),
        hit_distribution=dict(hit_distribution),
        must_coverage_rows=sum(1 for row in coverage_rows if row["priority"] == "must"),
        must_hit_rows=sum(1 for row in coverage_rows if row["priority"] == "must" and row["hit"] == 1),
        optional_coverage_rows=sum(1 for row in coverage_rows if row["priority"] != "must"),
        optional_hit_rows=sum(1 for row in coverage_rows if row["priority"] != "must" and row["hit"] == 1),
        optional_miss_rows=sum(1 for row in coverage_rows if row["priority"] != "must" and row["hit"] == 0),
    ),
    violations=dict(
        pre_total=pre_violation_total,
        correction_actions=correction_total,
        post_total=post_violation_total,
        by_type=pre_issue_counts,
        closure=pre_violation_total == correction_total and post_violation_total == 0,
    ),
    ab_test=dict(
        lead_counts=dict(lead_counts),
        lead_closure=sum(lead_counts.values()) == len(pair_results),
        by_version=version_summary,
        by_market=market_summary,
        exact_limit_candidates=exact_limit_count,
        exact_limit_examples=[c["candidate_id"] for c in candidates if c["char_count"] == c["char_limit"]],
    ),
    localization=dict(
        markets=MARKET_ORDER,
        distinct_title_rows=sum(1 for p, pm in loc_rows_data if len({pm[m]["title"] for m in MARKET_ORDER}) == 3),
        examples=[
            "US crib/changing pad/bassinet vs UK cot bed/changing mat/Moses basket",
            "US Gray vs UK Grey",
            "US in vs UK/DE cm",
            "DE German core/material/color terms",
        ],
    ),
    formula_verification=dict(
        formula_cells=len(expected_cache),
        cache_errors=len(formula_errors),
        zero_error=len(formula_errors) == 0,
    ),
    files=dict(
        attachments=sorted(os.path.basename(pth) for pth in all_xlsx[:-1]),
        deliverable=deliverable_name,
        attachment_count=len(all_xlsx) - 1,
        deliverable_count=1,
    ),
    pairs=[dict(
        pair_id=r["pair"]["pair_id"], sku=r["pair"]["sku"], market=r["pair"]["market"],
        archetype=r["pair"]["archetype"] + 1,
        a_title=r["ca"]["title"], b_title=r["cb"]["title"],
        a_chars=r["ca"]["char_count"], b_chars=r["cb"]["char_count"],
        a_weighted_coverage=r["ca"]["weighted_coverage_ratio"], b_weighted_coverage=r["cb"]["weighted_coverage_ratio"],
        coverage_diff=r["coverage_diff"],
        a_score=r["ca"]["total_score"], b_score=r["cb"]["total_score"], score_diff=r["score_diff"],
        leader=r["leader"],
        pre_violations=next(x["pre_count"] for x in raw_rows if x["pair_id"] == r["pair"]["pair_id"]),
        correction_actions=next(x["correction_count"] for x in raw_rows if x["pair_id"] == r["pair"]["pair_id"]),
    ) for r in pair_results],
    assertions=dict(
        product_count_is_8=len(PRODUCTS) == 8,
        pair_grid_closed=len(pair_results) == len(PRODUCTS) * len(MARKET_ORDER),
        candidate_grid_closed=len(candidates) == len(pair_results) * 2,
        keyword_grid_closed=len(keyword_rows) == len(pair_results) * KEYWORDS_PER_PAIR,
        coverage_grid_closed=len(coverage_rows) == len(candidates) * KEYWORDS_PER_PAIR,
        hit_distribution_closed=sum(hit_distribution.values()) == len(candidates),
        slot_distribution_closed=sum(slot_distribution.values()) == len(pair_results),
        must_keywords_all_hit=all(row["hit"] == 1 for row in coverage_rows if row["priority"] == "must"),
        all_candidates_pass=all(c["hard_gate"] == "通过" for c in candidates),
        all_titles_within_limit=all(c["char_count"] <= c["char_limit"] for c in candidates),
        all_brand_once=all(c["brand_count"] == 1 for c in candidates),
        violation_correction_closed=pre_violation_total == correction_total and post_violation_total == 0,
        violation_type_sum_closed=sum(pre_issue_counts.values()) == pre_violation_total,
        ab_lead_closure=sum(lead_counts.values()) == len(pair_results),
        attachment_count_is_5=len(all_xlsx) - 1 == 5,
        deliverable_count_is_1=True,
        formula_zero_error=len(formula_errors) == 0,
        banned_token_scan_clean=not brand_hits,
    ),
)
assert all(stats["assertions"].values())
json.dump(stats, open(os.path.join(TMP, "stats.json"), "w"), ensure_ascii=False, indent=1)
print("stats.json written")
print("core:", json.dumps({
    "pairs": len(pair_results), "candidates": len(candidates), "keywords": len(keyword_rows),
    "coverage_rows": len(coverage_rows), "lead_counts": dict(lead_counts),
    "pre_violations": pre_violation_total, "post_violations": post_violation_total,
    "avg_cov_A": avg_cov["A"], "avg_cov_B": avg_cov["B"],
    "exact_limit_candidates": exact_limit_count,
}, ensure_ascii=False, sort_keys=True))
print("files:", sorted(os.listdir(ATT)), "|", sorted(os.listdir(DEL)))
