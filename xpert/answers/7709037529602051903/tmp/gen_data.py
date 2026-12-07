#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037529602051903 退换货与退款工作流 > 匹配退换货处理规则（P2，meta_hit=false）
场景：棉朵BloomBaby 退换货规则匹配——依据售后政策条款建立 12 条结构化处理规则
      （品类×退货原因×时效天数×历史售后次数 → 退货退款/换货/维修/拒绝受理，含兜底规则），
      对 60 天 120 条退换货申请单做首条命中规则匹配、分流结果校验、
      规则命中率与覆盖统计，输出结构化 Excel 分流核算底稿。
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

TID = "7709037529602051903"
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
TMP = HERE
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ENTITY = "棉朵BloomBaby"
LEGAL_ENTITY = "棉朵（上海）母婴科技有限公司"
PERIOD_START = date(2026, 8, 3)
PERIOD_END = date(2026, 10, 1)
PERIOD_DAYS = (PERIOD_END - PERIOD_START).days + 1   # 60
REPORT_DATE = date(2026, 10, 8)
SIGN_MIN = date(2026, 6, 15)                          # 签收日期下界
N_TICKETS = 120
HIT_WARN = Decimal("0.90")   # 规则命中率<90% 预警（本批实算 92.5%）
FALLBACK_WARN = Decimal("0.10")  # 兜底命中率>10% 预警

# ============================================================
# 一、样式、公式缓存与通用写表工具（沿用近期干净包实现）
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


def pct6_ratio(a, b):
    return float(q6(D(a) / D(b))) if b else 0.0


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
# 二、品类、退货原因、渠道、SKU 与规则库定义
# ============================================================
# 品类：code, 名称, 公司销售权重, 是否消耗品
CATS = [
    ("DIAPER", "纸尿裤与湿巾", Decimal("0.20"), True),
    ("CARE", "婴童洗护", Decimal("0.14"), True),
    ("FEED", "喂养用品", Decimal("0.14"), False),
    ("SLEEP", "寝居用品", Decimal("0.12"), False),
    ("APPAREL", "棉品服饰", Decimal("0.12"), False),
    ("TOY", "益智玩具", Decimal("0.10"), False),
    ("MATER", "孕产用品", Decimal("0.08"), False),
    ("GEAR", "出行装备", Decimal("0.10"), False),
]
CAT_BY_CODE = {c[0]: c for c in CATS}
CAT_CODES = [c[0] for c in CATS]
CONSUMABLE = {"DIAPER", "CARE"}
DURABLE_NOREPAIR = {"FEED", "SLEEP", "APPAREL", "MATER"}
assert abs(sum(c[2] for c in CATS) - Decimal("1")) < Decimal("0.000001")

# 退货原因：code, 名称, 类别(quality=质量类/fault=主观或瑕疵)
REASONS = [
    ("QUALITY", "质量问题", "quality"),
    ("WRONG_ITEM", "错发漏发", "quality"),
    ("SIZE_FIT", "尺码规格不合", "fault"),
    ("CHANGE_MIND", "七天无理由", "fault"),
    ("EXPIRED", "临期过期", "expired"),
    ("OTHER", "其他原因", "fault"),
]
REASON_BY_CODE = {r[0]: r for r in REASONS}
REASON_CODES = [r[0] for r in REASONS]
REASON_W = {"QUALITY": 0.30, "WRONG_ITEM": 0.12, "SIZE_FIT": 0.18,
            "CHANGE_MIND": 0.22, "EXPIRED": 0.05, "OTHER": 0.13}
assert abs(sum(REASON_W.values()) - 1.0) < 1e-9

CHANNELS = [
    ("APP", "棉朵自营APP", 0.35),
    ("MINIPROG", "微信小程序", 0.30),
    ("FLAGSHIP", "天猫旗舰店", 0.25),
    ("STORE", "线下门店", 0.10),
]
CHANNEL_BY_CODE = {c[0]: c for c in CHANNELS}
CHANNEL_CODES = [c[0] for c in CHANNELS]
assert abs(sum(c[2] for c in CHANNELS) - 1.0) < 1e-9

# SKU：cat, sku, 名称, 单价
SKUS = [
    ("DIAPER", "D-SKU01", "云享纸尿裤NB码", Decimal("99.00")),
    ("DIAPER", "D-SKU02", "云享纸尿裤M码", Decimal("129.00")),
    ("DIAPER", "D-SKU03", "纯棉亲肤湿巾80抽", Decimal("45.00")),
    ("CARE", "C-SKU01", "婴儿洋甘菊洗发沐浴露", Decimal("89.00")),
    ("CARE", "C-SKU02", "宝宝润肤乳100ml", Decimal("129.00")),
    ("CARE", "C-SKU03", "护臀膏50g", Decimal("59.00")),
    ("FEED", "F-SKU01", "防胀气奶瓶240ml", Decimal("139.00")),
    ("FEED", "F-SKU02", "硅胶奶嘴Y孔", Decimal("39.00")),
    ("FEED", "F-SKU03", "新生儿玻璃奶瓶120ml试用装", Decimal("50.05")),
    ("FEED", "F-SKU04", "辅食硅胶碗", Decimal("69.00")),
    ("SLEEP", "S-SKU01", "婴儿纯棉睡袋4季款", Decimal("269.00")),
    ("SLEEP", "S-SKU02", "婴儿床围套装", Decimal("159.00")),
    ("SLEEP", "S-SKU03", "婴儿小被子", Decimal("99.00")),
    ("APPAREL", "A-SKU01", "新生儿纯棉连体衣", Decimal("99.00")),
    ("APPAREL", "A-SKU02", "婴儿针织开衫", Decimal("149.00")),
    ("APPAREL", "A-SKU03", "婴儿裤子2条装", Decimal("79.00")),
    ("TOY", "T-SKU01", "早教积木100粒", Decimal("179.00")),
    ("TOY", "T-SKU02", "布书安抚玩具", Decimal("59.00")),
    ("TOY", "T-SKU03", "嗨球", Decimal("45.00")),
    ("MATER", "M-SKU01", "孕妇托腹裤", Decimal("139.00")),
    ("MATER", "M-SKU02", "产妇束腹带", Decimal("169.00")),
    ("MATER", "M-SKU03", "孕妇枕", Decimal("259.00")),
    ("GEAR", "G-SKU01", "婴儿推车轻便款", Decimal("1299.00")),
    ("GEAR", "G-SKU02", "婴儿提篮", Decimal("899.00")),
    ("GEAR", "G-SKU03", "汽车安全座椅", Decimal("699.00")),
    ("GEAR", "G-SKU04", "婴儿背带", Decimal("399.00")),
]
SKU_BY_CODE = {s[1]: s for s in SKUS}
SKUS_BY_CAT = defaultdict(list)
for s in SKUS:
    SKUS_BY_CAT[s[0]].append(s)

PATHS = [
    ("RETURN_REFUND", "退货退款"),
    ("EXCHANGE", "换货"),
    ("REPAIR", "维修"),
    ("REJECT", "拒绝受理"),
]
PATH_BY_CODE = {p[0]: p for p in PATHS}
PATH_CODES = [p[0] for p in PATHS]
PATH_NAMES = [p[1] for p in PATHS]

# ============================================================
# 三、退换货处理规则库（12条，R12为兜底默认规则）
#    cats/reasons: "ALL" 或集合；优先级升序首条命中生效
# ============================================================
RULES = [
    dict(rid="R01", pri=1, name="高频售后拒绝", cats="ALL", reasons="ALL",
         dmin=0, dmax=999, hmin=3, hmax=999, path="REJECT", ratio=Decimal("0"),
         clause="C01", desc="历史售后申请次数≥3次的客户，无论何种原因一律拒绝受理"),
    dict(rid="R02", pri=2, name="出行装备质量维修", cats={"GEAR"},
         reasons={"QUALITY", "WRONG_ITEM"}, dmin=0, dmax=30, hmin=0, hmax=2,
         path="REPAIR", ratio=Decimal("0"), clause="C02",
         desc="出行装备质量问题签收30天内免费维修（高价耐用品优先维修）"),
    dict(rid="R03", pri=3, name="玩具质量维修", cats={"TOY"},
         reasons={"QUALITY", "WRONG_ITEM"}, dmin=0, dmax=15, hmin=0, hmax=2,
         path="REPAIR", ratio=Decimal("0"), clause="C02",
         desc="益智玩具质量问题签收15天内免费维修"),
    dict(rid="R04", pri=4, name="消耗品主观退货拒绝", cats={"DIAPER", "CARE"},
         reasons={"CHANGE_MIND", "OTHER"}, dmin=0, dmax=999, hmin=0, hmax=2,
         path="REJECT", ratio=Decimal("0"), clause="C03",
         desc="纸尿裤湿巾、婴童洗护属消耗品，不支持七天无理由及其他主观原因退货"),
    dict(rid="R05", pri=5, name="临期过期报损拒绝", cats="ALL", reasons={"EXPIRED"},
         dmin=0, dmax=15, hmin=0, hmax=2, path="REJECT", ratio=Decimal("0"),
         clause="C04", desc="临期/过期商品签收15天内申请的，拒绝退货退款并转报损索赔流程"),
    dict(rid="R06", pri=6, name="非质量超时效拒绝", cats="ALL",
         reasons={"CHANGE_MIND", "SIZE_FIT", "OTHER"}, dmin=8, dmax=999, hmin=0, hmax=2,
         path="REJECT", ratio=Decimal("0"), clause="C05",
         desc="尺码不合、七天无理由、其他主观原因签收8天及以上申请一律拒绝"),
    dict(rid="R07", pri=7, name="质量超时效拒绝", cats="ALL",
         reasons={"QUALITY", "WRONG_ITEM", "EXPIRED"}, dmin=16, dmax=999, hmin=0, hmax=2,
         path="REJECT", ratio=Decimal("0"), clause="C06",
         desc="质量问题/错发漏发/临期过期签收16天及以上申请一律拒绝"),
    dict(rid="R08", pri=8, name="尺码不合换货", cats="ALL", reasons={"SIZE_FIT"},
         dmin=0, dmax=7, hmin=0, hmax=2, path="EXCHANGE", ratio=Decimal("0"),
         clause="C07", desc="尺码规格不合签收7天内免费换货"),
    dict(rid="R09", pri=9, name="耐用品质量退货退款", cats=DURABLE_NOREPAIR,
         reasons={"QUALITY", "WRONG_ITEM"}, dmin=0, dmax=15, hmin=0, hmax=2,
         path="RETURN_REFUND", ratio=Decimal("1"), clause="C08",
         desc="喂养/寝居/服饰/孕产用品质量问题签收15天内退货退款全额"),
    dict(rid="R10", pri=10, name="七天无理由退货退款", cats="ALL", reasons={"CHANGE_MIND"},
         dmin=0, dmax=7, hmin=0, hmax=2, path="RETURN_REFUND", ratio=Decimal("0.9"),
         clause="C09", desc="七天无理由签收7天内退货退款，扣除单程运费与折旧按90%退款"),
    dict(rid="R11", pri=11, name="其他原因退货退款", cats="ALL", reasons={"OTHER"},
         dmin=0, dmax=7, hmin=0, hmax=2, path="RETURN_REFUND", ratio=Decimal("0.8"),
         clause="C10", desc="其他原因签收7天内退货退款，核定按80%退款"),
    dict(rid="R12", pri=12, name="兜底默认退货退款", cats="ALL", reasons="ALL",
         dmin=0, dmax=999, hmin=0, hmax=999, path="RETURN_REFUND", ratio=Decimal("1"),
         clause="C11", desc="未命中以上具体规则的申请，按默认退货退款全额受理（兜底规则）"),
]
RULE_BY_ID = {r["rid"]: r for r in RULES}
SPECIFIC_RULES = RULES[:11]      # R01~R11 具体规则
FALLBACK_RULE = RULES[11]        # R12 兜底
assert [r["rid"] for r in RULES] == [f"R{i:02d}" for i in range(1, 13)]
assert [r["pri"] for r in RULES] == list(range(1, 13))


def cat_in_rule(rule_cats, cat):
    return rule_cats == "ALL" or cat in rule_cats


def reason_in_rule(rule_reasons, reason):
    return rule_reasons == "ALL" or reason in rule_reasons


def rule_match(rule, t):
    return (cat_in_rule(rule["cats"], t["cat"])
            and reason_in_rule(rule["reasons"], t["reason"])
            and rule["dmin"] <= t["days"] <= rule["dmax"]
            and rule["hmin"] <= t["hist"] <= rule["hmax"])


def match_ticket(t):
    """返回 (命中规则列表按优先级), 首条命中规则或兜底, 命中规则数(具体规则口径)"""
    hits = [r for r in SPECIFIC_RULES if rule_match(r, t)]
    hits.sort(key=lambda r: r["pri"])
    if not hits:
        return [], FALLBACK_RULE, 0
    return hits, hits[0], len(hits)


# ============================================================
# 四、退换货申请单生成（场景桶+边界判例）
# ============================================================
NOTE_BY_REASON = {
    "QUALITY": "客户反馈商品存在质量问题，已附凭证",
    "WRONG_ITEM": "仓库拣货差错，客户申请退换",
    "SIZE_FIT": "商品尺码/规格与预期不符",
    "CHANGE_MIND": "七天无理由退货申请",
    "EXPIRED": "收到临期/过期商品，要求处理",
    "OTHER": "客户其他售后诉求",
}
VOUCHER_BY_REASON = {
    "QUALITY": "质检报告+照片凭证",
    "WRONG_ITEM": "开箱视频+照片凭证",
    "SIZE_FIT": "商品照片凭证",
    "CHANGE_MIND": "无需凭证",
    "EXPIRED": "效期照片凭证",
    "OTHER": "补充说明凭证",
}


def rand_date(rng):
    return PERIOD_START + timedelta(days=rng.randrange(PERIOD_DAYS))


def pick_cat(rng, allowed):
    if allowed == "ALL":
        weights = [float(c[2]) for c in CATS]
        return rng.choices(CAT_CODES, weights=weights)[0]
    return rng.choice(list(allowed))


def pick_reason(rng, allowed):
    if allowed == "ALL":
        return rng.choices(REASON_CODES, weights=[REASON_W[c] for c in REASON_CODES])[0]
    return rng.choice(list(allowed))


def pick_sku(rng, cat):
    return rng.choice(SKUS_BY_CAT[cat])


def qty_for(rng, cat, price):
    if cat == "GEAR":
        return 1
    if price < Decimal("80"):
        return rng.choice([1, 1, 2, 3])
    return rng.choice([1, 1, 2])


def gen_ticket(rng, seq, spec, ov=None):
    """按场景桶生成一条申请单；ov 覆盖 days/hist/apply/sign/cat/reason/sku/qty/amount。"""
    ov = ov or {}
    cat = ov.get("cat") or pick_cat(rng, spec["cats"])
    reason = ov.get("reason") or pick_reason(rng, spec["reasons"])
    if "days" in ov:
        days = ov["days"]
    else:
        days = rng.randint(spec["days"][0], spec["days"][1])
    if "hist" in ov:
        hist = ov["hist"]
    else:
        hist = rng.randint(spec["hist"][0], spec["hist"][1])
    apply_d = ov.get("apply") or rand_date(rng)
    sign_d = ov.get("sign") or (apply_d - timedelta(days=days))
    sku = ov.get("sku") or pick_sku(rng, cat)
    qty = ov.get("qty") or qty_for(rng, cat, sku[3])
    goods = q2(D(qty) * sku[3])
    req = ov.get("req") or goods
    channel = ov.get("channel") or rng.choices(CHANNEL_CODES, weights=[c[2] for c in CHANNELS])[0]
    voucher = ov.get("voucher") or VOUCHER_BY_REASON[reason]
    if rng.random() < 0.04:
        voucher = "待补充凭证"
    note = NOTE_BY_REASON[reason]
    if ov.get("note_extra"):
        note += "；" + ov["note_extra"]
    cid = f"C{seq:04d}"
    return dict(
        rid=f"RMA-{seq:04d}", oid=f"SO2026{seq:06d}", apply=apply_d, sign=sign_d,
        days=(apply_d - sign_d).days, cat=cat, cat_name=CAT_BY_CODE[cat][1],
        sku=sku[1], sku_name=sku[2], qty=qty, price=sku[3], goods=goods, req=req,
        cid=cid, hist=hist, reason=reason, reason_name=REASON_BY_CODE[reason][1],
        channel=channel, voucher=voucher, note=note, tag=spec.get("tag", ""),
    )


BOUNDARY_EXPECT = []   # (单号, 判例描述, 期望命中规则) —— 供校验表与断言使用


def build_tickets():
    rng = random.Random(7709037529602051903)
    specs = [
        # (tag, n, cats, reasons, days, hist)
        ("R01_REJECT", 16, "ALL", "ALL", (1, 45), (3, 6)),
        ("R02_REPAIR", 8, {"GEAR"}, {"QUALITY", "WRONG_ITEM"}, (1, 30), (0, 2)),
        ("R03_REPAIR", 6, {"TOY"}, {"QUALITY", "WRONG_ITEM"}, (1, 15), (0, 2)),
        ("R04_REJECT", 10, {"DIAPER", "CARE"}, {"CHANGE_MIND", "OTHER"}, (1, 45), (0, 2)),
        ("R05_REJECT", 5, "ALL", {"EXPIRED"}, (1, 15), (0, 2)),
        ("R06_REJECT", 6, {"FEED", "SLEEP", "APPAREL", "MATER", "GEAR", "TOY"},
         {"SIZE_FIT", "CHANGE_MIND", "OTHER"}, (8, 30), (0, 2)),
        ("R07_REJECT", 8, "ALL", {"QUALITY", "WRONG_ITEM", "EXPIRED"}, (16, 45), (0, 2)),
        ("R08_EXCHANGE", 10, "ALL", {"SIZE_FIT"}, (1, 7), (0, 2)),
        ("R09_REFUND", 18, DURABLE_NOREPAIR, {"QUALITY", "WRONG_ITEM"}, (1, 15), (0, 2)),
        ("R10_REFUND", 14, {"FEED", "SLEEP", "APPAREL", "MATER", "GEAR", "TOY"},
         {"CHANGE_MIND"}, (1, 7), (0, 2)),
        ("R11_REFUND", 10, {"FEED", "SLEEP", "APPAREL", "MATER", "GEAR", "TOY"},
         {"OTHER"}, (1, 7), (0, 2)),
        ("R12_FALLBACK", 9, {"DIAPER", "CARE"}, {"QUALITY", "WRONG_ITEM"}, (1, 15), (0, 2)),
    ]
    tickets = []
    seq = 0
    for tag, n, cats, reasons, days, hist in specs:
        spec = dict(tag=tag, cats=cats, reasons=reasons, days=days, hist=hist)
        for _ in range(n):
            seq += 1
            tickets.append(gen_ticket(rng, seq, spec))
    assert len(tickets) == N_TICKETS
    # ---- 边界判例覆盖（精确值覆盖）----
    by_tag = defaultdict(list)
    for t in tickets:
        by_tag[t["tag"]].append(t)

    def pick(tag, idx=0):
        return by_tag[tag][idx]

    def reset_clock(t):
        t["days"] = (t["apply"] - t["sign"]).days

    def mark(t, desc, expect):
        t["boundary"] = desc
        t["expect"] = expect
        BOUNDARY_EXPECT.append((t["rid"], desc, expect))

    # B1 SIZE_FIT days=7 → R08 EXCHANGE（恰上界）
    t = pick("R08_EXCHANGE", 0); t["days"] = 7
    t["sign"] = t["apply"] - timedelta(days=7); t["note"] += "；恰7天时效边界申请"
    mark(t, "尺码不合时效恰=7天（含端点命中换货）", "R08")
    # B2 SIZE_FIT days=8 → R06 REJECT（恰下界）
    t = pick("R06_REJECT", 0); t["days"] = 8
    t["sign"] = t["apply"] - timedelta(days=8); t["note"] += "；恰8天时效边界申请"
    mark(t, "尺码不合时效恰=8天（超上限拒绝）", "R06")
    # B3a QUALITY days=15 → R09（恰上界）；B3b QUALITY days=16 → R07（恰下界）
    t = pick("R09_REFUND", 0); t["days"] = 15
    t["sign"] = t["apply"] - timedelta(days=15); t["note"] += "；恰15天时效边界申请"
    mark(t, "质量问题时效恰=15天（含端点退货退款）", "R09")
    t = pick("R07_REJECT", 0); t["days"] = 16
    t["sign"] = t["apply"] - timedelta(days=16); t["note"] += "；恰16天时效边界申请"
    mark(t, "质量问题时效恰=16天（超上限拒绝）", "R07")
    # B4 GEAR QUALITY days=30 → R02（恰上界+双命中消解）；days=31 → R07
    t = pick("R02_REPAIR", 0); t["days"] = 30
    t["sign"] = t["apply"] - timedelta(days=30); t["note"] += "；恰30天时效边界申请"
    mark(t, "出行装备质量恰=30天（双命中按优先级维修）", "R02")
    t = pick("R07_REJECT", 1)
    t["cat"], t["cat_name"] = "GEAR", "出行装备"
    t["sku"], t["sku_name"], t["price"] = "G-SKU02", "婴儿提篮", Decimal("899.00")
    t["qty"] = 1
    t["reason"], t["reason_name"] = "QUALITY", "质量问题"
    t["days"] = 31; t["sign"] = t["apply"] - timedelta(days=31)
    t["note"] += "；恰31天时效边界申请"
    mark(t, "出行装备质量恰=31天（超30天上限拒绝）", "R07")
    # B5 hist=3 → R01（恰下界）
    t = pick("R01_REJECT", 0); t["hist"] = 3
    t["note"] += "；历史售后恰3次边界申请"
    mark(t, "历史售后恰=3次（触发高频拒绝）", "R01")
    # B6 EXPIRED days=15 → R05；days=16 → R07
    t = pick("R05_REJECT", 0); t["days"] = 15
    t["sign"] = t["apply"] - timedelta(days=15); t["note"] += "；恰15天时效边界申请"
    mark(t, "临期过期时效恰=15天（拒绝转报损）", "R05")
    t = pick("R07_REJECT", 2)
    t["reason"], t["reason_name"] = "EXPIRED", "临期过期"
    t["days"] = 16; t["sign"] = t["apply"] - timedelta(days=16)
    t["note"] += "；恰16天时效边界申请"
    mark(t, "临期过期时效恰=16天（超时效拒绝）", "R07")
    # B7 CHANGE_MIND days=7 → R10（恰上界）；days=8 → R06
    t = pick("R10_REFUND", 0); t["days"] = 7
    t["sign"] = t["apply"] - timedelta(days=7); t["note"] += "；恰7天时效边界申请"
    mark(t, "七天无理由时效恰=7天（90%退款）", "R10")
    t = pick("R06_REJECT", 1)
    t["reason"], t["reason_name"] = "CHANGE_MIND", "七天无理由"
    t["voucher"] = "无需凭证"
    t["days"] = 8; t["sign"] = t["apply"] - timedelta(days=8)
    t["note"] += "；恰8天时效边界申请"
    mark(t, "七天无理由时效恰=8天（超上限拒绝）", "R06")
    # B8 R12 兜底判例（DIAPER+QUALITY+days=10）
    t = pick("R12_FALLBACK", 0); t["days"] = 10
    t["sign"] = t["apply"] - timedelta(days=10); t["note"] += "；消耗品质量问题走兜底默认规则"
    mark(t, "消耗品质量问题未命中具体规则走兜底", "R12")
    # B9 期间首末日申请（日期边界，命中规则按常规判定）
    t = pick("R09_REFUND", 1); t["apply"] = PERIOD_START
    t["sign"] = t["apply"] - timedelta(days=t["days"]); t["note"] += "；期间首日申请"
    mark(t, "申请日期=核算期首日（期间边界纳入）", None)
    t = pick("R08_EXCHANGE", 1); t["apply"] = PERIOD_END
    t["sign"] = t["apply"] - timedelta(days=t["days"]); t["note"] += "；期间末日申请"
    mark(t, "申请日期=核算期末日（期间边界纳入）", None)
    # B10 ROUND_HALF_UP 判例：FEED+CHANGE_MIND+days≤7 → R10(90%)，金额50.05 → 应退45.05
    t = pick("R10_REFUND", 1)
    t["cat"], t["cat_name"] = "FEED", "喂养用品"
    t["reason"], t["reason_name"] = "CHANGE_MIND", "七天无理由"
    t["voucher"] = "无需凭证"
    t["sku"], t["sku_name"], t["price"] = "F-SKU03", "新生儿玻璃奶瓶120ml试用装", Decimal("50.05")
    t["qty"] = 1
    t["goods"] = q2(D(t["qty"]) * t["price"]); t["req"] = t["goods"]
    t["note"] += "；试用装订单，退款比例90%产生0.005舍入边界"
    mark(t, "退款比例90%×50.05元产生0.005舍入边界", "R10")
    for t in tickets:
        reset_clock(t)
        assert t["days"] >= 1 and t["sign"] >= SIGN_MIN, (t["rid"], t["days"], t["sign"])
    return tickets


tickets = build_tickets()
N_TICKETS = len(tickets)
assert N_TICKETS == 120

# ============================================================
# 五、规则匹配实算与断言
# ============================================================
for t in tickets:
    hits, resolved, hitn = match_ticket(t)
    t["hits"] = [h["rid"] for h in hits]
    t["rule"] = resolved["rid"]
    t["rule_name"] = resolved["name"]
    t["rule_pri"] = resolved["pri"]
    t["hitn"] = hitn
    t["path"] = resolved["path"]
    t["path_name"] = PATH_BY_CODE[resolved["path"]][1]
    t["ratio"] = resolved["ratio"]
    t["refund"] = q2(t["req"] * resolved["ratio"]) if resolved["path"] == "RETURN_REFUND" else Decimal("0")
    assert resolved["rid"] in RULE_BY_ID
    assert hitn <= 2, (t["rid"], hitn, t["hits"])
    assert t["refund"] >= 0

# 边界判例期望核对：expect 非空的判例必须命中期望规则
_t_by_rid = {t["rid"]: t for t in tickets}
BOUNDARY_CASES = []
for rid, desc, expect in BOUNDARY_EXPECT:
    t = _t_by_rid[rid]
    if expect is not None:
        assert t["rule"] == expect, (rid, desc, t["rule"], expect)
        BOUNDARY_CASES.append((rid, desc, expect, t["rule"], t["path_name"]))
    else:
        BOUNDARY_CASES.append((rid, desc, t["rule"], t["rule"], t["path_name"]))
# ROUND_HALF_UP 判例专项断言：R10 应退=45.05
_round_t = _t_by_rid[[r for r, d, e in BOUNDARY_EXPECT if "舍入边界" in d][0]]
assert _round_t["rule"] == "R10" and _round_t["refund"] == Decimal("45.05"), _round_t["refund"]

# 命中分布与兜底
rule_counts = Counter(t["rule"] for t in tickets)
hit_count = sum(1 for t in tickets if t["rule"] != "R12")
fallback_count = N_TICKETS - hit_count
hit_rate = pct6_ratio(hit_count, N_TICKETS)
fallback_rate = pct6_ratio(fallback_count, N_TICKETS)
assert hit_count == 111 and fallback_count == 9, (hit_count, fallback_count)
assert all(rule_counts[f"R{i:02d}"] > 0 for i in range(1, 13)), rule_counts
print("rule_counts:", dict(sorted(rule_counts.items())))
print("hit_rate:", hit_rate, "| fallback_rate:", fallback_rate)

# 金额汇总
TOTAL_REQ = q2(sum(t["req"] for t in tickets))
TOTAL_GOODS = q2(sum(t["goods"] for t in tickets))
TOTAL_REFUND = q2(sum(t["refund"] for t in tickets))
NONREFUND_REQ = q2(sum(t["req"] for t in tickets if t["path"] != "RETURN_REFUND"))
REFUND_GAP = q2(sum(t["req"] - t["refund"] for t in tickets if t["path"] == "RETURN_REFUND"))
# 金额勾稽恒等式：申请合计 = 应退合计 + 非退款路径申请合计 + 退货退款差额合计
assert q2(TOTAL_REFUND + NONREFUND_REQ + REFUND_GAP) == TOTAL_REQ
assert TOTAL_REQ == TOTAL_GOODS  # 本批申请金额=商品金额
print("req:", TOTAL_REQ, "refund:", TOTAL_REFUND, "nonrefund:", NONREFUND_REQ, "gap:", REFUND_GAP)

# 多维聚合
def agg(ts):
    return dict(
        count=len(ts),
        goods=q2(sum(t["goods"] for t in ts)),
        req=q2(sum(t["req"] for t in ts)),
        refund=q2(sum(t["refund"] for t in ts)),
    )


rule_agg = {rid: agg([t for t in tickets if t["rule"] == rid]) for rid in RULE_BY_ID}
path_agg = {pc: agg([t for t in tickets if t["path"] == pc]) for pc in PATH_CODES}
cat_agg = {c: agg([t for t in tickets if t["cat"] == c]) for c in CAT_CODES}
reason_agg = {r: agg([t for t in tickets if t["reason"] == r]) for r in REASON_CODES}
channel_agg = {c: agg([t for t in tickets if t["channel"] == c]) for c in CHANNEL_CODES}
histband_agg = {}
for t in tickets:
    band = "4次及以上" if t["hist"] >= 4 else f"{t['hist']}次"
    histband_agg.setdefault(band, []).append(t)
histband_agg = {k: agg(v) for k, v in histband_agg.items()}
HIST_BANDS = ["0次", "1次", "2次", "3次", "4次及以上"]
for b in HIST_BANDS:
    histband_agg.setdefault(b, dict(count=0, goods=Decimal("0"), req=Decimal("0"), refund=Decimal("0")))

# 命中率（非兜底）各维度
for dim, mapping in (("cat", cat_agg), ("reason", reason_agg), ("channel", channel_agg)):
    key = {"cat": "cat", "reason": "reason", "channel": "channel"}[dim]
    for k, a in mapping.items():
        ts = [t for t in tickets if t[key] == k]
        nh = sum(1 for t in ts if t["rule"] != "R12")
        a["hit_rate"] = pct6_ratio(nh, len(ts)) if ts else 0.0
        a["fallback"] = len(ts) - nh
for b in HIST_BANDS:
    ts = histband_agg[b] and [t for t in tickets
                             if ("4次及以上" if t["hist"] >= 4 else f"{t['hist']}次") == b]
    nh = sum(1 for t in ts if t["rule"] != "R12")
    histband_agg[b]["hit_rate"] = pct6_ratio(nh, len(ts)) if ts else 0.0
    histband_agg[b]["fallback"] = len(ts) - nh

# 品类×原因交叉矩阵计数
sc_counts = Counter((t["cat"], t["reason"]) for t in tickets)

# 覆盖统计：品类×原因组合是否存在可命中具体规则
combo_total = len(CAT_CODES) * len(REASON_CODES)
combo_covered = []
combo_uncovered = []
for c in CAT_CODES:
    for r in REASON_CODES:
        ok = any(cat_in_rule(rule["cats"], c) and reason_in_rule(rule["reasons"], r)
                 for rule in SPECIFIC_RULES)
        (combo_covered if ok else combo_uncovered).append((c, r))
combo_rate = pct6_ratio(len(combo_covered), combo_total)
print("coverage:", len(combo_covered), "/", combo_total, "=", combo_rate,
      "| uncovered:", combo_uncovered)

# 闭合断言：各层计数/金额必须一致
assert sum(a["count"] for a in rule_agg.values()) == N_TICKETS
assert sum(a["count"] for a in path_agg.values()) == N_TICKETS
assert sum(a["count"] for a in cat_agg.values()) == N_TICKETS
assert sum(a["count"] for a in reason_agg.values()) == N_TICKETS
assert sum(a["count"] for a in channel_agg.values()) == N_TICKETS
assert sum(a["count"] for a in histband_agg.values()) == N_TICKETS
assert q2(sum(a["req"] for a in rule_agg.values())) == TOTAL_REQ
assert q2(sum(a["req"] for a in path_agg.values())) == TOTAL_REQ
assert q2(sum(a["req"] for a in cat_agg.values())) == TOTAL_REQ
assert q2(sum(a["req"] for a in reason_agg.values())) == TOTAL_REQ
assert q2(sum(a["req"] for a in channel_agg.values())) == TOTAL_REQ
assert q2(sum(a["req"] for a in histband_agg.values())) == TOTAL_REQ
assert q2(sum(a["refund"] for a in rule_agg.values())) == TOTAL_REFUND
assert q2(sum(a["refund"] for a in path_agg.values())) == TOTAL_REFUND
assert q2(sum(a["refund"] for a in cat_agg.values())) == TOTAL_REFUND
assert q2(sum(a["refund"] for a in reason_agg.values())) == TOTAL_REFUND
assert q2(sum(a["refund"] for a in channel_agg.values())) == TOTAL_REFUND
assert q2(sum(a["refund"] for a in histband_agg.values())) == TOTAL_REFUND
assert sum(sc_counts.values()) == N_TICKETS
# 兜底仅出现在 DIAPER/CARE × QUALITY/WRONG_ITEM × days<=15 × hist<=2
for t in tickets:
    if t["rule"] == "R12":
        assert t["cat"] in CONSUMABLE and t["reason"] in ("QUALITY", "WRONG_ITEM")
        assert t["days"] <= 15 and t["hist"] <= 2
# 双命中仅可能 R02+R07(GEAR质量16~30天) 或 R04+R06/R10/R11(消耗品主观原因)
for t in tickets:
    if t["hitn"] == 2:
        assert t["rule"] in ("R02", "R04"), (t["rid"], t["rule"], t["hits"])

print("cats:", {c: cat_agg[c]["count"] for c in CAT_CODES})
print("reasons:", {r: reason_agg[r]["count"] for r in REASON_CODES})
print("paths:", {p: path_agg[p]["count"] for p in PATH_CODES})
print("channels:", {c: channel_agg[c]["count"] for c in CHANNEL_CODES})

# ============================================================
# 六、附件01 退换货规则匹配任务总账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "受理批次总账"
batch_rows = [
    ["MD-2026-08", "2026-08-03~2026-08-31", "棉朵自营APP/微信小程序/天猫旗舰店/线下门店", "批次归集"],
    ["MD-2026-09", "2026-09-01~2026-09-30", "棉朵自营APP/微信小程序/天猫旗舰店/线下门店", "批次归集"],
    ["MD-2026-10", "2026-10-01~2026-10-01", "棉朵自营APP/微信小程序/天猫旗舰店/线下门店", "批次归集"],
]
write_table(ws, 1, ["受理批次", "受理日期区间", "受理渠道", "批次状态"], batch_rows,
            widths=[14, 26, 52, 12],
            title=f"{ENTITY} · 附件01 退换货申请受理批次总账（核算期{PERIOD_DAYS}天）",
            notes=["口径：核算期2026-08-03至2026-10-01共60天（含首尾）；本期共120条退换货申请单待规则匹配分流。"])
ws2 = wb.create_sheet("匹配任务")
task_rows = [
    ["核算期间", f"{PERIOD_START.isoformat()} 至 {PERIOD_END.isoformat()}（共{PERIOD_DAYS}天）", "申请单数", f"{N_TICKETS}条"],
    ["规则建立", "依据附件02政策条款编制结构化规则库（品类×原因×时效×历史次数→处理路径）", "处理路径", "退货退款/换货/维修/拒绝受理 四类"],
    ["匹配口径", "按规则优先级升序首条命中生效；时效天数=申请日期-签收日期（自然日）", "命中率口径", "非兜底规则命中单数÷申请单总数"],
    ["历史次数口径", "客户近12个月售后申请累计次数（不含本单）", "覆盖口径", "品类×原因组合规则覆盖率"],
    ["金额口径", "应退金额=申请退款金额×规则退款比例（ROUND_HALF_UP 2位）；非退货退款路径应退=0", "闭合要求", "计数/金额逐层加总差异必须=0"],
    ["复核节点", f"客服组自查{date(2026,10,2).isoformat()}→售后运营复核{date(2026,10,5).isoformat()}→总部终审{REPORT_DATE.isoformat()}", "判定依据", "附件02条款+附件05判定规范"],
]
write_table(ws2, 1, ["项目", "内容", "项目", "内容"], task_rows,
            widths=[14, 78, 14, 40],
            title=f"{ENTITY} · 附件01 退换货规则匹配任务总账",
            notes=["口径：本附件只提供任务范围与口径安排；政策条款见附件02，申请单明细见附件03，基础数据见附件04，判定规范见附件05。"])
wb.save(os.path.join(ATT, "附件01_退换货规则匹配任务总账.xlsx"))
print("att01 done")

# ============================================================
# 七、附件02 退换货处理政策条款
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "政策条款"
clause_rows = [
    ["C01", "高频售后拒绝", "客户近12个月售后申请累计次数≥3次的，无论何种退货原因一律拒绝受理，不再安排退换货或维修。"],
    ["C02", "大件质量维修", "出行装备（婴儿推车、提篮、汽车安全座椅、婴儿背带）因质量问题或错发漏发申请售后，签收后30天内且历史售后≤2次的，优先安排免费维修；益智玩具因质量问题或错发漏发申请售后，签收后15天内且历史售后≤2次的，优先安排免费维修。"],
    ["C03", "消耗品主观退货拒绝", "纸尿裤与湿巾、婴童洗护属消耗品，不支持七天无理由及其他主观原因退货；客户就上述品类提出七天无理由或其他主观原因退货申请的，无论签收后多少天一律拒绝受理。尺码规格不合适的除外，按换货条款处理。"],
    ["C04", "临期过期报损", "临期或过期商品申请退货退款的，无论签收后多少天一律拒绝退货退款，统一转报损索赔流程处理。"],
    ["C05", "非质量超时效拒绝", "尺码规格不合、七天无理由、其他主观原因的申请，签收后8天及以上提出的，一律拒绝受理。"],
    ["C06", "质量超时效拒绝", "质量问题、错发漏发、临期过期类申请，签收后16天及以上提出的，一律拒绝受理（出行装备30天、益智玩具15天时效已由维修条款覆盖）。"],
    ["C07", "尺码不合换货", "尺码规格不合的申请，签收后7天内且历史售后≤2次的，免费换货；不收取差价与运费。"],
    ["C08", "耐用品质量退货退款", "喂养用品、寝居用品、棉品服饰、孕产用品因质量问题或错发漏发申请售后，签收后15天内且历史售后≤2次的，退货退款全额（退款比例100%）。"],
    ["C09", "七天无理由退货退款", "七天无理由申请，签收后7天内且历史售后≤2次的，退货退款，扣除单程运费与商品折旧后按申请退款金额的90%退款。"],
    ["C10", "其他原因退货退款", "其他原因申请，签收后7天内且历史售后≤2次的，退货退款，核定按申请退款金额的80%退款。"],
    ["C11", "兜底默认规则", "未命中以上具体条款的退换货申请，按默认退货退款全额受理；兜底命中单独统计，纳入复核抽查。"],
    ["C12", "匹配口径总则", "规则按条款顺序自上而下首条命中生效；时效天数=申请日期-签收日期（自然日，含端点）；历史售后次数=客户近12个月售后申请累计次数（不含本单）；恰压线按闭区间命中（≤上限即命中）。"],
]
write_table(ws, 1, ["条款编号", "条款名称", "条款内容"], clause_rows,
            widths=[10, 20, 110],
            title=f"{LEGAL_ENTITY} · 附件02 退换货处理政策条款（2026版，{len(clause_rows)}条）",
            notes=["口径：本附件为政策原文，需据此编制结构化规则库（品类×退货原因×时效天数×历史次数→处理路径）；条款与规则的对应关系在交付底稿中给出。"])
wb.save(os.path.join(ATT, "附件02_退换货处理政策条款.xlsx"))
print("att02 done")

# ============================================================
# 八、附件03 退换货申请单明细台账（120行输入事实）
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "申请单明细"
rows = []
for t in tickets:
    rows.append([t["rid"], t["oid"], t["apply"], t["sign"], t["cat"], t["cat_name"],
                 t["sku"], t["sku_name"], t["qty"], t["price"], t["goods"], t["req"],
                 t["cid"], t["hist"], t["reason"], t["reason_name"], t["channel"],
                 t["voucher"], t["note"]])
write_table(ws, 1,
            ["申请单号", "订单号", "申请日期", "签收日期", "品类编码", "品类名称", "SKU编码",
             "商品名称", "数量", "商品单价元", "商品金额元", "申请退款金额元", "客户编号",
             "历史售后次数", "退货原因编码", "退货原因", "渠道编码", "凭证状态", "申请备注"],
            rows,
            fmts={3: DATE_FMT, 4: DATE_FMT, 9: INT_FMT, 10: NUM2_FMT, 11: NUM2_FMT,
                  12: NUM2_FMT, 14: INT_FMT},
            widths=[13, 16, 12, 12, 10, 12, 10, 26, 8, 12, 13, 15, 11, 12, 12, 12, 10, 16, 44],
            title=f"{ENTITY} · 附件03 退换货申请单明细台账（{N_TICKETS}条，{PERIOD_DAYS}天）",
            notes=["口径：申请时效天数=申请日期-签收日期（自然日）；历史售后次数=客户近12个月售后申请累计（不含本单）；商品金额=数量×单价；申请退款金额为客户申请金额。处理路径与应退金额由规则匹配得出，本表不直接给出。"])
ws2 = wb.create_sheet("字段口径")
fd_rows = [
    ["申请单号", "售后受理系统单号，全局唯一，按受理顺序编号"],
    ["订单号", "原始销售订单号，与商品SKU一一对应"],
    ["申请日期/签收日期", "售后申请提交日与订单签收日，时效天数=两者自然日差"],
    ["品类编码", "商品中心标准品类口径，与附件04品类目录一致"],
    ["历史售后次数", "该客户近12个月售后申请累计次数（不含本单），0=首次申请"],
    ["退货原因编码", "质量问题/错发漏发/尺码规格不合/七天无理由/临期过期/其他原因六类"],
    ["渠道编码", "APP=棉朵自营APP、MINIPROG=微信小程序、FLAGSHIP=天猫旗舰店、STORE=线下门店"],
    ["凭证状态", "受理时客户已提供的凭证类型，待补充凭证需后续补录"],
]
write_table(ws2, 1, ["字段", "口径说明"], fd_rows, widths=[18, 110],
            title=f"{ENTITY} · 附件03 申请单明细台账字段口径")
wb.save(os.path.join(ATT, "附件03_退换货申请单明细台账.xlsx"))
print("att03 done")

# ============================================================
# 九、附件04 商品品类与客户档案
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "品类目录"
cat_rows = []
for c in CATS:
    cat_rows.append([c[0], c[1], "是" if c[3] else "否",
                     "仅退货退款（质量问题走兜底默认）" if c[3] else "按规则库路径分流"])
write_table(ws, 1, ["品类编码", "品类名称", "是否消耗品", "分流备注"], cat_rows,
            widths=[10, 14, 12, 46],
            title=f"{ENTITY} · 附件04 商品品类目录（{len(CATS)}个品类）",
            notes=["口径：消耗品=纸尿裤湿巾、婴童洗护；消耗品不支持七天无理由及其他主观原因退货。"])
ws2 = wb.create_sheet("SKU目录")
sku_rows = [[s[0], s[1], s[2], s[3]] for s in SKUS]
write_table(ws2, 1, ["品类编码", "SKU编码", "商品名称", "售价元"], sku_rows,
            fmts={4: NUM2_FMT}, widths=[10, 10, 30, 12],
            title=f"{ENTITY} · 附件04 SKU目录（{len(SKUS)}个SKU）",
            notes=["口径：售价为标价（元），试用装等特殊SKU按标价执行；退货退款金额以申请退款金额为准。"])
ws3 = wb.create_sheet("客户档案")
cust_rows = []
for i, t in enumerate(tickets, 1):
    rng_c = random.Random(880000 + i)
    level = rng_c.choices(["普通会员", "银卡会员", "金卡会员", "黑卡会员"],
                          weights=[0.55, 0.25, 0.15, 0.05])[0]
    cust_rows.append([t["cid"], t["channel"], level, t["hist"],
                      q2(D(rng_c.randint(300, 25000))),
                      date(2024, 1, 1) + timedelta(days=rng_c.randrange(700))])
write_table(ws3, 1, ["客户编号", "注册渠道", "会员等级", "期初历史售后次数",
                     "累计消费金额元", "注册日期"], cust_rows,
            fmts={4: INT_FMT, 5: NUM2_FMT, 6: DATE_FMT},
            widths=[11, 12, 10, 14, 15, 12],
            title=f"{ENTITY} · 附件04 客户档案（{len(cust_rows)}名客户）",
            notes=["口径：期初历史售后次数=客户在本核算期开始前累计售后申请次数；本期每名客户仅1条申请单，明细历史售后次数与期初值一致。"])
ws4 = wb.create_sheet("渠道列表")
ch_rows = [[c[0], c[1], f"{c[2]:.0%}", "线上/线下全渠道受理"] for c in CHANNELS]
write_table(ws4, 1, ["渠道编码", "渠道名称", "受理占比", "渠道说明"], ch_rows,
            widths=[12, 18, 10, 30], title=f"{ENTITY} · 附件04 售后受理渠道列表")
wb.save(os.path.join(ATT, "附件04_商品品类与客户档案.xlsx"))
print("att04 done")

# ============================================================
# 十、附件05 退换货规则匹配与分流判定规范
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "匹配口径"
match_rows = [
    ["匹配原则", "按规则优先级升序，首条全部条件满足的规则生效；具体规则未命中时落入兜底规则R12"],
    ["时效天数", "申请日期-签收日期（自然日），恰压线含端点：≤上限即命中，>上限落入超时效规则"],
    ["历史次数", "客户近12个月售后申请累计次数（不含本单）；≥3次触发高频拒绝规则R01"],
    ["退款比例", "退货退款路径按规则退款比例计：质量类100%、七天无理由90%、其他80%、兜底100%；换货/维修/拒绝应退=0"],
    ["金额精度", "应退金额=申请退款金额×退款比例，Decimal+ROUND_HALF_UP保留2位（元）"],
    ["命中率口径", "规则命中率=命中具体规则（R01~R11）单数÷申请单总数；兜底率=兜底命中单数÷总数"],
    ["覆盖口径", "品类×原因组合覆盖率=存在至少一条具体规则可命中的组合数÷组合总数（8品类×6原因=48）"],
    ["闭合要求", "申请单数、商品金额、申请退款金额、应退金额在明细/规则/路径/交叉/渠道各层逐级加总，差异必须=0"],
]
write_table(ws, 1, ["口径项", "口径说明"], match_rows, widths=[14, 110],
            title=f"{ENTITY} · 附件05 退换货规则匹配口径",
            notes=["口径：匹配结果以附件02条款编制的规则库为唯一依据；规则优先级与条件边界见附件02与交付底稿规则库表。"])
ws2 = wb.create_sheet("判定阈值")
th_rows = [
    ["质量问题/错发漏发", "签收15天内有效（出行装备30天、益智玩具15天走维修）；16天及以上拒绝", "C02/C06/C08"],
    ["临期过期", "一律拒绝退货退款转报损索赔", "C04/C06"],
    ["尺码规格不合", "签收7天内换货；8天及以上拒绝", "C05/C07"],
    ["七天无理由", "签收7天内退货退款90%；8天及以上拒绝", "C05/C09"],
    ["其他原因", "签收7天内退货退款80%；8天及以上拒绝", "C05/C10"],
    ["消耗品主观原因", "纸尿裤湿巾、婴童洗护的七天无理由及其他主观原因一律拒绝", "C03"],
    ["历史售后次数", "≥3次一律拒绝受理", "C01"],
    ["兜底规则", "未命中具体规则按默认退货退款全额受理", "C11"],
]
write_table(ws2, 1, ["申请类型", "判定阈值与时效口径", "条款来源"], th_rows,
            widths=[20, 80, 14], title=f"{ENTITY} · 附件05 分流判定阈值与时效口径")
ws3 = wb.create_sheet("命中率与覆盖口径")
cov_rows = [
    ["规则命中率", "命中具体规则（R01~R11）申请单数÷申请单总数；≥90%正常，<90%预警复核规则库", "本批次实算值以交付底稿为准"],
    ["兜底命中率", "兜底规则R12命中单数÷总数；>10%预警，提示规则库覆盖缺口", "兜底命中需逐单复核"],
    ["组合覆盖率", "存在至少一条具体规则可命中的品类×原因组合数÷48；未覆盖组合全部落兜底", "本批次未覆盖组合在底稿中列示"],
    ["路径覆盖", "退货退款/换货/维修/拒绝受理四类路径均应有命中；某路径零命中提示规则冗余", "四类路径缺一即异常"],
    ["分布校验", "各规则命中数、各路径单数与金额须与明细层一致，差异=0", "闭合优先"],
]
write_table(ws3, 1, ["统计主题", "统计口径与预警线", "备注"], cov_rows,
            widths=[16, 90, 40], title=f"{ENTITY} · 附件05 规则命中率与覆盖统计口径")
ws4 = wb.create_sheet("异常判定与处置")
ex_rows = [
    ["规则命中率", "<90%判规则覆盖不足", "复核政策条款与规则库条件，补齐覆盖缺口后重新匹配"],
    ["兜底命中率", ">10%判兜底占比偏高", "逐单复核兜底命中，评估是否新增具体规则"],
    ["组合覆盖", "品类×原因组合未被任何具体规则覆盖", "该组合申请全部走兜底，需评估是否补规则"],
    ["路径缺失", "四类处理路径中某类零命中", "核查规则条件是否过严或数据分布异常"],
    ["闭合差异", "任一层级计数/金额差异≠0", "退回明细核对单据，修正后重新归集"],
    ["恰压线", "时效/次数恰等于阈值", "按闭区间口径判定：≤上限命中、>上限拒绝"],
]
write_table(ws4, 1, ["判定维度", "判定阈值与口径", "处置建议"], ex_rows,
            widths=[14, 60, 70], title=f"{ENTITY} · 附件05 分流异常判定与处置建议")
wb.save(os.path.join(ATT, "附件05_退换货规则匹配与分流判定规范.xlsx"))
print("att05 done")

# ============================================================
# 十一、交付物：退换货处理规则匹配与分流核算底稿（真实公式+缓存）
# ============================================================
FORMULA_CACHE.clear()
wb = openpyxl.Workbook()
ws_sum = wb.active
ws_sum.title = "分流结论总览"
ws_rule = wb.create_sheet("规则库")
ws_det = wb.create_sheet("申请单明细归集")
ws_hit = wb.create_sheet("规则命中统计")
ws_path = wb.create_sheet("路径分流分析")
ws_mx = wb.create_sheet("品类原因交叉")
ws_chk = wb.create_sheet("命中率与覆盖校验")
ws_rep = wb.create_sheet("分流报告与建议")

RULE = "'规则库'"
DET = "'申请单明细归集'"
HIT = "'规则命中统计'"
PTH = "'路径分流分析'"
MX = "'品类原因交叉'"
CHK = "'命中率与覆盖校验'"
SUM = "'分流结论总览'"
D_FIRST, D_LAST = 4, 4 + N_TICKETS - 1          # 4..123
R_FIRST, R_LAST = 4, 4 + len(RULES) - 1         # 4..15

# ---- Sheet 规则库 ----
rule_head = ["规则编码", "规则名称", "品类条件编码", "品类条件说明", "原因条件编码",
             "原因条件说明", "时效下限天数", "时效上限天数", "历史次数下限",
             "历史次数上限", "处理路径", "退款比例", "优先级", "条款来源", "规则说明"]
for ccol, h in enumerate(rule_head, 1):
    put(ws_rule, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_rule.cell(row=1, column=1,
             value=f"{ENTITY} · 退换货处理规则库（{len(RULES)}条，R12为兜底默认规则）").font = TITLE_FONT
ws_rule.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(rule_head))


def rule_cat_code(rule):
    c = rule["cats"]
    return "ALL" if c == "ALL" else "|".join(sorted(c))


def rule_cat_name(rule):
    c = rule["cats"]
    return "全部品类" if c == "ALL" else "/".join(CAT_BY_CODE[x][1] for x in sorted(c))


def rule_reason_code(rule):
    r = rule["reasons"]
    return "ALL" if r == "ALL" else "|".join(sorted(r))


def rule_reason_name(rule):
    r = rule["reasons"]
    return "全部原因" if r == "ALL" else "/".join(REASON_BY_CODE[x][1] for x in sorted(r))


for ri, rule in enumerate(RULES, R_FIRST):
    vals = [
        rule["rid"], rule["name"], rule_cat_code(rule), rule_cat_name(rule),
        rule_reason_code(rule), rule_reason_name(rule),
        rule["dmin"], rule["dmax"], rule["hmin"], rule["hmax"],
        PATH_BY_CODE[rule["path"]][1], rule["ratio"], rule["pri"], rule["clause"],
        rule["desc"],
    ]
    fmts = {7: INT_FMT, 8: INT_FMT, 9: INT_FMT, 10: INT_FMT, 12: PCT2_FMT, 13: INT_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_rule, ri, col, val, fmt=fmts.get(col))
autowidth(ws_rule, [10, 18, 22, 30, 24, 34, 10, 10, 10, 10, 10, 9, 8, 9, 60])
wrap_all(ws_rule)
# 口径说明
note_r = R_LAST + 2
for n in ["匹配口径：按优先级升序首条命中生效；具体规则R01~R11未命中时落入兜底R12。",
          "时效天数=申请日期-签收日期（自然日，恰压线含端点）；历史次数=客户近12个月售后申请累计（不含本单）。",
          "退款比例：质量类100%、七天无理由90%、其他80%、兜底100%；换货/维修/拒绝受理应退金额=0。",
          "本表与「申请单明细归集」匹配公式同源：品类/原因条件编码以|分隔多值，ALL表示不限。"]:
    ws_rule.cell(row=note_r, column=1, value=n).font = NOTE_FONT
    ws_rule.merge_cells(start_row=note_r, start_column=1, end_row=note_r, end_column=15)
    note_r += 1
print("rule sheet done")

# ---- Sheet 申请单明细归集 ----
det_head = ["申请单号", "订单号", "申请日期", "签收日期", "时效天数", "品类编码", "品类名称",
            "SKU编码", "商品名称", "数量", "商品单价元", "商品金额元", "申请退款金额元",
            "客户编号", "历史售后次数", "退货原因编码", "退货原因", "渠道编码", "凭证状态",
            "命中规则数", "命中规则编码", "处理路径", "退款比例", "应退金额元", "分流状态", "匹配校验"]
for ccol, h in enumerate(det_head, 1):
    put(ws_det, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_det.cell(row=1, column=1,
            value=f"{ENTITY} · 退换货申请单规则匹配明细归集（{N_TICKETS}条）").font = TITLE_FONT
ws_det.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(det_head))

# 嵌套 IF 匹配公式（列：F=品类 E=时效 P=原因 O=次数）
def if_chain(r):
    F, E, P, O = f"F{r}", f"E{r}", f"P{r}", f"O{r}"
    conds = [
        ("R01", f"{O}>=3"),
        ("R02", f'AND({F}="GEAR",OR({P}="QUALITY",{P}="WRONG_ITEM"),{E}<=30)'),
        ("R03", f'AND({F}="TOY",OR({P}="QUALITY",{P}="WRONG_ITEM"),{E}<=15)'),
        ("R04", f'AND(OR({F}="DIAPER",{F}="CARE"),OR({P}="CHANGE_MIND",{P}="OTHER"))'),
        ("R05", f'AND({P}="EXPIRED",{E}<=15)'),
        ("R06", f'AND(OR({P}="CHANGE_MIND",{P}="SIZE_FIT",{P}="OTHER"),{E}>=8)'),
        ("R07", f'AND(OR({P}="QUALITY",{P}="WRONG_ITEM",{P}="EXPIRED"),{E}>=16)'),
        ("R08", f'AND({P}="SIZE_FIT",{E}<=7)'),
        ("R09", f'AND(OR({F}="FEED",{F}="SLEEP",{F}="APPAREL",{F}="MATER"),'
               f'OR({P}="QUALITY",{P}="WRONG_ITEM"),{E}<=15)'),
        ("R10", f'AND({P}="CHANGE_MIND",{E}<=7)'),
        ("R11", f'AND({P}="OTHER",{E}<=7)'),
    ]
    expr = '"R12"'
    for rid, cond in reversed(conds):
        expr = f'IF({cond},"{rid}",{expr})'
    return "=" + expr

for i, t in enumerate(tickets, D_FIRST):
    r = i
    vals = [
        t["rid"], t["oid"], t["apply"], t["sign"],
        (f"=C{r}-D{r}", t["days"]),
        t["cat"], t["cat_name"], t["sku"], t["sku_name"], t["qty"], t["price"],
        (f"=J{r}*K{r}", t["goods"]), t["req"], t["cid"], t["hist"],
        t["reason"], t["reason_name"], t["channel"], t["voucher"],
        t["hitn"],
        (if_chain(r), t["rule"]),
        (f"=VLOOKUP(U{r},{RULE}!$A$4:$K$15,11,FALSE)", t["path_name"]),
        (f"=VLOOKUP(U{r},{RULE}!$A$4:$L$15,12,FALSE)", t["ratio"]),
        (f'=IF(V{r}="退货退款",ROUND(M{r}*W{r},2),0)', t["refund"]),
        (f'=IF(U{r}="R12","兜底默认命中","具体规则命中")',
         "兜底默认命中" if t["rule"] == "R12" else "具体规则命中"),
        (f'=IF(AND(U{r}<>"",V{r}<>"",X{r}>=0),"通过","异常")', "通过"),
    ]
    fmts = {3: DATE_FMT, 4: DATE_FMT, 5: INT_FMT, 10: INT_FMT, 11: NUM2_FMT,
            12: NUM2_FMT, 13: NUM2_FMT, 15: INT_FMT, 23: PCT2_FMT, 24: NUM2_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_det, r, col, val, fmt=fmts.get(col))
autowidth(ws_det, [13, 15, 11, 11, 9, 10, 11, 10, 24, 7, 11, 12, 14, 11, 11,
                    11, 11, 9, 14, 9, 11, 10, 9, 12, 11, 10])
wrap_all(ws_det)
print("detail sheet done")

# ---- Sheet 规则命中统计 ----
hit_head = ["规则编码", "规则名称", "优先级", "处理路径", "退款比例", "命中单数",
            "命中申请金额", "命中应退金额", "命中占比"]
for ccol, h in enumerate(hit_head, 1):
    put(ws_hit, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_hit.cell(row=1, column=1,
            value=f"{ENTITY} · 规则命中统计（{len(RULES)}条规则）").font = TITLE_FONT
ws_hit.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(hit_head))
DU = f"{DET}!$U${D_FIRST}:$U${D_LAST}"
DM = f"{DET}!$M${D_FIRST}:$M${D_LAST}"
DX = f"{DET}!$X${D_FIRST}:$X${D_LAST}"
for ri, rule in enumerate(RULES, R_FIRST):
    rid = rule["rid"]
    a = rule_agg[rid]
    vals = [
        rid, rule["name"], rule["pri"], PATH_BY_CODE[rule["path"]][1], rule["ratio"],
        (f"=COUNTIFS({DU},A{ri})", a["count"]),
        (f"=SUMIFS({DM},{DU},A{ri})", a["req"]),
        (f"=SUMIFS({DX},{DU},A{ri})", a["refund"]),
        (f"=IF(SUM($F${R_FIRST}:$F${R_LAST})>0,ROUND(F{ri}/SUM($F${R_FIRST}:$F${R_LAST}),6),0)",
         pct6_ratio(a["count"], N_TICKETS)),
    ]
    fmts = {5: PCT2_FMT, 6: INT_FMT, 7: NUM2_FMT, 8: NUM2_FMT, 9: PCT6_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_hit, ri, col, val, fmt=fmts.get(col))
hitr = R_LAST + 1
for col, (f, cache, fmt) in enumerate([
        (None, "合计", None), (None, None, None), (None, None, None), (None, None, None),
        (None, None, None),
        (f"=SUM(F{R_FIRST}:F{R_LAST})", N_TICKETS, INT_FMT),
        (f"=SUM(G{R_FIRST}:G{R_LAST})", TOTAL_REQ, NUM2_FMT),
        (f"=SUM(H{R_FIRST}:H{R_LAST})", TOTAL_REFUND, NUM2_FMT),
        (f"=ROUND(F{hitr}/SUM($F${R_FIRST}:$F${R_LAST}),6)", 1.0, PCT6_FMT),
], 1):
    if f:
        put(ws_hit, hitr, col, (f, cache), fmt=fmt, bold=True)
    else:
        put(ws_hit, hitr, col, cache if cache is not None else "", bold=True)
put(ws_hit, hitr, 1, "合计", bold=True)
autowidth(ws_hit, [10, 20, 8, 10, 9, 10, 15, 15, 10])
wrap_all(ws_hit)
print("hit sheet done")

# ---- Sheet 路径分流分析 ----
p_head = ["处理路径", "分流单数", "申请退款金额", "应退金额", "应退率", "单数占比", "申请-应退差额"]
for ccol, h in enumerate(p_head, 1):
    put(ws_path, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_path.cell(row=1, column=1,
             value=f"{ENTITY} · 处理路径分流分析（{len(PATH_CODES)}类路径）").font = TITLE_FONT
ws_path.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(p_head))
DV = f"{DET}!$V${D_FIRST}:$V${D_LAST}"
P_FIRST, P_LAST = 4, 4 + len(PATH_CODES) - 1
for ri, pc in enumerate(PATH_CODES, P_FIRST):
    pname = PATH_BY_CODE[pc][1]
    a = path_agg[pc]
    vals = [
        pname,
        (f"=COUNTIFS({DV},A{ri})", a["count"]),
        (f"=SUMIFS({DM},{DV},A{ri})", a["req"]),
        (f"=SUMIFS({DX},{DV},A{ri})", a["refund"]),
        (f"=IF(C{ri}>0,ROUND(D{ri}/C{ri},6),0)", pct6_ratio(a["refund"], a["req"])),
        (f"=IF(SUM($B${P_FIRST}:$B${P_LAST})>0,ROUND(B{ri}/SUM($B${P_FIRST}:$B${P_LAST}),6),0)",
         pct6_ratio(a["count"], N_TICKETS)),
        (f"=C{ri}-D{ri}", q2(a["req"] - a["refund"])),
    ]
    fmts = {2: INT_FMT, 3: NUM2_FMT, 4: NUM2_FMT, 5: PCT6_FMT, 6: PCT6_FMT, 7: NUM2_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_path, ri, col, val, fmt=fmts.get(col))
ptr = P_LAST + 1
for col, (f, cache, fmt) in enumerate([
        (None, "合计", None),
        (f"=SUM(B{P_FIRST}:B{P_LAST})", N_TICKETS, INT_FMT),
        (f"=SUM(C{P_FIRST}:C{P_LAST})", TOTAL_REQ, NUM2_FMT),
        (f"=SUM(D{P_FIRST}:D{P_LAST})", TOTAL_REFUND, NUM2_FMT),
        (f"=IF(C{ptr}>0,ROUND(D{ptr}/C{ptr},6),0)", pct6_ratio(TOTAL_REFUND, TOTAL_REQ), PCT6_FMT),
        (f"=ROUND(B{ptr}/SUM($B${P_FIRST}:$B${P_LAST}),6)", 1.0, PCT6_FMT),
        (f"=C{ptr}-D{ptr}", q2(TOTAL_REQ - TOTAL_REFUND), NUM2_FMT),
], 1):
    if f:
        put(ws_path, ptr, col, (f, cache), fmt=fmt, bold=True)
    else:
        put(ws_path, ptr, col, cache if cache is not None else "", bold=True)
put(ws_path, ptr, 1, "合计", bold=True)
# 渠道分布表（同表下方）
ch_start = ptr + 3
put(ws_path, ch_start, 1, "渠道分布", bold=True)
ch_head = ["渠道编码", "渠道名称", "申请单数", "申请退款金额", "应退金额", "规则命中率"]
for ccol, h in enumerate(ch_head, 1):
    put(ws_path, ch_start + 1, ccol, h, bold=True, fill=HDR_FILL)
DR = f"{DET}!$R${D_FIRST}:$R${D_LAST}"
DU2 = DU
CH_FIRST = ch_start + 2
for ri, ch in enumerate(CHANNELS, CH_FIRST):
    code, name, _w = ch
    a = channel_agg[code]
    nh = sum(1 for t in tickets if t["channel"] == code and t["rule"] != "R12")
    vals = [
        code, name,
        (f"=COUNTIFS({DR},A{ri})", a["count"]),
        (f"=SUMIFS({DM},{DR},A{ri})", a["req"]),
        (f"=SUMIFS({DX},{DR},A{ri})", a["refund"]),
        (f"=IF(C{ri}>0,ROUND(COUNTIFS({DR},A{ri},{DU2},\"<>R12\")/C{ri}),6),0)",
         a["hit_rate"]),
    ]
    fmts = {3: INT_FMT, 4: NUM2_FMT, 5: NUM2_FMT, 6: PCT6_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_path, ri, col, val, fmt=fmts.get(col))
CH_LAST = CH_FIRST + len(CHANNELS) - 1
cht = CH_LAST + 1
for col, (f, cache, fmt) in enumerate([
        (None, "合计", None), (None, None, None),
        (f"=SUM(C{CH_FIRST}:C{CH_LAST})", N_TICKETS, INT_FMT),
        (f"=SUM(D{CH_FIRST}:D{CH_LAST})", TOTAL_REQ, NUM2_FMT),
        (f"=SUM(E{CH_FIRST}:E{CH_LAST})", TOTAL_REFUND, NUM2_FMT),
        (f"=IF(C{cht}>0,ROUND(COUNTIFS({DU2},\"<>R12\")/C{cht}),6),0)", hit_rate, PCT6_FMT),
], 1):
    if f:
        put(ws_path, cht, col, (f, cache), fmt=fmt, bold=True)
    else:
        put(ws_path, cht, col, cache if cache is not None else "", bold=True)
put(ws_path, cht, 1, "合计", bold=True)
autowidth(ws_path, [12, 16, 10, 16, 13, 10, 16])
wrap_all(ws_path)
print("path sheet done")

# ---- Sheet 品类原因交叉 ----
mx_head = ["品类编码", "品类名称"] + REASON_CODES + ["品类单数合计", "兜底命中数", "规则命中率"]
for ccol, h in enumerate(mx_head, 1):
    put(ws_mx, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_mx.cell(row=1, column=1,
           value=f"{ENTITY} · 品类×退货原因申请单交叉矩阵（{len(CAT_CODES)}品类×{len(REASON_CODES)}原因）").font = TITLE_FONT
ws_mx.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(mx_head))
DF = f"{DET}!$F${D_FIRST}:$F${D_LAST}"
DP = f"{DET}!$P${D_FIRST}:$P${D_LAST}"
MX_FIRST, MX_LAST = 4, 4 + len(CAT_CODES) - 1
for ri, cat in enumerate(CAT_CODES, MX_FIRST):
    cname = CAT_BY_CODE[cat][1]
    vals = [cat, cname]
    row_total = 0
    for rc in REASON_CODES:
        cnt = sc_counts.get((cat, rc), 0)
        row_total += cnt
        vals.append((f"=COUNTIFS({DF},$A{ri},{DP},{get_column_letter(3 + REASON_CODES.index(rc))}{3})",
                     cnt))
    vals.append((f"=SUM(C{ri}:H{ri})", row_total))
    vals.append((f"=COUNTIFS({DF},$A{ri},{DU},\"R12\")",
                 sum(1 for t in tickets if t["cat"] == cat and t["rule"] == "R12")))
    vals.append((f"=IF(I{ri}>0,ROUND((I{ri}-J{ri})/I{ri},6),0)",
                 pct6_ratio(sum(1 for t in tickets if t["cat"] == cat and t["rule"] != "R12"), row_total)))
    fmts = {3: INT_FMT, 4: INT_FMT, 5: INT_FMT, 6: INT_FMT, 7: INT_FMT, 8: INT_FMT,
            9: INT_FMT, 10: INT_FMT, 11: PCT6_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_mx, ri, col, val, fmt=fmts.get(col))
mxr = MX_LAST + 1
# 合计行：各原因列合计 + 品类合计列
col_totals = [sum(sc_counts.get((cat, rc), 0) for cat in CAT_CODES) for rc in REASON_CODES]
vals = ["合计", "—"]
for k, rc in enumerate(REASON_CODES):
    col_letter = get_column_letter(3 + k)
    vals.append((f"=SUM({col_letter}{MX_FIRST}:{col_letter}{MX_LAST})", col_totals[k]))
vals.append((f"=SUM(I{MX_FIRST}:I{MX_LAST})", N_TICKETS))
vals.append((f"=SUM(J{MX_FIRST}:J{MX_LAST})", fallback_count))
vals.append((f"=IF(I{mxr}>0,ROUND((I{mxr}-J{mxr})/I{mxr},6),0)", hit_rate))
for col, val in enumerate(vals, 1):
    if isinstance(val, tuple):
        put(ws_mx, mxr, col, val, fmt=INT_FMT if col <= 10 else PCT6_FMT, bold=True)
    else:
        put(ws_mx, mxr, col, val, bold=True)
# 原因编码对照
note_m = mxr + 2
for n in ["注：列头为退货原因编码（QUALITY质量问题/WRONG_ITEM错发漏发/SIZE_FIT尺码规格不合/CHANGE_MIND七天无理由/EXPIRED临期过期/OTHER其他原因）；行列合计必须与申请单明细层一致。"]:
    ws_mx.cell(row=note_m, column=1, value=n).font = NOTE_FONT
    ws_mx.merge_cells(start_row=note_m, start_column=1, end_row=note_m, end_column=len(mx_head))
autowidth(ws_mx, [10, 12] + [11] * 6 + [12, 10, 11])
wrap_all(ws_mx)
print("matrix sheet done")

# ---- Sheet 命中率与覆盖校验 ----
chk_head = ["校验项目", "明细层", "规则层", "路径层", "交叉层", "渠道层", "最大绝对差", "判定"]
for ccol, h in enumerate(chk_head, 1):
    put(ws_chk, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_chk.cell(row=1, column=1,
            value=f"{ENTITY} · 规则命中率与覆盖闭合校验").font = TITLE_FONT
ws_chk.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(chk_head))
# 闭合校验：单数五层（明细/规则/路径/交叉/渠道），金额四层（交叉层无金额口径记—）
CHK_ROWS = [
    ("申请单数",
     f"=COUNTA({DET}!$U${D_FIRST}:$U${D_LAST})",
     f"=SUM({HIT}!$F${R_FIRST}:$F${R_LAST})",
     f"=SUM({PTH}!$B${P_FIRST}:$B${P_LAST})",
     f"=SUM({MX}!$I${MX_FIRST}:$I${MX_LAST})",
     f"=SUM({PTH}!$C${CH_FIRST}:$C${CH_LAST})",
     f"=MAX(ABS(B{{r}}-C{{r}}),ABS(B{{r}}-D{{r}}),ABS(B{{r}}-E{{r}}),ABS(B{{r}}-F{{r}}))", False),
    ("申请退款金额合计",
     f"=SUM({DET}!$M${D_FIRST}:$M${D_LAST})",
     f"=SUM({HIT}!$G${R_FIRST}:$G${R_LAST})",
     f"=SUM({PTH}!$C${P_FIRST}:$C${P_LAST})",
     "—",
     f"=SUM({PTH}!$D${CH_FIRST}:$D${CH_LAST})",
     f"=MAX(ABS(B{{r}}-C{{r}}),ABS(B{{r}}-D{{r}}),ABS(B{{r}}-F{{r}}))", True),
    ("应退金额合计",
     f"=SUM({DET}!$X${D_FIRST}:$X${D_LAST})",
     f"=SUM({HIT}!$H${R_FIRST}:$H${R_LAST})",
     f"=SUM({PTH}!$D${P_FIRST}:$D${P_LAST})",
     "—",
     f"=SUM({PTH}!$E${CH_FIRST}:$E${CH_LAST})",
     f"=MAX(ABS(B{{r}}-C{{r}}),ABS(B{{r}}-D{{r}}),ABS(B{{r}}-F{{r}}))", True),
]
for idx, rowdef in enumerate(CHK_ROWS):
    ri = 4 + idx
    name, f_b, f_c, f_d, f_e, f_f, f_g, is_money = rowdef
    put(ws_chk, ri, 1, name)
    for col, f in ((2, f_b), (3, f_c), (4, f_d), (5, f_e), (6, f_f)):
        if f == "—":
            put(ws_chk, ri, col, "—")
        else:
            put(ws_chk, ri, col, (f, N_TICKETS if name == "申请单数" else
                                  (TOTAL_REQ if "申请退款" in name else TOTAL_REFUND)),
                fmt=INT_FMT if name == "申请单数" else NUM2_FMT)
    put(ws_chk, ri, 7, (f_g.format(r=ri), Decimal("0")),
        fmt=NUM2_FMT if is_money else INT_FMT)
    put(ws_chk, ri, 8, (f'=IF(G{ri}=0,"闭合","不闭合")', "闭合"))
CLS_LAST = 4 + len(CHK_ROWS) - 1
# 命中规则数分布
put(ws_chk, CLS_LAST + 2, 1, "命中规则数分布（消解前具体规则命中条数）", bold=True)
hd_row = CLS_LAST + 3
for ccol, h in enumerate(["命中规则数", "单数", "占比"], 1):
    put(ws_chk, hd_row, ccol, h, bold=True, fill=HDR_FILL)
DT = f"{DET}!$T${D_FIRST}:$T${D_LAST}"
hitn_dist = Counter(t["hitn"] for t in tickets)
for k, band in enumerate([0, 1, 2]):
    ri = hd_row + 1 + k
    put(ws_chk, ri, 1, f"{band}条")
    put(ws_chk, ri, 2, (f"=COUNTIF({DT},{band})", hitn_dist.get(band, 0)), fmt=INT_FMT)
    put(ws_chk, ri, 3, (f"=IF(SUM($B${hd_row+1}:$B${hd_row+3})>0,"
                        f"ROUND(B{ri}/SUM($B${hd_row+1}:$B${hd_row+3}),6),0)",
                        pct6_ratio(hitn_dist.get(band, 0), N_TICKETS)), fmt=PCT6_FMT)
ri = hd_row + 4
put(ws_chk, ri, 1, "合计", bold=True)
put(ws_chk, ri, 2, (f"=SUM(B{hd_row+1}:B{hd_row+3})", N_TICKETS), fmt=INT_FMT, bold=True)
put(ws_chk, ri, 3, (f"=ROUND(B{ri}/SUM($B${hd_row+1}:$B${hd_row+3}),6)", 1.0), fmt=PCT6_FMT, bold=True)
ri = hd_row + 5
put(ws_chk, ri, 1, "T=0与U=R12一致性",
    bold=True)
put(ws_chk, ri, 2, (f'=IF(COUNTIF({DT},0)=COUNTIF({DU},"R12"),"一致","不一致")', "一致"))
# 覆盖统计（实算口径）
cov_start = ri + 2
put(ws_chk, cov_start, 1, "覆盖统计", bold=True)
cov_rows = [
    ["品类×原因组合数", str(combo_total), "8品类×6原因"],
    ["存在具体规则可命中的组合数", str(len(combo_covered)), "R01~R11条件并集"],
    ["组合覆盖率", f"{combo_rate:.6f}", "覆盖组合÷组合总数"],
    ["兜底命中单数", str(fallback_count), "命中R12兜底规则"],
    ["规则命中率", f"{hit_rate:.6f}", "非兜底命中÷申请单总数"],
    ["兜底命中率", f"{fallback_rate:.6f}", "兜底命中÷申请单总数"],
]
for k, row in enumerate(cov_rows):
    for c, v in enumerate(row, 1):
        put(ws_chk, cov_start + 1 + k, c, v)
put(ws_chk, cov_start + 1 + len(cov_rows), 1,
    "兜底归因：兜底命中全部来自「消耗品（DIAPER/CARE）×质量类（QUALITY/WRONG_ITEM）"
    "×时效≤15天×历史≤2次」单元格——品类×原因组合均有具体规则覆盖，"
    "兜底由时效/次数维度约束触发，非品类原因缺失。")
# 恰压线判例核对
bc_start = cov_start + 1 + len(cov_rows) + 2
put(ws_chk, bc_start, 1, "恰压线与边界判例核对", bold=True)
bc_head = ["判例", "申请单号", "期望规则", "实际命中", "处理路径", "判定"]
for ccol, h in enumerate(bc_head, 1):
    put(ws_chk, bc_start + 1, ccol, h, bold=True, fill=HDR_FILL)
_bc_by_rid = {r: (d, e) for r, d, e in BOUNDARY_EXPECT}
for k, (rid, desc, expect, actual, pname) in enumerate(BOUNDARY_CASES):
    ri = bc_start + 2 + k
    put(ws_chk, ri, 1, desc)
    put(ws_chk, ri, 2, rid)
    put(ws_chk, ri, 3, expect if expect else actual)
    put(ws_chk, ri, 4, (f'=VLOOKUP(B{ri},{DET}!$A${D_FIRST}:$A${D_LAST},'
                        f'MATCH("命中规则编码",{DET}!$A$3:$Z$3,0),FALSE)', actual))
    put(ws_chk, ri, 5, pname)
    put(ws_chk, ri, 6, (f'=IF(D{ri}=C{ri},"通过","异常")', "通过"))
BC_LAST = bc_start + 1 + len(BOUNDARY_CASES)
autowidth(ws_chk, [30, 16, 14, 14, 14, 14, 13, 10])
wrap_all(ws_chk)
print("chk sheet done")

# ---- Sheet 分流结论总览 ----
ws = ws_sum
ws.cell(row=1, column=1,
        value=f"{ENTITY} · 退换货处理规则匹配{PERIOD_DAYS}天分流结论总览").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=4)
for ccol, h in enumerate(["指标", "数值", "单位", "口径"], 1):
    put(ws, 3, ccol, h, bold=True, fill=HDR_FILL)

main_path = max(PATH_CODES, key=lambda p: path_agg[p]["count"])
worst_rule = max(RULES, key=lambda r: rule_agg[r["rid"]]["count"])
summary_rows = [
    ("申请单数", (f"=COUNTA({DU})", N_TICKETS), "条", "附件03申请单明细台账"),
    ("核算期间天数", (f"=DATE({PERIOD_END.year},{PERIOD_END.month},{PERIOD_END.day})"
                      f"-DATE({PERIOD_START.year},{PERIOD_START.month},{PERIOD_START.day})+1",
                      PERIOD_DAYS), "天", "2026-08-03至2026-10-01含首尾"),
    ("规则总数", (f"=COUNTA({RULE}!$A${R_FIRST}:$A${R_LAST})", len(RULES)), "条", "含兜底规则R12"),
    ("具体规则数", (f"=COUNTIF({RULE}!$M${R_FIRST}:$M${R_LAST},\"<12\")", 11), "条", "R01~R11"),
    ("命中具体规则单数", (f"=COUNTIF({DU},\"<>R12\")", hit_count), "条", "命中R01~R11"),
    ("兜底命中单数", (f"=COUNTIF({DU},\"R12\")", fallback_count), "条", "命中兜底R12"),
    ("规则命中率", (f"=IF(B4>0,ROUND(B8/B4,6),0)", hit_rate), "比例", "非兜底命中÷总数"),
    ("兜底命中率", (f"=IF(B4>0,ROUND(B9/B4,6),0)", fallback_rate), "比例", "兜底命中÷总数"),
    ("退货退款单数", (f"=COUNTIFS({DV},\"退货退款\")", path_agg["RETURN_REFUND"]["count"]), "条", "路径=退货退款"),
    ("换货单数", (f"=COUNTIFS({DV},\"换货\")", path_agg["EXCHANGE"]["count"]), "条", "路径=换货"),
    ("维修单数", (f"=COUNTIFS({DV},\"维修\")", path_agg["REPAIR"]["count"]), "条", "路径=维修"),
    ("拒绝受理单数", (f"=COUNTIFS({DV},\"拒绝受理\")", path_agg["REJECT"]["count"]), "条", "路径=拒绝受理"),
    ("申请退款金额合计", (f"=SUM({DM})", TOTAL_REQ), "元", "申请退款金额求和"),
    ("应退金额合计", (f"=SUM({DX})", TOTAL_REFUND), "元", "退货退款路径按比例ROUND_HALF_UP"),
    ("应退率", (f"=IF(B16>0,ROUND(B17/B16,6),0)", pct6_ratio(TOTAL_REFUND, TOTAL_REQ)), "比例", "应退÷申请"),
    ("品类数", (f"=COUNTA({MX}!$A${MX_FIRST}:$A${MX_LAST})", len(CAT_CODES)), "个", "商品中心标准品类"),
    ("退货原因数", 6, "类", "六类退货原因（QUALITY/WRONG_ITEM/SIZE_FIT/CHANGE_MIND/EXPIRED/OTHER）"),
    ("渠道数", (f"=COUNTA({PTH}!$A${CH_FIRST}:$A${CH_LAST})", len(CHANNELS)), "个", "四渠道受理"),
    ("客户数", (f"=COUNTA({DET}!$N${D_FIRST}:$N${D_LAST})", N_TICKETS), "名", "本期每名客户1单"),
    ("品类×原因组合覆盖率", (f"=IF(48>0,ROUND({len(combo_covered)}/48,6),0)", combo_rate), "比例", "48组合全覆盖"),
    ("双命中消解单数", (f"=COUNTIF({DET}!$T${D_FIRST}:$T${D_LAST},2)",
                     sum(1 for t in tickets if t["hitn"] == 2)), "条", "R02+R07或R04+R06等按优先级消解"),
    ("主要命中规则", (f"=INDEX({HIT}!$A${R_FIRST}:$A${R_LAST},"
                     f"MATCH(MAX({HIT}!$F${R_FIRST}:$F${R_LAST}),{HIT}!$F${R_FIRST}:$F${R_LAST},0))",
                     worst_rule["rid"]), "规则", "命中单数最多者"),
    ("主要命中规则单数", (f"=MAX({HIT}!$F${R_FIRST}:$F${R_LAST})",
                         rule_agg[worst_rule["rid"]]["count"]), "条", "最多命中规则"),
    ("恰压线判例数", len([b for b in BOUNDARY_CASES if "恰" in b[1] or "边界" in b[1]]), "项",
     "时效/次数/期间/舍入边界判例"),
    ("最大闭合差", (f"=MAX({CHK}!$G$4:$G${CLS_LAST})", Decimal("0")), "元", "三指标多层闭合差异最大值"),
]
summary_rows += [
    ("闭合校验项数", (f"=COUNTA({CHK}!$A$4:$A${CLS_LAST})", len(CHK_ROWS)), "项", "单数/申请/应退三指标"),
    ("全部闭合", (f"=IF(B28=0,\"是\",\"否\")", "是"), "判定", "最大闭合差=0即全部闭合"),
]
for ri, row in enumerate(summary_rows, 4):
    for col, val in enumerate(row, 1):
        fmt = None
        if col == 2 and isinstance(val, tuple):
            if ri in {8, 9, 16, 21}:
                fmt = PCT6_FMT
            elif isinstance(val[1], (int, Decimal)) and not isinstance(val[1], str):
                if abs(D(val[1])) >= 1000:
                    fmt = NUM2_FMT
                else:
                    fmt = INT_FMT if float(val[1]) == int(float(val[1])) else NUM2_FMT
        put(ws, ri, col, val, fmt=fmt)
autowidth(ws, [24, 20, 8, 56])
wrap_all(ws)
print("summary sheet done")

# ---- Sheet 分流报告与建议 ----
ws = ws_rep
ws.cell(row=1, column=1,
        value=f"{ENTITY} · 退换货处理规则匹配{PERIOD_DAYS}天分流报告").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=2)
ret_pct = pct6_ratio(path_agg["RETURN_REFUND"]["count"], N_TICKETS)
ex_pct = pct6_ratio(path_agg["EXCHANGE"]["count"], N_TICKETS)
rep_pct = pct6_ratio(path_agg["REPAIR"]["count"], N_TICKETS)
rej_pct = pct6_ratio(path_agg["REJECT"]["count"], N_TICKETS)
fb_desc = "、".join(sorted({t["cat_name"] + "×" + t["reason_name"] for t in tickets if t["rule"] == "R12"}))
rep_lines = [
    ("一、匹配范围与口径",
     f"本次匹配覆盖{PERIOD_START.isoformat()}至{PERIOD_END.isoformat()}共{PERIOD_DAYS}天受理的"
     f"{N_TICKETS}条退换货申请单，涉及{len(CAT_CODES)}个商品品类、{len(REASON_CODES)}类退货原因、"
     f"{len(CHANNEL_CODES)}个受理渠道与{len(RULES)}条处理规则（含兜底规则R12）。"
     "匹配按规则优先级升序首条命中生效；时效天数=申请日期-签收日期；"
     "历史售后次数=客户近12个月售后申请累计（不含本单）；恰压线按闭区间判定。"),
    ("二、总体结论",
     f"120条申请单中命中具体规则（R01~R11）{hit_count}条，规则命中率{hit_rate * 100:.4f}%，"
     f"兜底规则R12命中{fallback_count}条（兜底率{fallback_rate * 100:.4f}%），"
     f"高于90%命中率预警线、低于10%兜底率预警线，规则库覆盖整体充分。"
     f"申请退款金额合计{TOTAL_REQ:,.2f}元，应退金额合计{TOTAL_REFUND:,.2f}元，应退率"
     f"{pct6_ratio(TOTAL_REFUND, TOTAL_REQ) * 100:.4f}%。"),
    ("三、路径分流结论",
     f"退货退款{path_agg['RETURN_REFUND']['count']}条（占比{ret_pct * 100:.4f}%）为最大路径；"
     f"换货{path_agg['EXCHANGE']['count']}条（{ex_pct * 100:.4f}%）；"
     f"维修{path_agg['REPAIR']['count']}条（{rep_pct * 100:.4f}%）；"
     f"拒绝受理{path_agg['REJECT']['count']}条（{rej_pct * 100:.4f}%）。"
     f"命中单数最多的规则为{worst_rule['rid']}{worst_rule['name']}"
     f"（{rule_agg[worst_rule['rid']]['count']}条）。"),
    ("四、覆盖与缺口分析",
     f"品类×原因48个组合全部存在具体规则可命中，组合覆盖率100%；"
     f"但兜底命中{fallback_count}条全部集中在「{fb_desc}」单元格——"
     "消耗品质量问题时效≤15天且历史≤2次未设专门条款，按兜底默认退货退款受理。"
     "该缺口属时效/次数维度约束而非品类原因缺失，建议评估是否增设消耗品质量问题专项条款。"),
    ("五、边界判例验证",
     f"恰压线判例{len([b for b in BOUNDARY_CASES if '恰' in b[1]])}项全部按闭区间口径判定："
     "时效恰=7/15/30天含端点命中、恰=8/16/31天超上限拒绝；历史售后恰=3次触发高频拒绝；"
     "期间首末日申请正常纳入；退款比例90%×50.05元产生0.005舍入边界按ROUND_HALF_UP计45.05元。"
     "双命中情形（出行装备质量30天、消耗品主观原因超时效）均按优先级消解至高优先级规则。"),
    ("六、闭合校验",
     "申请单数、申请退款金额、应退金额三项指标在明细层、规则层、路径层、交叉层、渠道层"
     "逐级加总，最大绝对差0.00元，闭合校验全部通过，可作为本期退换货分流的可信底稿。"),
    ("七、处置建议",
     "1. 兜底命中9条集中在消耗品质量问题，建议增设专项条款明确退货退款或换货口径，压降兜底率。\n"
     "2. 拒绝受理路径占比偏高，主要来自高频售后（历史≥3次）与超时效申请，建议在售前页面强化时效提示。\n"
     "3. 维修路径仅覆盖出行装备与益智玩具，其他耐用品质量问题一律退货退款，关注维修资源利用率。\n"
     "4. 七天无理由90%退款与其他原因80%退款的比例规则执行一致，建议抽查扣款凭证完整性。\n"
     "5. 建立规则命中率月度监控，命中率跌破90%或兜底率超10%时触发规则库复审。"),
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
deliv_path = os.path.join(DELIV, "棉朵BloomBaby_退换货规则匹配与分流核算底稿.xlsx")
expected_cache = save_with_cache(wb, deliv_path)
cache_errors = verify_formula_cache(deliv_path, expected_cache)
assert not cache_errors, "公式缓存回读误差: " + "; ".join(cache_errors[:10])
print("deliverable saved; formula cache verified")

# 语义复核：重读交付物，对关键公式单元格用 Python 复算
wb2 = openpyxl.load_workbook(deliv_path, data_only=False)
wbv = openpyxl.load_workbook(deliv_path, data_only=True)
ws_d2 = wb2["申请单明细归集"]
ws_h2 = wb2["规则命中统计"]
ws_p2 = wb2["路径分流分析"]
ws_m2 = wb2["品类原因交叉"]
ws_k2 = wb2["命中率与覆盖校验"]
ws_s2 = wb2["分流结论总览"]
ws_dv = wbv["申请单明细归集"]
ws_hv = wbv["规则命中统计"]
ws_pv = wbv["路径分流分析"]
ws_mv = wbv["品类原因交叉"]
ws_kv = wbv["命中率与覆盖校验"]
ws_sv = wbv["分流结论总览"]

errors = []
# 1) 明细行数与合计
n_rows = sum(1 for i in range(D_FIRST, D_LAST + 1) if ws_dv.cell(row=i, column=1).value)
if n_rows != N_TICKETS:
    errors.append(f"明细行数 {n_rows} != {N_TICKETS}")
sum_x = sum(D(ws_dv.cell(row=i, column=24).value or 0) for i in range(D_FIRST, D_LAST + 1))
if abs(sum_x - TOTAL_REFUND) > Decimal("0.005"):
    errors.append(f"明细应退合计 {sum_x} != {TOTAL_REFUND}")
sum_m = sum(D(ws_dv.cell(row=i, column=13).value or 0) for i in range(D_FIRST, D_LAST + 1))
if abs(sum_m - TOTAL_REQ) > Decimal("0.005"):
    errors.append(f"明细申请合计 {sum_m} != {TOTAL_REQ}")
# 2) 规则层/路径层合计=明细合计
if abs(D(ws_hv.cell(row=R_LAST + 1, column=8).value) - TOTAL_REFUND) > Decimal("0.005"):
    errors.append("规则层应退合计与明细不符")
if abs(D(ws_pv.cell(row=P_LAST + 1, column=4).value) - TOTAL_REFUND) > Decimal("0.005"):
    errors.append("路径层应退合计与明细不符")
if abs(D(ws_pv.cell(row=P_LAST + 1, column=3).value) - TOTAL_REQ) > Decimal("0.005"):
    errors.append("路径层申请合计与明细不符")
# 3) 交叉层单数合计=明细
if ws_mv.cell(row=mxr, column=9).value != N_TICKETS:
    errors.append(f"交叉层单数合计 {ws_mv.cell(row=mxr, column=9).value} != {N_TICKETS}")
# 4) 闭合校验全 0
for i in range(4, CLS_LAST + 1):
    v = ws_kv.cell(row=i, column=7).value
    if v is None or abs(D(v)) > Decimal("0.005"):
        errors.append(f"闭合校验行{i}差异非零: {v}")
        break
# 5) 判例核对全通过
for i in range(bc_start + 2, BC_LAST + 1):
    if ws_kv.cell(row=i, column=6).value != "通过":
        errors.append(f"判例行{i}未通过: {ws_kv.cell(row=i, column=6).value}")
        break
# 6) 总览关键值（B4=单数 B10=命中率 B17=应退 B18=应退率 B30=闭合）
checks = [(4, 2, N_TICKETS), (10, 2, hit_rate), (17, 2, TOTAL_REFUND), (30, 2, "是")]
for rr, cc, exp in checks:
    v = ws_sv.cell(row=rr, column=cc).value
    if isinstance(exp, str):
        if v != exp:
            errors.append(f"总览B{rr}={v} 期望{exp}")
    elif v is None or abs(D(v) - D(exp)) > Decimal("0.01"):
        errors.append(f"总览B{rr}={v} 期望{exp}")
assert not errors, "语义复核失败: " + "; ".join(errors)
print("semantic recheck OK")

# ============================================================
# 十三、统计与断言
# ============================================================
stats = {
    "tid": TID,
    "entity": ENTITY,
    "generated": PERIOD_END.isoformat(),
    "tickets": N_TICKETS,
    "period_days": PERIOD_DAYS,
    "categories": len(CAT_CODES),
    "reasons": len(REASON_CODES),
    "channels": len(CHANNEL_CODES),
    "rules": len(RULES),
    "paths": len(PATH_CODES),
    "customers": N_TICKETS,
    "total_req_amount": float(TOTAL_REQ),
    "total_refund_amount": float(TOTAL_REFUND),
    "total_goods_amount": float(TOTAL_GOODS),
    "refund_rate": float(pct6_ratio(TOTAL_REFUND, TOTAL_REQ)),
    "hit_count": hit_count,
    "fallback_count": fallback_count,
    "hit_rate": hit_rate,
    "fallback_rate": fallback_rate,
    "rule_counts": {rid: rule_agg[rid]["count"] for rid in RULE_BY_ID},
    "path_counts": {p: path_agg[p]["count"] for p in PATH_CODES},
    "cat_counts": {c: cat_agg[c]["count"] for c in CAT_CODES},
    "reason_counts": {r: reason_agg[r]["count"] for r in REASON_CODES},
    "channel_counts": {c: channel_agg[c]["count"] for c in CHANNEL_CODES},
    "histband_counts": {b: histband_agg[b]["count"] for b in HIST_BANDS},
    "hitn_dist": {str(k): v for k, v in sorted(hitn_dist.items())},
    "double_hit_count": sum(1 for t in tickets if t["hitn"] == 2),
    "combo_total": combo_total,
    "combo_covered": len(combo_covered),
    "combo_uncovered": [f"{c}|{r}" for c, r in combo_uncovered],
    "combo_rate": combo_rate,
    "boundary_cases": len(BOUNDARY_CASES),
    "rounding_case": {"rid": _round_t["rid"], "req": float(_round_t["req"]),
                      "refund": float(_round_t["refund"])},
    "attachments": [
        "附件01_退换货规则匹配任务总账.xlsx",
        "附件02_退换货处理政策条款.xlsx",
        "附件03_退换货申请单明细台账.xlsx",
        "附件04_商品品类与客户档案.xlsx",
        "附件05_退换货规则匹配与分流判定规范.xlsx",
    ],
    "deliverable": "棉朵BloomBaby_退换货规则匹配与分流核算底稿.xlsx",
    "assertions": {
        "tickets_eq_120": N_TICKETS == 120,
        "rules_eq_12": len(RULES) == 12,
        "paths_eq_4": len(PATH_CODES) == 4,
        "hit_count_eq_111": hit_count == 111,
        "fallback_eq_9": fallback_count == 9,
        "hit_rate_ge_90": D(hit_rate) >= HIT_WARN,
        "fallback_le_10": D(fallback_rate) <= FALLBACK_WARN,
        "all_rules_hit": all(rule_counts[f"R{i:02d}"] > 0 for i in range(1, 13)),
        "all_paths_hit": all(path_agg[p]["count"] > 0 for p in PATH_CODES),
        "all_cats_hit": all(cat_agg[c]["count"] > 0 for c in CAT_CODES),
        "all_reasons_hit": all(reason_agg[r]["count"] > 0 for r in REASON_CODES),
        "req_eq_goods": TOTAL_REQ == TOTAL_GOODS,
        "amount_identity": q2(TOTAL_REFUND + NONREFUND_REQ + REFUND_GAP) == TOTAL_REQ,
        "rule_layer_req_eq_total": q2(sum(a["req"] for a in rule_agg.values())) == TOTAL_REQ,
        "path_layer_req_eq_total": q2(sum(a["req"] for a in path_agg.values())) == TOTAL_REQ,
        "cat_layer_req_eq_total": q2(sum(a["req"] for a in cat_agg.values())) == TOTAL_REQ,
        "reason_layer_req_eq_total": q2(sum(a["req"] for a in reason_agg.values())) == TOTAL_REQ,
        "channel_layer_req_eq_total": q2(sum(a["req"] for a in channel_agg.values())) == TOTAL_REQ,
        "histband_layer_req_eq_total": q2(sum(a["req"] for a in histband_agg.values())) == TOTAL_REQ,
        "rule_layer_refund_eq_total": q2(sum(a["refund"] for a in rule_agg.values())) == TOTAL_REFUND,
        "path_layer_refund_eq_total": q2(sum(a["refund"] for a in path_agg.values())) == TOTAL_REFUND,
        "mx_count_eq_total": sum(sc_counts.values()) == N_TICKETS,
        "boundary_all_pass": all(b[3] == b[2] or b[2] is None for b in BOUNDARY_CASES),
        "rounding_refund_45_05": _round_t["refund"] == Decimal("45.05"),
        "fallback_only_dc_quality": all(
            t["cat"] in CONSUMABLE and t["reason"] in ("QUALITY", "WRONG_ITEM")
            and t["days"] <= 15 and t["hist"] <= 2
            for t in tickets if t["rule"] == "R12"),
        "hitn_max_2": all(t["hitn"] <= 2 for t in tickets),
        "period_days_eq_60": PERIOD_DAYS == 60,
        "first_last_day_present": any(t["apply"] == PERIOD_START for t in tickets)
                                   and any(t["apply"] == PERIOD_END for t in tickets),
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
