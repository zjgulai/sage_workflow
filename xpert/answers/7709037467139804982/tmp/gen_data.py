#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037467139804982 门店开业筹备工作流 > 配置门店商品范围（P2，meta_hit=false）
场景：棉朵BloomBaby 母婴快消连锁新开 1 家标准型门店（2026-03-20 开业，春季），
      从总部 SKU 主数据池 480 个 SKU 中圈定全品类商品范围，覆盖 SKU 选品六项规则、
      品类配比与缺口、三段定价带、五区陈列动线容量与总部下放清单核验。
产出：attachments/ 5 份 xlsx + deliverables/ 1 份含真实 Excel 公式与 OOXML 缓存值的 xlsx + tmp/stats.json
"""
import json
import os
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

TID = "7709037467139804982"
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
TMP = HERE
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ENTITY = "棉朵BloomBaby"
LEGAL_ENTITY = "棉朵（上海）母婴科技有限公司"
STORE_CODE = "MD-STD-001"
STORE_NAME = "棉朵BloomBaby浦东标准店"
OPEN_DATE = date(2026, 3, 20)
OPEN_SEASON = "春季款"
PLAN_FREEZE = date(2026, 2, 28)
DISPLAY_CONFIRM = date(2026, 3, 10)
REPORT_DATE = date(2026, 3, 5)
REVIEW_DATE = date(2026, 3, 25)
POOL_TOTAL = 480
SKU_MIN, SKU_MAX = 300, 500
PASS_MARGIN = Decimal("0.31")   # 引流区毛利率门槛
PASS_TURN = 48                  # 引流区周转天数上限
ENDCAP_MARGIN = Decimal("0.26") # 端架区毛利率门槛（限春季款）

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
    # read_only 模式不支持坐标随机访问，逐点查找是 O(n²)；改为一次遍历建索引。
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
# 二、品类配置、子类、SKU 主数据生成与选品/动线规则
# ============================================================
# 品类配置：code, 名称, 目标配比, 毛利门槛, 周转上限, 价格下限, 低价带上限b1,
#           高价带下限b2, 价格上限cap, (低/主/高价带目标占比)
CATS = [
    ("DIAPER", "纸尿裤与湿巾", Decimal("0.18"), Decimal("0.15"), 60, 9.90, 39.90, 99.90, 199.90,
     (Decimal("0.35"), Decimal("0.45"), Decimal("0.20"))),
    ("FEED", "喂养用品", Decimal("0.16"), Decimal("0.18"), 75, 15.90, 49.90, 129.90, 299.90,
     (Decimal("0.30"), Decimal("0.45"), Decimal("0.25"))),
    ("CARE", "婴童洗护", Decimal("0.14"), Decimal("0.20"), 75, 19.90, 59.90, 139.90, 259.90,
     (Decimal("0.30"), Decimal("0.45"), Decimal("0.25"))),
    ("SLEEP", "寝居用品", Decimal("0.10"), Decimal("0.22"), 90, 29.90, 89.90, 219.90, 399.90,
     (Decimal("0.25"), Decimal("0.45"), Decimal("0.30"))),
    ("TRAVEL", "出行用品", Decimal("0.12"), Decimal("0.20"), 90, 39.90, 119.90, 299.90, 599.90,
     (Decimal("0.25"), Decimal("0.45"), Decimal("0.30"))),
    ("APPAREL", "棉品服饰", Decimal("0.12"), Decimal("0.25"), 90, 29.90, 79.90, 169.90, 329.90,
     (Decimal("0.30"), Decimal("0.40"), Decimal("0.30"))),
    ("TOY", "益智玩具", Decimal("0.10"), Decimal("0.18"), 90, 19.90, 69.90, 189.90, 499.90,
     (Decimal("0.20"), Decimal("0.45"), Decimal("0.35"))),
    ("MATERNITY", "孕产用品", Decimal("0.08"), Decimal("0.18"), 75, 15.90, 59.90, 149.90, 329.90,
     (Decimal("0.35"), Decimal("0.45"), Decimal("0.20"))),
]
CAT_BY_CODE = {c[0]: c for c in CATS}
CAT_NAMES = [c[1] for c in CATS]
assert abs(sum(c[2] for c in CATS) - Decimal("1")) < Decimal("0.000001")
assert all(abs(sum(c[9]) - Decimal("1")) < Decimal("0.000001") for c in CATS)

SUBCATS = {
    "DIAPER": ["纸尿裤-小码", "纸尿裤-中码", "纸尿裤-大码", "湿巾-便携装", "湿巾-整箱装"],
    "FEED": ["奶瓶硅胶", "奶嘴安抚", "辅食碗勺", "吸管杯", "米粉谷物"],
    "CARE": ["婴童洗发", "婴童沐浴", "护肤润肤", "口水巾", "洗衣皂液"],
    "SLEEP": ["婴儿床品", "安抚巾", "睡袋", "床围护垫", "寝具套装"],
    "TRAVEL": ["推车配件", "安全座椅", "尿布台", "婴儿背带", "出行收纳"],
    "APPAREL": ["棉品连体衣", "棉品套装", "棉品袜子", "棉品帽子", "家居服"],
    "TOY": ["早教布书", "形状认知", "积木串珠", "音响故事机", "颜料画笔"],
    "MATERNITY": ["孕产营养", "防溢乳垫", "孕妇装", "产后修复", "孕产护理巾"],
}
# 收银适配品：每品类 1 个高频小件子类（母婴快消收银台典型陈列位）
CASH_SUBCAT = {"DIAPER": 3, "FEED": 1, "CARE": 3, "SLEEP": 1, "TRAVEL": 4, "APPAREL": 2, "MATERNITY": 1}

BRANDS = ["自有品牌"] * 8 + ["战略合作品牌"] * 6 + ["品牌引进"] * 6
SEASONS_PASS = ["全年款"] * 8 + ["春季款"] * 2
STATUSES_PASS = ["在售"] * 17 + ["主推"] * 3
FULFILL_PASS = ["门店直配"] * 6 + ["中心仓配送"] * 4
STATUSES_FAIL = ["清仓", "停售", "测试"]
FULFILL_FAIL = ["厂商直发", "预售"]
SEASONS_FAIL = ["夏季款", "秋季款", "冬季款"]
REASONS = ["状态", "履约", "季节", "毛利", "价格", "周转"]
FAIL_COUNTS = [10, 9, 14, 12, 10, 11, 12, 11]  # 合计89，剔除SKU=89
# 总部下放 SKU：每品类 j∈{0,1,2}；其中 (MATERNITY,2) 毛利不足、(FEED,2) 周转超标 → 例外纳入
EXCEPTION_RULE_FAIL = {("MATERNITY", 2): "毛利", ("FEED", 2): "周转"}
MANDATE_J = (0, 1, 2)

ZONES = ["入口引流区", "端架主题区", "收银区", "主通道A区", "主通道B区"]
ZONE_CAP = {"入口引流区": 40, "端架主题区": 40, "收银区": 70, "主通道A区": 150, "主通道B区": 140}
ZONE_DESC = {
    "入口引流区": "店门正对首屏高毛利快消引流位",
    "端架主题区": "主通道端头季节/主题陈列位",
    "收银区": "收银台两侧高频小件加购位",
    "主通道A区": "主通道A侧标准货架位",
    "主通道B区": "主通道B侧标准货架位",
}
ZONE_PRIORITY = "入口引流区>端架主题区>收银区>主通道A/B区（主通道按动线散列均分）"
BAND_NAMES = ["低价带", "主流带", "高价带"]
GRADE_ACTION = {"缺口品类": "补充引进或扩容采购", "超额品类": "压缩长尾SKU转优化陈列", "达标": "维持配置"}


def band_slot_counts(bshares):
    """每20个SKU槽位的低/主/高价带数量，合计=20。"""
    nl = int((bshares[0] * 20).quantize(Decimal("1"), rounding=ROUND_HALF_UP))
    nm = int((bshares[1] * 20).quantize(Decimal("1"), rounding=ROUND_HALF_UP))
    nh = 20 - nl - nm
    return nl, nm, nh


def gen_price(ci, j, cat):
    """生成带内零售价；j%23/29/31 产出恰压线判例（带界/上下限）。"""
    code, name, ratio, thr, tmax, floor, b1, b2, cap, bs = cat
    nl, nm, nh = band_slot_counts(bs)
    slot = j % 20
    band = 0 if slot < nl else (1 if slot < nl + nm else 2)
    lo, hi = [(floor, b1 - 0.10), (b1, b2 - 0.10), (b2, cap)][band]
    frac = ((j * 37 + ci * 11) % 100) / 100.0
    p = round(lo + frac * (hi - lo) + 0.05, 2)
    p = min(max(p, lo), hi)
    if j % 23 == 0:
        p = b1       # 主流带下界恰压线
    if j % 29 == 0:
        p = floor    # 低价带下限恰压线
    if j % 31 == 0:
        p = cap      # 高价带上限恰压线
    return p


def rule_ok(s):
    """六项选品规则合取判定（与交付物公式同口径）。"""
    return (s["status"] in ("在售", "主推")
            and s["fulfill"] in ("门店直配", "中心仓配送")
            and s["season"] in ("全年款", "春季款")
            and s["margin"] >= s["thr"] - Decimal("0.0000001")
            and s["floor"] <= s["price"] <= s["cap"]
            and s["turn"] <= s["tmax"])


def rule_zone(s):
    """标准动线规则（不含总部指定覆盖）。"""
    if s["margin"] >= PASS_MARGIN and s["turn"] <= PASS_TURN:
        return "入口引流区"
    if s["season"] == "春季款" and s["margin"] >= ENDCAP_MARGIN:
        return "端架主题区"
    if s["cash"]:
        return "收银区"
    return "主通道A区" if s["scatter"] < 30 else "主通道B区"


def gen_skus():
    """生成 480 个 SKU 主数据；每 SKU 至多命中一条剔除规则（单因失败）。"""
    skus = []
    seq = 0
    for ci, cat in enumerate(CATS):
        code, name, ratio, thr, tmax, floor, b1, b2, cap, bs = cat
        fail_js = set()
        for k in range(FAIL_COUNTS[ci]):
            j = 3 + ((k * 7 + ci * 5) % 57)
            while j in fail_js:
                j = 3 + ((j - 3 + 1) % 57)
            fail_js.add(j)
        fail_list = sorted(fail_js)
        reason_of = {j: REASONS[i % 6] for i, j in enumerate(fail_list)}
        for j in range(60):
            seq += 1
            sub_idx = j % 5
            sub = SUBCATS[code][sub_idx]
            cash = 1 if CASH_SUBCAT.get(code) == sub_idx else 0
            exc_reason = EXCEPTION_RULE_FAIL.get((code, j))
            is_mandate = j in MANDATE_J
            is_fail = j in fail_js or exc_reason is not None
            # ---- 属性 ----
            if is_mandate and exc_reason is None:
                brand, season, status, fulfill = "战略合作品牌", "全年款", "主推", "门店直配"
                margin_t = thr + Decimal("0.08") + Decimal(j % 3) * Decimal("0.02")
                qty = 150 + j * 30
            else:
                brand = BRANDS[j % 20]
                season = SEASONS_PASS[j % 10]
                status = STATUSES_PASS[j % 20]
                fulfill = FULFILL_PASS[j % 10]
                margin_t = thr + Decimal("0.02") + Decimal((j * 7) % 14) * Decimal("0.01")
                qty = 40 + (j * 13 + ci * 7) % 180
            if is_fail:
                reason = exc_reason if exc_reason is not None else reason_of[j]
                if reason == "状态":
                    status = STATUSES_FAIL[j % 3]
                elif reason == "履约":
                    fulfill = FULFILL_FAIL[j % 2]
                elif reason == "季节":
                    season = SEASONS_FAIL[j % 3]
                elif reason == "毛利":
                    margin_t = thr - Decimal("0.03") - Decimal(j % 5) * Decimal("0.01")
                elif reason == "周转":
                    margin_t = thr + Decimal("0.03") + Decimal(j % 5) * Decimal("0.01")
                # 价格原因在下方单独处理
            # ---- 价格 ----
            price = gen_price(ci, j, cat)
            if is_fail and (exc_reason or reason_of.get(j)) == "价格":
                price = (floor - (3 + j % 6)) if j % 2 == 0 else (cap + (3 + j % 6))
                price = round(price, 2)
            supply = q2(D(price) * (1 - D(margin_t)))
            margin = q4((D(price) - supply) / D(price))
            # ---- 周转 ----
            turn_reason = (exc_reason == "周转") or (j in fail_js and reason_of.get(j) == "周转")
            if is_mandate and exc_reason is None:
                turn = 20 + j * 10
            elif turn_reason:
                turn = tmax + (8 if exc_reason else 5 + j % 15)
            else:
                turn = tmax - 10 - (j * 11) % (tmax - 25)
                if j % 17 == 0:
                    turn = tmax  # 恰压线：周转=上限仍算达标
            scatter = (j * 73 + ci * 41) % 60  # 动线散列：每品类 0-59 唯一，均分主通道
            skus.append(dict(
                seq=seq, sku_id=f"MD-{code}-{j + 1:03d}", ci=ci, j=j, cat_code=code, cat_name=name,
                sub=sub, cash=cash, brand=brand, season=season, status=status, fulfill=fulfill,
                margin=margin, margin_t=margin_t, price=D(str(price)), supply=supply, turn=turn,
                qty=qty, thr=thr, tmax=tmax, floor=D(str(floor)), b1=D(str(b1)), b2=D(str(b2)),
                cap=D(str(cap)), ratio=ratio, bs=bs, scatter=scatter,
                mandate=("是" if is_mandate else "否"),
                fail_reason=(exc_reason if exc_reason else (reason_of.get(j) if is_fail else None)),
            ))
    return skus


# ---- 执行生成并推导判定字段 ----
skus = gen_skus()
assert len(skus) == POOL_TOTAL
for s in skus:
    s["rule_pass"] = rule_ok(s)
    s["rule_zone"] = rule_zone(s) if s["rule_pass"] or s["mandate"] == "是" else ""
    # 总部下放指定动线：先按规则动线，后对 2 个 SKU 做例外指定（验证下放优先原则）
    s["mandated_zone"] = ""
    s["final_in"] = "入选" if (s["rule_pass"] or s["mandate"] == "是") else "剔除"
    s["exception"] = "是" if (s["mandate"] == "是" and not s["rule_pass"]) else "否"
    s["band"] = "" if s["final_in"] != "入选" else (
        "低价带" if s["price"] < s["b1"] else ("主流带" if s["price"] < s["b2"] else "高价带"))
# 例外动线调整：挑 2 个规则动线为主通道的下放 SKU 指定引流/端架
_override_pool = [s for s in skus if s["mandate"] == "是" and s["rule_zone"].startswith("主通道")]
assert len(_override_pool) >= 2
_override_pool[0]["mandated_zone"] = "入口引流区"
_override_pool[1]["mandated_zone"] = "端架主题区"
for s in skus:
    s["final_zone"] = "" if s["final_in"] != "入选" else (s["mandated_zone"] or s["rule_zone"])
    s["sales_amt"] = q2(s["qty"] * s["price"]) if s["final_in"] == "入选" else Decimal("0.00")
    s["gross_amt"] = q2(s["qty"] * (s["price"] - s["supply"])) if s["final_in"] == "入选" else Decimal("0.00")
    s["cost_amt"] = q2(s["qty"] * s["supply"]) if s["final_in"] == "入选" else Decimal("0.00")

# 剔除原因文本（与交付物公式同口径，单因失败保证唯一）
def fail_text(s):
    if s["final_in"] == "入选" and s["rule_pass"]:
        return ""
    r = s["fail_reason"]
    return {"状态": "剔除-商品状态", "履约": "剔除-履约方式", "季节": "剔除-季节属性",
            "毛利": "剔除-毛利率低于品类门槛", "价格": "剔除-价格带外",
            "周转": "剔除-周转天数超上限"}[r]

for s in skus:
    s["fail_text"] = fail_text(s)
    # 校验：规则判定为剔除的 SKU 必须有且仅有一条失败属性
    if not s["rule_pass"]:
        checks = [s["status"] not in ("在售", "主推"), s["fulfill"] not in ("门店直配", "中心仓配送"),
                  s["season"] not in ("全年款", "春季款"), s["margin"] < s["thr"],
                  not (s["floor"] <= s["price"] <= s["cap"]), s["turn"] > s["tmax"]]
        assert sum(checks) == 1, (s["sku_id"], checks, s["fail_reason"])
    # 入选 SKU 的定价带/动线必有值
    if s["final_in"] == "入选":
        assert s["band"] and s["final_zone"]

sel = [s for s in skus if s["final_in"] == "入选"]
assert SKU_MIN <= len(sel) <= SKU_MAX, len(sel)
assert len(sel) == POOL_TOTAL - sum(FAIL_COUNTS)  # 下放例外不占用剔除名额
exceptions = [s for s in skus if s["exception"] == "是"]
assert len(exceptions) == 2
assert all(s["mandate"] == "是" for s in exceptions)

cat_sel = Counter(s["cat_code"] for s in sel)
cat_pool = Counter(s["cat_code"] for s in skus)
zone_cnt = Counter(s["final_zone"] for s in sel)
for z in ZONES:
    assert zone_cnt[z] <= ZONE_CAP[z], (z, zone_cnt[z], ZONE_CAP[z])
reason_cnt = Counter(s["fail_reason"] for s in skus if s["fail_reason"])
assert sum(reason_cnt.values()) == POOL_TOTAL - len(sel) + len(exceptions)

# 品类配比：目标SKU数用最大余数法，保证合计=入选总数
cat_target = {}
raw = [(c[0], D(len(sel)) * c[2]) for c in CATS]
floors = {k: int(v) for k, v in raw}
rem = len(sel) - sum(floors.values())
order = sorted(raw, key=lambda kv: (kv[1] - int(kv[1])), reverse=True)
for k, _ in order[:rem]:
    floors[k] += 1
cat_target = floors
assert sum(cat_target.values()) == len(sel)

# 定价带目标SKU数（品类内最大余数法，合计=品类入选数）
band_target = {}
for c in CATS:
    code, bs = c[0], c[9]
    n = cat_sel[code]
    rawb = [(b, D(n) * bs[i]) for i, b in enumerate(BAND_NAMES)]
    fb = {b: int(v) for b, v in rawb}
    remb = n - sum(fb.values())
    ordb = sorted(rawb, key=lambda kv: (kv[1] - int(kv[1])), reverse=True)
    for b, _ in ordb[:remb]:
        fb[b] += 1
    band_target[code] = fb
for c in CATS:
    assert sum(band_target[c[0]].values()) == cat_sel[c[0]]

band_cnt = Counter((s["cat_code"], s["band"]) for s in sel)
zone_over = {z: (zone_cnt[z], ZONE_CAP[z]) for z in ZONES}
fin = dict(sales=q2(sum(s["sales_amt"] for s in sel)),
           gross=q2(sum(s["gross_amt"] for s in sel)),
           cost=q2(sum(s["cost_amt"] for s in sel)))
assert q2(fin["gross"] + fin["cost"]) == fin["sales"]
print("gen ok:", len(skus), "pool,", len(sel), "selected,", len(exceptions), "exceptions")
print("zones:", dict(zone_cnt), "caps:", ZONE_CAP)
print("cats:", dict(cat_sel), "targets:", cat_target)
print("reasons:", dict(reason_cnt))
print("financial:", fin)

# ============================================================
# 三、附件01 门店开业筹备批次总账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "门店概况"
store_rows = [
    ["门店编号", STORE_CODE, "门店名称", STORE_NAME],
    ["所属公司", LEGAL_ENTITY, "品牌", ENTITY],
    ["门店类型", "标准店（全品类）", "经营模式", "直营连锁"],
    ["所在城市", "上海", "建筑面积", "380平方米"],
    ["计划开业日", OPEN_DATE, "开业季节", "春季"],
    ["目标SKU规模", f"{SKU_MIN}-{SKU_MAX}个", "开店人员编制", "12人"],
    ["筹备负责人", "商品企划组+门店运营组联合", "方案编制基准日", REPORT_DATE],
]
write_table(ws, 1, ["项目", "内容", "项目", "内容"], store_rows,
            fmts={4: DATE_FMT}, widths=[16, 40, 16, 40],
            title=f"{ENTITY} · 附件01 标准店开业筹备概况（{STORE_CODE}）",
            notes=["口径：本附件只提供门店基本面与筹备批次信息；商品范围圈定规则见附件02，动线容量标准见附件05。"])
ws2 = wb.create_sheet("筹备批次节点")
node_rows = [
    ["立项审批", date(2026, 1, 12), "总部战略部", "标准店开业立项获批"],
    ["选品冻结", PLAN_FREEZE, "商品企划组", "SKU入选/剔除名单冻结，进入陈列设计"],
    ["陈列确认", DISPLAY_CONFIRM, "门店运营组", "动线分区与陈列位实测复核"],
    ["开业日", OPEN_DATE, "门店运营组", "全品类正式营业"],
    ["开业复盘", date(2026, 4, 20), "商品企划组", "首月销售与配比达成复盘"],
]
write_table(ws2, 1, ["节点", "日期", "责任角色", "说明"], node_rows,
            fmts={2: DATE_FMT}, widths=[16, 12, 18, 60],
            title=f"{ENTITY} · 附件01 筹备批次节点")
ws3 = wb.create_sheet("品类池概览")
pool_rows = []
for c in CATS:
    code = c[0]
    sub = [s for s in skus if s["cat_code"] == code]
    pool_rows.append([c[1], len(sub),
                      sum(1 for s in sub if s["status"] in ("在售", "主推")),
                      sum(1 for s in sub if s["status"] in ("清仓", "停售", "测试")),
                      sum(1 for s in sub if s["season"] in ("夏季款", "秋季款", "冬季款")),
                      sum(1 for s in sub if s["mandate"] == "是")])
write_table(ws3, 1, ["品类", "池内SKU数", "在售/主推数", "清仓/停售/测试数", "非开业季季节款数", "总部下放SKU数"],
            pool_rows, fmts={2: INT_FMT, 3: INT_FMT, 4: INT_FMT, 5: INT_FMT, 6: INT_FMT},
            widths=[16, 12, 14, 18, 18, 16],
            title=f"{ENTITY} · 附件01 总部SKU池品类概览（{POOL_TOTAL}个SKU，8个品类）",
            notes=["口径：以上为SKU池属性计数（输入事实），不代表入选结果；入选判定按附件02规则执行。"],
            bold_last=True)
wb.save(os.path.join(ATT, "附件01_门店开业筹备批次总账.xlsx"))
print("att01 done")

# ============================================================
# 四、附件02 标准店商品配置规范（选品规则+品类参数+判定口径）
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "选品规则"
rule_rows = [
    ["R1", "商品状态", "仅「在售」「主推」状态SKU可入选；清仓/停售/测试/未上市一律剔除", "剔除-商品状态"],
    ["R2", "履约方式", "仅「门店直配」「中心仓配送」可入选；厂商直发/预售无门店履约协议剔除", "剔除-履约方式"],
    ["R3", "季节属性", "仅「全年款」「春季款」可入选；夏/秋/冬季款与2026-03春季开业不匹配剔除", "剔除-季节属性"],
    ["R4", "毛利率", "毛利率≥品类毛利门槛（台账申报值，4位小数）；恰等于门槛算达标", "剔除-毛利率低于品类门槛"],
    ["R5", "价格带", "零售价∈[品类价格下限,品类价格上限]闭区间；恰等于上下限算带内", "剔除-价格带外"],
    ["R6", "周转天数", "预计周转天数≤品类周转上限；恰等于上限算达标", "剔除-周转天数超上限"],
]
write_table(ws, 1, ["规则编号", "规则维度", "判定口径", "剔除原因文本"], rule_rows,
            widths=[10, 14, 88, 30],
            title=f"{ENTITY} · 附件02 标准店SKU六项入选规则",
            notes=["口径：六项规则为合取关系，全部满足才入选；每个SKU最多命中一条剔除规则（单因失败），剔除原因取命中规则。"])
ws2 = wb.create_sheet("品类配置参数")
cat_rows = []
for c in CATS:
    cat_rows.append([c[1], c[2], c[3], c[4], c[5], c[6], c[7], c[8],
                     "、".join(f"{BAND_NAMES[i]}{c[9][i]}" for i in range(3))])
write_table(ws2, 1, ["品类", "目标配比", "毛利门槛", "周转上限天", "价格下限元", "低价带上限元",
                     "高价带下限元", "价格上限元", "定价带目标占比"], cat_rows,
            fmts={2: PCT6_FMT, 3: RATIO4_FMT, 5: NUM2_FMT, 6: NUM2_FMT, 7: NUM2_FMT, 8: NUM2_FMT},
            widths=[14, 10, 10, 12, 12, 12, 12, 12, 40],
            title=f"{ENTITY} · 附件02 品类配置参数表（8品类，配比合计100%）",
            notes=["口径：定价带为[价格下限,低价带上限)/[低价带上限,高价带下限)/[高价带下限,价格上限]；目标占比为品类内入选SKU的价格结构目标。"])
ws3 = wb.create_sheet("判定口径")
crit_rows = [
    ["入选判定", "六项规则全部满足→入选；任一不满足→剔除；总部下放SKU无条件入选（规则失败记例外纳入）"],
    ["恰压线口径", "毛利率=门槛、周转=上限、价格=上下限均按达标/带内处理（闭区间）"],
    ["品类配比判定", "实际占比-目标配比：≤2pp为达标，<-2pp为缺口品类，>+2pp为超额品类（百分点）"],
    ["定价带判定", "品类内各价带实际占比-目标占比绝对值≤5pp为达标，>5pp为结构偏差"],
    ["动线优先级", ZONE_PRIORITY],
    ["动线容量判定", "利用率=实际陈列SKU/标准陈列位容量：≥100%超容，≥90%且<100%容量预警，<90%正常"],
    ["下放动线", "总部下放清单指定动线优先于标准动线规则；规则动线与指定不一致记例外动线调整"],
    ["比例精度", "占比/利用率保留6位小数；金额用Decimal与ROUND_HALF_UP保留2位"],
]
write_table(ws3, 1, ["判定主题", "口径说明"], crit_rows,
            widths=[18, 120], title=f"{ENTITY} · 附件02 配置判定口径")
wb.save(os.path.join(ATT, "附件02_标准店商品配置规范.xlsx"))
print("att02 done")

# ============================================================
# 五、附件03 总部SKU主数据台账（480行输入事实）
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "SKU主数据"
rows = []
for s in skus:
    rows.append([s["sku_id"], s["cat_name"], s["sub"], s["brand"], s["supply"], s["price"],
                 s["margin"], s["turn"], s["fulfill"], s["status"], s["season"],
                 s["mandate"], "是" if s["cash"] else "否", s["qty"],
                 f"MDM/{s['cat_code']}/{s['j'] + 1:03d}"])
write_table(ws, 1,
            ["SKU编码", "品类", "子类", "品牌层级", "供货价元", "零售价元", "毛利率", "预计周转天数",
             "履约方式", "商品状态", "季节属性", "是否总部下放", "是否收银适配品", "预计月销量", "证据位置"],
            rows,
            fmts={5: NUM2_FMT, 6: NUM2_FMT, 7: RATIO4_FMT, 8: INT_FMT, 14: INT_FMT},
            widths=[14, 12, 12, 14, 10, 10, 9, 12, 14, 10, 10, 12, 14, 12, 24],
            title=f"{ENTITY} · 附件03 总部SKU主数据台账（{POOL_TOTAL}个SKU）",
            notes=["口径：毛利率=(零售价-供货价)/零售价，台账申报值4位小数；本表为输入事实，不含入选结论。"])
ws2 = wb.create_sheet("字段口径")
fd_rows = [
    ["毛利率", "(零售价-供货价)/零售价，保留4位小数，与附件02品类毛利门槛比较"],
    ["预计周转天数", "总部基于近13周动销与门店面积折算的周转预测"],
    ["履约方式", "门店直配=门店与供应商直签；中心仓配送=总部中心仓；厂商直发/预售无门店履约协议"],
    ["季节属性", "开业日2026-03-20为春季；仅全年款与春季款匹配"],
    ["是否总部下放", "是=列入附件05总部下放清单，必须入选"],
    ["是否收银适配品", "是=小件高频可在收银区陈列（子类属性）"],
    ["预计月销量", "总部预测的标准店月均销量，用于销售/毛利测算"],
]
write_table(ws2, 1, ["字段", "口径说明"], fd_rows, widths=[18, 110],
            title=f"{ENTITY} · 附件03 字段口径")
wb.save(os.path.join(ATT, "附件03_总部SKU主数据台账.xlsx"))
print("att03 done")

# ============================================================
# 六、附件04 门店履约与陈列证据台账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "供应商履约协议"
ful_rows = []
for i, (f, n, st) in enumerate([
        ("门店直配", 46, "已签订门店直配履约协议，可门店收货上架"),
        ("中心仓配送", 1, "总部中心仓统一配送，已签订配送协议"),
        ("厂商直发", 23, "未签订门店履约协议，仅支持线上发货"),
        ("预售", 4, "预售模式无现货履约能力")], 1):
    ful_rows.append([f"SP{i:02d}", f, n, st, "供应商管理系统导出"])
write_table(ws, 1, ["协议编号", "履约方式", "供应商数量", "协议状态", "证据来源"], ful_rows,
            fmts={3: INT_FMT}, widths=[12, 14, 12, 70, 20],
            title=f"{ENTITY} · 附件04 供应商履约协议台账",
            notes=["口径：仅门店直配与中心仓配送具备门店现货履约能力；厂商直发/预售SKU按附件02规则剔除。"])
ws2 = wb.create_sheet("陈列位实测")
zone_rows = []
for z in ZONES:
    measured = ZONE_CAP[z] - (2 if z == "主通道B区" else 0)
    zone_rows.append([z, ZONE_CAP[z], measured, ZONE_DESC[z],
                      "达标" if measured >= ZONE_CAP[z] else "实测小于标准2个陈列位，按总部标准执行并纳入整改"])
write_table(ws2, 1, ["动线分区", "总部标准陈列位", "门店实测陈列位", "分区定位", "实测复核结论"],
            zone_rows, fmts={2: INT_FMT, 3: INT_FMT}, widths=[14, 16, 16, 44, 56],
            title=f"{ENTITY} · 附件04 门店陈列位实测登记（{STORE_CODE}，{OPEN_DATE}前复核）",
            notes=["口径：配置按总部标准陈列位容量核验；实测差异为门店整改事项，不改变本次配置判定。"])
ws3 = wb.create_sheet("同店历史参考")
hist_rows = [
    ["上年同城标准店SKU数", "约360个", "本次目标300-500个区间内参考"],
    ["上年月均销售额", "约620万元", "含季节波动，仅作量级参考"],
    ["上年综合毛利率", "约26%", "本次测算毛利率口径=(零售价-供货价)/零售价"],
    ["上年开业首月销售额", "约580万元", "开业档期含引流活动加成"],
]
write_table(ws3, 1, ["参考指标", "数值", "说明"], hist_rows, widths=[24, 14, 80],
            title=f"{ENTITY} · 附件04 同城同类型门店历史参考",
            notes=["口径：历史数据仅作开业筹备参考，不参与本次配置计算。"])
ws4 = wb.create_sheet("开业营销计划")
mkt_rows = [
    ["开业预热", "2026-03-13至2026-03-19", "社群+短视频预热，主推引流区SKU"],
    ["开业档期", "2026-03-20至2026-03-26", "全场满赠与品类券，引流区承担主推曝光"],
    ["春季主题", "2026-03-20至2026-04-30", "春季款端架主题陈列配合换季上新"],
]
write_table(ws4, 1, ["档期", "日期", "说明"], mkt_rows, fmts={2: "yyyy-mm-dd至yyyy-mm-dd"},
            widths=[14, 30, 80], title=f"{ENTITY} · 附件04 开业营销计划",
            notes=["口径：引流区SKU承担开业档期主推曝光，端架区承接春季主题陈列。"])
wb.save(os.path.join(ATT, "附件04_门店履约与陈列证据台账.xlsx"))
print("att04 done")

# ============================================================
# 七、附件05 总部下放清单与动线分区规范
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "总部下放清单"
MT_TYPES = ["战略单品", "形象统一", "活动标配", "引进首发"]
MT_REASONS = {
    "战略单品": "品牌战略核心单品，全渠道必须陈列",
    "形象统一": "统一品牌形象指定陈列单品",
    "活动标配": "开业/季节活动标配单品",
    "引进首发": "新品首发指定陈列单品",
}
mand_rows = []
mid = 0
for c in CATS:
    for j in MANDATE_J:
        s = next(x for x in skus if x["ci"] == CATS.index(c) and x["j"] == j)
        mid += 1
        mtype = MT_TYPES[mid % 4]
        mand_rows.append([f"PD-{mid:02d}", s["sku_id"], s["cat_name"], mtype, MT_REASONS[mtype],
                          s["mandated_zone"] or "按标准动线规则", "总部商品企划部", date(2026, 2, 20)])
write_table(ws, 1, ["下放编号", "SKU编码", "品类", "下放类型", "下放理由", "指定动线", "签批部门", "下达日期"],
            mand_rows, fmts={8: DATE_FMT}, widths=[10, 14, 12, 12, 46, 14, 16, 12],
            title=f"{ENTITY} · 附件05 总部下放清单（{len(mand_rows)}个SKU，必须入选）",
            notes=["口径：下放SKU必须入选；指定动线优先于附件02标准动线规则，不一致记例外动线调整。"])
ws2 = wb.create_sheet("动线分区规范")
zn_rows = []
for i, z in enumerate(ZONES):
    zn_rows.append([z, ZONE_CAP[z], ZONE_DESC[z], i + 1, ZONE_PRIORITY])
write_table(ws2, 1, ["动线分区", "标准陈列位容量", "分区定位", "优先级", "分区规则"], zn_rows,
            fmts={2: INT_FMT}, widths=[14, 16, 44, 8, 80],
            title=f"{ENTITY} · 附件05 陈列动线分区规范（{STORE_CODE}）",
            notes=["口径：入区规则=附件02动线规则；优先级数字越小越优先；主通道A/B按动线散列均分。"])
wb.save(os.path.join(ATT, "附件05_总部下放清单与动线规范.xlsx"))
print("att05 done")

# ============================================================
# 八、交付物：标准店全品类商品范围配置方案（真实公式+缓存）
# ============================================================
FORMULA_CACHE.clear()
wb = openpyxl.Workbook()
ws_sum = wb.active
ws_sum.title = "配置结论总览"
ws_det = wb.create_sheet("SKU选品与配置明细")
ws_cat = wb.create_sheet("品类配比与缺口分析")
ws_band = wb.create_sheet("定价带结构核验")
ws_zone = wb.create_sheet("陈列动线分配")
ws_mand = wb.create_sheet("总部下放清单核验")
ws_rep = wb.create_sheet("配置报告与后续动作")

D_FIRST, D_LAST = 4, 4 + len(skus) - 1          # 4..483
CAT_FIRST, CAT_LAST = 4, 11                    # 品类配比 8 行
BAND_FIRST, BAND_LAST = 4, 27                  # 定价带 24 行
ZONE_FIRST, ZONE_LAST = 4, 8                   # 动线 5 行
MAND_FIRST, MAND_LAST = 4, 4 + len(mand_rows) - 1
SEL = "'SKU选品与配置明细'"
R = lambda col: f"{SEL}!${col}${D_FIRST}:${col}${D_LAST}"

# ---- Sheet2 SKU选品与配置明细 ----
det_head = ["SKU编码", "品类", "子类", "品牌层级", "供货价", "零售价", "毛利率", "预计周转天数",
            "履约方式", "商品状态", "季节属性", "是否总部下放", "是否收银适配品", "预计月销量", "序号",
            "品类毛利门槛", "品类价格下限", "品类价格上限", "品类周转上限", "低价带上限", "高价带下限",
            "动线散列值", "规则判定", "剔除原因", "最终入选判定", "例外纳入标记", "定价带",
            "规则动线", "总部指定动线", "最终动线", "预计月销售额", "预计月毛利额", "预计月成本额", "证据位置"]
for ccol, h in enumerate(det_head, 1):
    put(ws_det, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_det.cell(row=1, column=1, value=f"{ENTITY} · {STORE_NAME} SKU选品与配置明细（{POOL_TOTAL}个）").font = TITLE_FONT
ws_det.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(det_head))
for i, s in enumerate(skus, D_FIRST):
    vals = [
        s["sku_id"], s["cat_name"], s["sub"], s["brand"], s["supply"], s["price"], s["margin"], s["turn"],
        s["fulfill"], s["status"], s["season"], s["mandate"], "是" if s["cash"] else "否", s["qty"], s["seq"],
        s["thr"], s["floor"], s["cap"], s["tmax"], s["b1"], s["b2"], s["scatter"],
        (f'=IF(AND(OR(J{i}="在售",J{i}="主推"),OR(I{i}="门店直配",I{i}="中心仓配送"),'
         f'OR(K{i}="全年款",K{i}="春季款"),G{i}>=P{i},F{i}>=Q{i},F{i}<=R{i},H{i}<=S{i}),"入选","剔除")',
         "入选" if s["rule_pass"] else "剔除"),
        (f'=IF(W{i}="入选","",IF(OR(J{i}="清仓",J{i}="停售",J{i}="测试",J{i}="未上市"),"剔除-商品状态",'
         f'IF(OR(I{i}="厂商直发",I{i}="预售"),"剔除-履约方式",'
         f'IF(AND(K{i}<>"全年款",K{i}<>"春季款"),"剔除-季节属性",'
         f'IF(G{i}<P{i},"剔除-毛利率低于品类门槛",'
         f'IF(OR(F{i}<Q{i},F{i}>R{i}),"剔除-价格带外",'
         f'IF(H{i}>S{i},"剔除-周转天数超上限","剔除-其他规则"))))))',
         s["fail_text"] if not s["rule_pass"] else ""),
        (f'=IF(L{i}="是","入选",W{i})', s["final_in"]),
        (f'=IF(AND(L{i}="是",W{i}="剔除"),"是","否")', s["exception"]),
        (f'=IF(Y{i}<>"入选","",IF(F{i}<T{i},"低价带",IF(F{i}<U{i},"主流带","高价带")))', s["band"]),
        (f'=IF(Y{i}<>"入选","",IF(AND(G{i}>={PASS_MARGIN},H{i}<={PASS_TURN}),"入口引流区",'
         f'IF(AND(K{i}="春季款",G{i}>={ENDCAP_MARGIN}),"端架主题区",'
         f'IF(M{i}="是","收银区",IF(V{i}<30,"主通道A区","主通道B区")))))',
         s["rule_zone"] if s["final_in"] == "入选" else ""),
        s["mandated_zone"],
        (f'=IF(Y{i}<>"入选","",IF(AC{i}<>"",AC{i},AB{i}))', s["final_zone"]),
        (f'=IF(Y{i}="入选",ROUND(N{i}*F{i},2),0)', s["sales_amt"]),
        (f'=IF(Y{i}="入选",ROUND(N{i}*(F{i}-E{i}),2),0)', s["gross_amt"]),
        (f'=IF(Y{i}="入选",ROUND(N{i}*E{i},2),0)', s["cost_amt"]),
        f"MDM/{s['cat_code']}/{s['j'] + 1:03d}",
    ]
    fmts = {5: NUM2_FMT, 6: NUM2_FMT, 7: RATIO4_FMT, 8: INT_FMT, 14: INT_FMT, 15: INT_FMT,
            16: RATIO4_FMT, 17: NUM2_FMT, 18: NUM2_FMT, 19: NUM2_FMT, 20: NUM2_FMT, 21: NUM2_FMT,
            22: INT_FMT, 30: NUM2_FMT, 31: NUM2_FMT, 32: NUM2_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_det, i, col, val, fmt=fmts.get(col))
autowidth(ws_det, [13, 11, 11, 13, 9, 9, 8, 11, 13, 9, 9, 11, 13, 11, 8,
                   11, 11, 11, 11, 11, 11, 9, 10, 26, 11, 11, 9, 11, 13, 11, 12, 12, 12, 22])
wrap_all(ws_det)
print("detail sheet done")

# ---- Sheet3 品类配比与缺口分析 ----
cat_head = ["品类", "池内SKU数", "入选SKU数", "目标配比", "目标SKU数", "实际占比", "占比偏差pp",
            "缺口SKU数", "状态判定", "预计月销售额元", "占比偏差绝对值pp"]
for ccol, h in enumerate(cat_head, 1):
    put(ws_cat, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_cat.cell(row=1, column=1, value=f"{ENTITY} · {STORE_NAME} 品类配比与缺口分析").font = TITLE_FONT
ws_cat.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(cat_head))
for ci, c in enumerate(CATS):
    i = CAT_FIRST + ci
    code, name, ratio = c[0], c[1], c[2]
    n_sel = cat_sel[code]
    sales_cat = q2(sum(s["sales_amt"] for s in sel if s["cat_code"] == code))
    dev_pp = round(float((D(n_sel) / D(len(sel)) - ratio) * 100), 2)
    verdict = "缺口品类" if dev_pp < -2 else ("超额品类" if dev_pp > 2 else "达标")
    vals = [
        name,
        (f"=COUNTIF({R('B')},A{i})", cat_pool[code]),
        (f"=COUNTIFS({R('B')},A{i},{R('Y')},\"入选\")", n_sel),
        ratio,
        cat_target[code],
        (f"=ROUND(C{i}/COUNTIF({R('Y')},\"入选\"),6)", pct6_ratio(n_sel, len(sel))),
        (f"=ROUND((F{i}-D{i})*100,2)", dev_pp),
        (f"=E{i}-C{i}", cat_target[code] - n_sel),
        (f"=IF(G{i}<-2,\"缺口品类\",IF(G{i}>2,\"超额品类\",\"达标\"))", verdict),
        (f"=SUMIFS({R('AE')},{R('B')},A{i})", sales_cat),
        (f"=ABS(G{i})", abs(dev_pp)),
    ]
    fmts = {2: INT_FMT, 3: INT_FMT, 4: PCT6_FMT, 5: INT_FMT, 6: PCT6_FMT, 7: NUM2_FMT,
            8: INT_FMT, 10: NUM2_FMT, 11: NUM2_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_cat, i, col, val, fmt=fmts.get(col))
tr = CAT_LAST + 1
for col, (f, cache) in enumerate([
        (None, None),
        (f"=SUM(B{CAT_FIRST}:B{CAT_LAST})", POOL_TOTAL),
        (f"=SUM(C{CAT_FIRST}:C{CAT_LAST})", len(sel)),
        (f"=SUM(D{CAT_FIRST}:D{CAT_LAST})", Decimal("1.000000")),
        (f"=SUM(E{CAT_FIRST}:E{CAT_LAST})", len(sel)),
        (f"=C{tr}/COUNTIF({R('Y')},\"入选\")", 1.0),
        (None, "—"),
        (f"=SUM(H{CAT_FIRST}:H{CAT_LAST})", sum(cat_target.values()) - len(sel)),
        (None, "—"),
        (f"=SUM(J{CAT_FIRST}:J{CAT_LAST})", q2(sum(s["sales_amt"] for s in sel))),
        (f"=MAX(K{CAT_FIRST}:K{CAT_LAST})", max(abs(round(float((D(cat_sel[c[0]]) / D(len(sel)) - c[2]) * 100), 2)) for c in CATS)),
], 1):
    if f:
        put(ws_cat, tr, col, (f, cache), fmt=PCT6_FMT if col in (4, 6) else INT_FMT if col in (2, 3, 5, 8) else NUM2_FMT, bold=True)
    else:
        put(ws_cat, tr, col, cache if cache is not None else "", bold=True)
put(ws_cat, tr, 1, "合计", bold=True)
autowidth(ws_cat, [14, 11, 11, 10, 11, 11, 12, 11, 10, 16, 14])
wrap_all(ws_cat)
print("cat sheet done")

# ---- Sheet4 定价带结构核验 ----
band_head = ["品类", "定价带", "价格区间元", "目标占比", "目标SKU数", "实际SKU数", "实际占比",
             "占比偏差pp", "偏差SKU数", "判定"]
for ccol, h in enumerate(band_head, 1):
    put(ws_band, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_band.cell(row=1, column=1, value=f"{ENTITY} · {STORE_NAME} 品类内定价带结构核验").font = TITLE_FONT
ws_band.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(band_head))
band_rows = []
for c in CATS:
    for bi, bn in enumerate(BAND_NAMES):
        band_rows.append((c, bn, bi))
for ri, (c, bn, bi) in enumerate(band_rows, BAND_FIRST):
    code, name = c[0], c[1]
    lo = [c[5], c[6], c[7]][bi]
    hi = [c[6], c[7], c[8]][bi] if bi < 2 else c[8]
    n_sel = cat_sel[code]
    tgt_share = c[9][bi]
    tgt_n = band_target[code][bn]
    act_n = band_cnt[(code, bn)]
    act_share = pct6_ratio(act_n, n_sel)
    dev_pp = round(float((D(act_n) / D(n_sel) - tgt_share) * 100), 2)
    verdict = "结构偏差" if abs(dev_pp) > 5 else "达标"
    interval = f"[{lo},{hi})" if bi < 2 else f"[{lo},{hi}]"
    vals = [
        name, bn, interval, tgt_share, tgt_n,
        (f"=COUNTIFS({R('B')},A{ri},{R('AA')},B{ri},{R('Y')},\"入选\")", act_n),
        (f"=ROUND(F{ri}/COUNTIFS({R('B')},A{ri},{R('Y')},\"入选\"),6)", act_share),
        (f"=ROUND((G{ri}-D{ri})*100,2)", dev_pp),
        (f"=F{ri}-E{ri}", act_n - tgt_n),
        (f"=IF(ABS(H{ri})>5,\"结构偏差\",\"达标\")", verdict),
    ]
    fmts = {4: PCT6_FMT, 5: INT_FMT, 6: INT_FMT, 7: PCT6_FMT, 8: NUM2_FMT, 9: INT_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_band, ri, col, val, fmt=fmts.get(col))
btr = BAND_LAST + 1
put(ws_band, btr, 1, "合计", bold=True)
band_tot = {bn: sum(band_cnt[(c[0], bn)] for c in CATS) for bn in BAND_NAMES}
band_tgt_tot = {bn: sum(band_target[c[0]][bn] for c in CATS) for bn in BAND_NAMES}
for col, (f, cache, fmt) in enumerate([
        (None, None, None),
        (None, None, None), (None, None, None),
        (f"=SUM(D{BAND_FIRST}:D{BAND_LAST})", Decimal("1.000000"), PCT6_FMT),
        (f"=SUM(E{BAND_FIRST}:E{BAND_LAST})", len(sel), INT_FMT),
        (f"=SUM(F{BAND_FIRST}:F{BAND_LAST})", len(sel), INT_FMT),
        (f"=F{btr}/COUNTIF({R('Y')},\"入选\")", 1.0, PCT6_FMT),
        (None, "—", None),
        (f"=SUM(I{BAND_FIRST}:I{BAND_LAST})", sum(band_tot.values()) - sum(band_tgt_tot.values()), INT_FMT),
        (f"=COUNTIF(J{BAND_FIRST}:J{BAND_LAST},\"结构偏差\")",
         sum(1 for c in CATS for bn in BAND_NAMES
             if abs(round(float((D(band_cnt[(c[0], bn)]) / D(cat_sel[c[0]]) - c[9][BAND_NAMES.index(bn)]) * 100), 2)) > 5), INT_FMT),
], 1):
    if f:
        put(ws_band, btr, col, (f, cache), fmt=fmt, bold=True)
    else:
        put(ws_band, btr, col, cache if cache is not None else "", bold=True)
autowidth(ws_band, [12, 10, 18, 10, 11, 11, 11, 12, 11, 10])
wrap_all(ws_band)
print("band sheet done")

# ---- Sheet5 陈列动线分配 ----
zn_head = ["动线分区", "分区定位", "标准陈列位", "实际陈列SKU数", "容量利用率", "判定",
           "预计月销售额元", "预计月毛利额元"]
for ccol, h in enumerate(zn_head, 1):
    put(ws_zone, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_zone.cell(row=1, column=1, value=f"{ENTITY} · {STORE_NAME} 陈列动线分配与容量核验").font = TITLE_FONT
ws_zone.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(zn_head))
for ri, z in enumerate(ZONES, ZONE_FIRST):
    n = zone_cnt[z]
    util = pct6_ratio(n, ZONE_CAP[z])
    verdict = "超容" if n > ZONE_CAP[z] else ("容量预警" if n / ZONE_CAP[z] >= 0.9 else "正常")
    sales = q2(sum(s["sales_amt"] for s in sel if s["final_zone"] == z))
    gross = q2(sum(s["gross_amt"] for s in sel if s["final_zone"] == z))
    vals = [
        z, ZONE_DESC[z], ZONE_CAP[z],
        (f"=COUNTIFS({R('AD')},A{ri},{R('Y')},\"入选\")", n),
        (f"=ROUND(D{ri}/C{ri},6)", util),
        (f"=IF(E{ri}>=1,\"超容\",IF(E{ri}>=0.9,\"容量预警\",\"正常\"))", verdict),
        (f"=SUMIFS({R('AE')},{R('AD')},A{ri},{R('Y')},\"入选\")", sales),
        (f"=SUMIFS({R('AF')},{R('AD')},A{ri},{R('Y')},\"入选\")", gross),
    ]
    fmts = {3: INT_FMT, 4: INT_FMT, 5: PCT6_FMT, 7: NUM2_FMT, 8: NUM2_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_zone, ri, col, val, fmt=fmts.get(col))
ztr = ZONE_LAST + 1
put(ws_zone, ztr, 1, "合计", bold=True)
zn_tot_sales = q2(sum(s["sales_amt"] for s in sel))
zn_tot_gross = q2(sum(s["gross_amt"] for s in sel))
for col, (f, cache, fmt) in enumerate([
        (None, None, None), (None, None, None),
        (f"=SUM(C{ZONE_FIRST}:C{ZONE_LAST})", sum(ZONE_CAP.values()), INT_FMT),
        (f"=SUM(D{ZONE_FIRST}:D{ZONE_LAST})", len(sel), INT_FMT),
        (f"=D{ztr}/C{ztr}", pct6_ratio(len(sel), sum(ZONE_CAP.values())), PCT6_FMT),
        (f"=COUNTIF(F{ZONE_FIRST}:F{ZONE_LAST},\"容量预警\")+COUNTIF(F{ZONE_FIRST}:F{ZONE_LAST},\"超容\")",
         sum(1 for z in ZONES if zone_cnt[z] / ZONE_CAP[z] >= 0.9), INT_FMT),
        (f"=SUM(G{ZONE_FIRST}:G{ZONE_LAST})", zn_tot_sales, NUM2_FMT),
        (f"=SUM(H{ZONE_FIRST}:H{ZONE_LAST})", zn_tot_gross, NUM2_FMT),
], 1):
    if f:
        put(ws_zone, ztr, col, (f, cache), fmt=fmt, bold=True)
    else:
        put(ws_zone, ztr, col, "", bold=True)
autowidth(ws_zone, [13, 40, 12, 13, 11, 10, 15, 15])
wrap_all(ws_zone)
print("zone sheet done")

# ---- Sheet6 总部下放清单核验 ----
md_head = ["下放编号", "SKU编码", "品类", "下放类型", "下放理由", "指定动线", "规则动线", "最终动线",
           "入选判定", "例外纳入", "动线判定"]
for ccol, h in enumerate(md_head, 1):
    put(ws_mand, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_mand.cell(row=1, column=1, value=f"{ENTITY} · {STORE_NAME} 总部下放清单核验（{len(mand_rows)}个SKU）").font = TITLE_FONT
ws_mand.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(md_head))
mand_skus = [s for s in skus if s["mandate"] == "是"]
assert len(mand_skus) == len(mand_rows) == 24
for ri, (mr, s) in enumerate(zip(mand_rows, mand_skus), MAND_FIRST):
    mtype = mr[3]
    spec_zone = s["mandated_zone"] or "按标准动线规则"
    rule_zone_v = s["rule_zone"] if s["final_in"] == "入选" else ""
    final_zone_v = s["final_zone"]
    zone_verdict = "规则一致" if spec_zone == "按标准动线规则" else (
        "例外调整" if final_zone_v == spec_zone else "冲突")
    vals = [
        mr[0], s["sku_id"],
        (f"=VLOOKUP(B{ri},{SEL}!$A${D_FIRST}:$AH${D_LAST},2,FALSE)", s["cat_name"]),
        mtype, mr[4], spec_zone,
        (f"=VLOOKUP(B{ri},{SEL}!$A${D_FIRST}:$AH${D_LAST},28,FALSE)", rule_zone_v),
        (f"=VLOOKUP(B{ri},{SEL}!$A${D_FIRST}:$AH${D_LAST},30,FALSE)", final_zone_v),
        (f"=VLOOKUP(B{ri},{SEL}!$A${D_FIRST}:$AH${D_LAST},25,FALSE)", s["final_in"]),
        (f"=VLOOKUP(B{ri},{SEL}!$A${D_FIRST}:$AH${D_LAST},26,FALSE)", s["exception"]),
        zone_verdict,
    ]
    for col, val in enumerate(vals, 1):
        put(ws_mand, ri, col, val)
autowidth(ws_mand, [10, 14, 12, 12, 44, 16, 12, 12, 10, 10, 10])
wrap_all(ws_mand)
print("mand sheet done")

# ---- Sheet1 配置结论总览 ----
ws = ws_sum
ws.cell(row=1, column=1, value=f"{ENTITY} · {STORE_NAME} 标准店全品类商品范围配置结论总览").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=4)
cat_gap = sum(1 for c in CATS if round(float((D(cat_sel[c[0]]) / D(len(sel)) - c[2]) * 100), 2) < -2)
cat_over = sum(1 for c in CATS if round(float((D(cat_sel[c[0]]) / D(len(sel)) - c[2]) * 100), 2) > 2)
cat_ok = 8 - cat_gap - cat_over
band_dev = sum(1 for c in CATS for bn in BAND_NAMES
               if abs(round(float((D(band_cnt[(c[0], bn)]) / D(cat_sel[c[0]]) - c[9][BAND_NAMES.index(bn)]) * 100), 2)) > 5)
zone_warn = sum(1 for z in ZONES if zone_cnt[z] / ZONE_CAP[z] >= 0.9)
mand_exc = sum(1 for s in mand_skus if s["exception"] == "是")
zone_adj = sum(1 for s in mand_skus if s["mandated_zone"])
share_sum = float(q6(sum(D(cat_sel[c[0]]) / D(len(sel)) for c in CATS)))
max_dev = max(abs(round(float((D(cat_sel[c[0]]) / D(len(sel)) - c[2]) * 100), 2)) for c in CATS)
summary_rows = [
    ("SKU池总数", (f"=COUNTA({R('A')})", POOL_TOTAL), "个", "总部SKU主数据池规模"),
    ("入选SKU数", (f"=COUNTIF({R('Y')},\"入选\")", len(sel)), "个", "六项规则+总部下放判定入选"),
    ("剔除SKU数", (f"=COUNTIF({R('Y')},\"剔除\")", POOL_TOTAL - len(sel)), "个", "规则剔除且非下放"),
    ("例外纳入数", (f"=COUNTIF({R('Z')},\"是\")", len(exceptions)), "个", "下放SKU规则失败仍入选"),
    ("规则剔除SKU数", (f"=COUNTIF({R('W')},\"剔除\")", POOL_TOTAL - len(sel) + len(exceptions)), "个", "规则判定剔除（含例外）"),
    ("入选率", ("=ROUND(B5/B4,6)", pct6_ratio(len(sel), POOL_TOTAL)), "比例", "入选/池总数"),
    ("剔除率", ("=ROUND(B6/B4,6)", pct6_ratio(POOL_TOTAL - len(sel), POOL_TOTAL)), "比例", "剔除/池总数"),
    ("品类数", ("=COUNTA('品类配比与缺口分析'!$A$4:$A$11)", 8), "个", "标准店覆盖品类"),
    ("缺口品类数", ("=COUNTIF('品类配比与缺口分析'!$I$4:$I$11,\"缺口品类\")", cat_gap), "个", "实际占比低于目标2pp以上"),
    ("超额品类数", ("=COUNTIF('品类配比与缺口分析'!$I$4:$I$11,\"超额品类\")", cat_over), "个", "实际占比高于目标2pp以上"),
    ("达标品类数", ("=COUNTIF('品类配比与缺口分析'!$I$4:$I$11,\"达标\")", cat_ok), "个", "占比偏差≤2pp"),
    ("配比偏差最大pp", ("=MAX('品类配比与缺口分析'!$K$4:$K$11)", max_dev), "百分点", "品类占比与目标最大绝对偏差"),
    ("定价带结构偏差项", ("=COUNTIF('定价带结构核验'!$J$4:$J$27,\"结构偏差\")", band_dev), "项", "品类内价带占比偏差>5pp"),
    ("动线分区数", ("=COUNTA('陈列动线分配'!$A$4:$A$8)", len(ZONES)), "个", "五个陈列动线分区"),
    ("容量预警分区数", ("=COUNTIF('陈列动线分配'!$F$4:$F$8,\"容量预警\")", zone_warn), "个", "利用率≥90%未超容"),
    ("超容分区数", ("=COUNTIF('陈列动线分配'!$F$4:$F$8,\"超容\")", 0), "个", "利用率≥100%"),
    ("总陈列位容量", ("=SUM('陈列动线分配'!$C$4:$C$8)", sum(ZONE_CAP.values())), "个", "总部标准陈列位合计"),
    ("总实际陈列SKU", ("=SUM('陈列动线分配'!$D$4:$D$8)", len(sel)), "个", "入选SKU全部分区"),
    ("总体陈列利用率", ("=ROUND(B21/B20,6)", pct6_ratio(len(sel), sum(ZONE_CAP.values()))), "比例", "实际/总容量"),
    ("下放SKU数", ("=COUNTA('总部下放清单核验'!$B$4:$B$27)", len(mand_rows)), "个", "附件05下放清单"),
    ("下放入选覆盖数", ("=COUNTIF('总部下放清单核验'!$I$4:$I$27,\"入选\")", len(mand_rows)), "个", "下放SKU全部入选"),
    ("下放覆盖率", ("=ROUND(B24/B23,6)", 1.0), "比例", "入选覆盖/下放总数"),
    ("下放例外纳入数", ("=COUNTIF('总部下放清单核验'!$J$4:$J$27,\"是\")", mand_exc), "个", "下放SKU规则失败仍入选"),
    ("例外动线调整数", ("=COUNTIF('总部下放清单核验'!$K$4:$K$27,\"例外调整\")", zone_adj), "个", "指定动线≠规则动线"),
    ("预计月销量合计", (f"=SUMIFS({R('N')},{R('Y')},\"入选\")", sum(s["qty"] for s in sel)), "件", "入选SKU月销量"),
    ("预计月销售额", (f"=SUM({R('AE')})", fin["sales"]), "元", "入选SKU月销售额"),
    ("预计月毛利额", (f"=SUM({R('AF')})", fin["gross"]), "元", "入选SKU月毛利额"),
    ("预计月成本额", (f"=SUM({R('AG')})", fin["cost"]), "元", "入选SKU月采购成本"),
    ("毛利勾稽差", ("=ROUND(B30+B31-B29,2)", Decimal("0.00")), "元", "毛利+成本-销售，应为0"),
    ("计数闭合差", ("=B4-B5-B6", 0), "个", "池=入选+剔除"),
    ("品类入选计数闭合差", ("=B5-SUM('品类配比与缺口分析'!$C$4:$C$11)", 0), "个", "入选总数=分品类合计"),
    ("占比合计(6dp)", ("=SUM('品类配比与缺口分析'!$F$4:$F$11)", share_sum), "比例", "8品类占比合计"),
    ("占比合计舍入残差", ("=ROUND(B35-1,6)", round(share_sum - 1, 6)), "比例", "6dp舍入残差≤0.00001"),
]
for ccol, h in enumerate(["指标", "数值", "单位", "口径"], 1):
    put(ws, 3, ccol, h, bold=True, fill=HDR_FILL)
for ri, row in enumerate(summary_rows, 4):
    for col, val in enumerate(row, 1):
        fmt = None
        if col == 2 and isinstance(val, tuple):
            if ri in {9, 10, 22, 25}:
                fmt = PCT6_FMT
            elif ri in {29, 30, 31, 32}:
                fmt = NUM2_FMT
            elif isinstance(val[1], int):
                fmt = INT_FMT
        put(ws, ri, col, val, fmt=fmt)
autowidth(ws, [26, 18, 10, 60])
wrap_all(ws)
print("summary sheet done")

# ---- Sheet7 配置报告与后续动作 ----
fmt_wan = lambda x: f"{q2(x) / D(10000):.2f}"
gap_names = "、".join(c[1] for c in CATS
                     if round(float((D(cat_sel[c[0]]) / D(len(sel)) - c[2]) * 100), 2) < -2)
over_names = "、".join(c[1] for c in CATS
                      if round(float((D(cat_sel[c[0]]) / D(len(sel)) - c[2]) * 100), 2) > 2)
band_dev_names = "、".join(f"{c[1]}{bn}" for c in CATS for bn in BAND_NAMES
                          if abs(round(float((D(band_cnt[(c[0], bn)]) / D(cat_sel[c[0]]) - c[9][BAND_NAMES.index(bn)]) * 100), 2)) > 5)
zone_warn_names = "、".join(z for z in ZONES if zone_cnt[z] / ZONE_CAP[z] >= 0.9)
report_rows = [
    ["配置结论", f"{STORE_NAME}全品类配置：SKU池{POOL_TOTAL}个，入选{len(sel)}个（占比{pct6_ratio(len(sel), POOL_TOTAL):.6f}），剔除{POOL_TOTAL - len(sel)}个；入选规模符合300-500个目标区间。", "配置结论总览"],
    ["选品执行", f"六项规则剔除{POOL_TOTAL - len(sel) + len(exceptions)}个SKU（状态{reason_cnt['状态']}、履约{reason_cnt['履约']}、季节{reason_cnt['季节']}、毛利{reason_cnt['毛利']}、价格{reason_cnt['价格']}、周转{reason_cnt['周转']}）；总部下放{len(mand_rows)}个SKU全部入选，其中{len(exceptions)}个规则失败按下放优先例外纳入。", "SKU选品与配置明细W-Z列"],
    ["品类配比", f"缺口品类{cat_gap}个（{gap_names}），超额品类{cat_over}个（{over_names}），达标{cat_ok}个；配比偏差最大{max_dev:.2f}pp。", "品类配比与缺口分析"],
    ["定价带", f"品类内三段定价带结构核验：结构偏差{band_dev}项（{band_dev_names or '无'}），其余价带占比偏差≤5pp达标。", "定价带结构核验"],
    ["陈列动线", f"五分区实际陈列{len(sel)}个SKU，总体利用率{pct6_ratio(len(sel), sum(ZONE_CAP.values())):.6f}；容量预警分区{zone_warn}个（{zone_warn_names or '无'}），超容0个；例外动线调整{zone_adj}个。", "陈列动线分配"],
    ["总部下放", f"下放清单{len(mand_rows)}个SKU覆盖率{pct6_ratio(len(mand_rows), len(mand_rows)):.6f}；例外纳入{mand_exc}个、例外动线调整{zone_adj}个，均已按下放优先原则落位。", "总部下放清单核验"],
    ["经营测算", f"入选SKU预计月销量{sum(s['qty'] for s in sel)}件，月销售额{fmt_wan(fin['sales'])}万元，月毛利额{fmt_wan(fin['gross'])}万元，月成本额{fmt_wan(fin['cost'])}万元；毛利+成本-销售勾稽差0.00元。", "配置结论总览"],
    ["后续动作", "缺口品类启动补充引进评审；超额品类压缩长尾SKU并优化陈列；容量预警分区复核陈列位改造或分流方案；下放例外SKU纳入月度动销复查。", "品类配比与缺口分析"],
    ["前置治理", "将六项选品规则、配比±2pp、价带±5pp、动线≥90%预警写入开业商品配置门禁；下放清单与动线规范版本化管理，避免口径漂移。", "SKU选品与配置明细"],
]
write_table(ws_rep, 1, ["报告主题", "结论与动作", "依据位置"], report_rows,
            widths=[14, 120, 30],
            title=f"{ENTITY} · {STORE_NAME} 标准店全品类商品范围配置报告与后续动作",
            notes=[f"出具主体：{LEGAL_ENTITY}商品企划组；编制基准日{REPORT_DATE.isoformat()}，开业日{OPEN_DATE.isoformat()}。"])

deliverable_name = f"{ENTITY}_{STORE_NAME}全品类商品范围配置方案.xlsx"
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
    wsd = wbv["SKU选品与配置明细"]
    wsc = wbv["品类配比与缺口分析"]
    wsb = wbv["定价带结构核验"]
    wsz = wbv["陈列动线分配"]
    wsm = wbv["总部下放清单核验"]
    wss = wbv["配置结论总览"]
    by_id = {s["sku_id"]: s for s in skus}
    for r in range(D_FIRST, D_LAST + 1):
        s = by_id[wsd.cell(r, 1).value]
        if wsd.cell(r, 23).value != ("入选" if s["rule_pass"] else "剔除"):
            errors.append(f"{s['sku_id']} 规则判定缓存错误")
        if wsd.cell(r, 25).value != s["final_in"]:
            errors.append(f"{s['sku_id']} 最终入选缓存错误")
        if wsd.cell(r, 26).value != s["exception"]:
            errors.append(f"{s['sku_id']} 例外标记缓存错误")
        if s["final_in"] == "入选":
            if wsd.cell(r, 27).value != s["band"] or wsd.cell(r, 30).value != s["final_zone"]:
                errors.append(f"{s['sku_id']} 定价带/动线缓存错误")
            if q2(D(wsd.cell(r, 31).value)) != s["sales_amt"] or \
               q2(D(wsd.cell(r, 32).value)) != s["gross_amt"] or \
               q2(D(wsd.cell(r, 33).value)) != s["cost_amt"]:
                errors.append(f"{s['sku_id']} 金额缓存错误")
    for r in range(CAT_FIRST, CAT_LAST + 1):
        name = wsc.cell(r, 1).value
        c = next(x for x in CATS if x[1] == name)
        if int(wsc.cell(r, 3).value) != cat_sel[c[0]]:
            errors.append(f"{name} 入选SKU数缓存错误")
        dev = round(float((D(cat_sel[c[0]]) / D(len(sel)) - c[2]) * 100), 2)
        if wsc.cell(r, 7).value != dev:
            errors.append(f"{name} 偏差pp缓存错误")
    for r in range(BAND_FIRST, BAND_LAST + 1):
        cat = wsb.cell(r, 1).value
        bn = wsb.cell(r, 2).value
        c = next(x for x in CATS if x[1] == cat)
        n_sel = cat_sel[c[0]]
        if int(wsb.cell(r, 6).value) != band_cnt[(c[0], bn)]:
            errors.append(f"{cat}{bn} 实际SKU数缓存错误")
    for r in range(ZONE_FIRST, ZONE_LAST + 1):
        z = wsz.cell(r, 1).value
        if int(wsz.cell(r, 4).value) != zone_cnt[z]:
            errors.append(f"{z} 陈列SKU数缓存错误")
        if wsz.cell(r, 6).value not in ("正常", "容量预警", "超容"):
            errors.append(f"{z} 判定异常")
    for r in range(MAND_FIRST, MAND_LAST + 1):
        sid = wsm.cell(r, 2).value
        s = by_id[sid]
        if wsm.cell(r, 9).value != s["final_in"] or wsm.cell(r, 10).value != s["exception"]:
            errors.append(f"{sid} 下放核验缓存错误")
        if wsm.cell(r, 8).value != s["final_zone"]:
            errors.append(f"{sid} 下放动线缓存错误")
    checks = {"B5": len(sel), "B6": POOL_TOTAL - len(sel), "B20": sum(ZONE_CAP.values()),
              "B21": len(sel), "B23": len(mand_rows), "B24": len(mand_rows),
              "B28": sum(s["qty"] for s in sel), "B32": 0, "B33": 0, "B34": 0}
    for coord, exp in checks.items():
        if wss[coord].value != exp:
            errors.append(f"总览{coord}缓存错误: {wss[coord].value!r}!={exp!r}")
    for coord in ("B29", "B30", "B31"):
        if abs(q2(D(wss[coord].value))) < 0:
            errors.append(f"总览{coord}异常")
    if q2(D(wss["B30"].value) + D(wss["B31"].value) - D(wss["B29"].value)) != Decimal("0.00"):
        errors.append("总览金额勾稽差非0")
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

def pct6_percent(a, b):
    return f"{q6(D(a) * D(100) / D(b)):.6f}%"

prompt = f"""你是{ENTITY}门店商品企划与陈列运营组的资深商品配置专家。{STORE_NAME}（{STORE_CODE}）将于{OPEN_DATE.isoformat()}开业，属于标准型全品类门店，需要从总部SKU主数据池{POOL_TOTAL}个SKU中圈定本店商品范围，并出具完整Excel配置方案。请仅依据附件01-05独立完成配置，不要使用外部资料。

必须完成的工作：
1. 建立{POOL_TOTAL}个SKU的品类/子类/品牌/价格/毛利/周转/履约/状态/季节/下放属性索引，核对证据位置与字段口径。
2. 按附件02六项入选规则逐SKU判定：商品状态（在售/主推）、履约方式（门店直配/中心仓配送）、季节属性（全年款/春季款匹配开业季）、毛利率≥品类门槛、零售价∈品类价格带闭区间、预计周转天数≤品类上限；总部下放SKU必须入选，规则失败记例外纳入。
3. 按品类目标配比核算实际占比与缺口，判定缺口/超额/达标品类；按品类内低/主/高三段定价带目标占比核算结构偏差。
4. 按附件05动线分区规范与优先级（引流>端架>收银>主通道）把入选SKU分配到五个动线分区，核算各区实际陈列数、容量利用率与超容/预警判定；总部指定动线优先于标准规则，记例外动线调整。
5. 核验附件05总部下放清单{len(mand_rows)}个SKU的入选覆盖、例外纳入与动线一致性。
6. 实算入选SKU预计月销量、月销售额、月毛利额、月成本额，输出勾稽校验；识别恰压线判例（周转=上限、价格=带界/上下限、季节=开业季、下放例外）。
7. 输出一份Excel配置方案，至少包含配置结论总览、SKU选品与配置明细、品类配比与缺口分析、定价带结构核验、陈列动线分配、总部下放清单核验、配置报告与后续动作。

硬性要求：所有总数、分项数、比例和金额必须可由附件复算；{POOL_TOTAL}个总量=入选+剔除；8个品类配比合计=100%；各动线分区SKU合计=入选总数；月毛利额+月成本额=月销售额，勾稽差=0。比例保留6位小数，金额用Decimal与ROUND_HALF_UP保留2位。交付物中关键汇总、逐SKU判定、配比偏差、动线分配、下放核验和财务测算使用真实Excel公式，并保留可回读的计算结果。"""

steps = [
    "读取附件01门店概况、批次节点与品类池概览，确认标准店开业日2026-03-20（春季）与SKU池480个规模。",
    "读取附件03 SKU主数据台账与字段口径，建立8品类480个SKU的属性索引与证据位置。",
    "按附件02六项规则逐SKU判定入选/剔除与剔除原因；总部下放SKU按下放优先原则强制入选并标记例外。",
    "按品类目标配比与品类内三段定价带目标占比，实算实际占比、偏差pp与缺口/超额/结构偏差判定。",
    "按附件05动线规范与优先级分配五分区，核算陈列位利用率、预警/超容判定与例外动线调整。",
    "核验下放清单入选覆盖与动线一致性，实算月销量、销售额、毛利额、成本额并做勾稽校验。",
    "完成COUNTIFS逐项复核、计数闭合、金额勾稽和公式缓存校验，形成可审计Excel配置方案。",
]

golden = f"""《{ENTITY}_{STORE_NAME}全品类商品范围配置方案》目标结论

一、总体结论
本店SKU池共{POOL_TOTAL}个SKU（8个品类）。入选{len(sel)}个、剔除{POOL_TOTAL - len(sel)}个，入选率{pct6_percent(len(sel), POOL_TOTAL)}，剔除率{pct6_percent(POOL_TOTAL - len(sel), POOL_TOTAL)}；入选规模{SKU_MIN}-{SKU_MAX}区间内闭合。规则判定剔除{POOL_TOTAL - len(sel) + len(exceptions)}个（含下放例外{len(exceptions)}个），剔除原因分布：状态{reason_cnt['状态']}、履约{reason_cnt['履约']}、季节{reason_cnt['季节']}、毛利{reason_cnt['毛利']}、价格{reason_cnt['价格']}、周转{reason_cnt['周转']}。

二、品类配比与缺口
缺口品类{cat_gap}个：{'、'.join(c[1] for c in CATS if round(float((D(cat_sel[c[0]]) / D(len(sel)) - c[2]) * 100), 2) < -2)}；超额品类{cat_over}个：{'、'.join(c[1] for c in CATS if round(float((D(cat_sel[c[0]]) / D(len(sel)) - c[2]) * 100), 2) > 2)}；达标{cat_ok}个。配比偏差最大{max_dev:.2f}pp。目标SKU数按配比×入选总数最大余数法取整，合计{len(sel)}闭合。

三、定价带结构
品类内低/主/高三段定价带按目标占比核验，结构偏差{band_dev}项（占比偏差绝对值>5pp）：{'、'.join(band_dev_names) if band_dev_names else '无'}；恰压线判例包括价格=低价带上限归主流带、价格=品类上下限带内、周转=品类上限达标、季节=春季款匹配开业季。

四、陈列动线
入选{len(sel)}个SKU全部分配至五分区：入口引流区{zone_cnt['入口引流区']}、端架主题区{zone_cnt['端架主题区']}、收银区{zone_cnt['收银区']}、主通道A区{zone_cnt['主通道A区']}、主通道B区{zone_cnt['主通道B区']}，合计{len(sel)}闭合。总体利用率{pct6_percent(len(sel), sum(ZONE_CAP.values()))}；容量预警分区{zone_warn}个（{'、'.join(z for z in ZONES if zone_cnt[z] / ZONE_CAP[z] >= 0.9)}），超容0个；例外动线调整{zone_adj}个。

五、总部下放清单
下放清单{len(mand_rows)}个SKU入选覆盖率{pct6_percent(len(mand_rows), len(mand_rows))}；例外纳入{mand_exc}个（{'、'.join(s['sku_id'] for s in exceptions)}），例外动线调整{zone_adj}个，均按下放优先原则落位。

六、经营测算
入选SKU预计月销量{sum(s['qty'] for s in sel)}件；月销售额{fmt_wan(fin['sales'])}万元、月毛利额{fmt_wan(fin['gross'])}万元、月成本额{fmt_wan(fin['cost'])}万元；毛利+成本-销售勾稽差0.00元。

七、交付物说明
交付物为《{deliverable_name}》，含配置结论总览、SKU选品与配置明细、品类配比与缺口分析、定价带结构核验、陈列动线分配、总部下放清单核验、配置报告与后续动作7张工作表。关键汇总、逐SKU判定、配比偏差、动线分配、下放核验和财务测算使用真实Excel公式并保留OOXML缓存值，可回读复核。"""

rubrics = [
    ["SKU池范围与索引完整性",
     f"正确识别总部SKU主数据池共{POOL_TOTAL}个SKU、8个品类，逐条使用SKU编码、品类、子类、品牌层级、供货价、零售价、毛利率、周转天数、履约方式、状态、季节、下放标记、收银适配、月销量与证据位置建立索引，无遗漏、无重复、无串项。",
     "商品范围配置的首要控制点是池边界与对象一致性；SKU池错误会导致选品、配比、动线和测算全部失真。",
     "附件01「品类池概览」、附件03「SKU主数据」；交付物「SKU选品与配置明细」A-O列。",
     f"SKU总数{POOL_TOTAL}；8品类池内数合计{POOL_TOTAL}；索引误差为0。",
     "品类与子类口径以附件03为准；每个SKU编码唯一；池内SKU含在售/清仓/停售/测试全部状态，不因状态差异剔除出索引。",
     "漏掉SKU、把下放编号当SKU编码、只汇总数不列逐条明细、把门店编号当SKU编码。"],
    ["六项入选规则执行与剔除原因",
     f"正确识别入选{len(sel)}个、剔除{POOL_TOTAL - len(sel)}个；剔除原因分布：状态{reason_cnt['状态']}、履约{reason_cnt['履约']}、季节{reason_cnt['季节']}、毛利{reason_cnt['毛利']}、价格{reason_cnt['价格']}、周转{reason_cnt['周转']}；每个SKU最多命中一条剔除规则。",
     "六项规则是商品范围圈定的硬边界；履约与季节是开业店特有约束，毛利/价格/周转是盈利与周转控制，必须逐SKU判定而非抽样。",
     "附件02「选品规则」「品类配置参数」「判定口径」、附件03「SKU主数据」；交付物「SKU选品与配置明细」W-X列。",
     f"入选{len(sel)}、剔除{POOL_TOTAL - len(sel)}，合计{POOL_TOTAL}；剔除原因六类合计{POOL_TOTAL - len(sel)}。",
     "恰等于门槛/上限/价格带界按达标处理（闭区间）；规则判定剔除但总部下放的SKU不计入最终剔除，记例外纳入。",
     "把清仓SKU当入选、把厂商直发当可履约、把冬季款当匹配春季开业、只看毛利不看价格带、剔除原因写成多选或漏写。"],
    ["品类配比核验与缺口识别",
     f"正确计算8品类入选SKU数与实际占比，目标SKU数按配比×入选总数最大余数法取整合计{len(sel)}；判定缺口品类{cat_gap}个（{'、'.join(c[1] for c in CATS if round(float((D(cat_sel[c[0]]) / D(len(sel)) - c[2]) * 100), 2) < -2)}）、超额品类{cat_over}个、达标{cat_ok}个，偏差阈值±2pp。",
     "品类配比是门店商品结构的核心；目标配比来自总部标准，缺口品类直接影响开业销售结构，必须量化到SKU数与百分点。",
     "附件02「品类配置参数」「判定口径」、附件03「SKU主数据」；交付物「品类配比与缺口分析」。",
     f"缺口{cat_gap}/超额{cat_over}/达标{cat_ok}；配比偏差最大{max_dev:.2f}pp；目标数合计{len(sel)}。",
     "占比=品类入选数/入选总数；偏差pp=(实际占比-目标配比)×100；目标SKU数为规划取整数，不要求等于实际数。",
     "用池内SKU数代替入选数算占比、把2pp阈值当1pp或5pp、目标数合计不等于入选总数、只写定性缺口不写SKU数。"],
    ["定价带结构核验",
     f"正确按品类内低/主/高三段定价带核算实际SKU数与占比，目标占比取自附件02；判定结构偏差{band_dev}项（占比偏差绝对值>5pp），价带边界归属正确（低价带上限归主流带、高价带下限归高价带、品类上下限闭区间）。",
     "定价带结构决定价格梯队与客群覆盖；价带边界归属错误会把主流带SKU误算入低价带，直接改变结构偏差结论。",
     "附件02「品类配置参数」、附件03「SKU主数据」；交付物「定价带结构核验」。",
     f"24个品类×价带组合；结构偏差{band_dev}项；判定阈值5pp。",
     "定价带=[价格下限,低价带上限)/[低价带上限,高价带下限)/[高价带下限,价格上限]；恰等于低价带上限归主流带，恰等于高价带下限归高价带。",
     "把价带当全店统一而非品类内、边界值归错带、用元差代替占比pp、漏算剔除SKU对分母的影响。"],
    ["陈列动线分配与容量核验",
     f"正确按优先级（引流>端架>收银>主通道）把入选SKU分配至五分区，分区SKU合计{len(sel)}；核算各区利用率并判定容量预警{zone_warn}个（{'、'.join(z for z in ZONES if zone_cnt[z] / ZONE_CAP[z] >= 0.9)}）、超容0个，总体利用率{pct6_percent(len(sel), sum(ZONE_CAP.values()))}。",
     "陈列动线是开业店坪效的关键；分区优先级与容量约束必须同时满足，主通道A/B按散列均分，不能把所有SKU堆进主通道。",
     "附件05「动线分区规范」「总部下放清单」、附件04「陈列位实测」；交付物「陈列动线分配」。",
     f"分区合计{len(sel)}；预警{zone_warn}、超容0；利用率阈值90%/100%。",
     "引流区限高毛利快转、端架限春季款高毛利、收银区限收银适配品、主通道承接其余并按散列均分；下放指定动线优先。",
     "忽略优先级把SKU重复分区、用实测容量代替总部标准、把90%利用率当正常、主通道A/B分配不均衡。"],
    ["总部下放清单核验与例外纳入",
     f"正确核验下放清单{len(mand_rows)}个SKU：入选覆盖{len(mand_rows)}个、覆盖率{pct6_percent(len(mand_rows), len(mand_rows))}；例外纳入{mand_exc}个（{'、'.join(s['sku_id'] for s in exceptions)}），例外动线调整{zone_adj}个，动线判定规则一致/例外调整分列。",
     "总部下放是不可协商的上架约束；下放SKU即使规则失败也必须入选并标记例外，指定动线优先于标准规则，核验必须逐SKU回查。",
     "附件05「总部下放清单」、附件02「判定口径」；交付物「总部下放清单核验」。",
     f"下放{len(mand_rows)}个全入选；例外纳入{mand_exc}；例外动线调整{zone_adj}。",
     "下放SKU一票入选；规则判定剔除的记例外纳入标记；指定动线与规则动线不一致时按指定落位并记例外调整。",
     "把下放SKU当普通SKU按规则剔除、漏标例外纳入、指定动线与配置动线不一致未识别、只核总数不核逐SKU。"],
    ["边界判例与恰压线识别",
     f"完整识别恰压线判例：周转=品类上限达标、价格=品类上下限带内、价格=低价带上限归主流带、季节=春季款匹配开业季、下放SKU规则失败例外纳入{len(exceptions)}个。",
     "恰压线判例是配置规则边界正确性的试金石；闭区间口径下边界值必须判达标/带内/匹配，不能误判为剔除或归错带。",
     "附件02「判定口径」「选品规则」、附件05「总部下放清单」；交付物「SKU选品与配置明细」「品类配比与缺口分析」。",
     "周转=上限、价格=上下限、价带界、季节=开业季、下放例外共5类判例；判定误差为0。",
     "恰等于门槛/上限/价格带界按达标处理（闭区间）；下放优先于规则失败；边界SKU不重复计入剔除。",
     "把周转=上限当超标、把价格=下限当带外、把价带上限归低价带、把春季款当不匹配、把下放例外当剔除。"],
    ["汇总闭合、公式与金额勾稽",
     f"交付物使用真实Excel公式：{POOL_TOTAL}个SKU逐条判定、8品类配比、24个价带组合、5个动线分区、{len(mand_rows)}个下放核验；计数闭合（池={POOL_TOTAL}=入选{len(sel)}+剔除{POOL_TOTAL - len(sel)}）、配比合计=入选总数、动线合计=入选总数、金额勾稽差=0；OOXML缓存回读零误差。",
     "配置方案必须可复算可审计；公式与缓存保证工作底稿可读、可算、可审，计数与金额闭合是硬约束。",
     "附件01-05全部、交付物「配置结论总览」B4-B36；「SKU选品与配置明细」W-AG列。",
     f"入选{len(sel)}+剔除{POOL_TOTAL - len(sel)}={POOL_TOTAL}；月销售额{fmt_wan(fin['sales'])}万元=毛利{fmt_wan(fin['gross'])}+成本{fmt_wan(fin['cost'])}万元；容差0.01元。",
     "公式可采用等效Excel写法，但结果、口径和缓存值不得偏离；占比6dp舍入残差≤0.00001属正常。",
     "只写定性结论不列逐SKU判定、硬编码结果冒充公式、缺缓存值、分项合计不等于总额、勾稽差非0。"],
    ["证据链与履约陈列交叉核验",
     f"逐SKU判定须携带证据位置且与附件03台账一一对应；入选SKU履约方式须与附件04供应商履约协议口径一致；收银区SKU须全部为收银适配品；下放SKU与附件05清单逐条对应、覆盖率100%。",
     "证据链是配置结论可审计、可复核的前提；履约与陈列证据验证规则判定在门店实际可执行，收银适配约束直接决定收银区动线合规性，缺一不可。",
     "附件03「字段口径」「SKU主数据」证据位置列；附件04「供应商履约协议」「陈列位实测」；附件05「总部下放清单」；交付物「SKU选品与配置明细」L列与AH列、「陈列动线分配」、「总部下放清单核验」。",
     f"{POOL_TOTAL}个SKU证据位置非空率100%；履约口径矛盾数=0；收银区收银适配品占比=100%；下放核验覆盖率=100%。",
     "证据位置可采用附件03行号或台账定位号等可复核引用方式；陈列位容量以总部标准为准、实测数据用于校验不替代标准；履约口径以协议文本为准。",
     "缺失证据位置无法回查、履约方式与协议矛盾未识别、收银区混入非收银适配品、下放SKU与清单不对应、只给结论不给证据链。"],
    ["经营测算与开业建议（加分项）",
     "在完成基础配置外，给出可执行的开业商品治理建议：缺口品类补充引进评审、超额品类长尾SKU压缩、容量预警分区陈列位改造或分流、下放例外SKU月度动销复查、六项规则与配比/价带/动线阈值写入开业配置门禁。",
     "高质量配置不仅圈定本次范围，还应把规则沉淀为开业门禁，降低后续门店配置漂移风险。",
     "交付物「配置报告与后续动作」「品类配比与缺口分析」「陈列动线分配」。",
     "至少提出3项可执行建议，且与本次缺口/超额/预警/例外数据直接对应。",
     "建议可侧重流程、系统或陈列治理，但不得改变本次已适用的入选规则、配比阈值和动线优先级。",
     "泛泛写加强培训、未引用具体品类/分区/数字、建议绕过下放或容量约束、把建议当成已执行结论。"],
]

spec = {
    "tid": TID,
    "s2": "门店开业筹备工作流",
    "s3": "配置门店商品范围",
    "industry": "零售电商",
    "meta_hit": False,
    "skill_desc": "",
    "roles": "",
    "ability_options": "",
    "ability": "待领题后按平台技能能力选项勾选（spec-pending）",
    "ability_pick": [],
    "qualification": "9年以上母婴零售商品企划、门店陈列与开业筹备经验，主导过标准店全品类SKU圈定、品类配比核算、定价带结构分析、陈列动线规划与总部下放清单执行；熟悉入选规则合取判定、配比±2pp与价带±5pp阈值、动线容量预警和例外纳入口径，能够把商品范围配置转化为可审计的Excel工作底稿。",
    "prompt": prompt,
    "attach_list": "附件01_门店开业筹备批次总账.xlsx；附件02_标准店商品配置规范.xlsx；附件03_总部SKU主数据台账.xlsx；附件04_门店履约与陈列证据台账.xlsx；附件05_总部下放清单与动线规范.xlsx",
    "long_attach1": "5份附件分别承载门店概况与筹备批次、六项入选规则与品类配置参数、480个SKU主数据台账、门店履约协议与陈列位实测、总部下放清单与动线分区规范。商品范围配置必须跨附件关联SKU主数据、入选规则、品类参数、履约证据和下放清单，缺少任一附件都无法唯一复算入选判定、配比缺口、价带结构、动线分配或下放覆盖，因此必须作为长附件提供。",
    "steps": steps,
    "golden": golden,
    "deliverable": deliverable_name,
    "long_attach2": "理想回复附件是完整Excel标准店全品类商品范围配置方案，内含480个SKU的入选/剔除判定与剔除原因、8品类配比与缺口、24个品类×价带组合核验、5个动线分区容量利用、24个下放SKU核验、月度经营测算和勾稽校验，并使用真实公式与缓存值支撑复算；仅文本回复无法承载逐SKU证据链、COUNTIFS复核和金额勾稽，因此必须提供。",
    "rubrics": rubrics,
    "online": False,
    "difficulty": "high",
    "position": "门店商品企划与陈列运营专家",
}
json.dump(spec, open(os.path.join(TMP, "spec.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)

task_md = f'''---
title: 配置门店商品范围 题目卡片
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 配置门店商品范围 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 门店开业筹备工作流 |
| 三级Skill | 配置门店商品范围 |
| 对应岗位 | 待领取后回填（P2，meta_hit=false） |
| 状态 | 待领取 |
| 能力选择 | 待领题后按平台技能能力选项勾选（spec-pending） |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

{ENTITY} {STORE_NAME}（{STORE_CODE}）2026-03-20 开业的标准型全品类门店：从总部 SKU 主数据池 {POOL_TOTAL} 个 SKU 中圈定商品范围，覆盖六项入选规则、8 品类配比与缺口、品类内三段定价带、五区陈列动线容量与总部下放清单核验。任务链路为批次索引→规则判定→配比/价带核算→动线分配→下放核验→经营测算→勾稽闭合。

meta 说明：本题为 wave_66 T5 P2，`skill_desc/roles/ability_options` 留空，`ability` 使用占位串，`ability_pick=[]`，`meta_hit=false`。领题后按平台实际能力选项回填 `tmp/form_extra.json`；平台能力选项数量/顺序以领取时为准。

## 关键数字（tmp/stats.json 实算）

- SKU 池：{POOL_TOTAL} 个（8 品类）；入选 {len(sel)} 个、剔除 {POOL_TOTAL - len(sel)} 个；例外纳入 {len(exceptions)} 个。
- 品类配比：缺口 {cat_gap} 个、超额 {cat_over} 个、达标 {cat_ok} 个；偏差最大 {max_dev:.2f}pp。
- 定价带：结构偏差 {band_dev} 项；动线：预警 {zone_warn} 个、超容 0 个、总体利用率 {pct6_percent(len(sel), sum(ZONE_CAP.values()))}。
- 下放清单 {len(mand_rows)} 个全入选；例外动线调整 {zone_adj} 个。
- 经营测算：月销量 {sum(s['qty'] for s in sel)} 件、月销售额 {fmt_wan(fin['sales'])} 万元、月毛利额 {fmt_wan(fin['gross'])} 万元、月成本额 {fmt_wan(fin['cost'])} 万元；勾稽差 0.00。
- 交付物公式：{len(expected_cache)} 个公式单元格，OOXML 缓存值回读零误差。

## 产物清单

- `attachments/`（5）：附件01_门店开业筹备批次总账.xlsx、附件02_标准店商品配置规范.xlsx、附件03_总部SKU主数据台账.xlsx、附件04_门店履约与陈列证据台账.xlsx、附件05_总部下放清单与动线规范.xlsx
- `deliverables/`（1）：{deliverable_name}（7 表，真实 Excel 公式+OOXML 缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94 行=70 rubric+24 其他）
- `attempt_input/`：不创建
'''
open(os.path.join(PKG, "TASK.md"), "w", encoding="utf-8").write(task_md)

doc_md = f'''---
title: 配置门店商品范围 题目档案
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 配置门店商品范围

## 基本信息

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 门店开业筹备工作流 |
| 三级Skill | 配置门店商品范围 |
| 对应岗位 | 待领取后回填（P2，meta_hit=false） |
| 场景 | {ENTITY} {STORE_NAME} 标准店全品类配置：从总部 SKU 池 {POOL_TOTAL} 个中按六项规则圈定入选 {len(sel)} 个，核算 8 品类配比、三段定价带、五区陈列动线与 24 个下放 SKU，输出可审计 Excel 配置方案 |
| 状态 | 待领取（答案包已生成） |
| 提交通道 | Xpert mark-v3 表单（豆包区实测回填 → 暂存 → 提交 → 「已完成全部题目」验证） |

## 作答配置

- 能力选择：待领题后按平台技能能力选项勾选（spec-pending）；平台能力选项数量/顺序以领取时为准。
- meta_hit=false：`skill_desc/roles/ability_options` 留空，`ability` 使用占位串，`ability_pick=[]`。领题后按平台实际能力选项回填。
- 难度：高；联网：否；联网时限：否。
- Rubric：10 条（rubrics10 为加分项，见 answer.json 评分标准分组）。

## 场景区隔

- 本题是**标准型门店全品类商品配置**（SKU 池 480 → 入选约 390，8 品类全覆盖），与同 s3 的社区精选店（SKU 精简+高周转筛选+小包装适配+缺口分析）和季节主题店（节庆/季节 SKU 组合+生命周期+撤场计划）题型不同：本题强调全品类配比、三段定价带、五区动线容量与总部下放核验，不做 SKU 精简或生命周期管理。
- 与「验证门店系统链路」P2 题无关：本题是商品范围配置，不涉及 POS/库存/会员/支付联调。
- 六项入选规则为合取关系，恰压线按闭区间判达标；总部下放 SKU 一票入选，规则失败记例外纳入，指定动线优先。

## 关键数字（tmp/stats.json 实算）

- SKU 池：{POOL_TOTAL} 个（8 品类）；入选 {len(sel)} 个、剔除 {POOL_TOTAL - len(sel)} 个；例外纳入 {len(exceptions)} 个。
- 品类配比：目标数合计 {len(sel)}；缺口 {cat_gap}、超额 {cat_over}、达标 {cat_ok}；偏差最大 {max_dev:.2f}pp。
- 定价带：24 个品类×价带组合，结构偏差 {band_dev} 项。
- 动线：引流 {zone_cnt['入口引流区']}、端架 {zone_cnt['端架主题区']}、收银 {zone_cnt['收银区']}、主通道A {zone_cnt['主通道A区']}、主通道B {zone_cnt['主通道B区']}；预警 {zone_warn}、超容 0；例外动线调整 {zone_adj}。
- 下放清单 {len(mand_rows)} 个全入选；覆盖率 {pct6_percent(len(mand_rows), len(mand_rows))}。
- 经营测算：月销量 {sum(s['qty'] for s in sel)} 件；月销售额 {fmt_wan(fin['sales'])} 万元、月毛利额 {fmt_wan(fin['gross'])} 万元、月成本额 {fmt_wan(fin['cost'])} 万元；勾稽差 0.00。
- 剔除原因：状态 {reason_cnt['状态']}、履约 {reason_cnt['履约']}、季节 {reason_cnt['季节']}、毛利 {reason_cnt['毛利']}、价格 {reason_cnt['价格']}、周转 {reason_cnt['周转']}。
- 公式质量：交付物 {len(expected_cache)} 个公式单元格，OOXML 缓存值回读零误差。

## 产物清单

| 目录 | 文件 |
|---|---|
| `attachments/` | 附件01_门店开业筹备批次总账.xlsx, 附件02_标准店商品配置规范.xlsx, 附件03_总部SKU主数据台账.xlsx, 附件04_门店履约与陈列证据台账.xlsx, 附件05_总部下放清单与动线规范.xlsx |
| `deliverables/`（GT） | {deliverable_name}（7 表：配置结论总览/SKU选品与配置明细/品类配比与缺口分析/定价带结构核验/陈列动线分配/总部下放清单核验/配置报告与后续动作，含真实 Excel 公式与 OOXML 缓存值） |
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
# 十、禁用词扫描与 stats.json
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
    tid=TID, entity=ENTITY, legal_entity=LEGAL_ENTITY, store_code=STORE_CODE,
    store_name=STORE_NAME, generated_date=TODAY,
    open_date=OPEN_DATE.isoformat(), open_season=OPEN_SEASON,
    plan_freeze=PLAN_FREEZE.isoformat(), display_confirm=DISPLAY_CONFIRM.isoformat(),
    report_date=REPORT_DATE.isoformat(),
    scenario="标准型门店全品类商品范围配置：SKU圈定+品类配比+定价带+陈列动线+总部下放清单",
    store=dict(area_sqm=380, target_sku_range=[SKU_MIN, SKU_MAX], staff=12),
    pool=dict(total=POOL_TOTAL, categories=len(CATS),
              per_category={c[0]: cat_pool[c[0]] for c in CATS}),
    selection=dict(
        selected=len(sel), excluded=POOL_TOTAL - len(sel),
        rule_excluded=POOL_TOTAL - len(sel) + len(exceptions),
        exceptions=len(exceptions),
        exception_ids=[s["sku_id"] for s in exceptions],
        selected_rate=pct6_ratio(len(sel), POOL_TOTAL),
        excluded_rate=pct6_ratio(POOL_TOTAL - len(sel), POOL_TOTAL),
        in_target_range=SKU_MIN <= len(sel) <= SKU_MAX,
        reason_counts=dict(reason_cnt),
        per_category_selected={c[0]: cat_sel[c[0]] for c in CATS},
        per_category_targets=cat_target,
    ),
    category_ratio=dict(
        gaps=[c[1] for c in CATS if round(float((D(cat_sel[c[0]]) / D(len(sel)) - c[2]) * 100), 2) < -2],
        overs=[c[1] for c in CATS if round(float((D(cat_sel[c[0]]) / D(len(sel)) - c[2]) * 100), 2) > 2],
        ok=[c[1] for c in CATS if abs(round(float((D(cat_sel[c[0]]) / D(len(sel)) - c[2]) * 100), 2)) <= 2],
        gap_count=cat_gap, over_count=cat_over, ok_count=cat_ok,
        max_abs_dev_pp=max_dev,
        share_sum_6dp=share_sum, share_residue=round(share_sum - 1, 6),
    ),
    price_band=dict(
        band_names=BAND_NAMES, combos=len(CATS) * 3,
        deviation_items=band_dev, deviation_cells=band_dev_names,
        per_category={c[0]: {bn: band_cnt[(c[0], bn)] for bn in BAND_NAMES} for c in CATS},
        targets={c[0]: band_target[c[0]] for c in CATS},
    ),
    zones=dict(
        order=ZONES, capacities=ZONE_CAP,
        counts={z: zone_cnt[z] for z in ZONES},
        utilization={z: pct6_ratio(zone_cnt[z], ZONE_CAP[z]) for z in ZONES},
        warning_zones=[z for z in ZONES if zone_cnt[z] / ZONE_CAP[z] >= 0.9],
        over_capacity=[z for z in ZONES if zone_cnt[z] > ZONE_CAP[z]],
        total_capacity=sum(ZONE_CAP.values()), total_actual=len(sel),
        overall_utilization=pct6_ratio(len(sel), sum(ZONE_CAP.values())),
        zone_adjustments=zone_adj,
    ),
    mandate=dict(
        total=len(mand_rows), covered=len(mand_rows),
        coverage_rate=pct6_percent(len(mand_rows), len(mand_rows)),
        exceptions_included=mand_exc, zone_adjustments=zone_adj,
    ),
    financial=dict(
        monthly_qty=sum(s["qty"] for s in sel),
        monthly_sales=float(fin["sales"]), monthly_gross=float(fin["gross"]),
        monthly_cost=float(fin["cost"]),
        gross_plus_cost_minus_sales=float(q2(fin["gross"] + fin["cost"] - fin["sales"])),
        sales_wan=float(q2(fin["sales"] / D(10000))),
        gross_wan=float(q2(fin["gross"] / D(10000))),
        cost_wan=float(q2(fin["cost"] / D(10000))),
    ),
    boundary_cases=dict(
        turn_equals_max="周转=品类上限判达标（闭区间）",
        price_equals_floor_cap="价格=品类上下限判带内",
        price_equals_b1="价格=低价带上限归主流带",
        season_equals_open="季节=春季款匹配2026-03春季开业",
        mandate_rule_fail="下放SKU规则失败记例外纳入",
        mandate_zone_override="下放指定动线优先于标准规则记例外调整",
    ),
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
        sku_id=s["sku_id"], cat=s["cat_name"], sub=s["sub"], brand=s["brand"],
        price=float(s["price"]), supply=float(s["supply"]), margin=float(s["margin"]),
        turn=s["turn"], season=s["season"], status=s["status"], fulfill=s["fulfill"],
        mandate=s["mandate"], final_in=s["final_in"], exception=s["exception"],
        fail_reason=s["fail_reason"], fail_text=s["fail_text"], band=s["band"],
        final_zone=s["final_zone"], qty=s["qty"],
        sales=float(s["sales_amt"]), gross=float(s["gross_amt"]), cost=float(s["cost_amt"]),
    ) for s in skus],
    assertions=dict(
        pool_is_480=len(skus) == POOL_TOTAL,
        selected_in_range=SKU_MIN <= len(sel) <= SKU_MAX,
        selected_closure=len(sel) == POOL_TOTAL - sum(FAIL_COUNTS),
        exceptions_are_mandate=all(s["mandate"] == "是" for s in exceptions),
        exceptions_count= len(exceptions) == 2,
        cat_selected_closure=sum(cat_sel.values()) == len(sel),
        cat_target_closure=sum(cat_target.values()) == len(sel),
        band_target_closure=all(sum(band_target[c[0]].values()) == cat_sel[c[0]] for c in CATS),
        band_count_closure=sum(band_cnt.values()) == len(sel),
        zone_count_closure=sum(zone_cnt.values()) == len(sel),
        zone_within_capacity=all(zone_cnt[z] <= ZONE_CAP[z] for z in ZONES),
        mandate_all_covered=all(s["final_in"] == "入选" for s in mand_skus),
        single_fail_reason=all(sum([s["status"] not in ("在售", "主推"),
                                    s["fulfill"] not in ("门店直配", "中心仓配送"),
                                    s["season"] not in ("全年款", "春季款"),
                                    s["margin"] < s["thr"],
                                    not (s["floor"] <= s["price"] <= s["cap"]),
                                    s["turn"] > s["tmax"]]) <= 1 for s in skus),
        financial_closure=q2(fin["gross"] + fin["cost"]) == fin["sales"],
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
    "pool": len(skus), "selected": len(sel), "excluded": POOL_TOTAL - len(sel),
    "exceptions": [s["sku_id"] for s in exceptions],
    "cat_gaps": cat_gap, "cat_over": cat_over, "cat_ok": cat_ok,
    "band_dev": band_dev, "zone_warn": zone_warn,
    "zones": dict(zone_cnt), "financial": {k: float(v) for k, v in fin.items()},
    "formulas": len(expected_cache),
}, ensure_ascii=False, sort_keys=True))
print("files:", sorted(os.listdir(ATT)), "|", sorted(os.listdir(DEL)))

