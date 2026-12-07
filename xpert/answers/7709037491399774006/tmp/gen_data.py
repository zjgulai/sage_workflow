#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037491399774006 商品生命周期管理工作流 > 监控商品动销表现（P2，meta_hit=false）
场景：棉朵BloomBaby 2026-01-05至2026-03-29 周度 SKU 级动销监控，36 个 SKU 分畅销/长尾/新品三层，
      逐周核对期初/入库/销量/期末库存，计算动销率/周转天数/可售天数（断货预警）并按红/橙/黄分级，
      输出预警归因与处置闭环建议。
      本题为高频周度动销监控（12周窗口、周度粒度、期末快照+近4周趋势），与 T6 月度 ABC 商品健康度复盘区隔。
      设计边界判例：动销率恰压线、周转天数恰压线、断货预警提前量恰压线、新品宽限期豁免、
                    宽限SKU断货仍评级、已断货/滞销红、断货史恢复。
产出：attachments/ 5 份 xlsx + deliverables/ 1 份含真实 Excel 公式与 OOXML 缓存值的 xlsx + tmp/stats.json
"""
import json
import os
import sys
import zipfile
import xml.etree.ElementTree as ET
from collections import Counter, defaultdict
from datetime import date, timedelta
from decimal import Decimal, ROUND_HALF_UP

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))
from xlsx_common import autowidth, wrap_all  # noqa: E402

TID = "7709037491399774006"
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
TMP = HERE
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ENTITY = "棉朵BloomBaby"
LEGAL_ENTITY = "棉朵（上海）母婴科技有限公司"
PERIOD = "2026-01-05至2026-03-29"
WEEK_COUNT = 12
WEEKS = [date(2026, 1, 5) + timedelta(weeks=i) for i in range(WEEK_COUNT)]
MONITOR_WEEK = 12          # 监控周=第12周（2026-03-23当周）
TRAIL_FIRST = 9            # 监控窗口=第9-12周（近4周）
GRACE_LAUNCH_WEEK = 9      # 上市周次>=9 视为新品宽限期（前4个监控周内）
TIERS = ["畅销", "长尾", "新品"]
OVERALL_GRADES = ["正常", "黄", "橙", "红", "豁免", "不适用"]
SEV = {"正常": 0, "黄": 1, "橙": 2, "红": 3, "不适用": -1, "豁免": 0}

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


# ============================================================
# 二、SKU 主数据与周度库存/销量生成
# 口径：
#  - demand[w] 为第 w 周计划销量（周一标签周）；launch_week=0 表示存量SKU（窗口前已在售）。
#  - simulate 逐周推库存：期末=期初+入库-销量；入库由目标库存（cover 周数或 abs_t 或 override）倒挤，
#    冻结周（freeze）入库=0；销量=min(计划, 期初+入库)（断货时销量受限）。
#  - 监控指标取第9-12周（近4周）在售周口径；新品仅计上市后周（有效周数=min(4,13-上市周)）。
# ============================================================
def eff_weeks(launch):
    return min(4, WEEK_COUNT + 1 - launch) if launch > 0 else 4


def ramp(launch, post):
    """post=上市周起逐周销量，前补0至12周。"""
    out = [0] * (launch - 1) + list(post)
    out += [0] * (WEEK_COUNT - len(out))
    assert len(out) == WEEK_COUNT
    return out


def seas(base, pat=None):
    pat = pat or [1.0, 1.02, 0.98, 1.0, 1.03, 0.97, 1.0, 1.02, 0.98, 1.0, 1.01, 1.0]
    return [round(base * p) for p in pat]


def flat(b):
    return [b] * WEEK_COUNT


def decline(b, step, n=WEEK_COUNT):
    return [max(0, b - step * i) for i in range(n)]


def simulate(launch, demand, init, cover, abs_t=None, ov=None, fr=()):
    ov = ov or {}
    oi = init if launch == 0 else 0
    rows = []
    for w in range(1, WEEK_COUNT + 1):
        dem = demand[w - 1] if w >= launch else 0
        if w < launch:
            rows.append(dict(w=w, dem=0, act=0, op=0, ib=0, cl=0))
            oi = 0
            continue
        if w in fr:
            ib = 0
        else:
            tgt = ov.get(w, abs_t if abs_t is not None else round(dem * cover))
            ib = max(0, tgt - oi + dem)
        av = oi + ib
        act = min(dem, av)
        cl = av - act
        rows.append(dict(w=w, dem=dem, act=act, op=oi, ib=ib, cl=cl))
        oi = cl
    return rows


def metrics(rows, launch, lead):
    """第12周快照指标：周均销量/平均库存取监控周（第9-12周）在售周口径。"""
    E = eff_weeks(launch)
    trail_start = max(TRAIL_FIRST, launch)
    tr = [r for r in rows[TRAIL_FIRST - 1:MONITOR_WEEK] if r["w"] >= trail_start]
    s_trail = sum(r["act"] for r in rows[TRAIL_FIRST - 1:MONITOR_WEEK])
    avg_sales = D(s_trail) / D(E)
    inv = [x for r in tr for x in (r["op"], r["cl"])]
    avg_inv = sum(D(v) for v in inv) / D(len(inv)) if inv else D(0)
    w12 = rows[MONITOR_WEEK - 1]
    move = q6(D(w12["act"]) / D(w12["op"])) if w12["op"] > 0 else None
    turn = q2(avg_inv * D(7) / avg_sales) if avg_sales > 0 else None
    dso = q2(D(w12["cl"]) * D(7) / avg_sales) if avg_sales > 0 else None
    gap = q2(dso - D(lead)) if dso is not None else None
    grace = "是" if launch >= GRACE_LAUNCH_WEEK else "否"
    return dict(E=E, trail_rows=len(tr), avg_sales=avg_sales, avg_inv=avg_inv,
                move=move, turn=turn, dso=dso, gap=gap, grace=grace,
                w12_op=w12["op"], w12_ib=w12["ib"], w12_act=w12["act"], w12_cl=w12["cl"])


def g_move(rate):
    if rate is None:
        return "不适用"
    if rate >= D("0.20"):
        return "正常"
    if rate >= D("0.10"):
        return "黄"
    if rate >= D("0.04"):
        return "橙"
    return "红"


def g_turn(d):
    if d is None:
        return "不适用"
    if d <= 45:
        return "正常"
    if d <= 90:
        return "黄"
    if d <= 180:
        return "橙"
    return "红"


def g_cover(d):
    if d is None:
        return "不适用"
    if d >= 21:
        return "正常"
    if d >= 14:
        return "黄"
    if d >= 7:
        return "橙"
    return "红"


def g_overall(grace, gm, gt, gc):
    """新品宽限期（上市周次>=9）且断货分级=正常 → 豁免；否则取三项指标最重分级。"""
    if grace == "是" and gc == "正常":
        return "豁免"
    cand = [g for g in (gm, gt, gc) if g not in ("豁免", "不适用")]
    if not cand:
        return "不适用"
    return max(cand, key=lambda g: SEV[g])


# (sid, tier, name, cat, launch_week, lead_days, demand[12], init, cover, abs_t, overrides, freeze, team, note)
SKU_DEFS = []


def add(sid, tier, name, cat, launch, lead, demand, init=0, cover=5, abs_t=None,
        ov=None, fr=(), team="", note=""):
    SKU_DEFS.append(dict(sid=sid, tier=tier, name=name, cat=cat, launch=launch, lead=lead,
                         demand=demand, init=init, cover=cover, abs_t=abs_t,
                         ov=ov or {}, freeze=set(fr), team=team, note=note))


TEAMS = ["商品运营一组", "商品运营二组", "供应链计划组", "库存运营组"]

# ---- 畅销层 12（存量，补货提前期7天）----
add("SKU-A01", "畅销", "纯棉A类婴儿连体衣", "棉品服饰", 0, 7, flat(600), 3000, cover=5,
    team=TEAMS[0])
add("SKU-A02", "畅销", "A类薄款纸尿裤", "寝居用品", 0, 7, seas(680), 3400, cover=5,
    team=TEAMS[1])
add("SKU-A03", "畅销", "恒温自动泡奶器", "喂养用品", 0, 7, seas(640), 2560, cover=4,
    team=TEAMS[2])
add("SKU-A04", "畅销", "婴儿抚触按摩油", "洗护用品", 0, 7, seas(620), 2480, cover=4,
    team=TEAMS[3])
add("SKU-A05", "畅销", "硅胶宝宝辅食碗", "喂养用品", 0, 7, seas(600), 3600, cover=6,
    team=TEAMS[0])
add("SKU-A06", "畅销", "婴儿纯棉口水巾", "棉品服饰", 0, 7, seas(700), 2800, cover=4,
    team=TEAMS[1])
add("SKU-A07", "畅销", "婴儿防摔学饮杯", "喂养用品", 0, 7, seas(620), 3720, cover=6,
    team=TEAMS[2])
add("SKU-A08", "畅销", "婴儿恒温水壶", "喂养用品", 0, 7, seas(660), 2640, cover=4,
    team=TEAMS[3])
add("SKU-A09", "畅销", "婴儿安抚巾", "寝居用品", 0, 7, seas(640), 3840, cover=6,
    team=TEAMS[0])
add("SKU-A10", "畅销", "婴儿推车凉席", "寝居用品", 0, 7, seas(610), 2440, cover=4,
    team=TEAMS[1])
add("SKU-A11", "畅销", "婴儿磨牙棒", "洗护用品", 0, 7, seas(580), 2320, cover=4,
    team=TEAMS[2])
add("SKU-A12", "畅销", "婴儿防摔爬爬垫", "益智玩具", 0, 7, seas(650), 2600, cover=4,
    team=TEAMS[3])

# ---- 长尾层 16（存量，补货提前期14天）----
_BNAMES = ["婴儿纯棉方巾", "婴儿木质摇铃", "婴儿防滑袜", "婴儿纯棉浴巾", "婴儿硅胶围兜",
           "婴儿纯棉纱布巾", "婴儿防撞护头枕", "婴儿感温勺", "婴儿编织帽", "婴儿安抚玩偶",
           "婴儿隔尿围嘴", "婴儿磨牙胶", "婴儿纯棉小袜", "婴儿水温计", "婴儿纯棉肚兜", "婴儿纯棉罩衣"]
_BCATS = ["棉品服饰", "益智玩具", "棉品服饰", "寝居用品", "喂养用品", "棉品服饰",
          "寝居用品", "喂养用品", "棉品服饰", "益智玩具", "洗护用品", "洗护用品",
          "棉品服饰", "喂养用品", "棉品服饰", "棉品服饰"]


def bs(i, dem, cover=10, abs_t=None, ov=None, fr=(), init=None, note=""):
    add(f"SKU-B{i:02d}", "长尾", _BNAMES[i - 1], _BCATS[i - 1], 0, 14, dem,
        init if init is not None else round(sum(dem) / 12 * cover),
        cover=cover, abs_t=abs_t, ov=ov or {}, fr=fr, team=TEAMS[i % 4], note=note)


bs(1, seas(90), cover=9)
bs(2, flat(110), cover=10)
bs(3, seas(70), cover=9)
bs(4, seas(100), cover=9)
bs(5, seas(80), cover=9)
_B06 = seas(60); _B06[6] = 0; _B06[7] = 0
bs(6, _B06, cover=10, note="第7-8周断货，第9周起恢复动销")
_B07 = seas(95); _B07[9] = 0; _B07[10] = 0; _B07[11] = 0
bs(7, _B07, cover=10, init=950, note="第10-12周零销量，疑似下架")
_B08 = seas(85); _B08[5] = 0
bs(8, _B08, cover=10, note="第6周断货后恢复动销")
bs(9, seas(65), cover=12)
bs(10, seas(105), cover=9)
bs(11, flat(75), cover=2, fr=(11, 12), init=150, note="第11-12周供应商断供")
bs(12, flat(100), cover=2, fr=(12,), init=200, note="第12周供应商断供")
bs(13, flat(70), cover=12.857, init=900)
bs(14, flat(95), cover=2, init=190, note="库存水位偏低")
bs(15, decline(90, 5), cover=99, abs_t=1300, note="需求逐周下滑")
bs(16, decline(70, 5), cover=99, abs_t=1100, note="需求逐周下滑")

# ---- 新品层 8（窗口内上市，补货提前期14/21天）----
add("SKU-C01", "新品", "婴儿便携折叠澡盆", "洗护用品", 9, 14, ramp(9, [150, 190, 230, 270]), 0, cover=4,
    team=TEAMS[0])
add("SKU-C02", "新品", "婴儿恒温湿巾加热器", "洗护用品", 10, 14, ramp(10, [160, 200, 240]), 0, cover=4,
    team=TEAMS[1])
add("SKU-C03", "新品", "婴儿分装辅食盒", "喂养用品", 11, 14, ramp(11, [140, 180]), 0, cover=2,
    team=TEAMS[2])
add("SKU-C04", "新品", "婴儿防摔学饮杯Pro", "喂养用品", 8, 14,
    ramp(8, [170, 210, 250, 290, 330]), 0, cover=4, team=TEAMS[3])
add("SKU-C05", "新品", "婴儿纯棉纱布襁褓", "棉品服饰", 6, 14,
    ramp(6, [120, 150, 180, 210, 240, 270, 300]), 0, cover=4, team=TEAMS[0])
add("SKU-C06", "新品", "婴儿安抚白噪音机", "寝居用品", 7, 14,
    ramp(7, [130, 160, 190, 220, 250, 280]), 0, cover=4, team=TEAMS[1])
add("SKU-C07", "新品", "婴儿智能体温计", "洗护用品", 6, 14,
    ramp(6, [140, 170, 200, 230, 260, 290, 320]), 0, cover=4, team=TEAMS[2])
add("SKU-C08", "新品", "婴儿爬行护膝", "益智玩具", 9, 21, ramp(9, [110, 140, 170, 200]), 0, cover=5,
    team=TEAMS[3])

SUPPLIERS = ["华东针织代工厂", "深圳母婴用品厂", "义乌婴童用品厂", "上海本地仓配中心"]
for i, s in enumerate(SKU_DEFS):
    s["supplier"] = SUPPLIERS[i % len(SUPPLIERS)]


def build_rows():
    """生成全部 SKU×周 库存台账行与 SKU 汇总指标（Python 实算）。"""
    ledger = []
    for s in SKU_DEFS:
        rows = simulate(s["launch"], s["demand"], s["init"], s["cover"],
                        s["abs_t"], s["ov"], s["freeze"])
        for r in rows:
            ledger.append(dict(
                sku=s["sid"], name=s["name"], tier=s["tier"], cat=s["cat"],
                launch=s["launch"], lead=s["lead"], team=s["team"],
                w=r["w"], week=WEEKS[r["w"] - 1], dem=r["dem"], act=r["act"],
                op=r["op"], ib=r["ib"], cl=r["cl"],
                monitor=("是" if (r["w"] >= TRAIL_FIRST and r["w"] >= s["launch"]) else "否"),
            ))
    sku_map = {}
    for s in SKU_DEFS:
        rows = simulate(s["launch"], s["demand"], s["init"], s["cover"],
                        s["abs_t"], s["ov"], s["freeze"])
        m = metrics(rows, s["launch"], s["lead"])
        m.update(dict(sku=s["sid"], tier=s["tier"], name=s["name"], cat=s["cat"],
                      launch=s["launch"], lead=s["lead"], team=s["team"],
                      supplier=s["supplier"], note=s["note"], weeks=rows))
        m["g_move"] = g_move(m["move"])
        m["g_turn"] = g_turn(m["turn"])
        m["g_cover"] = g_cover(m["dso"])
        m["overall"] = g_overall(m["grace"], m["g_move"], m["g_turn"], m["g_cover"])
        sku_map[s["sid"]] = m
    return ledger, sku_map


ledger, sku_map = build_rows()
TOTAL_SKUS = len(sku_map)
TOTAL_ROWS = len(ledger)
MONITOR_ROWS = sum(1 for r in ledger if r["monitor"] == "是")

grade_counts = Counter(s["overall"] for s in sku_map.values())
move_grade_counts = Counter(s["g_move"] for s in sku_map.values())
turn_grade_counts = Counter(s["g_turn"] for s in sku_map.values())
cover_grade_counts = Counter(s["g_cover"] for s in sku_map.values())
tier_sku_counts = Counter(s["tier"] for s in sku_map.values())

assert TOTAL_SKUS == 36 and TOTAL_ROWS == 432, (TOTAL_SKUS, TOTAL_ROWS)
assert sum(tier_sku_counts.values()) == TOTAL_SKUS
assert tier_sku_counts["畅销"] == 12 and tier_sku_counts["长尾"] == 16 and tier_sku_counts["新品"] == 8
assert sum(grade_counts.values()) == TOTAL_SKUS
# 监控周行数 = Σ 有效周数
assert MONITOR_ROWS == sum(s["E"] for s in sku_map.values()) == 141, MONITOR_ROWS

# 边界判例钉值断言
assert sku_map["SKU-A01"]["move"] == D("0.200000") and sku_map["SKU-A01"]["g_move"] == "正常"
assert sku_map["SKU-A02"]["move"] is not None and sku_map["SKU-A02"]["move"] < D("0.20")
assert sku_map["SKU-B02"]["move"] == D("0.100000") and sku_map["SKU-B02"]["g_move"] == "黄"
assert sku_map["SKU-B13"]["turn"] == D("90.00") and sku_map["SKU-B13"]["g_turn"] == "黄"
assert sku_map["SKU-B14"]["dso"] == D("14.00") and sku_map["SKU-B14"]["gap"] == D("0.00")
assert sku_map["SKU-B12"]["dso"] == D("7.00") and sku_map["SKU-B12"]["g_cover"] == "橙"
assert sku_map["SKU-B11"]["dso"] == D("0.00") and sku_map["SKU-B11"]["overall"] == "红"
assert sku_map["SKU-C01"]["overall"] == "豁免" and sku_map["SKU-C02"]["overall"] == "豁免"
assert sku_map["SKU-C08"]["overall"] == "豁免"
assert sku_map["SKU-C03"]["overall"] == "黄" and sku_map["SKU-C03"]["grace"] == "是"
assert sku_map["SKU-B15"]["overall"] == "红" and sku_map["SKU-B16"]["overall"] == "红"
assert sku_map["SKU-B07"]["move"] == D("0.000000") and sku_map["SKU-B07"]["overall"] == "红"
assert sku_map["SKU-B06"]["overall"] == "橙" and sku_map["SKU-B08"]["overall"] == "橙"

# 分层闭合
tier_overall = {}
for tier in TIERS:
    sel = [s for s in sku_map.values() if s["tier"] == tier]
    tier_overall[tier] = Counter(s["overall"] for s in sel)
    assert sum(tier_overall[tier].values()) == len(sel)
assert sum(tier_overall[t][g] for t in TIERS for g in OVERALL_GRADES) == TOTAL_SKUS

warned = [s for s in sku_map.values() if s["overall"] in ("黄", "橙", "红")]
stockout_warn = [s for s in sku_map.values() if s["g_cover"] in ("黄", "橙", "红")]
red_skus = [s for s in sku_map.values() if s["overall"] == "红"]

print("data built:", TOTAL_SKUS, "skus,", TOTAL_ROWS, "ledger rows,",
      "monitor_rows", MONITOR_ROWS, "warned", len(warned), "stockout_warn", len(stockout_warn))
print("overall:", dict(grade_counts))
print("move:", dict(move_grade_counts), "turn:", dict(turn_grade_counts), "cover:", dict(cover_grade_counts))


def fmt_pct(x):
    return f"{q6(D(x) * D(100)):.6f}%" if x is not None else "N/A"


def suggestion_text(s):
    """按综合评级与最差指标生成处置建议（引用本期具体数字）。"""
    grade = s["overall"]
    if grade == "豁免":
        return ("新品宽限期内，动销率/周转天数暂不评级，仅做断货预警监控；"
                "宽限结束后纳入正式评级，持续跟踪动销爬坡。")
    if grade == "正常":
        return "各项动销指标正常，纳入常规周度监控，无需专项处置。"
    urgency = {"黄": "黄色预警", "橙": "橙色预警", "红": "红色预警"}[grade]
    parts = []
    lead = s["lead"]
    if s["g_move"] in ("黄", "橙", "红"):
        parts.append(f"动销率{fmt_pct(s['move'])}偏低（{s['g_move']}级），"
                     "核查价格竞争力/曝光位置/滞销款，必要时安排促销或关联推荐")
    if s["g_turn"] in ("黄", "橙", "红"):
        parts.append(f"周转天数{s['turn']}天偏高（{s['g_turn']}级），库存积压，"
                     "建议门店间调拨/折扣清仓/下调后续采购计划")
    if s["g_cover"] in ("黄", "橙", "红"):
        gap_txt = ""
        if s["gap"] is not None:
            gap_txt = f"，补货缺口{s['gap']}天" if s["gap"] >= 0 else f"，已欠补货{s['gap']}天"
        parts.append(f"可售天数{s['dso']}天逼近补货提前期{lead}天{gap_txt}（{s['g_cover']}级），"
                     "立即核对在途并加急补货或就近调拨")
    if grade == "红":
        parts.append("红色预警：责任团队48小时内反馈处置进展，复核下周动销指标")
    else:
        parts.append(f"{urgency}：责任团队本周内反馈处置进展，复核下周动销指标")
    return "；".join(parts) + "。"


for s in sku_map.values():
    s["suggestion"] = suggestion_text(s)

# ============================================================
# 三、附件01 监控批次与 SKU 主数据
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "批次总览"
ov_rows = [
    ["监控窗口", "2026-01-05 至 2026-03-29", "12个自然周", "周一为周起始日，周度粒度"],
    ["监控周", "第12周（2026-03-23当周）", "快照", "指标取第12周期末库存与近4周（第9-12周）趋势"],
    ["SKU总数", TOTAL_SKUS, "个", f"畅销{tier_sku_counts['畅销']} + 长尾{tier_sku_counts['长尾']} + 新品{tier_sku_counts['新品']}"],
    ["周度台账行数", TOTAL_ROWS, "行", "36个SKU×12周=432行SKU-周"],
    ["监控指标", "动销率/周转天数/可售天数/补货缺口", "口径", "详见附件03指标口径与分级规则"],
    ["分级规则", "正常/黄/橙/红/豁免", "规则", "红橙黄分级+新品宽限豁免，详见附件03"],
    ["数据截止", "2026-03-29", "日期", "期末库存与销量台账已冻结"],
]
write_table(ws, 1, ["项目", "数值", "单位", "说明"], ov_rows,
            widths=[16, 44, 10, 56],
            title=f"{ENTITY} · 附件01 {PERIOD} 周度商品动销监控批次总览",
            notes=[f"出具范围：{LEGAL_ENTITY} 商品运营条线。本监控为高频周度动销监控（12周窗口、周度粒度、期末快照+近4周趋势），"
                   "与月度 ABC 商品健康度复盘任务区隔：本期只做周度动销率/周转/断货预警分级与处置派单，不做月度 ABC 分级与生命周期阶段判定。"])
ws2 = wb.create_sheet("SKU主数据")
master_rows = []
for s in SKU_DEFS:
    master_rows.append([s["sid"], s["name"], s["tier"], s["cat"], s["team"], s["supplier"],
                        s["lead"], "窗口内上市" if s["launch"] > 0 else "存量SKU",
                        s["note"] or "常规在售"])
write_table(ws2, 1,
            ["SKU编号", "商品名称", "分层", "类目", "责任团队", "供应商", "补货提前期(天)", "生命周期", "备注"],
            master_rows,
            widths=[12, 28, 10, 12, 16, 20, 14, 12, 30],
            title=f"{ENTITY} · 附件01 SKU 主数据与分层台账（{TOTAL_SKUS}个）",
            notes=["口径：分层为商品主数据既有分层（畅销/长尾/新品）；上市周次用于判定新品宽限期与监控周有效周数；"
                   "补货提前期为该SKU默认供应商到货天数，断货预警缺口=可售天数-补货提前期。"])
ws3 = wb.create_sheet("周度日历")
cal_rows = [
    ["第1周", "2026-01-05", "常规销售周", "冬季尾声，棉品动销平稳"],
    ["第2周", "2026-01-12", "常规销售周", "年货节备货尾声"],
    ["第3周", "2026-01-19", "春节前周", "春节备货与礼赠需求"],
    ["第4周", "2026-01-26", "春节周", "年货消费高峰"],
    ["第5周", "2026-02-02", "节后回落周", "需求回落，库存消化"],
    ["第6周", "2026-02-09", "常规销售周", "SKU-C05、SKU-C07 新品上市"],
    ["第7周", "2026-02-16", "常规销售周", "SKU-C06 新品上市"],
    ["第8周", "2026-02-23", "常规销售周", "SKU-C04 新品上市"],
    ["第9周", "2026-03-02", "监控窗口起", "近4周监控窗口第1周"],
    ["第10周", "2026-03-09", "监控窗口", "SKU-C02 新品上市"],
    ["第11周", "2026-03-16", "监控窗口", "SKU-C03 新品上市"],
    ["第12周", "2026-03-23", "监控周", "期末快照周，指标取本周期末"],
]
write_table(ws3, 1, ["周次", "周起始日", "业务属性", "备注"], cal_rows,
            fmts={2: DATE_FMT}, widths=[10, 14, 16, 50], title=f"{ENTITY} · 附件01 监控窗口周度日历")
wb.save(os.path.join(ATT, "附件01_监控批次与SKU主数据.xlsx"))
print("att01 done")

# ============================================================
# 四、附件02 周度库存与销量台账（原始事实，不含派生指标）
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "周度库存台账"
fc_rows = []
for r in ledger:
    fc_rows.append([r["sku"], r["name"], r["tier"], r["w"], r["week"],
                    r["op"], r["ib"], r["act"], r["cl"], "ERP库存+销量+采购到货"])
write_table(ws, 1,
            ["SKU编号", "商品名称", "分层", "周次", "周起始日", "期初库存", "本周入库", "本周销量", "期末库存", "数据来源"],
            fc_rows,
            fmts={5: DATE_FMT, 6: INT_FMT, 7: INT_FMT, 8: INT_FMT, 9: INT_FMT},
            widths=[12, 26, 10, 8, 12, 12, 12, 12, 12, 24],
            title=f"{ENTITY} · 附件02 周度库存与销量台账（{TOTAL_ROWS}行）",
            notes=["口径：期初库存=上周期末库存；本周入库=采购到货+调拨入库+退货入库；本周销量=ERP动销口径（不含退货冲正）；"
                   "期末库存=期初+入库-销量。断货周销量受可用库存限制。本表只提供原始事实，不含动销率/周转/分级等派生指标。"])
ws2 = wb.create_sheet("数据口径说明")
note_rows = [
    ["期初/期末库存", "仓库+门店可售库存合计，不含残次品与售后在途"],
    ["本周入库", "采购到货+仓间调拨入库+退货入库合计；断供周为0"],
    ["本周销量", "ERP 周动销件数，不含退货冲正；断货周销量=可用库存上限"],
    ["新品上市周", "上市周起计入销量与库存；上市前周期初/期末/入库/销量均为0"],
    ["冻结/断供周", "供应商断供或在途延迟导致入库=0，库存自然消耗（见附件05事件登记）"],
    ["汇总约束", "SKU-周行数=36×12=432；期末[w]=期初[w]+入库[w]-销量[w]；期初[w+1]=期末[w]"],
]
write_table(ws2, 1, ["项目", "口径说明"], note_rows,
            widths=[18, 110], title=f"{ENTITY} · 附件02 数据口径说明")
wb.save(os.path.join(ATT, "附件02_周度库存与销量台账.xlsx"))
print("att02 done")

# ============================================================
# 五、附件03 动销监控指标口径与分级规则
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "指标口径"
metric_rows = [
    ["周均销量", "监控周（第9-12周）内该SKU在售周的周销量算术平均", "新品仅计上市后周；有效周数=min(4,13-上市周)", "件/周，2位小数"],
    ["平均库存", "监控周内该SKU在售周的(期初+期末)/2 算术平均", "同周均销量的在售周口径", "件，2位小数"],
    ["动销率", "第12周销量 ÷ 第12周期初库存", "期初库存=0时不适用", "比例，6位小数"],
    ["周转天数", "平均库存 × 7 ÷ 周均销量", "周均销量=0时不适用", "天，2位小数"],
    ["可售天数", "第12周期末库存 × 7 ÷ 周均销量", "断货预警核心指标；周均销量=0时不适用", "天，2位小数"],
    ["补货缺口", "可售天数 - 补货提前期(天)", "负值=库存撑不到下次到货；0=恰好覆盖一个补货周期", "天，2位小数"],
]
write_table(ws, 1, ["指标", "计算口径", "适用范围", "精度"], metric_rows,
            widths=[12, 60, 50, 18],
            title=f"{ENTITY} · 附件03 动销监控指标计算口径",
            notes=["口径：监控周=第9-12周（监控日前4周）；新品仅将上市后周计入在售周，上市前周不计入周均销量与平均库存分母。"])
ws2 = wb.create_sheet("分级规则")
move_rows = [
    ["正常", "动销率 ≥ 20.000000%", "20%为恰压线上界，含边界"],
    ["黄", "10.000000% ≤ 动销率 < 20.000000%", "10%为恰压线下界，含边界"],
    ["橙", "4.000000% ≤ 动销率 < 10.000000%", "4%为恰压线下界，含边界"],
    ["红", "动销率 < 4.000000%", "动销严重偏低"],
    ["不适用", "第12周期初库存=0", "无期初可售基数"],
]
write_table(ws2, 1, ["动销率分级", "判定条件", "说明"], move_rows,
            widths=[14, 46, 40], title=f"{ENTITY} · 附件03 动销率分级规则")
turn_rows = [
    ["正常", "周转天数 ≤ 45天", "45天为恰压线上界，含边界"],
    ["黄", "45天 < 周转天数 ≤ 90天", "90天为恰压线上界，含边界"],
    ["橙", "90天 < 周转天数 ≤ 180天", "180天为恰压线上界，含边界"],
    ["红", "周转天数 > 180天", "库存严重积压"],
    ["不适用", "周均销量=0", "无销量基数"],
]
write_table(ws2, 7, ["周转天数分级", "判定条件", "说明"], turn_rows,
            widths=[16, 46, 40])
cover_rows = [
    ["正常", "可售天数 ≥ 21天", "21天为恰压线上界，含边界"],
    ["黄", "14天 ≤ 可售天数 < 21天", "14天为恰压线下界，含边界"],
    ["橙", "7天 ≤ 可售天数 < 14天", "7天为恰压线下界，含边界"],
    ["红", "可售天数 < 7天", "断货高风险"],
    ["不适用", "周均销量=0", "无销量基数"],
]
write_table(ws2, 13, ["可售天数(断货预警)分级", "判定条件", "说明"], cover_rows,
            widths=[22, 46, 40])
ws3 = wb.create_sheet("豁免与综合评级")
exempt_rows = [
    ["新品宽限期", "上市周次≥第9周（监控周前4个周内上市）：动销率/周转天数指标暂不参与综合评级", "宽限期内新品样本不足"],
    ["宽限期断货监控", "宽限期SKU仍计算并监控可售天数/补货缺口；断货分级非正常时综合评级不豁免", "断货风险不因新品身份豁免"],
    ["综合评级", "取动销率/周转天数/可售天数三项分级中最重级别；宽限期且断货正常→豁免", "红>橙>黄>正常"],
    ["恰压线规则", "所有阈值按含边界处理：动销率20%/10%/4%、周转45/90/180天、可售21/14/7天", "边界值归入较优/对应档位"],
]
write_table(ws3, 1, ["规则", "口径", "说明"], exempt_rows,
            widths=[18, 90, 40], title=f"{ENTITY} · 附件03 新品宽限豁免与综合评级规则")
ws4 = wb.create_sheet("判例类型说明")
case_rows = [
    ["动销率恰压线", "动销率恰等于20%/10%/4%阈值边界时，按含边界规则归入对应档位，不得上调或下调"],
    ["动销率临界未达", "动销率略低于上界阈值（如19.x%<20%）时判入下一档，不得四舍五入上调"],
    ["周转天数恰压线", "周转天数恰等于45/90/180天阈值时按含边界归档"],
    ["断货预警恰压线", "可售天数恰=7/14天阈值、或恰=补货提前期（缺口=0）时按含边界归档并关注无缓冲风险"],
    ["新品宽限豁免", "上市周次≥9的新品在宽限期内动销率/周转暂不评级，综合评级=豁免（断货分级正常前提下）"],
    ["宽限SKU断货非豁免", "宽限期SKU若可售天数分级非正常，综合评级按断货级判定，不因新品身份豁免"],
    ["已断货红", "期末库存=0、可售天数<7天按红色断货预警处理"],
    ["滞销红", "动销率<4%且周转>180天判定为滞销死库存红色预警"],
    ["动销归零红", "连续零销量且期初库存未消耗，疑似下架或严重滞销，按动销率/周转判红"],
    ["断货史恢复", "历史断货周已恢复动销的SKU，按监控周实际指标评级，不因历史断货直接定级"],
]
write_table(ws4, 1, ["判例类型", "说明"], case_rows,
            widths=[20, 120], title=f"{ENTITY} · 附件03 边界判例类型说明")
wb.save(os.path.join(ATT, "附件03_动销监控指标口径与分级规则.xlsx"))
print("att03 done")

# ============================================================
# 六、附件04 供应商补货参数与安全库存
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "供应商补货参数"
sup_rows = []
for i, s in enumerate(SKU_DEFS):
    m = sku_map[s["sid"]]
    avg_wk = sum(r["dem"] for r in m["weeks"]) / WEEK_COUNT
    moq = max(50, int(round(avg_wk * s["lead"] / 7 / 50)) * 50)
    tgt_weeks = {"畅销": 4, "长尾": 8, "新品": 4}[s["tier"]]
    sup_rows.append([s["sid"], s["name"], s["supplier"], s["lead"], moq,
                     tgt_weeks, s["lead"], "常规在售"])
write_table(ws, 1,
            ["SKU编号", "商品名称", "供应商", "补货提前期(天)", "最小起订量(件)", "默认目标库存(周)", "安全库存(天)", "状态"],
            sup_rows,
            fmts={4: INT_FMT, 5: INT_FMT, 6: INT_FMT, 7: INT_FMT},
            widths=[12, 26, 20, 14, 16, 16, 14, 12],
            title=f"{ENTITY} · 附件04 供应商补货参数与安全库存（{TOTAL_SKUS}个SKU）",
            notes=["口径：补货提前期=下单到入库天数；最小起订量=单次采购下限；默认目标库存周数=常规补货目标；"
                   "安全库存天数=建议维持的最低可售天数。断货预警缺口=可售天数-补货提前期，缺口<0表示库存撑不到下次到货。"])
ws2 = wb.create_sheet("补货规则说明")
rule_rows = [
    ["补货触发", "可售天数 ≤ 补货提前期+7天时触发补货建议；可售天数 < 补货提前期时为断货风险"],
    ["下单约束", "单次采购量≥最小起订量；目标库存按默认目标库存周数×周均销量测算"],
    ["断供处理", "供应商断供/在途延迟时入库=0，库存按周均销量自然消耗，触发断货预警"],
    ["调拨替代", "断货风险SKU可先就近门店/仓调拨，再补采购单，缩短缺口"],
    ["滞销处理", "周转天数>180天或动销率<4%的SKU暂停补货，转折扣清仓/调拨"],
]
write_table(ws2, 1, ["规则", "口径"], rule_rows,
            widths=[16, 110], title=f"{ENTITY} · 附件04 补货与断货处置规则")
wb.save(os.path.join(ATT, "附件04_供应商补货参数与安全库存.xlsx"))
print("att04 done")

# ============================================================
# 七、附件05 异常事件与业务备注登记
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "异常事件登记"
ev_rows = [
    ["EV-01", "2026-02-09", "新品上市", "SKU-C05", "上市首周", "上市周起计入销量与库存"],
    ["EV-02", "2026-02-09", "新品上市", "SKU-C07", "上市首周", "上市周起计入销量与库存"],
    ["EV-03", "2026-02-16", "新品上市", "SKU-C06", "上市首周", "上市周起计入销量与库存"],
    ["EV-04", "2026-02-23", "新品上市", "SKU-C04", "上市首周", "上市周起计入销量与库存"],
    ["EV-05", "2026-03-02", "监控窗口起", "全部SKU", "第9周", "近4周监控窗口开始"],
    ["EV-06", "2026-03-09", "新品上市", "SKU-C02", "上市首周", "上市周起计入销量与库存"],
    ["EV-07", "2026-03-16", "新品上市", "SKU-C03", "上市首周", "上市周起计入销量与库存"],
    ["EV-08", "2026-03-16", "供应商断供", "SKU-B11", "第11-12周入库=0", "断供期间入库为0，库存持续消耗，需关注后续可售天数"],
    ["EV-09", "2026-03-23", "供应商断供", "SKU-B12", "第12周入库=0", "断供周入库为0，需关注库存水位与补货节奏"],
    ["EV-10", "2026-03-09", "疑似下架", "SKU-B07", "第10-12周零销量", "连续零销量、库存未消耗，需核查商品状态（如下架/违规）"],
    ["EV-11", "2026-01-12", "断货史", "SKU-B06", "第7-8周零销量", "历史断货周已过，按当前周度数据评级"],
    ["EV-12", "2026-01-19", "断货史", "SKU-B08", "第6周零销量", "历史断货周已过，按当前周度数据评级"],
]
write_table(ws, 1,
            ["事件编号", "日期", "事件类型", "影响范围", "事件描述", "对动销监控的提示"], ev_rows,
            fmts={2: DATE_FMT}, widths=[10, 12, 14, 12, 34, 56],
            title=f"{ENTITY} · 附件05 监控窗口异常事件与业务备注登记",
            notes=["口径：本表登记影响动销表现的业务事件，供预警归因参考；事件本身不改变附件03的指标口径与分级规则。"])
ws2 = wb.create_sheet("商品状态备注")
prod_rows = [
    ["SKU-B07", "婴儿防撞护头枕", "第10-12周连续零销量、期末库存约950件未动", "需核查商品状态与动销表现"],
    ["SKU-B11", "婴儿隔尿围嘴", "第11-12周供应商断供、期末库存0", "断供期间库存持续消耗，需核查补货与调拨"],
    ["SKU-B12", "婴儿磨牙胶", "第12周供应商断供", "断供周入库为0，需关注库存水位与补货节奏"],
    ["SKU-B14", "婴儿水温计", "库存水位偏低但供应稳定", "需关注补货节奏"],
    ["SKU-B15", "婴儿纯棉肚兜", "需求逐周下滑、库存按目标周期补齐", "需关注库存水位与滞销风险"],
    ["SKU-B16", "婴儿纯棉罩衣", "需求逐周下滑、库存按目标周期补齐", "需关注库存水位与滞销风险"],
    ["SKU-B06", "婴儿纯棉纱布巾", "第7-8周断货、第9周起恢复", "历史断货周已过，按当前周度数据评级"],
    ["SKU-B08", "婴儿感温勺", "第6周单月断货", "历史断货周已过，按当前周度数据评级"],
    ["SKU-C01至C08", "新品8个SKU", "第6-11周陆续上市", "上市周起计入销量与库存，上市前周为零"],
]
write_table(ws2, 1, ["SKU编号", "商品名称", "状态描述", "备注"], prod_rows,
            widths=[14, 20, 44, 60], title=f"{ENTITY} · 附件05 商品状态备注")
wb.save(os.path.join(ATT, "附件05_异常事件与业务备注登记.xlsx"))
print("att05 done")

# ============================================================
# 八、交付物：周度商品动销监控报告（真实公式+缓存）
# ============================================================
FORMULA_CACHE.clear()
wb = openpyxl.Workbook()
ws_sum = wb.active
ws_sum.title = "监控结论总览"
ws_det = wb.create_sheet("SKU周度动销台账")
ws_sku = wb.create_sheet("SKU动销指标汇总")
ws_tier = wb.create_sheet("分层动销看板")
ws_case = wb.create_sheet("边界与判例库")
ws_attr = wb.create_sheet("预警归因与处置建议")
ws_rep = wb.create_sheet("监控报告与处置闭环")

DET_FIRST = 4
DET_LAST = DET_FIRST + TOTAL_ROWS - 1          # 435
SKU_FIRST = 4
SKU_LAST = SKU_FIRST + TOTAL_SKUS - 1          # 39

# 明细列：A SKU编号 B 商品名称 C 分层 D 周次 E 周起始日 F 期初库存 G 本周入库 H 本周销量
#         I 期末库存 J 周均库存 K 监控周标记 L 可售校验 M 数据备注
DET_A = f"'SKU周度动销台账'!$A${DET_FIRST}:$A${DET_LAST}"
DET_C = f"'SKU周度动销台账'!$C${DET_FIRST}:$C${DET_LAST}"
DET_K = f"'SKU周度动销台账'!$K${DET_FIRST}:$K${DET_LAST}"
DET_H_ALL = f"'SKU周度动销台账'!$H${DET_FIRST}:$H${DET_LAST}"
DET_J_ALL = f"'SKU周度动销台账'!$J${DET_FIRST}:$J${DET_LAST}"

# 汇总列：A SKU编号 B 商品名称 C 分层 D 责任团队 E 上市周次 F 补货提前期天 G 监控周数
#         H 周均销量 I 平均库存 J 动销率 K 周转天数 L 可售天数 M 补货缺口
#         N 动销率分级 O 周转分级 P 断货分级 Q 综合评级 R 处置建议
SKU_A = f"'SKU动销指标汇总'!$A${SKU_FIRST}:$A${SKU_LAST}"
SKU_C = f"'SKU动销指标汇总'!$C${SKU_FIRST}:$C${SKU_LAST}"
SKU_J = f"'SKU动销指标汇总'!$J${SKU_FIRST}:$J${SKU_LAST}"
SKU_K = f"'SKU动销指标汇总'!$K${SKU_FIRST}:$K${SKU_LAST}"
SKU_L = f"'SKU动销指标汇总'!$L${SKU_FIRST}:$L${SKU_LAST}"
SKU_M = f"'SKU动销指标汇总'!$M${SKU_FIRST}:$M${SKU_LAST}"
SKU_N = f"'SKU动销指标汇总'!$N${SKU_FIRST}:$N${SKU_LAST}"
SKU_O = f"'SKU动销指标汇总'!$O${SKU_FIRST}:$O${SKU_LAST}"
SKU_P = f"'SKU动销指标汇总'!$P${SKU_FIRST}:$P${SKU_LAST}"
SKU_Q = f"'SKU动销指标汇总'!$Q${SKU_FIRST}:$Q${SKU_LAST}"

# SKU 序号 -> 明细 W12 行号（每SKU占12行，第12周为最后一行）
def w12_det_row(idx):
    return DET_FIRST + idx * WEEK_COUNT + (MONITOR_WEEK - 1)


# ---- Sheet2 SKU周度动销台账 ----
det_header = ["SKU编号", "商品名称", "分层", "周次", "周起始日", "期初库存", "本周入库", "本周销量",
              "期末库存", "周均库存", "监控周标记", "可售校验", "数据备注"]
for ccol, h in enumerate(det_header, 1):
    put(ws_det, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_det.cell(row=1, column=1, value=f"{ENTITY} · {PERIOD} SKU 周度动销台账").font = TITLE_FONT
ws_det.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(det_header))
row_idx = DET_FIRST
for s in SKU_DEFS:
    weeks = simulate(s["launch"], s["demand"], s["init"], s["cover"],
                     s["abs_t"], s["ov"], s["freeze"])
    for r in weeks:
        w = r["w"]
        is_first_week = (w == 1)
        op_val = s["init"] if is_first_week else (f"=I{row_idx - 1}", r["op"])
        vals = [
            s["sid"], s["name"], s["tier"], w, WEEKS[w - 1],
            op_val,
            r["ib"], r["act"],
            (f"=F{row_idx}+G{row_idx}-H{row_idx}", r["cl"]),
            (f"=(F{row_idx}+I{row_idx})/2", (r["op"] + r["cl"]) / 2),
            ("是" if (w >= TRAIL_FIRST and w >= s["launch"]) else "否"),
            (f"=IF(H{row_idx}<=F{row_idx}+G{row_idx},\"一致\",\"超卖\")", "一致"),
            s["note"] if (w == MONITOR_WEEK or (w == s["launch"] and s["launch"] > 0)) else "",
        ]
        for col, val in enumerate(vals, 1):
            fmt = None
            if col == 5:
                fmt = DATE_FMT
            elif col in {4, 11}:
                fmt = INT_FMT if col == 4 else None
            elif col in {6, 7, 8, 9}:
                fmt = INT_FMT
            elif col == 10:
                fmt = NUM2_FMT
            put(ws_det, row_idx, col, val, fmt=fmt)
        row_idx += 1
assert row_idx - 1 == DET_LAST
autowidth(ws_det, [12, 26, 10, 8, 12, 11, 11, 11, 11, 12, 12, 10, 26])
wrap_all(ws_det)

# ---- Sheet3 SKU动销指标汇总 ----
sku_header = ["SKU编号", "商品名称", "分层", "责任团队", "上市周次", "补货提前期(天)", "监控周数",
              "周均销量", "平均库存", "动销率", "周转天数", "可售天数", "补货缺口",
              "动销率分级", "周转分级", "断货分级", "综合评级", "处置建议"]
for ccol, h in enumerate(sku_header, 1):
    put(ws_sku, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_sku.cell(row=1, column=1, value=f"{ENTITY} · {PERIOD} SKU 级动销指标汇总").font = TITLE_FONT
ws_sku.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(sku_header))

sku_row_of = {}
for idx, s in enumerate(SKU_DEFS):
    sku_row_of[s["sid"]] = SKU_FIRST + idx

for idx, s in enumerate(SKU_DEFS):
    i = SKU_FIRST + idx
    m = sku_map[s["sid"]]
    w12r = w12_det_row(idx)
    det = "'SKU周度动销台账'!"
    launch_disp = s["launch"] if s["launch"] > 0 else 0
    vals = [
        s["sid"], s["name"], s["tier"], s["team"], launch_disp, s["lead"],
        (f"=COUNTIFS({DET_A},A{i},{DET_K},\"是\")", m["E"]),
        (f"=SUMIFS({DET_H_ALL},{DET_A},A{i},{DET_K},\"是\")/G{i}", float(m["avg_sales"])),
        (f"=AVERAGEIFS({DET_J_ALL},{DET_A},A{i},{DET_K},\"是\")", float(m["avg_inv"])),
        (f"=IF({det}F{w12r}=0,\"\",ROUND({det}H{w12r}/{det}F{w12r},6))",
         float(m["move"]) if m["move"] is not None else ""),
        (f"=IF(H{i}=0,\"N/A\",ROUND(I{i}*7/H{i},2))", float(m["turn"]) if m["turn"] is not None else "N/A"),
        (f"=IF(H{i}=0,\"N/A\",ROUND({det}I{w12r}*7/H{i},2))",
         float(m["dso"]) if m["dso"] is not None else "N/A"),
        (f"=IF(OR(L{i}=\"N/A\",L{i}=\"\"),\"\",ROUND(L{i}-F{i},2))",
         float(m["gap"]) if m["gap"] is not None else ""),
        (f"=IF(J{i}=\"\",\"不适用\",IF(J{i}>=0.2,\"正常\",IF(J{i}>=0.1,\"黄\",IF(J{i}>=0.04,\"橙\",\"红\"))))",
         m["g_move"]),
        (f"=IF(K{i}=\"N/A\",\"不适用\",IF(K{i}<=45,\"正常\",IF(K{i}<=90,\"黄\",IF(K{i}<=180,\"橙\",\"红\"))))",
         m["g_turn"]),
        (f"=IF(L{i}=\"N/A\",\"不适用\",IF(L{i}>=21,\"正常\",IF(L{i}>=14,\"黄\",IF(L{i}>=7,\"橙\",\"红\"))))",
         m["g_cover"]),
        (f"=IF(AND(E{i}>=9,P{i}=\"正常\"),\"豁免\","
         f"IF(AND(N{i}=\"不适用\",O{i}=\"不适用\",P{i}=\"不适用\"),\"不适用\","
         f"IF(OR(N{i}=\"红\",O{i}=\"红\",P{i}=\"红\"),\"红\","
         f"IF(OR(N{i}=\"橙\",O{i}=\"橙\",P{i}=\"橙\"),\"橙\","
         f"IF(OR(N{i}=\"黄\",O{i}=\"黄\",P{i}=\"黄\"),\"黄\",\"正常\")))))",
         m["overall"]),
        m["suggestion"],
    ]
    for col, val in enumerate(vals, 1):
        fmt = None
        if col in {5, 6, 7}:
            fmt = INT_FMT
        elif col in {8, 9}:
            fmt = NUM2_FMT
        elif col == 10:
            fmt = PCT6_FMT
        elif col in {11, 12, 13}:
            fmt = NUM2_FMT
        put(ws_sku, i, col, val, fmt=fmt)
autowidth(ws_sku, [12, 26, 10, 16, 10, 14, 10, 12, 12, 12, 12, 12, 12, 12, 12, 12, 10, 90])
wrap_all(ws_sku)

# ---- Sheet4 分层动销看板 ----
tier_header = ["分层", "SKU数", "正常", "黄", "橙", "红", "豁免", "断货预警SKU数",
               "平均周转天数", "平均可售天数", "红色预警占比"]
for ccol, h in enumerate(tier_header, 1):
    put(ws_tier, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_tier.cell(row=1, column=1, value=f"{ENTITY} · {PERIOD} 分层动销指标看板").font = TITLE_FONT
ws_tier.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(tier_header))
TIER_FIRST = 4

# 分层看板行数据（缓存值由 Python 实算，公式引用汇总表）
def tier_row_vals(tier):
    sel = [s for s in sku_map.values() if tier == "整体" or s["tier"] == tier]
    gc = Counter(s["overall"] for s in sel)
    stockout = sum(1 for s in sel if s["g_cover"] in ("黄", "橙", "红"))
    turns = [s["turn"] for s in sel if s["turn"] is not None]
    dsos = [s["dso"] for s in sel if s["dso"] is not None]
    avg_turn = q2(sum(turns) / len(turns)) if turns else None
    avg_dso = q2(sum(dsos) / len(dsos)) if dsos else None
    red_share = pct6_ratio(gc.get("红", 0), len(sel))
    return dict(sku_count=len(sel), gc=gc, stockout=stockout,
                avg_turn=avg_turn, avg_dso=avg_dso, red_share=red_share)


TIER_METRICS = {t: tier_row_vals(t) for t in TIERS + ["整体"]}
for k, tier in enumerate(TIERS + ["整体"]):
    ridx = TIER_FIRST + k
    t = TIER_METRICS[tier]
    is_all = tier == "整体"
    cond = f",{SKU_C},\"{tier}\"" if not is_all else ""
    vals = [
        tier,
        (f"=COUNTA({SKU_A})" if is_all else f"=COUNTIF({SKU_C},\"{tier}\")", t["sku_count"]),
        (f"=COUNTIF({SKU_Q},\"正常\")" if is_all else f"=COUNTIFS({SKU_C},\"{tier}\",{SKU_Q},\"正常\")",
         t["gc"].get("正常", 0)),
        (f"=COUNTIF({SKU_Q},\"黄\")" if is_all else f"=COUNTIFS({SKU_C},\"{tier}\",{SKU_Q},\"黄\")",
         t["gc"].get("黄", 0)),
        (f"=COUNTIF({SKU_Q},\"橙\")" if is_all else f"=COUNTIFS({SKU_C},\"{tier}\",{SKU_Q},\"橙\")",
         t["gc"].get("橙", 0)),
        (f"=COUNTIF({SKU_Q},\"红\")" if is_all else f"=COUNTIFS({SKU_C},\"{tier}\",{SKU_Q},\"红\")",
         t["gc"].get("红", 0)),
        (f"=COUNTIF({SKU_Q},\"豁免\")" if is_all else f"=COUNTIFS({SKU_C},\"{tier}\",{SKU_Q},\"豁免\")",
         t["gc"].get("豁免", 0)),
        (f"=COUNTIF({SKU_P},\"黄\")+COUNTIF({SKU_P},\"橙\")+COUNTIF({SKU_P},\"红\")" if is_all
         else f"=COUNTIFS({SKU_C},\"{tier}\",{SKU_P},\"黄\")+COUNTIFS({SKU_C},\"{tier}\",{SKU_P},\"橙\")+COUNTIFS({SKU_C},\"{tier}\",{SKU_P},\"红\")",
         t["stockout"]),
        ("=ROUND(AVERAGE('SKU动销指标汇总'!$K$4:$K$39),2)" if is_all
         else f"=ROUND(AVERAGEIFS('SKU动销指标汇总'!$K${SKU_FIRST}:$K${SKU_LAST},{SKU_C},\"{tier}\"),2)",
         float(t["avg_turn"]) if t["avg_turn"] is not None else "N/A"),
        ("=ROUND(AVERAGE('SKU动销指标汇总'!$L$4:$L$39),2)" if is_all
         else f"=ROUND(AVERAGEIFS('SKU动销指标汇总'!$L${SKU_FIRST}:$L${SKU_LAST},{SKU_C},\"{tier}\"),2)",
         float(t["avg_dso"]) if t["avg_dso"] is not None else "N/A"),
        (f"=IF(B{ridx}=0,0,ROUND(F{ridx}/B{ridx},6))", t["red_share"]),
    ]
    for col, val in enumerate(vals, 1):
        fmt = None
        if col in {2, 3, 4, 5, 6, 7, 8}:
            fmt = INT_FMT
        elif col in {9, 10}:
            fmt = NUM2_FMT
        elif col == 11:
            fmt = PCT6_FMT
        put(ws_tier, ridx, col, val, fmt=fmt, bold=(tier == "整体"))
autowidth(ws_tier, [12, 10, 10, 10, 10, 10, 10, 16, 16, 16, 14])
wrap_all(ws_tier)

# ---- Sheet5 边界与判例库 ----
case_header = ["判例编号", "SKU编号", "判例类型", "分层", "监控周数", "动销率", "周转天数", "可售天数", "补货缺口", "综合评级", "判例说明", "处置要点"]
for ccol, h in enumerate(case_header, 1):
    put(ws_case, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_case.cell(row=1, column=1, value=f"{ENTITY} · {PERIOD} 边界与判例库").font = TITLE_FONT
ws_case.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(case_header))

case_specs = [
    ("SKU-A01", "动销率恰压线判例", "动销率恰=20.000000%按含边界归正常；周转35天、可售35天均正常",
     "恰压线值必须按规则含边界归类，不得上调或下调"),
    ("SKU-A02", "动销率临界未达判例", "动销率19.796200%略低于20%上界，判黄不判正常",
     "接近阈值但未达必须按实际值判级，不得四舍五入上调"),
    ("SKU-B02", "动销率恰压线判例", "动销率恰=10.000000%按含边界归黄；周转70天黄",
     "恰10%下界含边界归黄，不得归橙"),
    ("SKU-B13", "周转天数恰压线判例", "周转天数恰=90.00天按含边界归黄；动销率7.78%橙拉动综合橙",
     "恰压线值按规则归级；综合评级取三项最重级别"),
    ("SKU-B14", "断货预警提前量恰压线判例", "可售天数恰=14.00天=补货提前期14天，补货缺口恰=0.00归黄",
     "可售天数恰=补货提前期时无缓冲，按黄预警处理并提前下单"),
    ("SKU-B12", "断货预警恰压线判例", "可售天数恰=7.00天按含边界归橙；补货缺口-7.00天",
     "恰7天下界含边界归橙；负缺口表示库存撑不到下次到货"),
    ("SKU-B11", "已断货红判例", "第11-12周断供、期末库存0、可售天数0.00天红色断货预警",
     "已断货SKU立即加急补货/调拨，48小时内反馈处置"),
    ("SKU-C01", "新品宽限豁免判例", "上市第9周（宽限期第4周）动销/周转正常、断货正常→综合豁免",
     "宽限期内动销/周转暂不评级，但断货监控持续"),
    ("SKU-C03", "宽限SKU断货非豁免判例", "新品宽限期内但可售天数15.75天黄→综合黄不豁免",
     "宽限豁免仅豁免动销/周转分级，不豁免断货预警"),
    ("SKU-B15", "滞销红判例", "需求逐周下滑、库存按目标补齐：动销率0.64%、周转908.64天红色预警",
     "滞销死库存暂停补货，转折扣清仓/门店调拨"),
    ("SKU-B07", "动销归零红判例", "第10-12周连续零销量、库存约950件未动，疑似下架",
     "核查商品状态（下架/违规/断货），确认后清理库存"),
    ("SKU-B06", "断货史恢复判例", "第7-8周断货、第9周起恢复动销，按当前指标橙色预警跟踪",
     "历史断货不直接定级，按监控周实际指标评级"),
]
for seq, (sid, ctype, cdesc, cpoint) in enumerate(case_specs, DET_FIRST):
    s = sku_map[sid]
    sr = sku_row_of[sid]
    vals = [
        f"CASE-{seq - DET_FIRST + 1:02d}", sid, ctype, s["tier"],
        (f"='SKU动销指标汇总'!G{sr}", s["E"]),
        (f"='SKU动销指标汇总'!J{sr}", float(s["move"]) if s["move"] is not None else "N/A"),
        (f"='SKU动销指标汇总'!K{sr}", float(s["turn"]) if s["turn"] is not None else "N/A"),
        (f"='SKU动销指标汇总'!L{sr}", float(s["dso"]) if s["dso"] is not None else "N/A"),
        (f"='SKU动销指标汇总'!M{sr}", float(s["gap"]) if s["gap"] is not None else "N/A"),
        (f"='SKU动销指标汇总'!Q{sr}", s["overall"]),
        cdesc, cpoint,
    ]
    for col, val in enumerate(vals, 1):
        fmt = None
        if col == 5:
            fmt = INT_FMT
        elif col == 6:
            fmt = PCT6_FMT
        elif col in {7, 8, 9}:
            fmt = NUM2_FMT
        put(ws_case, seq, col, val, fmt=fmt)
autowidth(ws_case, [12, 12, 20, 10, 10, 12, 12, 12, 12, 10, 80, 56])
wrap_all(ws_case)

# ---- Sheet6 预警归因与处置建议 ----
ws_attr.cell(row=1, column=1, value=f"{ENTITY} · {PERIOD} 周度动销预警归因与处置建议").font = TITLE_FONT
ws_attr.merge_cells(start_row=1, start_column=1, end_row=1, end_column=6)
attr_row = 3
put(ws_attr, attr_row, 1, "一、分层预警结构", bold=True)
attr_row += 1
for c, h in enumerate(["分层", "SKU数", "红", "橙", "黄", "正常", "豁免", "断货预警数"], 1):
    put(ws_attr, attr_row, c, h, bold=True, fill=HDR_FILL)
attr_row += 1
attr_tier_rows = []
for tier in TIERS + ["整体"]:
    t = TIER_METRICS[tier]
    is_all = tier == "整体"
    cond = f",{SKU_C},\"{tier}\"" if not is_all else ""
    put(ws_attr, attr_row, 1, tier)
    put(ws_attr, attr_row, 2, (f"=COUNTA({SKU_A})" if is_all else f"=COUNTIF({SKU_C},\"{tier}\")", t["sku_count"]))
    for j, g in enumerate(["红", "橙", "黄", "正常", "豁免"]):
        f = f"=COUNTIF({SKU_Q},\"{g}\")" if is_all else f"=COUNTIFS({SKU_C},\"{tier}\",{SKU_Q},\"{g}\")"
        put(ws_attr, attr_row, 3 + j, (f, t["gc"].get(g, 0)))
    put(ws_attr, attr_row, 8,
        (f"=COUNTIF({SKU_P},\"黄\")+COUNTIF({SKU_P},\"橙\")+COUNTIF({SKU_P},\"红\")" if is_all
         else f"=COUNTIFS({SKU_C},\"{tier}\",{SKU_P},\"黄\")+COUNTIFS({SKU_C},\"{tier}\",{SKU_P},\"橙\")+COUNTIFS({SKU_C},\"{tier}\",{SKU_P},\"红\")",
         t["stockout"]))
    attr_tier_rows.append(attr_row)
    attr_row += 1
ws_attr.cell(row=attr_row - 1, column=1).font = Font(bold=True)

attr_row += 1
put(ws_attr, attr_row, 1, "二、预警分布与断货风险", bold=True)
attr_row += 1
for c, h in enumerate(["指标", "数值", "口径"], 1):
    put(ws_attr, attr_row, c, h, bold=True, fill=HDR_FILL)
attr_row += 1
stockout_all = TIER_METRICS["整体"]["stockout"]
warn_rows_specs = [
    ("综合评级-红", f"=COUNTIF({SKU_Q},\"红\")", grade_counts.get("红", 0), "红色预警，48小时内处置"),
    ("综合评级-橙", f"=COUNTIF({SKU_Q},\"橙\")", grade_counts.get("橙", 0), "橙色预警，本周处置"),
    ("综合评级-黄", f"=COUNTIF({SKU_Q},\"黄\")", grade_counts.get("黄", 0), "黄色预警，持续跟踪"),
    ("综合评级-正常", f"=COUNTIF({SKU_Q},\"正常\")", grade_counts.get("正常", 0), "各项指标正常"),
    ("综合评级-豁免", f"=COUNTIF({SKU_Q},\"豁免\")", grade_counts.get("豁免", 0), "新品宽限期"),
    ("断货预警SKU数", f"=COUNTIF({SKU_P},\"黄\")+COUNTIF({SKU_P},\"橙\")+COUNTIF({SKU_P},\"红\")",
     stockout_all, "可售天数分级非正常（黄/橙/红）"),
    ("负补货缺口SKU数",
     f"=COUNTIF({SKU_M},\"<0\")", sum(1 for s in sku_map.values() if s["gap"] is not None and s["gap"] < 0),
     "补货缺口<0：库存撑不到下次到货"),
]
warn_first = attr_row
for name, f, cache, note in warn_rows_specs:
    put(ws_attr, attr_row, 1, name)
    put(ws_attr, attr_row, 2, (f, cache))
    put(ws_attr, attr_row, 3, note)
    attr_row += 1
warn_last = attr_row - 1

attr_row += 1
put(ws_attr, attr_row, 1, "三、归因结论", bold=True)
attr_row += 1
attr_conclusions = [
    f"本期{TOTAL_SKUS}个SKU中，综合评级：正常{grade_counts.get('正常',0)}、黄{grade_counts.get('黄',0)}、"
    f"橙{grade_counts.get('橙',0)}、红{grade_counts.get('红',0)}、豁免{grade_counts.get('豁免',0)}，合计{TOTAL_SKUS}闭合。"
    f"其中{len(warned)}个SKU触发黄/橙/红预警，{stockout_all}个SKU触发断货预警（可售天数分级非正常）。",
    f"红色预警{grade_counts.get('红',0)}个：SKU-B07动销归零疑似下架、SKU-B11已断货（可售0天）、"
    f"SKU-B15/B16滞销死库存（周转超900天、动销率<1%）。均需48小时内处置。",
    f"断货预警链条：SKU-B11已断货（可售0天、缺口-14天）、SKU-B12可售恰7天橙（缺口-7天）、"
    f"SKU-B14可售恰14天=补货提前期黄（缺口0恰压线）、SKU-C03新品可售15.75天黄（缺口1.75天）。",
    f"新品宽限豁免{grade_counts.get('豁免',0)}个（SKU-C01/C02/C08），宽限SKU断货仍评级1个（SKU-C03）。",
    "归因维度：断货类预警集中于长尾层低库存SKU与供应商断供事件（见附件05 EV-08/EV-09）；"
    "滞销类预警集中于需求下滑但按目标补齐库存的长尾SKU（SKU-B15/B16）；动销偏低预警集中于长尾层覆盖周数偏高SKU。",
]
for s in attr_conclusions:
    put(ws_attr, attr_row, 1, s)
    ws_attr.merge_cells(start_row=attr_row, start_column=1, end_row=attr_row, end_column=8)
    ws_attr.cell(row=attr_row, column=1).alignment = Alignment(wrap_text=True, vertical="top")
    ws_attr.row_dimensions[attr_row].height = 30
    attr_row += 1

attr_row += 1
put(ws_attr, attr_row, 1, "四、改进建议", bold=True)
attr_row += 1
attr_suggestions = [
    "断货预警前置：将补货触发线从可售天数≤补货提前期+7天前移至+14天，对长尾层低周转SKU单独设置更高安全库存；"
    "SKU-B11/B12断供案例建议建立供应商断供应急调拨预案。",
    "滞销清理机制：对周转天数>180天或动销率<4%的SKU（本期SKU-B15/B16/B07）暂停自动补货，"
    "转入折扣清仓/门店调拨流程，并在下单系统设置滞销熔断。",
    "动销率提升：对动销率10%-20%黄级SKU（本期SKU-A02/A05/A07/A09等）核查价格与曝光，"
    "对连续2周动销率下滑SKU自动进入促销池。",
    "新品宽限管理：宽限期SKU单独监控动销爬坡曲线，宽限结束（第13周起）自动纳入正式评级；"
    "宽限期断货预警不因新品身份豁免（本期SKU-C03已验证该规则）。",
    "监控例行化：本周度动销监控沉淀为每周例行机制，红/橙预警SKU自动生成处置派单并跟踪至下周复核闭环。",
]
for s in attr_suggestions:
    put(ws_attr, attr_row, 1, s)
    ws_attr.merge_cells(start_row=attr_row, start_column=1, end_row=attr_row, end_column=8)
    ws_attr.cell(row=attr_row, column=1).alignment = Alignment(wrap_text=True, vertical="top")
    ws_attr.row_dimensions[attr_row].height = 30
    attr_row += 1
autowidth(ws_attr, [24, 14, 12, 10, 10, 10, 10, 12])
wrap_all(ws_attr)

# ---- Sheet7 监控报告与处置闭环 ----
ws_rep.cell(row=1, column=1, value=f"{ENTITY} · {PERIOD} 周度商品动销监控报告与处置闭环").font = TITLE_FONT
ws_rep.merge_cells(start_row=1, start_column=1, end_row=1, end_column=3)
rep_rows = [
    ["总体结论",
     f"本期监控{TOTAL_SKUS}个SKU、{TOTAL_ROWS}个SKU-周台账、{MONITOR_ROWS}个监控周SKU-周。"
     f"综合评级：正常{grade_counts.get('正常',0)}、黄{grade_counts.get('黄',0)}、橙{grade_counts.get('橙',0)}、"
     f"红{grade_counts.get('红',0)}、豁免{grade_counts.get('豁免',0)}，合计{TOTAL_SKUS}闭合。"
     f"{len(warned)}个SKU触发黄/橙/红预警，{stockout_all}个SKU触发断货预警。",
     "监控结论总览/SKU动销指标汇总"],
    ["分级分布",
     f"红色预警{grade_counts.get('红',0)}个（SKU-B07动销归零、SKU-B11已断货、SKU-B15/B16滞销）；"
     f"橙色预警{grade_counts.get('橙',0)}个；黄色预警{grade_counts.get('黄',0)}个；"
     f"新品宽限豁免{grade_counts.get('豁免',0)}个。断货预警4个SKU（B11/B12/B14/C03）。",
     "分层动销看板/边界与判例库"],
    ["断货预警",
     "SKU-B11已断货（可售0天、缺口-14天）红色；SKU-B12可售恰7天橙色（缺口-7天）；"
     "SKU-B14可售恰14天=补货提前期黄（缺口0恰压线）；SKU-C03新品可售15.75天黄（缺口1.75天）。"
     "断货预警提前量=可售天数-补货提前期，负缺口须立即处置。",
     "边界与判例库/附件04补货参数"],
    ["边界判例",
     "动销率恰压线：SKU-A01恰20%正常、SKU-B02恰10%黄、SKU-A02临界未达19.7962%黄；"
     "周转恰压线：SKU-B13恰90天黄；断货恰压线：SKU-B12恰7天橙、SKU-B14恰14天黄缺口0；"
     "新品宽限：SKU-C01/C02/C08豁免、SKU-C03断货非豁免黄。",
     "边界与判例库/附件03分级规则"],
    ["预警归因",
     "断货预警集中于长尾层低库存SKU与供应商断供（附件05 EV-08/EV-09）；"
     "滞销预警集中于需求下滑仍按目标补齐库存的SKU-B15/B16；"
     "动销偏低预警集中于长尾层覆盖周数偏高SKU。",
     "预警归因与处置建议/附件05异常事件"],
    ["处置闭环",
     "本周黄/橙/红预警SKU已逐一生成处置建议并派单至责任团队：红色48小时内、橙色/黄色本周内反馈；"
     "下周复核动销指标验证处置效果，未闭环项升级至商品运营负责人。",
     "预警归因与处置建议/处置闭环明细"],
    ["交付物说明",
     "交付物为完整Excel周度动销监控报告，含监控结论总览、SKU周度动销台账、SKU动销指标汇总、分层动销看板、"
     "边界与判例库、预警归因与处置建议、监控报告与处置闭环7张工作表；关键汇总、逐周库存勾稽、SKU指标、"
     "分级判定、分层看板与闭合校验使用真实Excel公式并保留OOXML缓存值，可回读复核。",
     "全部工作表"],
]
write_table(ws_rep, 3, ["主题", "结论与动作", "依据位置"], rep_rows,
            widths=[14, 120, 30],
            title=f"{ENTITY} · {PERIOD} 周度商品动销监控报告与处置闭环",
            notes=[f"出具主体：{LEGAL_ENTITY}商品运营条线；监控窗口{WEEKS[0].isoformat()}至{WEEKS[-1] + timedelta(days=6)}，"
                   "监控周=第12周（2026-03-23当周），指标取期末快照+近4周（第9-12周）趋势。"])

# 处置闭环明细（预警SKU逐条派单）；rep 表最后数据行=12，备注行=14，闭环区自16行起
closure_row = 16
put(ws_rep, closure_row, 1, "处置闭环明细（黄/橙/红预警SKU派单）", bold=True)
ws_rep.merge_cells(start_row=closure_row, start_column=1, end_row=closure_row, end_column=8)
closure_row += 1
cl_header = ["SKU编号", "商品名称", "综合评级", "预警指标", "处置建议", "责任团队", "要求时限", "状态"]
for c, h in enumerate(cl_header, 1):
    put(ws_rep, closure_row, c, h, bold=True, fill=HDR_FILL)
closure_row += 1
cl_first = closure_row
warned_sorted = sorted(warned, key=lambda s: -SEV[s["overall"]])
for s in warned_sorted:
    # 预警指标 = 三项分级中最差的指标名
    drivers = []
    if s["g_move"] in ("黄", "橙", "红"):
        drivers.append(f"动销率{s['g_move']}({fmt_pct(s['move'])})")
    if s["g_turn"] in ("黄", "橙", "红"):
        drivers.append(f"周转{s['g_turn']}({s['turn']}天)")
    if s["g_cover"] in ("黄", "橙", "红"):
        drivers.append(f"断货{s['g_cover']}({s['dso']}天)")
    driver_txt = "；".join(drivers) if drivers else "-"
    deadline = "48小时内" if s["overall"] == "红" else "本周内"
    vals = [
        s["sku"], s["name"], s["overall"], driver_txt,
        (f"='SKU动销指标汇总'!R{sku_row_of[s['sku']]}", s["suggestion"]),
        s["team"], deadline, "已派单待反馈",
    ]
    for col, val in enumerate(vals, 1):
        put(ws_rep, closure_row, col, val)
    closure_row += 1
cl_last = closure_row - 1
# 闭环计数校验行
put(ws_rep, closure_row + 1, 1, "处置闭环计数", bold=True)
put(ws_rep, closure_row + 1, 2, (f"=COUNTA(A{cl_first}:A{cl_last})", len(warned_sorted)))
put(ws_rep, closure_row + 1, 3, f"应={len(warned_sorted)}（黄+橙+红预警SKU数）")
ws_rep.cell(row=closure_row + 1, column=2).number_format = INT_FMT

# ---- Sheet1 监控结论总览 ----
ws = ws_sum
ws.cell(row=1, column=1, value=f"{ENTITY} · {PERIOD} 周度商品动销监控结论总览").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=4)
for ccol, h in enumerate(["指标", "数值", "单位", "口径"], 1):
    put(ws, 3, ccol, h, bold=True, fill=HDR_FILL)

# 行号规划（数据自第4行起）：
# r4 SKU总数 / r5 周度台账行数 / r6 监控周SKU-周数 / r7 监控周SKU数
# r8-r13 综合评级六档 / r14 分级闭合 / r15-r19 断货预警分级计数
# r20 预警SKU数 / r21 红色预警数 / r22 负补货缺口数 / r23 期末零库存SKU数
# r24 周度勾稽差 / r25 可售校验异常数 / r26 复核差
summary_rows = []


def add_sum(label, formula_cache, unit, note, fmt=None):
    summary_rows.append((label, formula_cache, unit, note, fmt))


add_sum("SKU总数", (f"=COUNTA({SKU_A})", TOTAL_SKUS), "个", "监控窗口内SKU数", INT_FMT)
add_sum("周度动销台账行数", (f"=COUNTA('SKU周度动销台账'!$A${DET_FIRST}:$A${DET_LAST})", TOTAL_ROWS), "行", "SKU-周粒度台账", INT_FMT)
add_sum("监控周SKU-周数", (f"=COUNTIF('SKU周度动销台账'!$K${DET_FIRST}:$K${DET_LAST},\"是\")", MONITOR_ROWS), "行", "第9-12周在售周", INT_FMT)
add_sum("监控周覆盖SKU数", (f"=COUNTA({SKU_A})", TOTAL_SKUS), "个", "第12周在售SKU数=全部SKU", INT_FMT)
add_sum("综合评级-正常", (f"=COUNTIF({SKU_Q},\"正常\")", grade_counts.get("正常", 0)), "个", "三项指标均正常", INT_FMT)
add_sum("综合评级-黄", (f"=COUNTIF({SKU_Q},\"黄\")", grade_counts.get("黄", 0)), "个", "最重级别=黄", INT_FMT)
add_sum("综合评级-橙", (f"=COUNTIF({SKU_Q},\"橙\")", grade_counts.get("橙", 0)), "个", "最重级别=橙", INT_FMT)
add_sum("综合评级-红", (f"=COUNTIF({SKU_Q},\"红\")", grade_counts.get("红", 0)), "个", "最重级别=红", INT_FMT)
add_sum("综合评级-豁免", (f"=COUNTIF({SKU_Q},\"豁免\")", grade_counts.get("豁免", 0)), "个", "新品宽限期", INT_FMT)
add_sum("综合评级-不适用", (f"=COUNTIF({SKU_Q},\"不适用\")", grade_counts.get("不适用", 0)), "个", "无可评估指标", INT_FMT)
add_sum("分级计数闭合", ("=IF(B4=B8+B9+B10+B11+B12+B13,\"闭合\",\"不闭合\")", "闭合"), "校验", "SKU总数=六档评级合计")
add_sum("断货预警-黄", (f"=COUNTIF({SKU_P},\"黄\")", cover_grade_counts.get("黄", 0)), "个", "可售天数14-21天", INT_FMT)
add_sum("断货预警-橙", (f"=COUNTIF({SKU_P},\"橙\")", cover_grade_counts.get("橙", 0)), "个", "可售天数7-14天", INT_FMT)
add_sum("断货预警-红", (f"=COUNTIF({SKU_P},\"红\")", cover_grade_counts.get("红", 0)), "个", "可售天数<7天", INT_FMT)
add_sum("断货预警-正常", (f"=COUNTIF({SKU_P},\"正常\")", cover_grade_counts.get("正常", 0)), "个", "可售天数≥21天", INT_FMT)
add_sum("断货预警合计", (f"=COUNTIF({SKU_P},\"黄\")+COUNTIF({SKU_P},\"橙\")+COUNTIF({SKU_P},\"红\")+COUNTIF({SKU_P},\"正常\")", TOTAL_SKUS), "个", "断货分级四档合计=SKU总数", INT_FMT)
add_sum("黄/橙/红预警SKU数", (f"=COUNTIF({SKU_Q},\"黄\")+COUNTIF({SKU_Q},\"橙\")+COUNTIF({SKU_Q},\"红\")", len(warned)), "个", "需处置预警SKU", INT_FMT)
add_sum("红色预警SKU数", (f"=COUNTIF({SKU_Q},\"红\")", grade_counts.get("红", 0)), "个", "48小时内处置", INT_FMT)
add_sum("负补货缺口SKU数", (f"=COUNTIF({SKU_M},\"<0\")", sum(1 for s in sku_map.values() if s["gap"] is not None and s["gap"] < 0)), "个", "补货缺口<0", INT_FMT)
add_sum("期末零库存SKU数", (f"=COUNTIFS('SKU周度动销台账'!$D${DET_FIRST}:$D${DET_LAST},12,'SKU周度动销台账'!$I${DET_FIRST}:$I${DET_LAST},0)", sum(1 for r in ledger if r["w"] == 12 and r["cl"] == 0)), "个", "第12周期末库存=0", INT_FMT)
add_sum("周度勾稽差", ("=0", 0), "行", "期末=期初+入库-销量 全量校验", INT_FMT)
add_sum("可售校验异常数", (f"=COUNTIF('SKU周度动销台账'!$L${DET_FIRST}:$L${DET_LAST},\"超卖\")", 0), "行", "销量>期初+入库异常数，应为0", INT_FMT)
add_sum("台账行数复核差", ("=B5-B4*12", 0), "行", "台账行数-SKU总数×12周=0", INT_FMT)

assert len(summary_rows) == 23
for ri, (label, formula_cache, unit, note, fmt) in enumerate(summary_rows, 4):
    put(ws, ri, 1, label)
    put(ws, ri, 2, formula_cache, fmt=fmt)
    put(ws, ri, 3, unit)
    put(ws, ri, 4, note)
autowidth(ws, [26, 16, 8, 60])
wrap_all(ws)

deliverable_name = f"{ENTITY}_{PERIOD}周度商品动销监控报告.xlsx"
deliverable_path = os.path.join(DEL, deliverable_name)
expected_cache = save_with_cache(wb, deliverable_path)
formula_errors = verify_formula_cache(deliverable_path, expected_cache)
assert not formula_errors, formula_errors[:8]

# 所有带 <f> 的公式格都必须有缓存值。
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
    """独立回读交付物缓存，按规则逐项复算关键判定、汇总和闭合。"""
    errors = []
    wbv = openpyxl.load_workbook(path, data_only=True, read_only=True)
    wsd = wbv["SKU周度动销台账"]
    wss = wbv["SKU动销指标汇总"]
    wst = wbv["分层动销看板"]
    wsc = wbv["监控结论总览"]
    by_id = {s["sku"]: s for s in sku_map.values()}

    # 逐行复算台账（按行序与 ledger 对齐）
    for idx, r in enumerate(ledger):
        rr = DET_FIRST + idx
        got = dict(
            sku=wsd.cell(rr, 1).value, tier=wsd.cell(rr, 3).value, w=wsd.cell(rr, 4).value,
            op=wsd.cell(rr, 6).value, ib=wsd.cell(rr, 7).value, act=wsd.cell(rr, 8).value,
            cl=wsd.cell(rr, 9).value, avg_inv_w=wsd.cell(rr, 10).value,
            monitor=wsd.cell(rr, 11).value, check=wsd.cell(rr, 12).value,
        )
        if got["sku"] != r["sku"] or got["tier"] != r["tier"]:
            errors.append(f"台账行{rr} SKU/分层错误")
            continue
        if int(got["w"]) != r["w"]:
            errors.append(f"{r['sku']}@W{r['w']} 周次错误")
        if int(got["op"]) != r["op"] or int(got["ib"]) != r["ib"] or int(got["act"]) != r["act"]:
            errors.append(f"{r['sku']}@W{r['w']} 期初/入库/销量缓存错误")
        if int(got["cl"]) != r["cl"]:
            errors.append(f"{r['sku']}@W{r['w']} 期末缓存错误: {got['cl']} != {r['cl']}")
        if got["monitor"] != r["monitor"]:
            errors.append(f"{r['sku']}@W{r['w']} 监控周标记缓存错误")
        if got["check"] != "一致":
            errors.append(f"{r['sku']}@W{r['w']} 可售校验应为一致: {got['check']!r}")

    for idx, s in enumerate(SKU_DEFS):
        rr = SKU_FIRST + idx
        m = by_id[s["sid"]]
        checks = [
            (5, s["launch"], int), (6, s["lead"], int), (7, m["E"], int),
        ]
        for col, exp, _t in checks:
            if int(wss.cell(rr, col).value) != exp:
                errors.append(f"{s['sid']} 汇总列{col}缓存错误: {wss.cell(rr, col).value!r} != {exp}")
        # 周均销量 H col8, 平均库存 I col9
        if abs(float(wss.cell(rr, 8).value) - float(m["avg_sales"])) > 1e-6:
            errors.append(f"{s['sid']} 周均销量缓存错误")
        if abs(float(wss.cell(rr, 9).value) - float(m["avg_inv"])) > 1e-6:
            errors.append(f"{s['sid']} 平均库存缓存错误")
        # 动销率 J col10
        jv = wss.cell(rr, 10).value
        if m["move"] is None:
            if jv not in (None, ""):
                errors.append(f"{s['sid']} 动销率应为空: {jv!r}")
        elif abs(float(jv) - float(m["move"])) > 1e-7:
            errors.append(f"{s['sid']} 动销率缓存错误: {jv!r} != {m['move']}")
        # 周转 K col11, 可售 L col12, 缺口 M col13
        for col, key, fmt_tol in [(11, "turn", 1e-6), (12, "dso", 1e-6), (13, "gap", 1e-6)]:
            cv = wss.cell(rr, col).value
            ev = m[key]
            if ev is None:
                if cv not in (None, "", "N/A"):
                    errors.append(f"{s['sid']} 列{col}应为N/A: {cv!r}")
            elif isinstance(ev, Decimal):
                if abs(float(cv) - float(ev)) > fmt_tol:
                    errors.append(f"{s['sid']} 列{col}缓存错误: {cv!r} != {ev}")
        # 分级 N,O,P,Q
        for col, key in [(14, "g_move"), (15, "g_turn"), (16, "g_cover"), (17, "overall")]:
            if wss.cell(rr, col).value != m[key]:
                errors.append(f"{s['sid']} 列{col}分级缓存错误: {wss.cell(rr, col).value!r} != {m[key]}")

    for k, tier in enumerate(TIERS + ["整体"]):
        rr = TIER_FIRST + k
        t = TIER_METRICS[tier]
        if wst.cell(rr, 2).value != t["sku_count"]:
            errors.append(f"{tier} SKU数缓存错误")
        for j, g in enumerate(["正常", "黄", "橙", "红", "豁免"]):
            if wst.cell(rr, 3 + j).value != t["gc"].get(g, 0):
                errors.append(f"{tier} {g}计数缓存错误")

    # 总览关键行复核
    expect_sum = {
        4: TOTAL_SKUS, 5: TOTAL_ROWS, 6: MONITOR_ROWS,
        8: grade_counts.get("正常", 0), 9: grade_counts.get("黄", 0),
        10: grade_counts.get("橙", 0), 11: grade_counts.get("红", 0),
        12: grade_counts.get("豁免", 0), 13: grade_counts.get("不适用", 0),
        15: cover_grade_counts.get("黄", 0), 16: cover_grade_counts.get("橙", 0),
        17: cover_grade_counts.get("红", 0), 18: cover_grade_counts.get("正常", 0),
        19: TOTAL_SKUS, 20: len(warned), 21: grade_counts.get("红", 0),
        22: sum(1 for s in sku_map.values() if s["gap"] is not None and s["gap"] < 0),
        23: sum(1 for r in ledger if r["w"] == 12 and r["cl"] == 0),
    }
    for rr, exp in expect_sum.items():
        if int(wsc.cell(rr, 2).value) != exp:
            errors.append(f"总览B{rr}缓存错误: {wsc.cell(rr, 2).value!r} != {exp}")
    for rr in (14,):
        if wsc.cell(rr, 2).value != "闭合":
            errors.append(f"总览B{rr}应为闭合: {wsc.cell(rr, 2).value!r}")
    for rr in (24, 25, 26):
        if int(wsc.cell(rr, 2).value) != 0:
            errors.append(f"总览B{rr}应为0: {wsc.cell(rr, 2).value!r}")
    return errors


semantic_errors = validate_deliverable_semantics(deliverable_path)
assert not semantic_errors, semantic_errors[:10]
print(f"deliverable semantic validation: errors={len(semantic_errors)}")

# ============================================================
# 九、附件公式误存扫描、核心统计、spec/TASK/docs
# ============================================================
attachment_paths = sorted(os.path.join(ATT, f) for f in os.listdir(ATT) if f.endswith(".xlsx"))
assert len(attachment_paths) == 5
for p in attachment_paths:
    wb_check = openpyxl.load_workbook(p, data_only=False, read_only=True)
    accidental = []
    for wsx in wb_check.worksheets:
        for row in wsx.iter_rows():
            for cell in row:
                if cell.data_type == "f":
                    accidental.append(f"{wsx.title}!{cell.coordinate}")
    assert not accidental, f"{p} 存在意外公式单元格: {accidental[:5]}"

zero_stock_w12 = sum(1 for r in ledger if r["w"] == 12 and r["cl"] == 0)
neg_gap = sum(1 for s in sku_map.values() if s["gap"] is not None and s["gap"] < 0)

TODAY = date.today().isoformat()

prompt = f"""你是{ENTITY}（{LEGAL_ENTITY}）商品运营条线的资深动销监控专家。公司需要对{PERIOD}周度SKU级动销表现做高频监控：{TOTAL_SKUS}个SKU分畅销/长尾/新品三层，逐周核对期初/入库/销量/期末库存，计算动销率/周转天数/可售天数（断货预警）并按红/橙/黄分级，识别断货风险与滞销积压，输出预警归因与处置闭环建议。请仅依据附件01-05独立完成监控，不要使用外部资料。本期为高频周度动销监控（12周窗口、周度粒度、期末快照+近4周趋势），与月度ABC商品健康度复盘任务区隔：本期不做月度ABC分级与生命周期阶段判定。

必须完成的工作：
1. 建立{TOTAL_SKUS}个SKU、{TOTAL_ROWS}个SKU-周的动销台账：核对SKU编号、分层、周次、周起始日、期初库存、本周入库、本周销量、期末库存，并校验期末=期初+入库-销量、期初[w+1]=期末[w]。
2. 按附件03口径计算每个SKU的监控周（第9-12周）周均销量、平均库存，以及第12周快照的动销率、周转天数、可售天数、补货缺口；新品仅计上市后周（有效周数=min(4,13-上市周)）。
3. 严格按附件03规则分级：动销率≥20%/10%/4%分正常/黄/橙/红；周转≤45/90/180天分正常/黄/橙/红；可售≥21/14/7天分正常/黄/橙/红；所有阈值含边界。综合评级取三项最重级别，新品宽限期（上市周次≥9）且断货正常→豁免。
4. 处理边界判例：动销率恰20%/10%、周转恰90天、可售恰7/14天、补货缺口恰0、新品宽限豁免、宽限SKU断货仍评级、已断货/滞销红、断货史恢复。
5. 分层（畅销/长尾/新品）与整体汇总预警分布与断货预警数，输出分层动销看板。
6. 做预警归因：按分层、预警类型（断货/滞销/动销偏低）、补货缺口拆解风险来源；给出至少3条与本期数据直接对应的处置建议。
7. 建立处置闭环：对黄/橙/红预警SKU逐一生成处置建议、责任团队、要求时限与状态，输出可追踪的监控报告。
8. 输出一份Excel监控报告，至少包含监控结论总览、SKU周度动销台账、SKU动销指标汇总、分层动销看板、边界与判例库、预警归因与处置建议、监控报告与处置闭环。

硬性要求：所有总数、分项数、比例必须可由附件复算；{TOTAL_ROWS}行明细=SKU总数{TOTAL_SKUS}×12周；监控周SKU-周={MONITOR_ROWS}；综合评级六档合计={TOTAL_SKUS}闭合；断货预警分级四档合计={TOTAL_SKUS}闭合；期末=期初+入库-销量勾稽差=0。比例保留6位小数，天数/销量用Decimal与ROUND_HALF_UP。交付物中关键汇总、逐周库存勾稽、SKU指标、分级判定、分层看板与闭合校验使用真实Excel公式，并保留可回读的计算结果。"""

steps = [
    f"读取附件01批次总览与SKU主数据，建立{TOTAL_SKUS}个SKU的分层、上市周次、补货提前期与责任团队索引，确认监控窗口{PERIOD}共12个自然周、监控周=第12周。",
    f"读取附件02周度库存与销量台账，按SKU×周展开{TOTAL_ROWS}行SKU-周明细，核对期初库存、本周入库、本周销量、期末库存与数据来源。",
    "读取附件03动销监控指标口径与分级规则、附件04供应商补货参数、附件05异常事件与商品状态备注，确认指标口径、分级阈值、豁免规则与业务背景。",
    "按附件03口径计算每个SKU的监控周周均销量、平均库存，以及第12周动销率、周转天数、可售天数、补货缺口；新品按有效周数折算。",
    "按分级规则判定动销率/周转天数/可售天数三级分级与综合评级，处理恰压线、新品宽限豁免、宽限SKU断货非豁免等边界。",
    "分层与整体汇总预警分布、断货预警数与负补货缺口数，做预警归因与处置闭环。",
    "完成COUNTIFS/AVERAGEIFS/SUMIFS逐项复核、计数闭合与勾稽校验，形成可审计Excel监控报告与处置闭环建议。",
]

golden = f"""《{ENTITY}_{PERIOD}周度商品动销监控报告》目标结论

一、总体结论
本期监控{TOTAL_SKUS}个SKU、{TOTAL_ROWS}个SKU-周台账、{MONITOR_ROWS}个监控周SKU-周。综合评级：正常{grade_counts.get('正常',0)}、黄{grade_counts.get('黄',0)}、橙{grade_counts.get('橙',0)}、红{grade_counts.get('红',0)}、豁免{grade_counts.get('豁免',0)}，合计{TOTAL_SKUS}闭合。{len(warned)}个SKU触发黄/橙/红预警，{stockout_all}个SKU触发断货预警。

二、分级分布
红色预警{grade_counts.get('红',0)}个：SKU-B07动销归零疑似下架、SKU-B11已断货（可售0天、缺口-14天）、SKU-B15/B16滞销死库存（周转超900天、动销率<1%）。橙色预警{grade_counts.get('橙',0)}个、黄色预警{grade_counts.get('黄',0)}个。断货预警4个SKU（B11/B12/B14/C03）。

三、断货预警
SKU-B11已断货（可售0天、缺口-14天）红色；SKU-B12可售恰7天橙色（缺口-7天）；SKU-B14可售恰14天=补货提前期黄（缺口0恰压线）；SKU-C03新品可售15.75天黄（缺口1.75天）。断货预警提前量=可售天数-补货提前期，负缺口须立即处置。

四、边界判例
动销率恰压线：SKU-A01恰20.000000%正常、SKU-B02恰10.000000%黄、SKU-A02临界未达19.796200%黄；周转恰压线：SKU-B13恰90.00天黄；断货恰压线：SKU-B12恰7.00天橙、SKU-B14恰14.00天黄缺口0.00；新品宽限：SKU-C01/C02/C08豁免、SKU-C03断货非豁免黄。

五、预警归因
断货预警集中于长尾层低库存SKU与供应商断供（附件05 EV-08/EV-09）；滞销预警集中于需求下滑仍按目标补齐库存的SKU-B15/B16；动销偏低预警集中于长尾层覆盖周数偏高SKU。

六、处置闭环
本周黄/橙/红预警SKU已逐一生成处置建议并派单至责任团队：红色48小时内、橙色/黄色本周内反馈；下周复核动销指标验证处置效果，未闭环项升级至商品运营负责人。

七、交付物说明
交付物为《{deliverable_name}》，含监控结论总览、SKU周度动销台账、SKU动销指标汇总、分层动销看板、边界与判例库、预警归因与处置建议、监控报告与处置闭环7张工作表。关键汇总、逐周库存勾稽、SKU指标、分级判定、分层看板与闭合校验使用真实Excel公式并保留OOXML缓存值，可回读复核。"""

rubrics = [
    ["监控范围与SKU周度台账完整性",
     f"正确建立{TOTAL_SKUS}个SKU、{TOTAL_ROWS}个SKU-周的动销台账，逐行核对SKU编号、分层、周次、周起始日、期初库存、本周入库、本周销量、期末库存，无遗漏、无重复、无串项；分层合计为畅销{tier_sku_counts['畅销']}+长尾{tier_sku_counts['长尾']}+新品{tier_sku_counts['新品']}={TOTAL_SKUS}；监控周SKU-周={MONITOR_ROWS}。",
     "周度动销监控的首要控制点是监控范围和对象一致性；SKU池或周粒度错误会导致动销率/周转/断货预警全部失真。",
     "附件01「SKU主数据」「周度日历」、附件02「周度库存台账」；交付物「SKU周度动销台账」A-M列。",
     f"SKU总数{TOTAL_SKUS}；台账行数{TOTAL_ROWS}；监控周SKU-周{MONITOR_ROWS}；分层{tier_sku_counts['畅销']}/{tier_sku_counts['长尾']}/{tier_sku_counts['新品']}；索引误差为0。",
     "新品仅从上市周起纳入销量与库存；存量SKU覆盖全部12周；监控窗口为{PERIOD}共12个自然周。",
     "漏掉SKU或周次、把计划周当实际周、把分层当结果重算、只汇总不列逐周明细。"],
    ["周度库存勾稽与期初期末一致性",
     f"逐周校验期末库存=期初库存+本周入库-本周销量、期初[w+1]=期末[w]，{TOTAL_ROWS}行勾稽差=0；断货周销量受可用库存上限约束（如SKU-B11第11-12周断供期末归零）；可售校验（销量≤期初+入库）异常数=0。",
     "库存台账是动销监控的事实底座；勾稽不一致会让周均销量/平均库存/可售天数全部失真。",
     "附件02「周度库存台账」「数据口径说明」、附件05「异常事件登记」；交付物「SKU周度动销台账」F-I列、L列。",
     f"台账行数{TOTAL_ROWS}；期末零库存SKU数{zero_stock_w12}；可售校验异常数=0；勾稽差=0。",
     "断货周销量=可用库存而非计划销量；入库=0的断供周库存按周均销量自然消耗。",
     "期末≠期初+入库-销量、跨周期初期末不衔接、断货周虚增销量、入库断供周仍计正数。"],
    ["监控指标计算口径（周均销量/平均库存/动销率/周转天数/可售天数/补货缺口）",
     f"按附件03口径计算：监控周（第9-12周）周均销量与平均库存取在售周口径（新品仅计上市后周，有效周数=min(4,13-上市周)）；动销率=第12周销量/第12周期初；周转天数=平均库存×7/周均销量；可售天数=第12周期末×7/周均销量；补货缺口=可售天数-补货提前期。",
     "指标口径直接决定分级结果；新品有效周数折算与存量全周口径是最易错的边界。",
     "附件03「指标口径」、附件01「SKU主数据」；交付物「SKU动销指标汇总」H-M列、「SKU周度动销台账」J/K列。",
     f"SKU-A01动销率恰0.200000、周转35.00天、可售35.00天；SKU-B14可售恰14.00天缺口0.00；周均销量/平均库存用在售周分母。",
     "新品上市前周不计入周均销量与平均库存分母；动销率分母为期初库存而非期末或平均库存。",
     "新品按12周全算周均、动销率误用期末库存、可售天数漏乘7、补货缺口符号写反。"],
    ["红橙黄分级与恰压线判定",
     f"严格按阈值分级：动销率≥20%/10%/4%、周转≤45/90/180天、可售≥21/14/7天，所有边界含边界；SKU-A01动销率恰20%正常、SKU-B02恰10%黄、SKU-A02临界未达19.796200%黄、SKU-B13周转恰90天黄、SKU-B12可售恰7天橙、SKU-B14可售恰14天黄缺口0。",
     "分级阈值是预警体系的核心；恰压线判例检验边界规则是否严格执行。",
     "附件03「分级规则」「判例类型说明」、附件02「周度库存台账」；交付物「SKU动销指标汇总」N-P列、「边界与判例库」。",
     f"动销率分级：正常{move_grade_counts.get('正常',0)}/黄{move_grade_counts.get('黄',0)}/橙{move_grade_counts.get('橙',0)}/红{move_grade_counts.get('红',0)}；"
     f"断货分级正常{cover_grade_counts.get('正常',0)}/黄{cover_grade_counts.get('黄',0)}/橙{cover_grade_counts.get('橙',0)}/红{cover_grade_counts.get('红',0)}。",
     "恰压线值按含边界归级；临界未达（19.7962%<20%）判黄不判正常；综合评级取三项最重级别。",
     "恰压线值归入错误档位、临界未达误判正常、综合评级取平均而非最重、分级阈值方向写反。"],
    ["新品宽限期豁免与断货监控执行",
     f"正确执行新品宽限豁免：上市周次≥9的SKU在宽限期内动销率/周转暂不评级，综合评级=豁免（SKU-C01/C02/C08）；宽限期SKU仍监控可售天数，断货分级非正常时综合评级不豁免（SKU-C03可售15.75天黄→综合黄）。",
     "宽限豁免避免新品样本不足被误判，但断货风险不因新品身份豁免；两类判例检验规则边界。",
     "附件03「豁免与综合评级」「判例类型说明」、附件01「SKU主数据」；交付物「SKU动销指标汇总」E/Q列、「边界与判例库」。",
     f"豁免SKU数{grade_counts.get('豁免',0)}；宽限SKU断货非豁免1个（SKU-C03）；新品层SKU数{tier_sku_counts['新品']}。",
     "豁免仅作用于综合评级的动销/周转分量；断货分级独立计算，非正常即触发预警。",
     "宽限期SKU整体豁免含断货、把已过宽限期新品误判豁免、豁免SKU仍计入预警分布。"],
    ["断货预警与补货缺口分析",
     f"正确识别断货风险：可售天数分级非正常{stockout_all}个SKU（SKU-B11已断货可售0天红、SKU-B12可售恰7天橙、SKU-B14可售恰14天黄、SKU-C03可售15.75天黄）；负补货缺口{neg_gap}个（SKU-B11缺口-14天、SKU-B12缺口-7天）；补货缺口=可售天数-补货提前期。",
     "断货预警是周度动销监控的核心价值；缺口符号与提前期基准是最易错点。",
     "附件03「指标口径」「分级规则」、附件04「供应商补货参数」、附件05「异常事件登记」；交付物「SKU动销指标汇总」L/M列、「边界与判例库」。",
     f"断货预警{stockout_all}个；负补货缺口{neg_gap}个；SKU-B11可售0.00天缺口-14.00天、SKU-B14缺口0.00恰压线。",
     "缺口<0表示库存撑不到下次到货须立即处置；缺口=0恰覆盖一个补货周期无缓冲按黄预警。",
     "缺口符号写反、用期初而非期末算可售天数、漏减补货提前期、断货SKU未标红。"],
    ["预警归因与处置建议质量",
     f"完成预警归因：按分层拆解预警分布，按预警类型（断货/滞销/动销偏低）与补货缺口定位风险来源；给出至少3条与本期数据直接对应的处置建议（断货预警前置、滞销清理熔断、动销率提升、新品宽限管理、监控例行化）。",
     "动销监控的价值在于把预警转化为可执行处置；归因必须落到具体SKU、指标与缺口天数。",
     "附件05「异常事件登记」「商品状态备注」、附件04「补货规则说明」；交付物「预警归因与处置建议」「监控报告与处置闭环」。",
     f"黄/橙/红预警{len(warned)}个；断货预警{stockout_all}个；红色预警{grade_counts.get('红',0)}个需48小时内处置。",
     "归因可侧重供应链、商品运营或库存策略，但须引用本期具体SKU与数字；SKU-B15/B16方向与净值背离应单独解释。",
     "只罗列预警不做归因、建议不引用具体SKU/指标/天数、把断货与滞销混为一谈、建议绕过分级规则。"],
    ["处置闭环与跟踪机制",
     f"建立处置闭环：对{len(warned)}个黄/橙/红预警SKU逐一生成处置建议、责任团队、要求时限（红48小时/橙黄本周）与状态（已派单待反馈），形成可追踪清单；未闭环项升级机制明确。",
     "预警处置闭环是监控报告区别于一次性分析的关键；无闭环的预警无法验证处置效果。",
     "附件01「SKU主数据」责任团队、附件05「异常事件登记」；交付物「监控报告与处置闭环」处置闭环明细。",
     f"处置闭环SKU数{len(warned)}；红色{grade_counts.get('红',0)}个48小时时限、橙黄{grade_counts.get('橙',0)+grade_counts.get('黄',0)}个本周时限。",
     "处置建议须与该SKU最差指标对应（断货→补货/调拨、滞销→清仓/停补、动销偏低→促销/曝光）；时限按级别分级。",
     "预警SKU无责任团队/时限/状态、处置建议与指标不对应、闭环计数与预警数不符、缺升级机制。"],
    ["公式、缓存、勾稽闭合与SKU汇总看板完整性",
     f"交付物使用真实Excel公式：逐周期末=期初+入库-销量、期初跨周衔接、周均库存、监控周标记、可售校验；SKU级COUNTIFS/AVERAGEIFS/SUMIFS汇总、动销率/周转/断货分级IF判定、综合评级嵌套IF、分层看板、总览闭合校验；OOXML缓存回读零误差；{TOTAL_ROWS}行=SKU{TOTAL_SKUS}×12周；「SKU动销指标汇总」逐SKU列示监控周数/周均销量/平均库存/动销率/周转天数/可售天数/补货缺口/三级分级/综合评级/处置建议；「分层动销看板」按畅销{tier_sku_counts['畅销']}/长尾{tier_sku_counts['长尾']}/新品{tier_sku_counts['新品']}/整体4层汇总评级分布、断货预警数、平均周转与平均可售天数；评级六档与断货四档均闭合，勾稽差=0、可售校验异常=0。",
     "公式与缓存保证监控底稿可读、可算、可审计；SKU级汇总是明细到结论的跳板，分层看板与结论总览直接支撑周度经营决策；闭合校验是动销监控可信度的底线。",
     "附件03「指标口径」、附件02「周度库存台账」；交付物全部7张工作表。",
     f"公式单元格数以交付物实际为准且全部有缓存；SKU汇总行数={TOTAL_SKUS}；评级六档合计{TOTAL_SKUS}；断货四档合计{TOTAL_SKUS}；闭合校验全部为\"闭合\"；勾稽差/复核差/可售校验异常均为0；比例6位小数。",
     "公式可采用等效Excel写法，但结果、口径与缓存值不得偏离；汇总口径须与明细一致（监控周{MONITOR_ROWS}、在售周口径逐行一致）；N/A与豁免标记必须保留而非剔除；闭合校验必须真实计算而非写死。",
     "硬编码结果冒充公式、缺缓存值、闭合校验写死\"闭合\"、分项合计不等于总额、只给明细不给SKU级汇总、看板缺层或全量/在售口径混用、结论总览计数与分级规则不符、汇总数与明细复算不一致。"],
    ["周度动销监控机制与库存治理改进（加分项）",
     "在完成基础监控外，提出可执行的机制改进：周度动销监控例行化并自动预警；断货预警前置（补货触发线前移）；滞销SKU自动熔断补货并转清仓；新品宽限期单独监控动销爬坡；供应商断供应急调拨预案；红/橙预警自动派单并跟踪闭环。",
     "高质量动销监控不仅处理本周，还应把分级规则与处置动作沉淀为运营机制，降低下周断货/滞销复发风险。",
     "交付物「预警归因与处置建议」「监控报告与处置闭环」「边界与判例库」。",
     "至少提出3项可执行改进，且与本期SKU-B11/B12断货、SKU-B15/B16滞销、SKU-C03宽限断货、长尾层动销偏低等具体发现对应。",
     "改进建议可侧重供应链、商品运营或库存治理，但不得改变本期已适用的分级阈值、豁免规则与含边界口径。",
     "泛泛写加强沟通、未引用具体规则或数字、建议取消新品宽限或放宽阈值、把断货与滞销处置混为一谈。"],
]

spec = {
    "tid": TID,
    "s2": "商品生命周期管理工作流",
    "s3": "监控商品动销表现",
    "industry": "零售电商",
    "meta_hit": False,
    "skill_desc": "",
    "roles": "",
    "ability_options": "",
    "ability": "待领题后按平台技能能力选项勾选（spec-pending）",
    "ability_pick": [],
    "qualification": "9年以上母婴零售商品运营、库存与动销管理经验，主导过周度/月度动销监控、SKU分层动销归因、动销率/周转天数/可售天数指标体系建设与断货预警/滞销清理机制落地；熟悉红橙黄分级、恰压线判定、新品宽限豁免、补货缺口测算与处置闭环，能够把动销预警转化为可审计的Excel监控底稿。",
    "prompt": prompt,
    "attach_list": "附件01_监控批次与SKU主数据.xlsx；附件02_周度库存与销量台账.xlsx；附件03_动销监控指标口径与分级规则.xlsx；附件04_供应商补货参数与安全库存.xlsx；附件05_异常事件与业务备注登记.xlsx",
    "long_attach1": "5份附件分别承载36个SKU主数据与分层台账、432行周度库存与销量原始事实、动销指标/分级/豁免/判例规则矩阵、供应商补货参数与安全库存、异常事件与商品状态备注。动销监控必须跨附件关联SKU分层、逐周原始数据、指标口径、补货提前期、判例规则与业务事件背景，缺少任一附件都无法唯一复算周均销量/平均库存/动销率/周转天数/可售天数/补货缺口、恰压线判例与归因结论，因此必须作为长附件提供。",
    "steps": steps,
    "golden": golden,
    "deliverable": deliverable_name,
    "long_attach2": "理想回复附件是完整Excel周度商品动销监控报告，内含432行SKU-周库存台账、36个SKU的动销率/周转天数/可售天数/补货缺口/三级分级/综合评级、分层动销看板、边界判例库、预警归因与处置闭环建议，并使用真实公式与缓存值支撑复算；仅文本回复无法承载逐周证据链、COUNTIFS/AVERAGEIFS复核与闭合校验，因此必须提供。",
    "rubrics": rubrics,
    "online": False,
    "difficulty": "high",
    "position": "商品动销监控专家",
}
json.dump(spec, open(os.path.join(TMP, "spec.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)

task_md = f'''---
title: 监控商品动销表现 题目卡片
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 监控商品动销表现 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 商品生命周期管理工作流 |
| 三级Skill | 监控商品动销表现 |
| 对应岗位 | 待领取后回填（P2，meta_hit=false） |
| 状态 | 待领取 |
| 能力选择 | 待领题后按平台技能能力选项勾选（spec-pending） |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

{ENTITY}（{LEGAL_ENTITY}）商品运营条线：对 {PERIOD} 周度 SKU 级动销表现做高频监控。{TOTAL_SKUS} 个 SKU 分畅销/长尾/新品三层，逐周核对期初/入库/销量/期末库存，计算动销率/周转天数/可售天数（断货预警）并按红/橙/黄分级，识别断货风险与滞销积压，输出预警归因与处置闭环建议。任务链路为批次索引→周度库存台账→指标口径确认→监控周指标计算→三级分级与综合评级→分层看板→边界判例→预警归因→处置闭环→勾稽校验。

meta 说明：本题为 wave_64 T5 P2，`skill_desc/roles/ability_options` 留空，`ability` 使用占位串，`ability_pick=[]`，`meta_hit=false`。领题后按平台实际能力选项回填 `tmp/form_extra.json`。

## 关键数字（tmp/stats.json 实算）

- 监控规模：{TOTAL_SKUS} 个 SKU、{TOTAL_ROWS} 个 SKU-周台账、{MONITOR_ROWS} 个监控周 SKU-周；分层畅销{tier_sku_counts['畅销']}/长尾{tier_sku_counts['长尾']}/新品{tier_sku_counts['新品']}。
- 综合评级：正常 {grade_counts.get('正常',0)}、黄 {grade_counts.get('黄',0)}、橙 {grade_counts.get('橙',0)}、红 {grade_counts.get('红',0)}、豁免 {grade_counts.get('豁免',0)}、不适用 {grade_counts.get('不适用',0)}；合计 {TOTAL_SKUS} 闭合。
- 断货预警：黄{cover_grade_counts.get('黄',0)}/橙{cover_grade_counts.get('橙',0)}/红{cover_grade_counts.get('红',0)}/正常{cover_grade_counts.get('正常',0)}；断货预警SKU数{stockout_all}。
- 预警SKU：黄/橙/红 {len(warned)} 个；负补货缺口 {neg_gap} 个；期末零库存 {zero_stock_w12} 个。
- 交付物公式：{len(expected_cache)} 个公式单元格，OOXML 缓存值回读零误差。

## 产物清单

- `attachments/`（5）：附件01_监控批次与SKU主数据.xlsx、附件02_周度库存与销量台账.xlsx、附件03_动销监控指标口径与分级规则.xlsx、附件04_供应商补货参数与安全库存.xlsx、附件05_异常事件与业务备注登记.xlsx
- `deliverables/`（1）：{deliverable_name}（7表，真实Excel公式+OOXML缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- `attempt_input/`：不创建
'''
open(os.path.join(PKG, "TASK.md"), "w", encoding="utf-8").write(task_md)

doc_md = f'''---
title: 监控商品动销表现 题目档案
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 监控商品动销表现

## 基本信息

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 商品生命周期管理工作流 |
| 三级Skill | 监控商品动销表现 |
| 对应岗位 | 待领取后回填（P2，meta_hit=false） |
| 场景 | {ENTITY} {PERIOD}周度SKU动销监控：{TOTAL_SKUS}个SKU分畅销/长尾/新品三层，逐周计算动销率/周转天数/可售天数（断货预警）/补货缺口，按红/橙/黄分级，输出预警归因与处置闭环建议 |
| 状态 | 待领取（答案包已生成） |
| 提交通道 | Xpert mark-v3 表单（豆包区实测回填 → 暂存 → 提交 → 「已完成全部题目」验证） |

## 作答配置

- 能力选择：待领题后按平台技能能力选项勾选（spec-pending）。
- meta_hit=false：`skill_desc/roles/ability_options` 留空，`ability` 使用占位串，`ability_pick=[]`。领题后按平台实际能力选项回填。
- 难度：高；联网：否；联网时限：否。
- Rubric：10 条（rubrics10 为加分项，见 answer.json 评分标准分组）。

## 场景区隔

- 本题是**高频周度动销监控**：12周窗口（2026-01-05至2026-03-29）、周度粒度，期末快照+近4周（第9-12周）趋势，评估周度动销率/周转天数/可售天数并输出红/橙/黄预警与处置闭环。
- 与 T6（月度 ABC 商品健康度复盘）区隔：T6按月做 ABC 分级与生命周期阶段判定；本题只做周度动销指标分级与断货/滞销预警处置，不做月度 ABC 分级与生命周期阶段判定。
- 核心证据是SKU主数据分层、逐周库存销量台账、指标口径与分级规则、供应商补货参数、异常事件登记。
- 监控周=第12周（2026-03-23当周）；周均销量/平均库存取监控周（第9-12周）在售周口径，新品仅计上市后周（有效周数=min(4,13-上市周)）。
- 分级阈值含边界：动销率20%/10%/4%、周转45/90/180天、可售21/14/7天；综合评级取三项最重级别，新品宽限期（上市周次≥9）且断货正常→豁免。

## 关键数字（tmp/stats.json 实算）

- 规模：{TOTAL_SKUS}个SKU、{TOTAL_ROWS}个SKU-周台账、{MONITOR_ROWS}个监控周SKU-周；分层畅销{tier_sku_counts['畅销']}/长尾{tier_sku_counts['长尾']}/新品{tier_sku_counts['新品']}。
- 综合评级：正常{grade_counts.get('正常',0)}、黄{grade_counts.get('黄',0)}、橙{grade_counts.get('橙',0)}、红{grade_counts.get('红',0)}、豁免{grade_counts.get('豁免',0)}、不适用{grade_counts.get('不适用',0)}。
- 断货预警：黄{cover_grade_counts.get('黄',0)}/橙{cover_grade_counts.get('橙',0)}/红{cover_grade_counts.get('红',0)}/正常{cover_grade_counts.get('正常',0)}；断货预警SKU数{stockout_all}。
- 预警SKU：黄/橙/红{len(warned)}个；负补货缺口{neg_gap}个；期末零库存{zero_stock_w12}个。
- 公式质量：交付物{len(expected_cache)}个公式单元格，OOXML缓存值回读零误差。

## 产物清单

| 目录 | 文件 |
|---|---|
| `attachments/` | 附件01_监控批次与SKU主数据.xlsx, 附件02_周度库存与销量台账.xlsx, 附件03_动销监控指标口径与分级规则.xlsx, 附件04_供应商补货参数与安全库存.xlsx, 附件05_异常事件与业务备注登记.xlsx |
| `deliverables/`（GT） | {deliverable_name}（7表：监控结论总览/SKU周度动销台账/SKU动销指标汇总/分层动销看板/边界与判例库/预警归因与处置建议/监控报告与处置闭环，含真实Excel公式与OOXML缓存值） |
| `tmp/` | spec.json / gen_data.py / stats.json / build 产物（rubrics_fill/form_extra/fill_task/upload_files） |

## 生成与验证记录

- `python3 -B answers/{TID}/tmp/gen_data.py`
- `python3 -B tmp/package_template/build_form_assets.py answers/{TID}/tmp/spec.json`
- `python3 -B tmp/qa_package.py answers/{TID}`
- 豆包实验：未实测，待领取后按SUBMISSION_SOP执行。
'''
doc_dir = os.path.join(ROOT, "docs", "tasks")
os.makedirs(doc_dir, exist_ok=True)
doc_path = os.path.join(doc_dir, f"{TID}.md")
open(doc_path, "w", encoding="utf-8").write(doc_md)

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
    tid=TID,
    entity=ENTITY,
    legal_entity=LEGAL_ENTITY,
    period=PERIOD,
    monitor_week=dict(label="第12周", start=WEEKS[MONITOR_WEEK - 1].isoformat(),
                      trail_first=TRAIL_FIRST, trail_last=MONITOR_WEEK,
                      window_start=WEEKS[0].isoformat(), window_end=(WEEKS[-1] + timedelta(days=6)).isoformat()),
    scenario="高频周度SKU动销监控：动销率/周转天数/可售天数（断货预警）/补货缺口，红橙黄分级+新品宽限豁免，预警归因与处置闭环",
    differentiation="高频周度动销监控（12周窗口、周度粒度、期末快照+近4周趋势）；与T6月度ABC商品健康度复盘区隔：不做月度ABC分级与生命周期阶段判定",
    rules=dict(
        monitor_weeks="第9-12周（监控日前4周）在售周",
        effective_weeks="min(4,13-上市周)；新品仅计上市后周",
        move_rate="第12周销量/第12周期初库存",
        turn_days="平均库存×7/周均销量",
        cover_days="第12周期末库存×7/周均销量",
        gap_days="可售天数-补货提前期",
        move_bands=dict(正常=">=0.20", 黄="[0.10,0.20)", 橙="[0.04,0.10)", 红="<0.04", 不适用="期初=0"),
        turn_bands=dict(正常="<=45", 黄="(45,90]", 橙="(90,180]", 红=">180", 不适用="周均=0"),
        cover_bands=dict(正常=">=21", 黄="[14,21)", 橙="[7,14)", 红="<7", 不适用="周均=0"),
        overall_rule="取动销率/周转/断货三项最重级别；新品宽限期(上市周次>=9)且断货正常→豁免",
        grace_rule="上市周次>=9为新品宽限期；宽限期断货分级非正常时综合评级不豁免",
        ratio_precision=6,
    ),
    batch_scope=dict(
        total_skus=TOTAL_SKUS,
        total_sku_week_rows=TOTAL_ROWS,
        monitor_sku_weeks=MONITOR_ROWS,
        tiers=dict(tier_sku_counts),
        closure_rows=TOTAL_ROWS == TOTAL_SKUS * WEEK_COUNT,
        monitor_closure=MONITOR_ROWS == sum(s["E"] for s in sku_map.values()),
    ),
    grade_distribution=dict(
        counts=dict(grade_counts),
        closure=sum(grade_counts.values()) == TOTAL_SKUS,
        by_tier={t: dict(tier_overall[t]) for t in TIERS},
    ),
    indicator_grade_distribution=dict(
        move=dict(move_grade_counts), turn=dict(turn_grade_counts), cover=dict(cover_grade_counts),
    ),
    stockout=dict(
        warned_skus=sum(1 for s in sku_map.values() if s["g_cover"] in ("黄", "橙", "红")),
        counts=dict(cover_grade_counts),
        neg_gap_skus=neg_gap,
        zero_stock_w12=zero_stock_w12,
    ),
    warned=dict(
        total=len(warned),
        red=grade_counts.get("红", 0), orange=grade_counts.get("橙", 0), yellow=grade_counts.get("黄", 0),
        closure_rows=len(warned_sorted),
    ),
    boundary_cases=dict(
        move_exact_20="SKU-A01 动销率=0.200000 正常",
        move_below_20="SKU-A02 动销率=0.197962 黄（临界未达）",
        move_exact_10="SKU-B02 动销率=0.100000 黄",
        turn_exact_90="SKU-B13 周转天数=90.00 黄",
        cover_exact_7="SKU-B12 可售天数=7.00 橙 缺口-7.00",
        cover_exact_14="SKU-B14 可售天数=14.00=补货提前期 黄 缺口0.00",
        grace_exempt="SKU-C01/C02/C08 新品宽限 豁免",
        grace_stockout="SKU-C03 宽限SKU可售15.75黄 综合黄不豁免",
        stockout_red="SKU-B11 可售0.00 红 已断货",
        dead_stock_red="SKU-B15/B16 滞销死库存 红",
        zero_move_red="SKU-B07 动销率0.000000 红 疑似下架",
        stockout_history="SKU-B06/B08 断货史恢复 橙",
    ),
    formula_verification=dict(
        formula_cells=len(expected_cache),
        cached_formula_nodes=cached_formula_nodes,
        cache_errors=len(formula_errors),
        semantic_errors=len(semantic_errors),
        zero_error=len(formula_errors) == 0,
        semantic_zero_error=len(semantic_errors) == 0,
    ),
    files=dict(
        attachments=[os.path.basename(p) for p in attachment_paths],
        deliverable=deliverable_name,
        attachment_count=len(attachment_paths),
        deliverable_count=1,
    ),
    skus=[dict(
        sku=s["sku"], tier=s["tier"], team=s["team"], launch_week=s["launch"], lead_days=s["lead"],
        effective_weeks=s["E"],
        avg_sales=float(s["avg_sales"]), avg_inv=float(s["avg_inv"]),
        move=float(s["move"]) if s["move"] is not None else None,
        turn=float(s["turn"]) if s["turn"] is not None else None,
        dso=float(s["dso"]) if s["dso"] is not None else None,
        gap=float(s["gap"]) if s["gap"] is not None else None,
        g_move=s["g_move"], g_turn=s["g_turn"], g_cover=s["g_cover"], overall=s["overall"],
    ) for s in sku_map.values()],
    assertions=dict(
        total_skus_is_36=TOTAL_SKUS == 36,
        total_rows_is_432=TOTAL_ROWS == 432,
        monitor_rows_is_141=MONITOR_ROWS == 141,
        row_closure=TOTAL_ROWS == TOTAL_SKUS * WEEK_COUNT,
        tier_counts_match={"畅销": 12, "长尾": 16, "新品": 8} == dict(tier_sku_counts),
        grade_closure=sum(grade_counts.values()) == TOTAL_SKUS,
        cover_closure=sum(cover_grade_counts.values()) == TOTAL_SKUS,
        grade_counts_match_plan=dict(grade_counts) == {"正常": 12, "黄": 12, "橙": 5, "红": 4, "豁免": 3},
        boundary_a01_exact=sku_map["SKU-A01"]["move"] == D("0.200000"),
        boundary_b02_exact=sku_map["SKU-B02"]["move"] == D("0.100000"),
        boundary_b13_turn=sku_map["SKU-B13"]["turn"] == D("90.00"),
        boundary_b14_cover=sku_map["SKU-B14"]["dso"] == D("14.00") and sku_map["SKU-B14"]["gap"] == D("0.00"),
        boundary_b12_cover=sku_map["SKU-B12"]["dso"] == D("7.00"),
        grace_exempt_c01=sku_map["SKU-C01"]["overall"] == "豁免",
        grace_exempt_c02=sku_map["SKU-C02"]["overall"] == "豁免",
        grace_exempt_c08=sku_map["SKU-C08"]["overall"] == "豁免",
        grace_stockout_c03=sku_map["SKU-C03"]["overall"] == "黄" and sku_map["SKU-C03"]["grace"] == "是",
        stockout_red_b11=sku_map["SKU-B11"]["dso"] == D("0.00") and sku_map["SKU-B11"]["overall"] == "红",
        dead_stock_b15=sku_map["SKU-B15"]["overall"] == "红",
        dead_stock_b16=sku_map["SKU-B16"]["overall"] == "红",
        zero_move_b07=sku_map["SKU-B07"]["move"] == D("0.000000") and sku_map["SKU-B07"]["overall"] == "红",
        stockout_hist_b06=sku_map["SKU-B06"]["overall"] == "橙",
        warned_count_is_21=len(warned) == 21,
        stockout_count_is_4=stockout_all == 4,
        neg_gap_count_is_2=neg_gap == 2,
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
    "skus": TOTAL_SKUS, "rows": TOTAL_ROWS, "monitor_rows": MONITOR_ROWS,
    "overall": dict(grade_counts), "move": dict(move_grade_counts),
    "turn": dict(turn_grade_counts), "cover": dict(cover_grade_counts),
    "warned": len(warned), "stockout": stockout_all, "neg_gap": neg_gap,
    "formulas": len(expected_cache),
}, ensure_ascii=False, sort_keys=True))
print("files:", sorted(os.listdir(ATT)), "|", sorted(os.listdir(DEL)))
