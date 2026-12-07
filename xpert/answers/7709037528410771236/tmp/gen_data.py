#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037528410771236 国际履约工作流 > 识别跨境清关异常（P2，meta_hit=false）
场景：棉朵BloomBaby 母婴跨境电商 2026-07-01~2026-09-30（Q3，92天）目的国清关
      拒收/退运专项——108条跨境清关异常候选记录（6目的国×4物流渠道×5类拒收原因），
      覆盖异常识别（已拒收/已放行误报/查验中三态判定）、拒收原因归因、
      退运成本五要素测算（仓储滞留费/退运运费/清关代理费/销毁弃货及变现费/货值核销）、
      申诉材料清单生成、五层归集闭合校验与结构化测算底稿输出。
      与同波 T5（出口侧清关异常：单证/查验/税费/归类）区隔：本题为目的国进口端
      拒收与退运链路专项。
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

TID = "7709037528410771236"
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
TMP = HERE
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ENTITY = "棉朵BloomBaby"
LEGAL_ENTITY = "棉朵（上海）母婴科技有限公司"
PERIOD_START = date(2026, 7, 1)
PERIOD_END = date(2026, 9, 30)
PERIOD_DAYS = (PERIOD_END - PERIOD_START).days + 1   # 92
REPORT_DATE = date(2026, 10, 15)
REVIEW_DATE = date(2026, 10, 30)
ASOF_STR = REPORT_DATE.isoformat()

# 异常分级阈值（申报货值USD，恰压线按低档判定）
TH_MAJOR = Decimal("2000.00")   # 申报货值>2000 判重大异常
TH_MINOR = Decimal("600.00")    # 申报货值>600 且≤2000 判一般异常，≤600 判轻微异常
RATE_HIGH = Decimal("0.0030")   # 目的国拒收率>0.30% 判高拒收率国家
RATE_WATCH = Decimal("0.0020")  # >0.20% 且≤0.30% 判关注国家，≤0.20% 判正常
SHARE_MAIN = Decimal("0.30")    # 拒收原因/退运方式成本占比≥30% 判主要来源
APPEAL_PRIOR_AMT = Decimal("1500")  # 申诉优先级：涉案货值>1500 或窗口剩余≤7天判高
RES_FEE_RATE = Decimal("0.05")  # 当地转售变现服务费率（按申报货值）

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
# 二、主数据：目的国、渠道、拒收原因、退运方式、品类、发货分母
# ============================================================
# 目的国：code, 名称, 代表清关口岸, 日仓储费USD/件, 销毁费USD/件, 弃货费USD/票,
#         当地变现率, 清关代理费USD/票, 申诉窗口天数
COUNTRIES = [
    ("US", "美国", "洛杉矶国际口岸", D("0.60"), D("3.50"), D("25.00"), D("0.35"), D("45.00"), 30),
    ("DE", "德国", "汉堡口岸", D("0.85"), D("4.20"), D("30.00"), D("0.30"), D("60.00"), 45),
    ("JP", "日本", "东京口岸", D("0.55"), D("5.00"), D("20.00"), D("0.40"), D("55.00"), 20),
    ("AU", "澳大利亚", "悉尼口岸", D("0.70"), D("3.80"), D("28.00"), D("0.32"), D("50.00"), 30),
    ("UK", "英国", "伦敦口岸", D("0.75"), D("4.00"), D("32.00"), D("0.33"), D("58.00"), 45),
    ("CA", "加拿大", "多伦多口岸", D("0.50"), D("3.20"), D("22.00"), D("0.38"), D("40.00"), 30),
]
CTRY_BY_CODE = {c[0]: c for c in COUNTRIES}
CTRY_CODES = [c[0] for c in COUNTRIES]

# 物流渠道：code, 名称, 退运运费USD/千克（仅退运回国模式适用）, 发生权重
CHANNELS = [
    ("SFEXP", "顺丰国际快递专线", D("4.20"), D("0.34")),
    ("AIR", "空运专线", D("3.60"), D("0.26")),
    ("SEA", "海运专线", D("1.85"), D("0.22")),
    ("DHL", "DHL/FedEx国际快递", D("5.50"), D("0.18")),
]
assert abs(sum(c[3] for c in CHANNELS) - Decimal("1")) < Decimal("0.000001")
CHAN_BY_CODE = {c[0]: c for c in CHANNELS}
CHAN_CODES = [c[0] for c in CHANNELS]

# 拒收原因：code, 名称, 是否可申诉, 发生权重, 细分原因池
REASONS = [
    ("CERT", "认证合规缺失", "是", D("0.22"),
     ["缺CE认证证书", "缺FDA设施注册", "缺PSE认证", "缺UKCA标识", "缺进口许可证", "符合性声明未签署"]),
    ("DOC", "单证不齐或不符", "是", D("0.32"),
     ["商业发票金额不符", "缺原产地证", "装箱单缺失", "MSDS未提供", "提单信息错误", "报关单品名不符"]),
    ("PROHIB", "禁限物品或侵权嫌疑", "否", D("0.15"),
     ["含禁运成分", "侵权嫌疑查扣", "申报品名不实", "锂电池未按规定运输"]),
    ("TAX", "税费拒缴或归类争议", "是", D("0.15"),
     ["清关税费拒缴", "HS重分类税费激增", "买家拒付关税", "完税价格争议"]),
    ("ADDR", "收件人信息异常", "否", D("0.16"),
     ["收件人拒签", "地址无法投递", "弃件转清关", "收件人信息不全"]),
]
RSN_BY_CODE = {r[0]: r for r in REASONS}
RSN_CODES = [r[0] for r in REASONS]
assert abs(sum(r[3] for r in REASONS) - Decimal("1")) < Decimal("0.000001")

# 退运方式：code, 名称, 适用情形, 权重（仅已拒收记录）
MODES = [
    ("RET", "退运回国", "安排退运回中国仓，货值保全", D("0.45")),
    ("DEST", "当地销毁", "目的国仓库就地销毁，货值全损", D("0.22")),
    ("ABAND", "弃货放弃", "放弃货物所有权，承担弃货手续", D("0.13")),
    ("RES", "当地转售", "目的国合规渠道变现，按变现率回收", D("0.20")),
]
MODE_BY_CODE = {m[0]: m for m in MODES}
MODE_CODES = [m[0] for m in MODES]
assert abs(sum(m[3] for m in MODES) - Decimal("1")) < Decimal("0.000001")

# 清关终态：已拒收=真异常需处置；已放行=误报剔除；查验中=待确认监控
STATUS_REJECTED = "已拒收"
STATUS_RELEASED = "已放行"
STATUS_PENDING = "查验中"
STATUSES = [STATUS_REJECTED, STATUS_RELEASED, STATUS_PENDING]

# 品类：code, 名称, 单件参考重量kg区间系数, 件均申报价USD区间, 件数区间, 发生权重
CATS = [
    ("DIAPER", "纸尿裤与湿巾", D("0.80"), (D("8"), D("25")), (5, 30), D("0.20")),
    ("CARE", "婴童洗护", D("0.45"), (D("6"), D("20")), (4, 25), D("0.15")),
    ("FEED", "喂养用品", D("0.60"), (D("10"), D("40")), (3, 20), D("0.14")),
    ("SLEEP", "寝居用品", D("1.10"), (D("15"), D("80")), (2, 12), D("0.13")),
    ("APPAREL", "棉品服饰", D("0.35"), (D("12"), D("45")), (3, 25), D("0.12")),
    ("TOY", "益智玩具", D("0.55"), (D("8"), D("35")), (3, 20), D("0.14")),
    ("MATER", "孕产用品", D("0.70"), (D("10"), D("50")), (2, 15), D("0.12")),
]
CAT_BY_CODE = {c[0]: c for c in CATS}
CAT_CODES = [c[0] for c in CATS]
assert abs(sum(c[5] for c in CATS) - Decimal("1")) < Decimal("0.000001")

# 各目的国 Q3 发货分母（附件04输入事实）：发货笔数, 发货货值USD
SHIPMENTS = {
    "US": (9200, D("1284000.00")),
    "DE": (6100, D("742000.00")),
    "JP": (7800, D("905000.00")),
    "AU": (4300, D("486000.00")),
    "UK": (5400, D("618000.00")),
    "CA": (3600, D("402000.00")),
}
TOTAL_SHIP_ORDERS = sum(v[0] for v in SHIPMENTS.values())
TOTAL_SHIP_VALUE = q2(sum(v[1] for v in SHIPMENTS.values()))

# 各目的国候选记录数与已拒收数（已拒收+已放行+查验中=候选）
REJ_PER_COUNTRY = {"US": 14, "DE": 16, "JP": 15, "AU": 16, "UK": 15, "CA": 14}
NONREJ_PER_COUNTRY = {"US": (2, 1), "DE": (2, 1), "JP": (2, 1),
                      "AU": (2, 1), "UK": (2, 1), "CA": (2, 1)}  # (放行数, 查验中数)
N_CANDIDATES = sum(REJ_PER_COUNTRY.values()) + sum(sum(v) for v in NONREJ_PER_COUNTRY.values())
N_REJECTED = sum(REJ_PER_COUNTRY.values())
assert N_CANDIDATES == 108 and N_REJECTED == 90
N_RELEASED = sum(v[0] for v in NONREJ_PER_COUNTRY.values())   # 12
N_PENDING = sum(v[1] for v in NONREJ_PER_COUNTRY.values())   # 6

# ============================================================
# 三、清关异常候选记录生成（含恰压线/零值/日期边界/舍入判例）
# ============================================================
SUB_REASON = {r[0]: r[4] for r in REASONS}


def rand_arrive(rng):
    """到港日期：Q3 内随机，保证 close=arrive+滞留 可落在报告日之前。"""
    return PERIOD_START + timedelta(days=rng.randrange(PERIOD_DAYS))


def close_for(arrive, days, status, rng_max=45):
    """已拒收/已放行：close=arrive+滞留天数且≤REPORT_DATE；查验中：close=REPORT_DATE快照。"""
    if status == STATUS_PENDING:
        return REPORT_DATE
    max_days = min(rng_max, (REPORT_DATE - arrive).days)
    if max_days < 1:
        max_days = 1
    d = rng_randint(3, max_days) if max_days >= 3 else max_days
    return arrive + timedelta(days=d)


def rng_randint(lo, hi):
    return random.randint(lo, hi)


def pick_weighted(rng, items, wi):
    return rng.choices(items, weights=[float(x[wi]) for x in items])[0]


def gen_qty(rng, cat):
    qty = rng.randint(*cat[4])
    if rng.random() < 0.10:
        qty = int(qty * rng.uniform(2.0, 3.0))
    return qty


def gen_weight(rng, cat, qty):
    """预估退运重量kg=件数×单件参考重量×0.9~1.15扰动，保留2位。"""
    w = D(qty) * cat[2] * D(str(round(rng.uniform(0.90, 1.15), 4)))
    return q2(w)


def gen_value(rng, cat, qty):
    price = q2(D(rng.uniform(float(cat[3][0]), float(cat[3][1]))))
    return q2(D(qty) * price), price


def solve_qty_price(target):
    """找 (cat, qty, price) 使 qty×price=target 精确成立（price 2dp 落在品类区间）。"""
    cents = int(D(target) * 100)
    cands = []
    for cat in CATS:
        lo, hi = cat[3]
        lo_c, hi_c = int(lo * 100), int(hi * 100)
        for qty in range(1, 61):
            if cents % qty:
                continue
            price_c = cents // qty
            if lo_c <= price_c <= hi_c:
                cands.append((cat, qty, Decimal(price_c) / Decimal(100)))
    if not cands:
        return None
    # 优先 qty∈[8,40] 的自然批量，其次价格居中
    def score(c):
        cat, qty, price = c
        return (0 if 8 <= qty <= 40 else 1, abs(qty - 20))
    return min(cands, key=score)


def gen_record(rng, ctry, seq, status, ov=None):
    """生成一条清关异常候选记录；ov 可覆盖 cat/qty/price/weight/value/dates/reason/mode。"""
    ov = ov or {}
    code, name, port = ctry[0], ctry[1], ctry[2]
    cat = ov.get("cat") or CAT_BY_CODE[pick_weighted(rng, CATS, 5)[0]]
    qty = ov.get("qty") or gen_qty(rng, cat)
    if "price" in ov:
        price = ov["price"]
        value = q2(D(qty) * price)
    elif "value" in ov:
        value = ov["value"]
        price = q2(value / D(qty))
    else:
        value, price = gen_value(rng, cat, qty)
    weight = ov.get("weight") or gen_weight(rng, cat, qty)
    arrive = ov.get("arrive") or rand_arrive(rng)
    if "close" in ov:
        close = ov["close"]
    else:
        maxd = (REPORT_DATE - arrive).days
        if status == STATUS_PENDING:
            close = REPORT_DATE
        else:
            d = rng.randint(3, min(45, max(3, maxd)))
            close = arrive + timedelta(days=d)
            if close > REPORT_DATE:
                close = REPORT_DATE
    reason = ov.get("reason") or pick_weighted(rng, REASONS, 3)
    if status == STATUS_REJECTED:
        mode = ov.get("mode") or pick_weighted(rng, MODES, 3)
    else:
        mode = None
    sub = ov.get("sub") or rng.choice(SUB_REASON[reason[0]])
    ch = ov.get("channel") or pick_weighted(rng, CHANNELS, 3)
    waybill = {
        "SFEXP": "SF", "AIR": "AV", "SEA": "SS", "DHL": "JD",
    }[ch[0]] + f"{2026}{seq:07d}"
    return dict(
        rid=f"RJ-{seq:04d}", waybill=waybill, ccode=code, cname=name, port=port,
        fcode=ch[0], fname=ch[1], hcode=cat[0], hname=cat[1],
        qty=qty, weight=weight, value=value, price=price,
        arrive=arrive, close=close, status=status,
        rcode=reason[0], rname=reason[1], rappeal=reason[2],
        sub=sub, mcode=mode[0] if mode else "—", mname=mode[1] if mode else "—",
    )


# ---- 生成全部候选记录 ----
all_records = []
seq = 0
for ctry in COUNTRIES:
    code = ctry[0]
    for _ in range(REJ_PER_COUNTRY[code]):
        seq += 1
        all_records.append(gen_record(random.Random(7709037 + seq * 131), ctry, seq, STATUS_REJECTED))
    n_rel, n_pen = NONREJ_PER_COUNTRY[code]
    for _ in range(n_rel):
        seq += 1
        all_records.append(gen_record(random.Random(8809037 + seq * 137), ctry, seq, STATUS_RELEASED))
    for _ in range(n_pen):
        seq += 1
        all_records.append(gen_record(random.Random(9909037 + seq * 139), ctry, seq, STATUS_PENDING))
assert len(all_records) == N_CANDIDATES

# ---- 特殊判例工程 ----
# 1) 申报货值恰压线：两条已拒收记录 value=TH_MAJOR 与 TH_MINOR（恰=阈值按低档）
PROTECTED = set()


def find_boundary_record(target, avoid_rids=()):
    sol = solve_qty_price(target)
    assert sol is not None, f"无 qty×price={target} 解"
    cat, qty, price = sol
    for r in all_records:
        if r["status"] == STATUS_REJECTED and r["rid"] not in avoid_rids:
            r["hcode"], r["hname"] = cat[0], cat[1]
            r["qty"], r["price"], r["value"] = qty, price, q2(D(qty) * price)
            # 固定 RET 模式：成本与货值解耦（proc/writeoff=0），避免货值微调破坏恰压线
            r["mcode"], r["mname"] = "RET", MODE_BY_CODE["RET"][1]
            r["weight"] = gen_weight(random.Random(555000 + int(target)), cat, qty)
            r["note_boundary"] = f"申报货值恰={target}压线判例"
            return r
    raise AssertionError("未找到可改写的已拒收记录")


b_major = find_boundary_record(TH_MAJOR)
PROTECTED.add(b_major["rid"])
b_minor = find_boundary_record(TH_MINOR, avoid_rids=PROTECTED)
PROTECTED.add(b_minor["rid"])
# 1b) 重大异常判例×2：申报货值>2000（自然分布难以出现，保证三级分级均有样本）
maj_cases = []
for tgt, lbl in ((D("2400.00"), "申报货值2400.00>2000重大异常判例"),
                 (D("2800.00"), "申报货值2800.00>2000重大异常判例")):
    r = find_boundary_record(tgt, avoid_rids=PROTECTED)
    r["note_boundary"] = lbl
    PROTECTED.add(r["rid"])
    maj_cases.append(r)

# 2) 退运运费 ROUND_HALF_UP 判例：SEA+RET，weight×1.85 产生 .xx5 且二进制浮点不低于十进制真值
#    （保证 Excel 与 Python ROUND_HALF_UP 同向）
def is_xx5(p):
    """p 恰为 x.xx5（小数恰3位且第3位=5）时返回 True。"""
    if p != p.quantize(Decimal("0.001")):
        return False
    return int((p * 1000).to_integral_value()) % 10 == 5


def half_case_safe(p_dec, p_float):
    """恰半值时要求浮点计算结果不低于十进制真值（Excel 看到≥半值则向上，与 HALF_UP 一致）。"""
    return Decimal(p_float) >= p_dec


sea_rate = D("1.85")
freight_case = None
for w10 in range(1000, 90000):  # weight 10.00~899.99
    w = Decimal(w10) / Decimal(100)
    p = w * sea_rate
    if is_xx5(p):
        pf = float(w) * float(sea_rate)
        if half_case_safe(p, pf):
            freight_case = (w, p, pf)
            break
assert freight_case is not None, "未找到退运运费舍入判例"
FW, FP, FPF = freight_case
# 找一条可改写为 SEA+RET 的已拒收记录
for r in all_records:
    if r["status"] == STATUS_REJECTED and r["rid"] not in PROTECTED:
        r["fcode"], r["fname"] = "SEA", "海运专线"
        r["mcode"], r["mname"] = "RET", MODE_BY_CODE["RET"][1]
        r["weight"] = FW
        r["note_boundary"] = f"退运运费=重量{FW}×1.85={FP} ROUND_HALF_UP判例"
        PROTECTED.add(r["rid"])
        break
else:
    raise AssertionError("未找到可改写的退运运费判例记录")

# 3) 申诉窗口恰压线：一条可申诉原因的已拒收记录 close+窗口=REPORT_DATE（恰=申诉截止日）
appeal_window_case = None
for ctry in COUNTRIES:
    w = ctry[8]
    target_close = REPORT_DATE - timedelta(days=w)
    for r in all_records:
        if (r["status"] == STATUS_REJECTED and r["ccode"] == ctry[0]
                and r["rappeal"] == "是" and r["rid"] not in
                (b_major["rid"], b_minor["rid"]) and r.get("note_boundary") is None):
            if target_close > r["arrive"] and target_close <= PERIOD_END:
                r["close"] = target_close
                r["note_boundary"] = f"清关完成日{target_close}距申诉截止日恰=报告日"
                PROTECTED.add(r["rid"])
                appeal_window_case = r
                break
    if appeal_window_case:
        break
assert appeal_window_case is not None, "未找到申诉窗口恰压线判例"

# 4) 期间边界：一条 arrive=PERIOD_START，一条 close=PERIOD_END
for r in all_records:
    if r["status"] == STATUS_REJECTED and r["rid"] not in PROTECTED:
        r["arrive"] = PERIOD_START
        r["close"] = min(r["arrive"] + timedelta(days=20), REPORT_DATE)
        r["note_boundary"] = "到港日期=期间首日边界"
        PROTECTED.add(r["rid"])
        break
for r in all_records:
    if r["status"] == STATUS_REJECTED and r["close"] < PERIOD_END \
            and r["rid"] not in PROTECTED and not r.get("note_boundary"):
        r["close"] = PERIOD_END
        r["note_boundary"] = "清关完成日=期间末日边界"
        PROTECTED.add(r["rid"])
        break

# 5) 复核滞留天数合法性并重排
for r in all_records:
    days = (r["close"] - r["arrive"]).days
    assert days >= 0, (r["rid"], days)
    if r["status"] != STATUS_PENDING:
        assert r["close"] <= REPORT_DATE, (r["rid"], r["close"])
    else:
        assert r["close"] == REPORT_DATE

# 全局重编号（按目的国+到港日期排序）
all_records.sort(key=lambda r: (r["ccode"], r["arrive"], r["close"], r["rid"]))
for i, r in enumerate(all_records, 1):
    r["rid"] = f"RJ-{i:04d}"
    r["seq"] = i
N_RECORDS = len(all_records)
assert N_RECORDS == N_CANDIDATES == 108
rej_records = [r for r in all_records if r["status"] == STATUS_REJECTED]
assert len(rej_records) == N_REJECTED == 90

# ---- 滞留天数与退运成本（Python 口径，与交付物公式逐一对应）----
def rec_days(r):
    return (r["close"] - r["arrive"]).days


def rec_cost(r):
    """返回 dict(days, wh, freight, agency, proc, writeoff, total)；非已拒收全为0。"""
    if r["status"] != STATUS_REJECTED:
        return dict(days=rec_days(r), wh=D("0"), freight=D("0"), agency=D("0"),
                    proc=D("0"), writeoff=D("0"), total=D("0"))
    c = CTRY_BY_CODE[r["ccode"]]
    daily, destroy, abandon, realize, agency, _w = c[3], c[4], c[5], c[6], c[7], c[8]
    days = rec_days(r)
    wh = q2(D(days) * D(r["qty"]) * daily)
    ch = CHAN_BY_CODE[r["fcode"]]
    freight = q2(r["weight"] * ch[2]) if r["mcode"] == "RET" else D("0")
    ag = agency
    if r["mcode"] == "DEST":
        proc = q2(D(r["qty"]) * destroy)
    elif r["mcode"] == "ABAND":
        proc = abandon
    elif r["mcode"] == "RES":
        proc = q2(r["value"] * RES_FEE_RATE)
    else:
        proc = D("0")
    if r["mcode"] in ("DEST", "ABAND"):
        writeoff = r["value"]
    elif r["mcode"] == "RES":
        writeoff = q2(r["value"] * (D("1") - realize))
    else:
        writeoff = D("0")
    total = q2(wh + freight + ag + proc + writeoff)
    return dict(days=days, wh=wh, freight=freight, agency=ag, proc=proc,
                writeoff=writeoff, total=total)


for r in all_records:
    r["cost"] = rec_cost(r)
    r["days"] = r["cost"]["days"]
    if r["status"] == STATUS_REJECTED:
        if r["value"] > TH_MAJOR:
            r["grade"] = "重大异常"
        elif r["value"] > TH_MINOR:
            r["grade"] = "一般异常"
        else:
            r["grade"] = "轻微异常"
        # 申诉判定：原因可申诉 且 清关完成日+申诉窗口 ≥ 报告日
        deadline = r["close"] + timedelta(days=CTRY_BY_CODE[r["ccode"]][8])
        r["appeal_deadline"] = deadline
        r["appealable"] = (r["rappeal"] == "是" and deadline >= REPORT_DATE)
        r["appeal_verdict"] = "可申诉" if r["appealable"] else "不可申诉"
    else:
        r["grade"] = "—"
        r["appeal_deadline"] = None
        r["appealable"] = False
        r["appeal_verdict"] = "—"

# 申诉材料清单（可申诉记录 × 材料项）
APPEAL_MATERIALS = {
    "GEN": ["商业发票", "装箱单", "提单或运单副本", "原产地证", "申报货值证明"],
    "CERT": ["目的国强制认证证书", "符合性声明", "产品检测报告"],
    "DOC": ["修正后单证全套", "单证差异说明及更正依据", "更正后报关单"],
    "TAX": ["HS归类依据及预裁定文件", "完税价格及关联关系说明", "税费缴纳凭证"],
}
CERT_NAME = {
    "US": "FDA/CPSC注册文件", "DE": "CE证书", "JP": "PSE认证",
    "AU": "RCM符合性声明", "UK": "UKCA证书", "CA": "进口许可证",
}


def appeal_materials_for(r):
    """返回该记录必备材料清单 [(类别, 材料名, 备注)]。"""
    items = [("通用材料", m, "申诉受理必备") for m in APPEAL_MATERIALS["GEN"]]
    code = r["rcode"]
    if code == "CERT":
        items.append(("专项材料", f"{CERT_NAME[r['ccode']]}", "须为目的国认可版本"))
        items += [("专项材料", m, "申诉受理必备") for m in APPEAL_MATERIALS["CERT"][1:]]
    else:
        items += [("专项材料", m, "申诉受理必备") for m in APPEAL_MATERIALS[code]]
    return items


appeal_records = [r for r in all_records if r["appeal_verdict"] == "可申诉"]
N_APPEAL = len(appeal_records)
assert N_APPEAL > 0
for i, r in enumerate(appeal_records, 1):
    r["appeal_id"] = f"AP-{i:04d}"

# ---- 全公式 ROUND 前值半值边界安全扫描（防 Excel 重算与缓存不一致）----
def raw_products(r):
    """返回各 ROUND 公式列的精确十进制原始积与对应 IEEE 双精度（与公式运算序一致）。"""
    c = CTRY_BY_CODE[r["ccode"]]
    ch = CHAN_BY_CODE[r["fcode"]]
    if r["status"] != STATUS_REJECTED:
        return {}
    dec = {}
    flt = {}
    dec["wh"] = D(r["days"]) * D(r["qty"]) * c[3]
    flt["wh"] = float(r["days"] * r["qty"]) * float(c[3])
    if r["mcode"] == "RET":
        dec["freight"] = r["weight"] * ch[2]
        flt["freight"] = float(r["weight"]) * float(ch[2])
    else:
        dec["freight"] = D("0"); flt["freight"] = 0.0
    if r["mcode"] == "DEST":
        dec["proc"] = D(r["qty"]) * c[4]; flt["proc"] = float(r["qty"]) * float(c[4])
    elif r["mcode"] == "ABAND":
        dec["proc"] = c[5]; flt["proc"] = float(c[5])
    elif r["mcode"] == "RES":
        dec["proc"] = r["value"] * RES_FEE_RATE; flt["proc"] = float(r["value"]) * 0.05
    else:
        dec["proc"] = D("0"); flt["proc"] = 0.0
    if r["mcode"] in ("DEST", "ABAND"):
        dec["writeoff"] = r["value"]; flt["writeoff"] = float(r["value"])
    elif r["mcode"] == "RES":
        dec["writeoff"] = r["value"] * (D("1") - c[6])
        flt["writeoff"] = float(r["value"]) * (1.0 - float(c[6]))
    else:
        dec["writeoff"] = D("0"); flt["writeoff"] = 0.0
    return dec, flt


def unsafe_half_cases():
    bad = []
    for r in all_records:
        out = raw_products(r)
        if not out:
            continue
        dec, flt = out
        for k in ("wh", "freight", "proc", "writeoff"):
            p = dec[k]
            if p == 0:
                continue
            if is_xx5(p) and not half_case_safe(p, flt[k]):
                bad.append((r["rid"], k, p, flt[k]))
    return bad


# 自动微调：对不安全半值记录按列扰动 weight/value ±0.01 直至安全（最多60轮）
# 恰压线货值判例记录已固定 RET 模式（proc/writeoff=0），其唯一可舍入列 freight 走 weight 扰动
BVAL_RIDS = {r["rid"] for r in all_records if "申报货值恰" in r.get("note_boundary", "")}
for _round in range(60):
    bad = unsafe_half_cases()
    if not bad:
        break
    for rid, col, p, pf in bad:
        r = next(x for x in all_records if x["rid"] == rid)
        if col == "freight" or rid in BVAL_RIDS:
            # freight 由 weight 驱动；恰压线记录只允许动 weight（不动 value）
            r["weight"] = q2(r["weight"] + D("0.01"))
        else:
            r["value"] = q2(r["value"] + D("0.01"))
            r["price"] = q2(r["value"] / D(r["qty"]))
        r["cost"] = rec_cost(r)
        if r["status"] == STATUS_REJECTED:
            r["grade"] = "重大异常" if r["value"] > TH_MAJOR else ("一般异常" if r["value"] > TH_MINOR else "轻微异常")
else:
    raise AssertionError("半值边界安全扫描未收敛")
final_bad = unsafe_half_cases()
# 工程判例 freight 必须仍是安全半值
fw_rec = next(r for r in all_records if r.get("note_boundary", "").startswith("退运运费"))
assert fw_rec["weight"] == FW and fw_rec["cost"]["freight"] == q2(FP)
assert not final_bad, f"仍存在不安全半值: {final_bad[:5]}"
# 恰压线判例未被破坏
assert b_major["value"] == TH_MAJOR and b_minor["value"] == TH_MINOR
assert b_major["grade"] == "一般异常" and b_minor["grade"] == "轻微异常"
print("half-case safety: all clear; boundary values intact")

# ============================================================
# 四、多维聚合（目的国/拒收原因/退运方式/目的国×原因）
# ============================================================
def agg_records(recs):
    """recs 为已拒收子集；返回五项闭合指标。"""
    return dict(
        count=len(recs),
        qty=sum(r["qty"] for r in recs),
        days=sum(r["days"] for r in recs),
        value=q2(sum(r["value"] for r in recs)),
        cost=q2(sum(r["cost"]["total"] for r in recs)),
        wh=q2(sum(r["cost"]["wh"] for r in recs)),
        freight=q2(sum(r["cost"]["freight"] for r in recs)),
        agency=q2(sum(r["cost"]["agency"] for r in recs)),
        proc=q2(sum(r["cost"]["proc"] for r in recs)),
        writeoff=q2(sum(r["cost"]["writeoff"] for r in recs)),
    )


ctry_agg = {c: agg_records([r for r in rej_records if r["ccode"] == c]) for c in CTRY_CODES}
rsn_agg = {c: agg_records([r for r in rej_records if r["rcode"] == c]) for c in RSN_CODES}
mode_agg = {c: agg_records([r for r in rej_records if r["mcode"] == c]) for c in MODE_CODES}
cross_agg = {}
for c in CTRY_CODES:
    for rc in RSN_CODES:
        cross_agg[(c, rc)] = agg_records(
            [r for r in rej_records if r["ccode"] == c and r["rcode"] == rc])

# 全局合计（已拒收口径）
TOTAL_REJ_QTY = sum(r["qty"] for r in rej_records)
TOTAL_REJ_DAYS = sum(r["days"] for r in rej_records)
TOTAL_REJ_VALUE = q2(sum(r["value"] for r in rej_records))
TOTAL_COST = q2(sum(r["cost"]["total"] for r in rej_records))
TOTAL_WH = q2(sum(r["cost"]["wh"] for r in rej_records))
TOTAL_FREIGHT = q2(sum(r["cost"]["freight"] for r in rej_records))
TOTAL_AGENCY = q2(sum(r["cost"]["agency"] for r in rej_records))
TOTAL_PROC = q2(sum(r["cost"]["proc"] for r in rej_records))
TOTAL_WRITEOFF = q2(sum(r["cost"]["writeoff"] for r in rej_records))
assert q2(TOTAL_WH + TOTAL_FREIGHT + TOTAL_AGENCY + TOTAL_PROC + TOTAL_WRITEOFF) == TOTAL_COST

# 目的国拒收率与判定
for c in CTRY_CODES:
    ship_n, ship_v = SHIPMENTS[c]
    ctry_agg[c]["ship_orders"] = ship_n
    ctry_agg[c]["ship_value"] = ship_v
    ctry_agg[c]["rej_rate"] = pct6_ratio(ctry_agg[c]["count"], ship_n)
    ctry_agg[c]["val_rate"] = pct6_ratio(ctry_agg[c]["value"], ship_v)
    rate = D(ctry_agg[c]["rej_rate"])
    if rate > RATE_HIGH:
        ctry_agg[c]["verdict"] = "高拒收率国家"
    elif rate > RATE_WATCH:
        ctry_agg[c]["verdict"] = "关注国家"
    else:
        ctry_agg[c]["verdict"] = "正常"

# 原因/方式占比与判定（成本占比≥30%判主要来源）
for c in RSN_CODES:
    rsn_agg[c]["share_cnt"] = pct6_ratio(rsn_agg[c]["count"], N_REJECTED)
    rsn_agg[c]["share_val"] = pct6_ratio(rsn_agg[c]["value"], TOTAL_REJ_VALUE)
    rsn_agg[c]["share_cost"] = pct6_ratio(rsn_agg[c]["cost"], TOTAL_COST)
    rsn_agg[c]["verdict"] = "主要拒收原因" if D(rsn_agg[c]["share_cost"]) >= SHARE_MAIN else "一般拒收原因"
for c in MODE_CODES:
    mode_agg[c]["share_cost"] = pct6_ratio(mode_agg[c]["cost"], TOTAL_COST)
    mode_agg[c]["avg_cost"] = q2(mode_agg[c]["cost"] / D(mode_agg[c]["count"])) if mode_agg[c]["count"] else D("0")
    mode_agg[c]["verdict"] = "主要退运方式" if D(mode_agg[c]["share_cost"]) >= SHARE_MAIN else "一般退运方式"
for k in cross_agg:
    cross_agg[k]["share_cost"] = pct6_ratio(cross_agg[k]["cost"], TOTAL_COST)

# 闭合断言：各层合计必须等于已拒收全层
assert q2(sum(a["cost"] for a in ctry_agg.values())) == TOTAL_COST
assert q2(sum(a["cost"] for a in rsn_agg.values())) == TOTAL_COST
assert q2(sum(a["cost"] for a in mode_agg.values())) == TOTAL_COST
assert q2(sum(a["cost"] for a in cross_agg.values())) == TOTAL_COST
assert sum(a["count"] for a in ctry_agg.values()) == N_REJECTED
assert sum(a["count"] for a in rsn_agg.values()) == N_REJECTED
assert sum(a["count"] for a in mode_agg.values()) == N_REJECTED
assert sum(a["count"] for a in cross_agg.values()) == N_REJECTED
assert sum(a["qty"] for a in ctry_agg.values()) == TOTAL_REJ_QTY
assert sum(a["days"] for a in ctry_agg.values()) == TOTAL_REJ_DAYS
assert q2(sum(a["value"] for a in ctry_agg.values())) == TOTAL_REJ_VALUE

# 状态分布
status_cnt = Counter(r["status"] for r in all_records)
assert status_cnt[STATUS_REJECTED] == N_REJECTED
assert status_cnt[STATUS_RELEASED] == N_RELEASED
assert status_cnt[STATUS_PENDING] == N_PENDING
assert sum(status_cnt.values()) == N_CANDIDATES

# 分级分布
grade_cnt = Counter(r["grade"] for r in rej_records)
print("records:", N_RECORDS, "| rejected:", N_REJECTED, "| appealable:", N_APPEAL)
print("grades:", dict(grade_cnt))
print("country verdicts:", {c: (ctry_agg[c]["rej_rate"], ctry_agg[c]["verdict"]) for c in CTRY_CODES})
print("reason shares:", {c: (rsn_agg[c]["count"], rsn_agg[c]["share_cost"], rsn_agg[c]["verdict"]) for c in RSN_CODES})
print("mode shares:", {c: (mode_agg[c]["count"], mode_agg[c]["share_cost"], mode_agg[c]["avg_cost"]) for c in MODE_CODES})
print("total cost:", TOTAL_COST, "| rej value:", TOTAL_REJ_VALUE, "| days:", TOTAL_REJ_DAYS)
print("boundary:", b_major["rid"], b_major["value"], "|", b_minor["rid"], b_minor["value"],
      "| freight:", freight_case[0], FP, "| appeal:", appeal_window_case["rid"],
      appeal_window_case["close"], appeal_window_case["appeal_deadline"])

# ============================================================
# 五、附件01 目的国清关拒收专项任务总账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "任务总账"
task_rows = [
    ["核查期间", f"{PERIOD_START.isoformat()} 至 {PERIOD_END.isoformat()}（共{PERIOD_DAYS}天，到港日期口径）", "清关终态口径", "已拒收/已放行/查验中三态；拒收口径=已拒收"],
    ["核查范围", f"{len(CTRY_CODES)}个目的国 × {len(CHAN_CODES)}条物流渠道 × {len(RSN_CODES)}类拒收原因 × {len(MODE_CODES)}种退运方式 × {N_CANDIDATES}条候选记录", "已拒收口径", "清关终态=已拒收的记录进入拒收口径；已放行按误报剔除、查验中按快照暂不计入"],
    ["金额单位", "USD（美元），申报货值与退运成本均为美元口径", "精度口径", "金额Decimal+ROUND_HALF_UP保留2位；占比/比率保留6位小数"],
    ["退运成本口径", "仓储滞留费+退运运费+清关代理费+销毁弃货及变现费+货值核销额五要素合计", "申诉窗口", "自清关完成（拒收确认）日起按目的国窗口天数，恰=截止日仍属窗口内"],
    ["复核节点", f"专员自查{date(2026,10,8).isoformat()}→国际部复核{date(2026,10,12).isoformat()}→总部终审{REPORT_DATE.isoformat()}", "归集要求", "明细→目的国→原因→退运方式→目的国×原因五层闭合，差异必须为0"],
    ["责任部门", f"{LEGAL_ENTITY} 国际履约中心清关组牵头，财务共享中心复核", "数据来源", "海关系统预警、客诉上报、物流商通报、系统巡检四类候选来源汇集"],
]
write_table(ws, 1, ["项目", "内容", "项目", "内容"], task_rows,
            fmts={2: DATE_FMT}, widths=[14, 72, 14, 52],
            title=f"{ENTITY} · 附件01 目的国清关拒收专项核查任务总账",
            notes=["口径：本附件只提供核查范围与任务安排；拒收原因分类与退运成本计价规范见附件02，候选明细见附件03，发货分母见附件04，判定与申诉规范见附件05。"])
ws2 = wb.create_sheet("候选来源构成")
src_rows = [
    ["海关系统预警", 46, "目的国海关查验/扣留/拒收系统推送"],
    ["客诉与买家反馈", 31, "海外买家拒签、弃件、投诉转清关异常"],
    ["物流商通报", 21, "承运渠道目的国清关异常通报"],
    ["系统巡检", 10, "履约系统清关节点超时巡检标记"],
]
write_table(ws2, 1, ["候选来源", "记录数", "来源说明"], src_rows,
            fmts={2: INT_FMT}, widths=[18, 10, 60],
            title=f"{ENTITY} · 附件01 清关异常候选来源构成（合计{N_CANDIDATES}条）",
            notes=["口径：同一票货仅计一条候选记录；来源按首报渠道归集，后续转办不重复计数。"])
wb.save(os.path.join(ATT, "附件01_目的国清关拒收专项任务总账.xlsx"))
print("att01 done")

# ============================================================
# 六、附件02 目的国清关与拒收归因规范
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "拒收原因分类"
reason_rows = []
for r in REASONS:
    reason_rows.append([r[1], r[0], r[2], r[3], "、".join(r[4][:3]) + "等"])
write_table(ws, 1, ["拒收原因", "原因编码", "是否可申诉", "发生权重", "典型细分原因"], reason_rows,
            widths=[16, 10, 10, 10, 60],
            title=f"{ENTITY} · 附件02 五类目的国清关拒收原因定义与归因口径",
            notes=["口径：拒收原因以目的国清关部门出具的拒收/扣留通知书及核查记录为准；可申诉性按原因类型判定，窗口期另按目的国参数执行。"])
ws2 = wb.create_sheet("退运方式与成本口径")
mode_rows = []
for m in MODES:
    mode_rows.append([m[1], m[0], m[2]])
write_table(ws2, 1, ["退运方式", "方式编码", "适用情形与成本特征"], mode_rows,
            widths=[14, 10, 90],
            title=f"{ENTITY} · 附件02 四种退运方式定义",
            notes=["口径：退运方式由运营按货值、时效与合规要求预填；本底稿按既定方式复核退运成本，不重做方式决策。"])
ws3 = wb.create_sheet("退运成本计价")
cost_rows = [
    ["仓储滞留费USD", "滞留天数×件数×目的国日仓储单价（USD/件/天），ROUND_HALF_UP保留2位"],
    ["退运运费USD", "仅退运回国（RET）适用：预估退运重量kg×渠道退运单价（USD/kg），ROUND_HALF_UP保留2位"],
    ["清关代理费USD", "按目的国清关代理费率每票固定收取（USD/票），已拒收记录全额计入"],
    ["销毁弃货及变现费USD", "当地销毁=件数×目的国销毁单价；弃货放弃=目的国弃货费/票；当地转售=申报货值×5%变现服务费；退运回国=0"],
    ["货值核销额USD", "当地销毁/弃货放弃=申报货值全额核销；当地转售=申报货值×(1-当地变现率)；退运回国=0（货值保全）"],
    ["退运成本合计USD", "上述五要素合计，ROUND_HALF_UP保留2位；非已拒收记录（已放行/查验中）全部按0计"],
    ["滞留天数", "清关完成日期-到港日期（自然日）；查验中记录按报告日快照计"],
]
write_table(ws3, 1, ["成本要素", "计价口径"], cost_rows, widths=[22, 110],
            title=f"{ENTITY} · 附件02 退运成本五要素计价规范",
            notes=["口径：退运运费费率按物流渠道取值，仓储/销毁/弃货/代理费/变现率/申诉窗口按目的国取值，参数详见下表与附件05。"])
# 目的国参数表
param_rows = []
for c in COUNTRIES:
    param_rows.append([c[0], c[1], c[2], c[3], c[4], c[5], c[6], c[7], c[8]])
ws3b = wb.create_sheet("目的国参数")
write_table(ws3b, 1, ["目的国编码", "目的国", "代表清关口岸", "日仓储费USD/件", "销毁费USD/件",
                      "弃货费USD/票", "当地变现率", "清关代理费USD/票", "申诉窗口天数"], param_rows,
            fmts={4: NUM2_FMT, 5: NUM2_FMT, 6: NUM2_FMT, 7: NUM2_FMT, 8: "0.00"},
            widths=[12, 10, 16, 14, 12, 12, 12, 16, 12],
            title=f"{ENTITY} · 附件02 目的国清关与退运参数表",
            notes=["口径：变现率为当地合规变现渠道对申报货值的回收比例；申诉窗口自清关完成（拒收确认）日起算，恰=截止日仍属窗口内。"])
# 渠道费率表
chan_rows = [[c[0], c[1], c[2]] for c in CHANNELS]
ws3c = wb.create_sheet("渠道费率")
write_table(ws3c, 1, ["渠道编码", "渠道名称", "退运运费USD/千克"], chan_rows,
            fmts={3: NUM2_FMT}, widths=[12, 26, 18],
            title=f"{ENTITY} · 附件02 物流渠道退运运费率表",
            notes=["口径：退运运费仅适用于退运回国（RET）模式；海运专线含配套拖车与报关环节，时效15-25个工作日。"])
wb.save(os.path.join(ATT, "附件02_目的国清关与拒收归因规范.xlsx"))
print("att02 done")

# ============================================================
# 七、附件03 跨境清关异常候选台账（108行输入事实）
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "异常候选台账"
rows = []
for r in all_records:
    rows.append([r["rid"], r["waybill"], r["ccode"], r["cname"], r["port"],
                 r["fcode"], r["fname"], r["hcode"], r["hname"],
                 r["qty"], r["weight"], r["value"], r["arrive"], r["close"],
                 r["status"], r["rcode"], r["rname"], r["sub"],
                 r["mcode"], r["mname"]])
write_table(ws, 1,
            ["候选单号", "运单号", "目的国编码", "目的国", "清关口岸", "渠道编码", "渠道名称",
             "品类编码", "品类", "件数", "预估退运重量kg", "申报货值USD", "到港日期",
             "清关完成日期", "清关终态", "原因编码", "拒收原因", "细分说明",
             "退运方式编码", "退运方式"],
            rows,
            fmts={10: INT_FMT, 11: NUM2_FMT, 12: NUM2_FMT, 13: DATE_FMT, 14: DATE_FMT},
            widths=[11, 18, 10, 10, 16, 10, 20, 10, 12, 8, 14, 14, 12, 14, 10, 10, 16, 22, 12, 12],
            title=f"{ENTITY} · 附件03 跨境清关异常候选台账（{N_RECORDS}条，{PERIOD_DAYS}天）",
            notes=["口径：清关终态三态——已拒收（真异常需处置）/已放行（误报剔除）/查验中（待确认监控）；退运方式仅对已拒收记录有效，非已拒收记「—」。滞留天数、退运成本与判定由核算底稿计算，本表不直接给出。"])
ws2 = wb.create_sheet("字段口径")
fd_rows = [
    ["候选单号", "清关异常候选记录唯一编号RJ-XXXX，按目的国+到港日期排序"],
    ["运单号", "国际物流运单号，渠道前缀区分（SF/AV/SS/JD）"],
    ["清关口岸", "目的国清关申报口岸/监管口岸"],
    ["件数", "候选记录涉及件数（最小销售单位）"],
    ["预估退运重量kg", "按件数×品类单件参考重量实测/预估，保留2位，用于退运运费计价"],
    ["申报货值USD", "目的国清关申报货值（美元），=件数×件均申报价"],
    ["到港日期", "货物到达目的国口岸日期，全部落在核查期2026-07-01~2026-09-30内"],
    ["清关完成日期", "清关终态确认日期；查验中记录按报告日2026-10-15快照"],
    ["清关终态", "已拒收/已放行/查验中三态之一，以海关通知书与系统回执为准"],
    ["拒收原因", "五类原因之一（认证合规/单证/禁限侵权/税费争议/收件人异常），以拒收通知书归因"],
    ["退运方式", "已拒收记录的既定处置方式：退运回国/当地销毁/弃货放弃/当地转售"],
]
write_table(ws2, 1, ["字段", "口径说明"], fd_rows, widths=[14, 110],
            title=f"{ENTITY} · 附件03 异常候选台账字段口径")
wb.save(os.path.join(ATT, "附件03_跨境清关异常候选台账.xlsx"))
print("att03 done")

# ============================================================
# 八、附件04 跨境发货与清关台账（分母输入事实）
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "发货统计"
ship_rows = []
for c in COUNTRIES:
    code = c[0]
    n, v = SHIPMENTS[code]
    # 发货件数按候选记录平均件数外推的合理值（输入事实，非结果）
    ship_rows.append([code, c[1], c[2], n, v, int(n * 6.5), int(n * 0.93)])
write_table(ws, 1, ["目的国编码", "目的国", "代表清关口岸", "发货笔数", "发货货值USD",
                    "发货件数", "清关放行笔数"], ship_rows,
            fmts={4: INT_FMT, 5: NUM2_FMT, 6: INT_FMT, 7: INT_FMT},
            widths=[12, 10, 16, 12, 16, 12, 14], bold_last=True,
            title=f"{ENTITY} · 附件04 跨境发货与清关台账（{PERIOD_START.isoformat()}~{PERIOD_END.isoformat()}）",
            notes=["口径：发货笔数/货值为期间该目的国全部跨境发货分母；清关放行笔数为同期海关放行记录数，放行+拒收+在途不必闭合（在途与查验中另行统计）。本表仅提供分母，不含拒收结果。"])
ws2 = wb.create_sheet("口径说明")
cal_rows = [
    ["发货笔数", "期间内该目的国全部跨境订单发货笔数（含已拒收、已放行、在途）"],
    ["发货货值USD", "期间内该目的国全部发货申报货值合计（美元）"],
    ["发货件数", "期间内该目的国全部发货件数合计"],
    ["清关放行笔数", "同期海关清关放行笔数，与拒收笔数不构成互补口径"],
    ["拒收率分母", "目的国拒收率=已拒收笔数÷发货笔数；货值拒收率=拒收货值÷发货货值"],
]
write_table(ws2, 1, ["指标", "口径说明"], cal_rows, widths=[16, 110],
            title=f"{ENTITY} · 附件04 发货与清关台账口径")
wb.save(os.path.join(ATT, "附件04_跨境发货与清关台账.xlsx"))
print("att04 done")

# ============================================================
# 九、附件05 拒收异常判定与申诉规范
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "异常判定规范"
jd_rows = [
    ["清关终态→异常判定", "已拒收→真异常（需处置）；已放行→误报剔除（不计入拒收口径）；查验中→待确认监控（暂不计入，持续跟踪）"],
    ["异常分级", f"已拒收记录按申报货值USD分级：>{TH_MAJOR}判重大异常；>{TH_MINOR}且≤{TH_MAJOR}判一般异常；≤{TH_MINOR}判轻微异常（恰=阈值按低档）"],
    ["目的国拒收率", f"已拒收笔数÷发货笔数：>{RATE_HIGH}判高拒收率国家；>{RATE_WATCH}且≤{RATE_HIGH}判关注国家；≤{RATE_WATCH}判正常（恰=阈值按低档）"],
    ["拒收原因归因", f"按退运成本占比归因：单一原因成本占比≥{SHARE_MAIN}判主要拒收原因，其余判一般拒收原因"],
    ["退运方式判定", f"按退运成本占比判定：单一方式成本占比≥{SHARE_MAIN}判主要退运方式"],
    ["恰压线口径", "所有阈值判定按闭区间低档处理（严格大于才升档）；金额边界按ROUND_HALF_UP"],
]
write_table(ws, 1, ["判定主题", "判定口径"], jd_rows, widths=[20, 110],
            title=f"{ENTITY} · 附件05 拒收异常判定规范",
            notes=["口径：误报与待确认记录不参与拒收归因、退运成本与申诉测算，但计入候选总数与状态分布。"])
ws2 = wb.create_sheet("申诉规范")
ap_rows = [
    ["可申诉原因", "认证合规缺失（CERT）、单证不齐或不符（DOC）、税费拒缴或归类争议（TAX）三类可申诉；禁限物品或侵权嫌疑（PROHIB）、收件人信息异常（ADDR）原则上不可申诉"],
    ["申诉窗口", "自清关完成（拒收确认）日起算，按目的国窗口天数（20-45天）；清关完成日+窗口天数≥报告日2026-10-15判窗口内，恰=截止日仍属窗口内"],
    ["申诉标的", "申报货值USD为涉案货值；退运成本合计为已发生成本；优先级按涉案货值>1500USD或窗口剩余≤7天判高"],
    ["通用材料", "商业发票、装箱单、提单或运单副本、原产地证、申报货值证明（5项，全部必备）"],
    ["专项材料-CERT", "目的国强制认证证书（按国别：美FDA/CPSC、欧CE、日PSE、澳RCM、英UKCA、加进口许可）、符合性声明、产品检测报告"],
    ["专项材料-DOC", "修正后单证全套、单证差异说明及更正依据、更正后报关单"],
    ["专项材料-TAX", "HS归类依据及预裁定文件、完税价格及关联关系说明、税费缴纳凭证"],
    ["逾期处理", "窗口已过仍可申诉的记录判「逾期不可申诉」，转入退运/销毁流程；查验中记录不启动申诉"],
]
write_table(ws2, 1, ["申诉主题", "规范内容"], ap_rows, widths=[18, 110],
            title=f"{ENTITY} · 附件05 申诉材料与窗口规范",
            notes=["口径：申诉材料清单按「通用5项+专项3项」生成；材料齐备后方可正式提交目的国海关/口岸申诉。"])
ws3 = wb.create_sheet("闭合校验口径")
cl_rows = [
    ["归集层级", f"L1明细层（{N_CANDIDATES}条候选记录）→L2目的国层（{len(CTRY_CODES)}国）→L3原因层（{len(RSN_CODES)}类）→L4退运方式层（{len(MODE_CODES)}种）→L5目的国×原因层（{len(CTRY_CODES)*len(RSN_CODES)}格）"],
    ["闭合指标", "已拒收笔数、拒收件数合计、滞留天数合计、申报货值合计、退运成本合计五项指标逐层加总"],
    ["计数闭合", "各层已拒收笔数合计必须=明细层已拒收笔数，差异=0"],
    ["金额闭合", "各层申报货值、退运成本合计必须与明细层一致，差异=0.00USD"],
    ["数量/天数闭合", "件数合计、滞留天数合计在各层级一致（件/天为整数须精确相等）"],
    ["差异判定", "任一层级差异≠0即判不闭合，须回查明细台账修正后重新归集"],
    ["容差", "金额容差0.005USD（ROUND_HALF_UP后必须为0.00）；计数与天数为整数须精确相等"],
]
write_table(ws3, 1, ["校验主题", "闭合口径"], cl_rows, widths=[16, 110],
            title=f"{ENTITY} · 附件05 归集闭合校验口径（五层归集）",
            notes=["口径：已放行/查验中记录不计入拒收口径各层，但计入候选总数；闭合校验仅对已拒收口径执行。"])
wb.save(os.path.join(ATT, "附件05_拒收异常判定与申诉规范.xlsx"))
print("att05 done")

# ============================================================
# 十、交付物：目的国清关拒收测算核算底稿（真实公式+OOXML缓存）
# ============================================================
# 申诉汇总指标（供总览/申诉清单缓存）
APPEAL_VALUE = q2(sum(r["value"] for r in appeal_records))
APPEAL_COST = q2(sum(r["cost"]["total"] for r in appeal_records))
APPEAL_HIGH = sum(1 for r in appeal_records
                  if r["value"] > APPEAL_PRIOR_AMT
                  or (r["appeal_deadline"] - REPORT_DATE).days <= 7)
APPEAL_EXPIRED = N_REJECTED - N_APPEAL  # 含原因不可申诉与窗口逾期
RELEASED_COST = q2(sum(r["cost"]["total"] for r in all_records if r["status"] == STATUS_RELEASED))
PENDING_COST = q2(sum(r["cost"]["total"] for r in all_records if r["status"] == STATUS_PENDING))
assert RELEASED_COST == 0 and PENDING_COST == 0
GRADE_CNT = {g: sum(1 for r in rej_records if r["grade"] == g)
             for g in ("重大异常", "一般异常", "轻微异常")}
CTRY_VERDICT_CNT = Counter(ctry_agg[c]["verdict"] for c in CTRY_CODES)
RSN_MAIN_CNT = sum(1 for c in RSN_CODES if rsn_agg[c]["verdict"] == "主要拒收原因")
MODE_MAIN_CNT = sum(1 for c in MODE_CODES if mode_agg[c]["verdict"] == "主要退运方式")

wb = openpyxl.Workbook()
ws_sum = wb.active
ws_sum.title = "拒收测算结论总览"
ws_par = wb.create_sheet("核算参数")
ws_det = wb.create_sheet("拒收明细归集")
ws_rsn = wb.create_sheet("拒收原因归因分析")
ws_cty = wb.create_sheet("目的国拒收测算")
ws_cst = wb.create_sheet("退运成本测算")
ws_app = wb.create_sheet("申诉材料清单")
ws_crx = wb.create_sheet("目的国×原因交叉")
ws_cls = wb.create_sheet("归集闭合校验")
ws_rep = wb.create_sheet("拒收专项报告与建议")

PAR = "'核算参数'"
DET = "'拒收明细归集'"
RSN_S = "'拒收原因归因分析'"
CTY_S = "'目的国拒收测算'"
CST_S = "'退运成本测算'"
APP_S = "'申诉材料清单'"
CRX_S = "'目的国×原因交叉'"
CLS_S = "'归集闭合校验'"
D_FIRST, D_LAST = 4, 4 + N_RECORDS - 1                    # 4..111
R_FIRST, R_LAST = 4, 4 + len(RSN_CODES) - 1                # 4..8
C_FIRST, C_LAST = 4, 4 + len(CTRY_CODES) - 1               # 4..9
M_FIRST, M_LAST = 4, 4 + len(MODE_CODES) - 1               # 4..7
X_FIRST, X_LAST = 4, 4 + len(CTRY_CODES) * len(RSN_CODES) - 1  # 4..33
R_ = lambda col: f"{DET}!${col}${D_FIRST}:${col}${D_LAST}"
TOTC = f"SUMIFS({R_('AA')},{R_('O')},\"已拒收\")"

# ---- Sheet2 核算参数（VLOOKUP 参数域）----
put(ws_par, 1, 1, f"{ENTITY} · 目的国清关拒收专项核算参数（{ENTITY}国际履约中心）", )
ws_par.cell(row=1, column=1).font = TITLE_FONT
ws_par.merge_cells(start_row=1, start_column=1, end_row=1, end_column=9)
put(ws_par, 3, 1, "一、目的国清关与退运参数", bold=True)
for c, h in enumerate(["目的国编码", "目的国", "代表清关口岸", "日仓储费USD/件",
                       "销毁费USD/件", "弃货费USD/票", "当地变现率",
                       "清关代理费USD/票", "申诉窗口天数"], 1):
    put(ws_par, 4, c, h, bold=True, fill=HDR_FILL)
for i, c in enumerate(COUNTRIES):
    rr = 5 + i
    vals = [c[0], c[1], c[2], c[3], c[4], c[5], c[6], c[7], c[8]]
    fmts = {4: NUM2_FMT, 5: NUM2_FMT, 6: NUM2_FMT, 7: "0.00", 8: NUM2_FMT, 9: INT_FMT}
    for col, v in enumerate(vals, 1):
        put(ws_par, rr, col, v, fmt=fmts.get(col))
CTY_TAB = f"{PAR}!$A$5:$I$10"

put(ws_par, 12, 1, "二、物流渠道退运运费率", bold=True)
for c, h in enumerate(["渠道编码", "渠道名称", "退运运费USD/千克"], 1):
    put(ws_par, 13, c, h, bold=True, fill=HDR_FILL)
for i, ch in enumerate(CHANNELS):
    put(ws_par, 14 + i, 1, ch[0])
    put(ws_par, 14 + i, 2, ch[1])
    put(ws_par, 14 + i, 3, ch[2], fmt=NUM2_FMT)
CHN_TAB = f"{PAR}!$A$14:$C$17"

put(ws_par, 19, 1, "三、判定阈值与口径", bold=True)
for c, h in enumerate(["指标", "阈值", "单位", "口径"], 1):
    put(ws_par, 20, c, h, bold=True, fill=HDR_FILL)
th_rows = [
    ["重大异常申报货值", TH_MAJOR, "USD", "已拒收记录申报货值>2000判重大异常；恰=2000按一般异常"],
    ["一般异常申报货值下限", TH_MINOR, "USD", "申报货值>600且≤2000判一般异常；恰=600按轻微异常"],
    ["高拒收率国家阈值", RATE_HIGH, "比率", "目的国拒收率>0.30%判高拒收率国家；恰=0.30%按关注"],
    ["关注国家阈值", RATE_WATCH, "比率", "拒收率>0.20%且≤0.30%判关注国家；恰=0.20%按正常"],
    ["主要来源成本占比", SHARE_MAIN, "比率", "单一拒收原因/退运方式成本占比≥30%判主要来源"],
    ["申诉优先级涉案货值", APPEAL_PRIOR_AMT, "USD", "可申诉记录涉案货值>1500判高优先级"],
    ["申诉优先级窗口剩余", 7, "天", "申诉截止日距报告日≤7天判高优先级"],
    ["当地转售变现服务费率", RES_FEE_RATE, "比率", "当地转售模式按申报货值×5%计变现服务费"],
]
for i, row in enumerate(th_rows):
    rr = 21 + i
    put(ws_par, rr, 1, row[0])
    put(ws_par, rr, 2, row[1], fmt=NUM2_FMT)
    put(ws_par, rr, 3, row[2])
    put(ws_par, rr, 4, row[3])

put(ws_par, 30, 1, "四、拒收原因参数（申诉性判定）", bold=True)
for c, h in enumerate(["原因编码", "拒收原因", "是否可申诉", "发生权重"], 1):
    put(ws_par, 31, c, h, bold=True, fill=HDR_FILL)
for i, r in enumerate(REASONS):
    rr = 32 + i
    put(ws_par, rr, 1, r[0]); put(ws_par, rr, 2, r[1]); put(ws_par, rr, 3, r[2])
    put(ws_par, rr, 4, r[3], fmt=RATIO6_FMT)
RSN_TAB = f"{PAR}!$A$32:$D$36"

put(ws_par, 39, 1, "五、退运方式参数", bold=True)
for c, h in enumerate(["方式编码", "退运方式", "适用情形与成本特征"], 1):
    put(ws_par, 40, c, h, bold=True, fill=HDR_FILL)
for i, m in enumerate(MODES):
    rr = 41 + i
    put(ws_par, rr, 1, m[0]); put(ws_par, rr, 2, m[1]); put(ws_par, rr, 3, m[2])
autowidth(ws_par, [12, 12, 18, 14, 12, 12, 11, 16, 12])
wrap_all(ws_par)
print("param sheet done")

# ---- Sheet3 拒收明细归集（公式列 U~AE）----
det_head = ["候选单号", "运单号", "目的国编码", "目的国", "清关口岸", "渠道编码",
            "渠道名称", "品类编码", "品类", "件数", "预估退运重量kg", "申报货值USD",
            "到港日期", "清关完成日期", "清关终态", "原因编码", "拒收原因", "细分说明",
            "退运方式编码", "退运方式", "滞留天数", "仓储滞留费USD", "退运运费USD",
            "清关代理费USD", "销毁弃货及变现费USD", "货值核销额USD", "退运成本合计USD",
            "异常分级", "申诉截止日", "申诉判定", "申诉编号"]
for c, h in enumerate(det_head, 1):
    put(ws_det, 3, c, h, bold=True, fill=HDR_FILL)
ws_det.cell(row=1, column=1,
            value=f"{ENTITY} · 目的国清关拒收明细归集（{N_RECORDS}条候选，{N_REJECTED}条已拒收）").font = TITLE_FONT
ws_det.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(det_head))
put(ws_det, 2, 1, "口径：清关终态三态——已拒收（真异常需处置）/已放行（误报剔除）/查验中（待确认监控）；"
                "滞留天数=清关完成日-到港日；退运成本五要素仅已拒收记录计价，非已拒收记0；"
                "申诉判定=原因可申诉且清关完成日+目的国申诉窗口≥报告日2026-10-15。", )
ws_det.cell(row=2, column=1).font = NOTE_FONT
ws_det.merge_cells(start_row=2, start_column=1, end_row=2, end_column=len(det_head))

for i, r in enumerate(all_records, D_FIRST):
    rr = i  # detail row == 4+seq-1
    wh_f = (f'=IF($O{rr}="已拒收",ROUND(U{rr}*J{rr}*VLOOKUP($C{rr},{CTY_TAB},4,FALSE),2),0)')
    fr_f = (f'=IF(AND($O{rr}="已拒收",$S{rr}="RET"),'
            f'ROUND(K{rr}*VLOOKUP($F{rr},{CHN_TAB},3,FALSE),2),0)')
    ag_f = f'=IF($O{rr}="已拒收",VLOOKUP($C{rr},{CTY_TAB},8,FALSE),0)'
    pr_f = (f'=IF($O{rr}<>"已拒收",0,'
            f'IF($S{rr}="DEST",ROUND(J{rr}*VLOOKUP($C{rr},{CTY_TAB},5,FALSE),2),'
            f'IF($S{rr}="ABAND",VLOOKUP($C{rr},{CTY_TAB},6,FALSE),'
            f'IF($S{rr}="RES",ROUND($L{rr}*0.05,2),0))))')
    wo_f = (f'=IF($O{rr}<>"已拒收",0,'
            f'IF(OR($S{rr}="DEST",$S{rr}="ABAND"),$L{rr},'
            f'IF($S{rr}="RES",ROUND($L{rr}*(1-VLOOKUP($C{rr},{CTY_TAB},7,FALSE)),2),0)))')
    tt_f = f'=ROUND(V{rr}+W{rr}+X{rr}+Y{rr}+Z{rr},2)'
    gr_f = (f'=IF($O{rr}<>"已拒收","—",'
            f'IF($L{rr}>2000,"重大异常",IF($L{rr}>600,"一般异常","轻微异常")))')
    dl_f = (f'=IF($O{rr}<>"已拒收","",'
            f'N{rr}+VLOOKUP($C{rr},{CTY_TAB},9,FALSE))')
    ap_f = (f'=IF($O{rr}<>"已拒收","—",'
            f'IF(AND(VLOOKUP($P{rr},{RSN_TAB},3,FALSE)="是",AC{rr}>=DATE(2026,10,15)),'
            f'"可申诉","不可申诉"))')
    vals = [
        r["rid"], r["waybill"], r["ccode"], r["cname"], r["port"],
        r["fcode"], r["fname"], r["hcode"], r["hname"],
        r["qty"], r["weight"], r["value"],
        r["arrive"], r["close"], r["status"],
        r["rcode"], r["rname"], r["sub"],
        r["mcode"], r["mname"],
        (f"=N{rr}-M{rr}", r["days"]),
        (wh_f, r["cost"]["wh"]), (fr_f, r["cost"]["freight"]),
        (ag_f, r["cost"]["agency"]), (pr_f, r["cost"]["proc"]),
        (wo_f, r["cost"]["writeoff"]), (tt_f, r["cost"]["total"]),
        (gr_f, r["grade"]), (dl_f, excel_serial(r["appeal_deadline"]) if r["appeal_deadline"] else ""),
        (ap_f, r["appeal_verdict"]), r.get("appeal_id") or "—",
    ]
    fmts = {10: INT_FMT, 11: NUM2_FMT, 12: NUM2_FMT, 13: DATE_FMT, 14: DATE_FMT,
            21: INT_FMT, 22: NUM2_FMT, 23: NUM2_FMT, 24: NUM2_FMT, 25: NUM2_FMT,
            26: NUM2_FMT, 27: NUM2_FMT, 29: DATE_FMT}
    for col, v in enumerate(vals, 1):
        put(ws_det, rr, col, v, fmt=fmts.get(col))
autowidth(ws_det, [10, 17, 9, 9, 15, 9, 18, 9, 11, 7, 14, 13, 11, 13, 9,
                   9, 14, 20, 10, 10, 8, 13, 13, 13, 15, 13, 14, 9, 12, 9, 10])
wrap_all(ws_det)
print("detail sheet done")

# ---- Sheet4 拒收原因归因分析 ----
rsn_head = ["原因编码", "拒收原因", "是否可申诉", "已拒收记录数", "拒收件数合计",
            "滞留天数合计", "申报货值合计USD", "退运成本合计USD", "成本占比", "判定"]
for c, h in enumerate(rsn_head, 1):
    put(ws_rsn, 3, c, h, bold=True, fill=HDR_FILL)
ws_rsn.cell(row=1, column=1, value=f"{ENTITY} · 拒收原因归因分析（{len(RSN_CODES)}类）").font = TITLE_FONT
ws_rsn.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(rsn_head))
for ri, code in enumerate(RSN_CODES, R_FIRST):
    r = RSN_BY_CODE[code]
    a = rsn_agg[code]
    crit = f'{R_("O")},"已拒收",{R_("P")},A{ri}'
    vals = [
        code, r[1], r[2],
        (f"=COUNTIFS({crit})", a["count"]),
        (f"=SUMIFS({R_('J')},{crit})", a["qty"]),
        (f"=SUMIFS({R_('U')},{crit})", a["days"]),
        (f"=SUMIFS({R_('L')},{crit})", a["value"]),
        (f"=SUMIFS({R_('AA')},{crit})", a["cost"]),
        (f"=IF({TOTC}>0,ROUND(H{ri}/{TOTC},6),0)", a["share_cost"]),
        (f"=IF(I{ri}>=0.3,\"主要拒收原因\",\"一般拒收原因\")", a["verdict"]),
    ]
    fmts = {4: INT_FMT, 5: INT_FMT, 6: INT_FMT, 7: NUM2_FMT, 8: NUM2_FMT, 9: PCT6_FMT}
    for col, v in enumerate(vals, 1):
        put(ws_rsn, ri, col, v, fmt=fmts.get(col))
rtr = R_LAST + 1
for col, (f, cache, fmt) in enumerate([
        (None, None, None), (None, None, None), (None, None, None),
        (f"=SUM(D{R_FIRST}:D{R_LAST})", N_REJECTED, INT_FMT),
        (f"=SUM(E{R_FIRST}:E{R_LAST})", TOTAL_REJ_QTY, INT_FMT),
        (f"=SUM(F{R_FIRST}:F{R_LAST})", TOTAL_REJ_DAYS, INT_FMT),
        (f"=SUM(G{R_FIRST}:G{R_LAST})", TOTAL_REJ_VALUE, NUM2_FMT),
        (f"=SUM(H{R_FIRST}:H{R_LAST})", TOTAL_COST, NUM2_FMT),
        (f"=ROUND(H{rtr}/{TOTC},6)", 1.0, PCT6_FMT),
        (None, "—", None),
], 1):
    if f:
        put(ws_rsn, rtr, col, (f, cache), fmt=fmt, bold=True)
    else:
        put(ws_rsn, rtr, col, cache if cache is not None else "", bold=True)
put(ws_rsn, rtr, 1, "合计", bold=True)
autowidth(ws_rsn, [10, 16, 10, 12, 12, 12, 15, 15, 10, 14])
wrap_all(ws_rsn)
print("reason sheet done")

# ---- Sheet5 目的国拒收测算（含发货分母拒收率）----
cty_head = ["目的国编码", "目的国", "发货笔数", "发货货值USD", "已拒收笔数",
            "拒收件数合计", "滞留天数合计", "申报货值合计USD", "退运成本合计USD",
            "拒收率", "货值拒收率", "判定"]
for c, h in enumerate(cty_head, 1):
    put(ws_cty, 3, c, h, bold=True, fill=HDR_FILL)
ws_cty.cell(row=1, column=1, value=f"{ENTITY} · 目的国清关拒收测算与拒收率判定（{len(CTRY_CODES)}国）").font = TITLE_FONT
ws_cty.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(cty_head))
for ri, code in enumerate(CTRY_CODES, C_FIRST):
    c = CTRY_BY_CODE[code]
    a = ctry_agg[code]
    crit = f'{R_("O")},"已拒收",{R_("C")},A{ri}'
    vals = [
        code, c[1], a["ship_orders"], a["ship_value"],
        (f"=COUNTIFS({crit})", a["count"]),
        (f"=SUMIFS({R_('J')},{crit})", a["qty"]),
        (f"=SUMIFS({R_('U')},{crit})", a["days"]),
        (f"=SUMIFS({R_('L')},{crit})", a["value"]),
        (f"=SUMIFS({R_('AA')},{crit})", a["cost"]),
        (f"=IF(C{ri}>0,ROUND(E{ri}/C{ri},6),0)", a["rej_rate"]),
        (f"=IF(D{ri}>0,ROUND(H{ri}/D{ri},6),0)", a["val_rate"]),
        (f"=IF(J{ri}>0.003,\"高拒收率国家\",IF(J{ri}>0.002,\"关注国家\",\"正常\"))",
         a["verdict"]),
    ]
    fmts = {3: INT_FMT, 4: NUM2_FMT, 5: INT_FMT, 6: INT_FMT, 7: INT_FMT,
            8: NUM2_FMT, 9: NUM2_FMT, 10: PCT6_FMT, 11: PCT6_FMT}
    for col, v in enumerate(vals, 1):
        put(ws_cty, ri, col, v, fmt=fmts.get(col))
ctr = C_LAST + 1
for col, (f, cache, fmt) in enumerate([
        (None, None, None), (None, None, None),
        (f"=SUM(C{C_FIRST}:C{C_LAST})", TOTAL_SHIP_ORDERS, INT_FMT),
        (f"=SUM(D{C_FIRST}:D{C_LAST})", TOTAL_SHIP_VALUE, NUM2_FMT),
        (f"=SUM(E{C_FIRST}:E{C_LAST})", N_REJECTED, INT_FMT),
        (f"=SUM(F{C_FIRST}:F{C_LAST})", TOTAL_REJ_QTY, INT_FMT),
        (f"=SUM(G{C_FIRST}:G{C_LAST})", TOTAL_REJ_DAYS, INT_FMT),
        (f"=SUM(H{C_FIRST}:H{C_LAST})", TOTAL_REJ_VALUE, NUM2_FMT),
        (f"=SUM(I{C_FIRST}:I{C_LAST})", TOTAL_COST, NUM2_FMT),
        (f"=IF(C{ctr}>0,ROUND(E{ctr}/C{ctr},6),0)", pct6_ratio(N_REJECTED, TOTAL_SHIP_ORDERS), PCT6_FMT),
        (f"=IF(D{ctr}>0,ROUND(H{ctr}/D{ctr},6),0)", pct6_ratio(TOTAL_REJ_VALUE, TOTAL_SHIP_VALUE), PCT6_FMT),
        (None, "—", None),
], 1):
    if f:
        put(ws_cty, ctr, col, (f, cache), fmt=fmt, bold=True)
    else:
        put(ws_cty, ctr, col, cache if cache is not None else "", bold=True)
put(ws_cty, ctr, 1, "合计", bold=True)
autowidth(ws_cty, [10, 10, 10, 14, 11, 12, 12, 15, 15, 10, 11, 14])
wrap_all(ws_cty)
print("country sheet done")

# ---- Sheet6 退运成本测算（方式汇总+渠道运费）----
put(ws_cst, 1, 1, f"{ENTITY} · 退运成本测算（已拒收口径，五要素拆分）", )
ws_cst.cell(row=1, column=1).font = TITLE_FONT
ws_cst.merge_cells(start_row=1, start_column=1, end_row=1, end_column=16)
put(ws_cst, 3, 1, "一、按退运方式汇总", bold=True)
cst1_head = ["方式编码", "退运方式", "适用情形", "记录数", "件数合计", "滞留天数合计",
             "申报货值合计USD", "仓储滞留费USD", "退运运费USD", "清关代理费USD",
             "销毁弃货及变现费USD", "货值核销额USD", "退运成本合计USD", "成本占比",
             "平均单票成本USD", "判定"]
for c, h in enumerate(cst1_head, 1):
    put(ws_cst, 4, c, h, bold=True, fill=HDR_FILL)
m_first, m_last, m_total = 5, 5 + len(MODE_CODES) - 1, 5 + len(MODE_CODES)
for ri, code in enumerate(MODE_CODES, m_first):
    m = MODE_BY_CODE[code]
    a = mode_agg[code]
    crit = f'{R_("O")},"已拒收",{R_("S")},A{ri}'
    vals = [
        code, m[1], m[2],
        (f"=COUNTIFS({crit})", a["count"]),
        (f"=SUMIFS({R_('J')},{crit})", a["qty"]),
        (f"=SUMIFS({R_('U')},{crit})", a["days"]),
        (f"=SUMIFS({R_('L')},{crit})", a["value"]),
        (f"=SUMIFS({R_('V')},{crit})", a["wh"]),
        (f"=SUMIFS({R_('W')},{crit})", a["freight"]),
        (f"=SUMIFS({R_('X')},{crit})", a["agency"]),
        (f"=SUMIFS({R_('Y')},{crit})", a["proc"]),
        (f"=SUMIFS({R_('Z')},{crit})", a["writeoff"]),
        (f"=SUMIFS({R_('AA')},{crit})", a["cost"]),
        (f"=IF({TOTC}>0,ROUND(M{ri}/{TOTC},6),0)", a["share_cost"]),
        (f"=IF(D{ri}>0,ROUND(M{ri}/D{ri},2),0)", a["avg_cost"]),
        (f"=IF(N{ri}>=0.3,\"主要退运方式\",\"一般退运方式\")", a["verdict"]),
    ]
    fmts = {4: INT_FMT, 5: INT_FMT, 6: INT_FMT, 7: NUM2_FMT, 8: NUM2_FMT, 9: NUM2_FMT,
            10: NUM2_FMT, 11: NUM2_FMT, 12: NUM2_FMT, 13: NUM2_FMT, 14: PCT6_FMT,
            15: NUM2_FMT}
    for col, v in enumerate(vals, 1):
        put(ws_cst, ri, col, v, fmt=fmts.get(col))
for col, (f, cache, fmt) in enumerate([
        (None, None, None), (None, None, None), (None, None, None),
        (f"=SUM(D{m_first}:D{m_last})", N_REJECTED, INT_FMT),
        (f"=SUM(E{m_first}:E{m_last})", TOTAL_REJ_QTY, INT_FMT),
        (f"=SUM(F{m_first}:F{m_last})", TOTAL_REJ_DAYS, INT_FMT),
        (f"=SUM(G{m_first}:G{m_last})", TOTAL_REJ_VALUE, NUM2_FMT),
        (f"=SUM(H{m_first}:H{m_last})", TOTAL_WH, NUM2_FMT),
        (f"=SUM(I{m_first}:I{m_last})", TOTAL_FREIGHT, NUM2_FMT),
        (f"=SUM(J{m_first}:J{m_last})", TOTAL_AGENCY, NUM2_FMT),
        (f"=SUM(K{m_first}:K{m_last})", TOTAL_PROC, NUM2_FMT),
        (f"=SUM(L{m_first}:L{m_last})", TOTAL_WRITEOFF, NUM2_FMT),
        (f"=SUM(M{m_first}:M{m_last})", TOTAL_COST, NUM2_FMT),
        (f"=ROUND(M{m_total}/{TOTC},6)", 1.0, PCT6_FMT),
        (f"=IF(D{m_total}>0,ROUND(M{m_total}/D{m_total},2),0)",
         q2(TOTAL_COST / D(N_REJECTED)), NUM2_FMT),
        (None, "—", None),
], 1):
    if f:
        put(ws_cst, m_total, col, (f, cache), fmt=fmt, bold=True)
    else:
        put(ws_cst, m_total, col, cache if cache is not None else "", bold=True)
put(ws_cst, m_total, 1, "合计", bold=True)

put(ws_cst, m_total + 2, 1, "二、按物流渠道退运运费（仅退运回国RET适用）", bold=True)
cst2_head = ["渠道编码", "渠道名称", "退运单价USD/千kg", "适用记录数", "退运重量合计kg",
             "退运运费合计USD", "平均单票运费USD"]
for c, h in enumerate(cst2_head, 1):
    put(ws_cst, m_total + 3, c, h, bold=True, fill=HDR_FILL)
ch_first, ch_last, ch_total = m_total + 4, m_total + 3 + len(CHANNELS), m_total + 4 + len(CHANNELS)
chan_ret = {}
for ri, code in enumerate(CHAN_CODES, ch_first):
    ch = CHAN_BY_CODE[code]
    recs = [r for r in rej_records if r["mcode"] == "RET" and r["fcode"] == code]
    a = agg_records(recs)
    wsum = q2(sum(r["weight"] for r in recs))
    chan_ret[code] = (a, wsum)
    crit = f'{R_("O")},"已拒收",{R_("S")},"RET",{R_("F")},A{ri}'
    vals = [
        code, ch[1], ch[2],
        (f"=COUNTIFS({crit})", a["count"]),
        (f"=SUMIFS({R_('K')},{crit})", wsum),
        (f"=SUMIFS({R_('W')},{crit})", a["freight"]),
        (f"=IF(D{ri}>0,ROUND(F{ri}/D{ri},2),0)",
         q2(a["freight"] / D(a["count"])) if a["count"] else D("0")),
    ]
    fmts = {3: NUM2_FMT, 4: INT_FMT, 5: NUM2_FMT, 6: NUM2_FMT, 7: NUM2_FMT}
    for col, v in enumerate(vals, 1):
        put(ws_cst, ri, col, v, fmt=fmts.get(col))
for col, (f, cache, fmt) in enumerate([
        (None, None, None), (None, None, None), (None, None, None),
        (f"=SUM(D{ch_first}:D{ch_last})", sum(chan_ret[c][0]["count"] for c in CHAN_CODES), INT_FMT),
        (f"=SUM(E{ch_first}:E{ch_last})",
         q2(sum(chan_ret[c][1] for c in CHAN_CODES)), NUM2_FMT),
        (f"=SUM(F{ch_first}:F{ch_last})", TOTAL_FREIGHT, NUM2_FMT),
        (f"=IF(D{ch_total}>0,ROUND(F{ch_total}/D{ch_total},2),0)",
         q2(TOTAL_FREIGHT / D(sum(chan_ret[c][0]["count"] for c in CHAN_CODES))), NUM2_FMT),
], 1):
    if f:
        put(ws_cst, ch_total, col, (f, cache), fmt=fmt, bold=True)
    else:
        put(ws_cst, ch_total, col, cache if cache is not None else "", bold=True)
put(ws_cst, ch_total, 1, "合计", bold=True)
autowidth(ws_cst, [9, 14, 20, 10, 10, 12, 14, 14, 13, 14, 16, 14, 15, 10, 14, 12])
wrap_all(ws_cst)
print("cost sheet done")

# ---- Sheet7 申诉材料清单 ----
put(ws_app, 1, 1, f"{ENTITY} · 申诉材料清单（可申诉{N_APPEAL}条已拒收记录）", )
ws_app.cell(row=1, column=1).font = TITLE_FONT
ws_app.merge_cells(start_row=1, start_column=1, end_row=1, end_column=10)
put(ws_app, 3, 1, "一、申诉概况", bold=True)
app_sum_head = ["指标", "数值", "口径"]
for c, h in enumerate(app_sum_head, 1):
    put(ws_app, 4, c, h, bold=True, fill=HDR_FILL)
app_table_first = 14
app_table_last = 13 + N_APPEAL
app_pri_rng = f"$J${app_table_first}:$J${app_table_last}"
N_MAT = sum(len(appeal_materials_for(r)) for r in appeal_records)
MAT_TITLE_ROW = app_table_last + 2          # 15+N_APPEAL
MAT_FIRST = MAT_TITLE_ROW + 2               # 17+N_APPEAL
MAT_LAST = MAT_FIRST + N_MAT - 1
app_sum_rows = [
    ("可申诉记录数",
     (f'=COUNTIFS({R_("O")},"已拒收",{R_("AD")},"可申诉")', N_APPEAL), INT_FMT,
     "原因可申诉且清关完成日+申诉窗口≥报告日2026-10-15"),
    ("涉案申报货值合计USD",
     (f'=SUMIFS({R_("L")},{R_("O")},"已拒收",{R_("AD")},"可申诉")', APPEAL_VALUE), NUM2_FMT,
     "可申诉记录申报货值合计"),
    ("涉案退运成本合计USD",
     (f'=SUMIFS({R_("AA")},{R_("O")},"已拒收",{R_("AD")},"可申诉")', APPEAL_COST), NUM2_FMT,
     "可申诉记录已发生成本合计"),
    ("高优先级申诉数",
     (f'=COUNTIF({app_pri_rng},"高")', APPEAL_HIGH), INT_FMT,
     "涉案货值>1500USD或窗口剩余≤7天"),
    ("申诉材料清单行数",
     (f"=COUNTA($A${MAT_FIRST}:$A${MAT_LAST})", N_MAT), INT_FMT,
     "可申诉记录×必备材料逐条列示"),
    ("不可申诉已拒收记录数",
     (f'=COUNTIFS({R_("O")},"已拒收",{R_("AD")},"不可申诉")', APPEAL_EXPIRED), INT_FMT,
     "含原因不可申诉与申诉窗口逾期两类"),
]
for i, (name, vc, fmt, note) in enumerate(app_sum_rows):
    rr = 5 + i
    put(ws_app, rr, 1, name)
    put(ws_app, rr, 2, vc, fmt=fmt)
    put(ws_app, rr, 3, note)

put(ws_app, 12, 1, "二、可申诉记录申诉清单", bold=True)
app_head = ["申诉编号", "候选单号", "目的国", "拒收原因", "涉案申报货值USD",
            "退运成本合计USD", "清关完成日", "申诉截止日", "窗口剩余天数", "申诉优先级"]
for c, h in enumerate(app_head, 1):
    put(ws_app, 13, c, h, bold=True, fill=HDR_FILL)
for i, r in enumerate(appeal_records):
    rr = app_table_first + i
    det_row = 4 + r["seq"] - 1
    vals = [
        r["appeal_id"],
        (f"={DET}!A{det_row}", r["rid"]),
        (f"={DET}!D{det_row}", r["cname"]),
        (f"={DET}!Q{det_row}", r["rname"]),
        (f"={DET}!L{det_row}", r["value"]),
        (f"={DET}!AA{det_row}", r["cost"]["total"]),
        (f"={DET}!N{det_row}", excel_serial(r["close"])),
        (f"={DET}!AC{det_row}", excel_serial(r["appeal_deadline"])),
        (f"=H{rr}-DATE(2026,10,15)", (r["appeal_deadline"] - REPORT_DATE).days),
        (f"=IF(OR(E{rr}>1500,I{rr}<=7),\"高\",\"一般\")",
         "高" if r["value"] > APPEAL_PRIOR_AMT or (r["appeal_deadline"] - REPORT_DATE).days <= 7 else "一般"),
    ]
    fmts = {5: NUM2_FMT, 6: NUM2_FMT, 7: DATE_FMT, 8: DATE_FMT, 9: INT_FMT}
    for col, v in enumerate(vals, 1):
        put(ws_app, rr, col, v, fmt=fmts.get(col))
app_last = app_table_last

mat_title_row = MAT_TITLE_ROW
assert mat_title_row == app_last + 2
put(ws_app, mat_title_row, 1, "三、申诉材料明细（通用5项+专项3项，全部必备）", bold=True)
mat_head = ["申诉编号", "候选单号", "目的国", "拒收原因", "材料类别", "材料名称", "是否必备", "备注"]
for c, h in enumerate(mat_head, 1):
    put(ws_app, mat_title_row + 1, c, h, bold=True, fill=HDR_FILL)
mat_first = MAT_FIRST
mat_rows = []
for r in appeal_records:
    for cat, name, note in appeal_materials_for(r):
        mat_rows.append([r["appeal_id"], r["rid"], r["cname"], r["rname"], cat, name, "必备", note])
assert len(mat_rows) == N_MAT
for i, row in enumerate(mat_rows):
    rr = mat_first + i
    for col, v in enumerate(row, 1):
        put(ws_app, rr, col, v)
mat_last = MAT_LAST
assert mat_last == mat_first + len(mat_rows) - 1
autowidth(ws_app, [10, 11, 9, 14, 14, 26, 10, 26, 12, 10])
wrap_all(ws_app)
print("appeal sheet done, materials:", len(mat_rows))

# ---- Sheet8 目的国×原因交叉 ----
put(ws_crx, 1, 1, f"{ENTITY} · 目的国×拒收原因交叉测算（{len(CTRY_CODES)}国×{len(RSN_CODES)}类）", )
ws_crx.cell(row=1, column=1).font = TITLE_FONT
ws_crx.merge_cells(start_row=1, start_column=1, end_row=1, end_column=11)
crx_head = ["目的国编码", "目的国", "原因编码", "拒收原因", "记录数", "件数合计",
            "滞留天数合计", "申报货值合计USD", "退运成本合计USD", "成本占比", "判定"]
for c, h in enumerate(crx_head, 1):
    put(ws_crx, 3, c, h, bold=True, fill=HDR_FILL)
ri = X_FIRST
for code in CTRY_CODES:
    for rc in RSN_CODES:
        c = CTRY_BY_CODE[code]
        rr = RSN_BY_CODE[rc]
        a = cross_agg[(code, rc)]
        crit = f'{R_("O")},"已拒收",{R_("C")},A{ri},{R_("P")},C{ri}'
        verdict = "重点关注" if a["cost"] > 0 and D(a["share_cost"]) >= SHARE_MAIN else "—"
        vals = [
            code, c[1], rc, rr[1],
            (f"=COUNTIFS({crit})", a["count"]),
            (f"=SUMIFS({R_('J')},{crit})", a["qty"]),
            (f"=SUMIFS({R_('U')},{crit})", a["days"]),
            (f"=SUMIFS({R_('L')},{crit})", a["value"]),
            (f"=SUMIFS({R_('AA')},{crit})", a["cost"]),
            (f"=IF({TOTC}>0,ROUND(I{ri}/{TOTC},6),0)", a["share_cost"]),
            (f"=IF(AND(E{ri}>0,J{ri}>=0.3),\"重点关注\",\"—\")", verdict),
        ]
        fmts = {5: INT_FMT, 6: INT_FMT, 7: INT_FMT, 8: NUM2_FMT, 9: NUM2_FMT, 10: PCT6_FMT}
        for col, v in enumerate(vals, 1):
            put(ws_crx, ri, col, v, fmt=fmts.get(col))
        ri += 1
xtr = X_LAST + 1
for col, (f, cache, fmt) in enumerate([
        (None, None, None), (None, None, None), (None, None, None), (None, None, None),
        (f"=SUM(E{X_FIRST}:E{X_LAST})", N_REJECTED, INT_FMT),
        (f"=SUM(F{X_FIRST}:F{X_LAST})", TOTAL_REJ_QTY, INT_FMT),
        (f"=SUM(G{X_FIRST}:G{X_LAST})", TOTAL_REJ_DAYS, INT_FMT),
        (f"=SUM(H{X_FIRST}:H{X_LAST})", TOTAL_REJ_VALUE, NUM2_FMT),
        (f"=SUM(I{X_FIRST}:I{X_LAST})", TOTAL_COST, NUM2_FMT),
        (f"=ROUND(I{xtr}/{TOTC},6)", 1.0, PCT6_FMT),
        (None, "—", None),
], 1):
    if f:
        put(ws_crx, xtr, col, (f, cache), fmt=fmt, bold=True)
    else:
        put(ws_crx, xtr, col, cache if cache is not None else "", bold=True)
put(ws_crx, xtr, 1, "合计", bold=True)
autowidth(ws_crx, [10, 10, 10, 16, 9, 10, 12, 14, 14, 10, 10])
wrap_all(ws_crx)
print("cross sheet done")

# ---- Sheet9 归集闭合校验 ----
put(ws_cls, 1, 1, f"{ENTITY} · 拒收归集闭合校验（五层归集）", )
ws_cls.cell(row=1, column=1).font = TITLE_FONT
ws_cls.merge_cells(start_row=1, start_column=1, end_row=1, end_column=8)
cls_head = ["校验指标", "明细层", "目的国层", "原因层", "退运方式层", "目的国×原因层",
            "最大绝对差", "判定"]
for c, h in enumerate(cls_head, 1):
    put(ws_cls, 3, c, h, bold=True, fill=HDR_FILL)
# 层引用：目的国层=CTY合计行(10), 原因层=RSN合计行(9), 方式层=CST合计行(m_total), 交叉层=CRX合计行(xtr)
cty_tot = C_LAST + 1      # 10
rsn_tot = R_LAST + 1      # 9
cls_metrics = [
    ("已拒收笔数",
     (f'=COUNTIFS({R_("O")},"已拒收")', N_REJECTED, INT_FMT),
     (f"={CTY_S}!E{cty_tot}", N_REJECTED, INT_FMT),
     (f"={RSN_S}!D{rsn_tot}", N_REJECTED, INT_FMT),
     (f"={CST_S}!D{m_total}", N_REJECTED, INT_FMT),
     (f"={CRX_S}!E{xtr}", N_REJECTED, INT_FMT)),
    ("拒收件数合计",
     (f'=SUMIFS({R_("J")},{R_("O")},"已拒收")', TOTAL_REJ_QTY, INT_FMT),
     (f"={CTY_S}!F{cty_tot}", TOTAL_REJ_QTY, INT_FMT),
     (f"={RSN_S}!E{rsn_tot}", TOTAL_REJ_QTY, INT_FMT),
     (f"={CST_S}!E{m_total}", TOTAL_REJ_QTY, INT_FMT),
     (f"={CRX_S}!F{xtr}", TOTAL_REJ_QTY, INT_FMT)),
    ("滞留天数合计",
     (f'=SUMIFS({R_("U")},{R_("O")},"已拒收")', TOTAL_REJ_DAYS, INT_FMT),
     (f"={CTY_S}!G{cty_tot}", TOTAL_REJ_DAYS, INT_FMT),
     (f"={RSN_S}!F{rsn_tot}", TOTAL_REJ_DAYS, INT_FMT),
     (f"={CST_S}!F{m_total}", TOTAL_REJ_DAYS, INT_FMT),
     (f"={CRX_S}!G{xtr}", TOTAL_REJ_DAYS, INT_FMT)),
    ("申报货值合计USD",
     (f'=SUMIFS({R_("L")},{R_("O")},"已拒收")', TOTAL_REJ_VALUE, NUM2_FMT),
     (f"={CTY_S}!H{cty_tot}", TOTAL_REJ_VALUE, NUM2_FMT),
     (f"={RSN_S}!G{rsn_tot}", TOTAL_REJ_VALUE, NUM2_FMT),
     (f"={CST_S}!G{m_total}", TOTAL_REJ_VALUE, NUM2_FMT),
     (f"={CRX_S}!H{xtr}", TOTAL_REJ_VALUE, NUM2_FMT)),
    ("退运成本合计USD",
     (f'=SUMIFS({R_("AA")},{R_("O")},"已拒收")', TOTAL_COST, NUM2_FMT),
     (f"={CTY_S}!I{cty_tot}", TOTAL_COST, NUM2_FMT),
     (f"={RSN_S}!H{rsn_tot}", TOTAL_COST, NUM2_FMT),
     (f"={CST_S}!M{m_total}", TOTAL_COST, NUM2_FMT),
     (f"={CRX_S}!I{xtr}", TOTAL_COST, NUM2_FMT)),
]
for i, (name, b, c, d, e, f_) in enumerate(cls_metrics):
    rr = 4 + i
    put(ws_cls, rr, 1, name)
    for col, vc in ((2, b), (3, c), (4, d), (5, e), (6, f_)):
        put(ws_cls, rr, col, (vc[0], vc[1]), fmt=vc[2])
    put(ws_cls, rr, 7,
        (f"=MAX(ABS(B{rr}-C{rr}),ABS(B{rr}-D{rr}),ABS(B{rr}-E{rr}),ABS(B{rr}-F{rr}))", 0), NUM2_FMT)
    put(ws_cls, rr, 8, (f'=IF(G{rr}<0.005,"闭合","不闭合")', "闭合"))

put(ws_cls, 10, 1, "二、专项勾稽校验", bold=True)
for c, h in enumerate(["校验项目", "校验结果", "判定标准", "判定"], 1):
    put(ws_cls, 11, c, h, bold=True, fill=HDR_FILL)
sp_rows = [
    ("三态候选闭合：已拒收+已放行+查验中=候选总数",
     (f'=COUNTIFS({R_("O")},"已拒收")+COUNTIFS({R_("O")},"已放行")+COUNTIFS({R_("O")},"查验中")',
      N_CANDIDATES), INT_FMT, str(N_CANDIDATES),
     f'=IF(B12={N_CANDIDATES},"通过","不通过")', "通过"),
    ("非已拒收零成本：已放行+查验中退运成本合计=0",
     (f'=SUMIFS({R_("AA")},{R_("O")},"已放行")+SUMIFS({R_("AA")},{R_("O")},"查验中")',
      D("0")), NUM2_FMT, "=0",
     '=IF(B13=0,"通过","不通过")', "通过"),
    ("查验中记录快照日=报告日2026-10-15",
     (f'=COUNTIFS({R_("O")},"查验中",{R_("N")},DATE(2026,10,15))', N_PENDING), INT_FMT,
     str(N_PENDING), f'=IF(B14={N_PENDING},"通过","不通过")', "通过"),
    ("申诉窗口内可申诉记录数>0",
     (f'=COUNTIFS({R_("O")},"已拒收",{R_("AD")},"可申诉")', N_APPEAL), INT_FMT,
     ">0", '=IF(B15>0,"通过","不通过")', "通过"),
    ("五层闭合总判定",
     (f'=IF(COUNTIF($H$4:$H$8,"闭合")=5,"全部闭合","存在不闭合")', "全部闭合"), None,
     "五层均闭合", '=IF(B16="全部闭合","通过","不通过")', "通过"),
]
for i, (name, vc, fmt, crit, check_f, verdict) in enumerate(sp_rows):
    rr = 12 + i
    put(ws_cls, rr, 1, name)
    put(ws_cls, rr, 2, vc, fmt=fmt)
    put(ws_cls, rr, 3, crit if isinstance(crit, str) else "")
    put(ws_cls, rr, 4, (check_f, verdict))
cls_total_row = 16
autowidth(ws_cls, [40, 14, 14, 14, 16, 18, 14, 10])
wrap_all(ws_cls)
print("closure sheet done")

# ---- Sheet10 拒收专项报告与建议 ----
rep_lines = [
    (f"{ENTITY} · 目的国清关拒收专项核算报告与建议", True),
    ("", False),
    (f"核查期间：{PERIOD_START.isoformat()}~{PERIOD_END.isoformat()}（{PERIOD_DAYS}天，到港日期口径）；"
     f"报告基准日：{REPORT_DATE.isoformat()}；复核基准日：{REVIEW_DATE.isoformat()}", False),
    ("", False),
    ("一、专项结论", True),
    (f"1. 本期共归集跨境清关异常候选记录{N_CANDIDATES}条，覆盖{len(CTRY_CODES)}个目的国、"
     f"{len(CHAN_CODES)}条物流渠道、{len(RSN_CODES)}类拒收原因与{len(MODE_CODES)}种退运方式。", False),
    (f"2. 经清关终态判定：已拒收（真异常）{N_REJECTED}条、已放行（误报剔除）{N_RELEASED}条、"
     f"查验中（待确认监控）{N_PENDING}条；拒收口径按已拒收{N_REJECTED}条执行，误报与待确认不计入归因与成本。", False),
    (f"3. 已拒收记录涉及件数{TOTAL_REJ_QTY}件、滞留天数合计{TOTAL_REJ_DAYS}天、"
     f"涉案申报货值{TOTAL_REJ_VALUE}USD，退运成本合计{TOTAL_COST}USD"
     f"（仓储滞留{TOTAL_WH}+退运运费{TOTAL_FREIGHT}+清关代理{TOTAL_AGENCY}"
     f"+销毁弃货及变现{TOTAL_PROC}+货值核销{TOTAL_WRITEOFF}）。", False),
    (f"4. 异常分级：重大异常{GRADE_CNT['重大异常']}条、一般异常{GRADE_CNT['一般异常']}条、"
     f"轻微异常{GRADE_CNT['轻微异常']}条（申报货值恰=2000/600阈值按低档判定）。", False),
    (f"5. 目的国拒收率判定：高拒收率国家{CTRY_VERDICT_CNT['高拒收率国家']}个、"
     f"关注国家{CTRY_VERDICT_CNT['关注国家']}个、正常{CTRY_VERDICT_CNT['正常']}个"
     f"（拒收率=已拒收笔数÷发货笔数，恰=阈值按低档）。", False),
    (f"6. 拒收原因归因：成本占比≥30%判主要拒收原因共{RSN_MAIN_CNT}类；"
     f"退运方式成本占比≥30%判主要退运方式共{MODE_MAIN_CNT}种。", False),
    ("", False),
    ("二、归集闭合校验", True),
    ("明细层→目的国层→原因层→退运方式层→目的国×原因层五层归集，已拒收笔数/件数/滞留天数/"
     "申报货值/退运成本五项指标逐层加总差异均为0，专项勾稽（含非已拒收零成本、查验中快照日）全部通过。", False),
    ("", False),
    ("三、处置建议", True),
    (f"1. 申诉：可申诉记录{N_APPEAL}条（高优先级{APPEAL_HIGH}条），按通用5项+专项3项材料清单"
     f"限期准备申诉材料；不可申诉{APPEAL_EXPIRED}条转入退运/销毁流程。", False),
    ("2. 目的国：对高拒收率国家优先核查渠道单证与认证要求，必要时调整发货结构或要求买家补充材料。", False),
    ("3. 退运方式：重点核算主要退运方式的成本构成，评估退运回国时效与滞留费用的匹配性。", False),
    ("4. 查验中记录：按周跟踪清关终态，转为已拒收后纳入下一周期归集。", False),
]
for i, (text, is_head) in enumerate(rep_lines):
    rr = 1 + i
    cell = ws_rep.cell(row=rr, column=1, value=text)
    if is_head:
        cell.font = TITLE_FONT if i == 0 else Font(bold=True, size=11)
    else:
        cell.font = Font(size=10)
    cell.alignment = Alignment(wrap_text=True, vertical="top")
ws_rep.column_dimensions["A"].width = 120
print("report sheet done")

# ---- Sheet1 拒收测算结论总览 ----
put(ws_sum, 1, 1, f"{ENTITY} · 目的国清关拒收专项测算结论总览", )
ws_sum.cell(row=1, column=1).font = TITLE_FONT
ws_sum.merge_cells(start_row=1, start_column=1, end_row=1, end_column=4)
put(ws_sum, 2, 1, f"核查期{PERIOD_START.isoformat()}~{PERIOD_END.isoformat()}｜报告基准日{REPORT_DATE.isoformat()}｜"
                  f"已拒收口径{N_REJECTED}条", )
ws_sum.cell(row=2, column=1).font = NOTE_FONT
ws_sum.merge_cells(start_row=2, start_column=1, end_row=2, end_column=4)
for c, h in enumerate(["指标", "数值", "单位/口径"], 1):
    put(ws_sum, 3, c, h, bold=True, fill=HDR_FILL)
REJ = f'{R_("O")},"已拒收"'
summary_rows = [
    ("候选清关异常记录总数", (f"=COUNTA({R_('A')})", N_RECORDS), INT_FMT, "条"),
    ("已拒收（真异常）笔数", (f"=COUNTIFS({REJ})", N_REJECTED), INT_FMT, "条"),
    ("已放行（误报剔除）笔数", (f'=COUNTIFS({R_("O")},"已放行")', N_RELEASED), INT_FMT, "条"),
    ("查验中（待确认监控）笔数", (f'=COUNTIFS({R_("O")},"查验中")', N_PENDING), INT_FMT, "条"),
    ("整体拒收率（笔数口径）",
     (f"=ROUND(COUNTIFS({REJ})/SUM({CTY_S}!C{C_FIRST}:{C_LAST}),6)",
      pct6_ratio(N_REJECTED, TOTAL_SHIP_ORDERS)), PCT6_FMT, "已拒收÷发货笔数"),
    ("涉及拒收件数合计", (f"=SUMIFS({R_('J')},{REJ})", TOTAL_REJ_QTY), INT_FMT, "件"),
    ("滞留天数合计", (f"=SUMIFS({R_('U')},{REJ})", TOTAL_REJ_DAYS), INT_FMT, "天"),
    ("涉案申报货值合计", (f"=SUMIFS({R_('L')},{REJ})", TOTAL_REJ_VALUE), NUM2_FMT, "USD"),
    ("退运成本合计", (f"=SUMIFS({R_('AA')},{REJ})", TOTAL_COST), NUM2_FMT, "USD"),
    ("其中：仓储滞留费", (f"=SUMIFS({R_('V')},{REJ})", TOTAL_WH), NUM2_FMT, "USD"),
    ("其中：退运运费", (f"=SUMIFS({R_('W')},{REJ})", TOTAL_FREIGHT), NUM2_FMT, "USD"),
    ("其中：清关代理费", (f"=SUMIFS({R_('X')},{REJ})", TOTAL_AGENCY), NUM2_FMT, "USD"),
    ("其中：销毁弃货及变现费", (f"=SUMIFS({R_('Y')},{REJ})", TOTAL_PROC), NUM2_FMT, "USD"),
    ("其中：货值核销额", (f"=SUMIFS({R_('Z')},{REJ})", TOTAL_WRITEOFF), NUM2_FMT, "USD"),
    ("重大异常笔数", (f'=COUNTIFS({R_("AB")},"重大异常")', GRADE_CNT["重大异常"]), INT_FMT, "条"),
    ("一般异常笔数", (f'=COUNTIFS({R_("AB")},"一般异常")', GRADE_CNT["一般异常"]), INT_FMT, "条"),
    ("轻微异常笔数", (f'=COUNTIFS({R_("AB")},"轻微异常")', GRADE_CNT["轻微异常"]), INT_FMT, "条"),
    ("高拒收率国家数",
     (f'=COUNTIF({CTY_S}!L{C_FIRST}:L{C_LAST},"高拒收率国家")',
      CTRY_VERDICT_CNT["高拒收率国家"]), INT_FMT, "个"),
    ("关注国家数",
     (f'=COUNTIF({CTY_S}!L{C_FIRST}:L{C_LAST},"关注国家")',
      CTRY_VERDICT_CNT["关注国家"]), INT_FMT, "个"),
    ("正常国家数",
     (f'=COUNTIF({CTY_S}!L{C_FIRST}:L{C_LAST},"正常")',
      CTRY_VERDICT_CNT["正常"]), INT_FMT, "个"),
    ("主要拒收原因数",
     (f'=COUNTIF({RSN_S}!J{R_FIRST}:J{R_LAST},"主要拒收原因")', RSN_MAIN_CNT), INT_FMT, "类"),
    ("主要退运方式数",
     (f'=COUNTIF({CST_S}!P{m_first}:P{m_last},"主要退运方式")', MODE_MAIN_CNT), INT_FMT, "种"),
    ("可申诉记录数",
     (f'=COUNTIFS({REJ},{R_("AD")},"可申诉")', N_APPEAL), INT_FMT, "条"),
    ("其中：高优先级申诉",
     (f'=COUNTIF({APP_S}!J{app_table_first}:J{app_table_last},"高")', APPEAL_HIGH), INT_FMT, "条"),
    ("不可申诉已拒收记录数",
     (f'=COUNTIFS({REJ},{R_("AD")},"不可申诉")', APPEAL_EXPIRED), INT_FMT, "条"),
    ("归集闭合结论", (f"={CLS_S}!B{cls_total_row}", "全部闭合"), None, "五层闭合校验"),
]
for i, (name, vc, fmt, unit) in enumerate(summary_rows):
    rr = 4 + i
    put(ws_sum, rr, 1, name)
    put(ws_sum, rr, 2, vc, fmt=fmt)
    put(ws_sum, rr, 3, unit)
autowidth(ws_sum, [30, 16, 30])
wrap_all(ws_sum)
print("summary sheet done")

# ============================================================
# 十一、公式缓存注入 + 回读校验 + 语义复核 + 禁词扫描 + stats.json
# ============================================================
DEL_PATH = os.path.join(DEL, "棉朵BloomBaby_目的国清关拒收测算核算底稿.xlsx")
expected = save_with_cache(wb, DEL_PATH)
errors = verify_formula_cache(DEL_PATH, expected)
assert not errors, "公式缓存校验失败: " + "; ".join(errors[:10])
print("formula cache verified:", len(expected), "cells")

# ---- 语义复核：data_only 回读关键单元格与 Python 口径一致 ----
wbv = openpyxl.load_workbook(DEL_PATH, data_only=True)
v_sum = wbv["拒收测算结论总览"]
v_det = wbv["拒收明细归集"]
v_cls = wbv["归集闭合校验"]
# 总览行4..对应 summary_rows 顺序：B5=已拒收,B11=货值,B12=成本,B26=可申诉
checks = [
    (v_sum["B5"].value, N_REJECTED),      # 已拒收笔数
    (v_sum["B11"].value, TOTAL_REJ_VALUE),  # 涉案申报货值
    (v_sum["B12"].value, TOTAL_COST),       # 退运成本合计
    (v_sum["B26"].value, N_APPEAL),        # 可申诉记录数
]
for got, exp in checks:
    assert got is not None and abs(float(got) - float(exp)) < 0.005, (got, exp)
# 闭合校验五行判定
for rr in range(4, 9):
    assert v_cls.cell(row=rr, column=8).value == "闭合", (rr, v_cls.cell(row=rr, column=8).value)
assert v_cls["B16"].value == "全部闭合"
# 抽查明细行：首条已拒收记录成本合计=五要素和
rej_first = next(r for r in all_records if r["status"] == STATUS_REJECTED)
det_row = 4 + rej_first["seq"] - 1
row_vals = [v_det.cell(row=det_row, column=c).value for c in range(22, 28)]
assert abs(sum(float(x) for x in row_vals[:5]) - float(row_vals[5])) < 0.005
print("semantic recheck passed")

# ---- 禁词扫描：全部 xlsx 的 XML 不得含品牌禁词 ----
BANNED = ["朵芽", "Dooya", "dooya", "乐购优品"]
def scan_banned(path):
    hits = []
    with zipfile.ZipFile(path) as z:
        for n in z.namelist():
            if n.endswith((".xml", ".rels")):
                data = z.read(n).decode("utf-8", "ignore")
                for b in BANNED:
                    if b in data:
                        hits.append((n, b))
    return hits
all_xlsx = []
for d in (ATT, DEL):
    for f in sorted(os.listdir(d)):
        if f.endswith(".xlsx"):
            all_xlsx.append(os.path.join(d, f))
for p in all_xlsx:
    h = scan_banned(p)
    assert not h, f"禁词命中 {p}: {h}"
print("banned-token scan clean:", len(all_xlsx), "xlsx")

# ---- stats.json ----
stats = {
    "tid": TID,
    "entity": ENTITY,
    "legal_entity": LEGAL_ENTITY,
    "period": {"start": PERIOD_START.isoformat(), "end": PERIOD_END.isoformat(),
               "days": PERIOD_DAYS, "report_date": REPORT_DATE.isoformat()},
    "records": {
        "candidates": N_CANDIDATES, "rejected": N_REJECTED,
        "released": N_RELEASED, "pending": N_PENDING,
        "qty": TOTAL_REJ_QTY, "days": TOTAL_REJ_DAYS,
        "value": str(TOTAL_REJ_VALUE), "cost": str(TOTAL_COST),
        "grades": dict(grade_cnt),
        "statuses": {k: v for k, v in status_cnt.items()},
    },
    "country": {c: {"count": ctry_agg[c]["count"], "ship_orders": ctry_agg[c]["ship_orders"],
                    "rej_rate": ctry_agg[c]["rej_rate"], "verdict": ctry_agg[c]["verdict"]}
                for c in CTRY_CODES},
    "reason": {c: {"count": rsn_agg[c]["count"], "share_cost": rsn_agg[c]["share_cost"],
                   "verdict": rsn_agg[c]["verdict"]} for c in RSN_CODES},
    "mode": {c: {"count": mode_agg[c]["count"], "share_cost": mode_agg[c]["share_cost"],
                 "avg_cost": str(mode_agg[c]["avg_cost"]), "verdict": mode_agg[c]["verdict"]}
             for c in MODE_CODES},
    "appeal": {"count": N_APPEAL, "value": str(APPEAL_VALUE), "cost": str(APPEAL_COST),
               "high_priority": APPEAL_HIGH, "not_appealable": APPEAL_EXPIRED},
    "boundary_cases": {
        "value_major": {"rid": b_major["rid"], "value": str(b_major["value"]), "grade": b_major["grade"]},
        "value_minor": {"rid": b_minor["rid"], "value": str(b_minor["value"]), "grade": b_minor["grade"]},
        "value_major_tier": [{"rid": r["rid"], "value": str(r["value"]), "grade": r["grade"]}
                             for r in maj_cases],
        "freight_rounding": {"rid": fw_rec["rid"], "weight": str(FW), "raw": str(FP),
                             "rounded": str(fw_rec["cost"]["freight"])},
        "appeal_window": {"rid": appeal_window_case["rid"], "close": appeal_window_case["close"].isoformat(),
                          "deadline": appeal_window_case["appeal_deadline"].isoformat()},
        "period_first_arrive": next(r["rid"] for r in all_records
                                    if r.get("note_boundary") == "到港日期=期间首日边界"),
        "period_last_close": next(r["rid"] for r in all_records
                                  if r.get("note_boundary") == "清关完成日=期间末日边界"),
    },
    "formula_cells": len(expected),
    "assertions": {
        "candidate_total": N_CANDIDATES == 108,
        "rejected_total": N_REJECTED == 90,
        "status_partition": N_REJECTED + N_RELEASED + N_PENDING == N_CANDIDATES,
        "five_layer_closure_cost": q2(sum(a["cost"] for a in ctry_agg.values())) == TOTAL_COST
            and q2(sum(a["cost"] for a in rsn_agg.values())) == TOTAL_COST
            and q2(sum(a["cost"] for a in mode_agg.values())) == TOTAL_COST
            and q2(sum(a["cost"] for a in cross_agg.values())) == TOTAL_COST,
        "five_layer_closure_count": all(
            sum(a["count"] for a in agg.values()) == N_REJECTED
            for agg in (ctry_agg, rsn_agg, mode_agg, cross_agg)),
        "cost_elements_sum": q2(TOTAL_WH + TOTAL_FREIGHT + TOTAL_AGENCY + TOTAL_PROC + TOTAL_WRITEOFF) == TOTAL_COST,
        "non_rejected_zero_cost": RELEASED_COST == 0 and PENDING_COST == 0,
        "appeal_positive": N_APPEAL > 0,
        "half_case_safe": not unsafe_half_cases(),
        "boundary_values": b_major["value"] == TH_MAJOR and b_minor["value"] == TH_MINOR,
        "freight_case": fw_rec["weight"] == FW and fw_rec["cost"]["freight"] == q2(FP),
        "banned_tokens_clean": True,
    },
    "attachments": [f"附件0{i}_{n}.xlsx" for i, n in enumerate(
        ["目的国清关拒收专项任务总账", "目的国清关与拒收归因规范", "跨境清关异常候选台账",
         "跨境发货与清关台账", "拒收异常判定与申诉规范"], 1)],
    "deliverable": "棉朵BloomBaby_目的国清关拒收测算核算底稿.xlsx",
}
with open(os.path.join(TMP, "stats.json"), "w", encoding="utf-8") as f:
    json.dump(stats, f, ensure_ascii=False, indent=2)
assert all(stats["assertions"].values()), [k for k, v in stats["assertions"].items() if not v]
print("ALL DONE. stats.json written; assertions all True")
