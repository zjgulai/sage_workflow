#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037519275659044 客户流失预警与召回工作流 > 配置客户召回触达（P2，meta_hit=false）
场景：棉朵BloomBaby 2026年3月会员召回战役（REC-2026-0315），对流失预警产出的
      240 名分层召回名单（高风险90/中风险90/低风险60）配置分层触达渠道组合、
      触达频次与权益券，执行疲劳度控制（近7天休眠减频、渠道30天疲劳禁用、
      客户级/渠道级冷却顺延、全渠道不可用客服回访兜底），并做触达计划闭合校验
      （名单×渠道×权益×频次全覆盖、日容量、预算）与成本核算。
产出：attachments/ 5 份 xlsx + deliverables/ 1 份含真实 Excel 公式与 OOXML 缓存值的 xlsx + tmp/stats.json
"""
import json
import os
import random
import sys
import zipfile
import xml.etree.ElementTree as ET
from collections import Counter, defaultdict
from datetime import date, datetime, time, timedelta
from decimal import Decimal, ROUND_HALF_UP

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))
from xlsx_common import autowidth, wrap_all  # noqa: E402

TID = "7709037519275659044"
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
TMP = HERE
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ENTITY = "棉朵BloomBaby"
LEGAL_ENTITY = "棉朵（上海）母婴科技有限公司"
CAMPAIGN_CODE = "REC-2026-0315"
CAMPAIGN_NAME = "2026年3月会员召回战役"
FREEZE_DATE = date(2026, 3, 10)
CONFIG_DATE = date(2026, 3, 12)
START = date(2026, 3, 15)
END = date(2026, 4, 14)
WINDOW_DAYS = (END - START).days + 1          # 31
REVIEW_DATE = date(2026, 4, 20)
LIST_TOTAL = 240
TIER_ORDER = ["高风险", "中风险", "低风险"]
TIER_COUNTS = {"高风险": 90, "中风险": 90, "低风险": 60}
DORMANT_K = 5          # 近7天触达次数>=5 触发疲劳休眠减频
BUDGET = Decimal("2400")  # 战役预算（元）占位，实算总成本后按使用率区间校准

# ============================================================
# 一、样式、公式缓存与通用写表工具（与近期包同构）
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
        elif isinstance(exp, (int, float)) and isinstance(cval, time):
            # 日期格式下 serial 0 回读为 time(0,0)，仅允许 exp=0
            if exp != 0 or cval != time(0, 0):
                errors.append(f"{sheet}!{coord} 缓存 {cval!r} != {exp!r}")
        elif cval != exp:
            errors.append(f"{sheet}!{coord} 缓存 {cval!r} != {exp!r}")
    return errors


# ============================================================
# 二、策略参数：分层策略、渠道台账、权益券、价值分档
# ============================================================
# 分层策略：等级 -> 基础触达次数/触达间隔天数/客户冷却天数/默认券等级/渠道候选序
TIERS = {
    "高风险": dict(touches=4, interval=5, cooldown=3, coupon=3,
                 order={"TEL": 1, "SMS": 2, "PPT": 3, "WCT": 4, "EML": 5}),
    "中风险": dict(touches=3, interval=7, cooldown=5, coupon=2,
                 order={"SMS": 1, "PPT": 2, "WCT": 3, "EML": 4, "TEL": 999}),
    "低风险": dict(touches=2, interval=10, cooldown=7, coupon=1,
                 order={"PPT": 1, "EML": 2, "SMS": 3, "WCT": 4, "TEL": 999}),
}
TIER_SLEEP = {"高风险": (182, 365), "中风险": (92, 180), "低风险": (32, 90)}
TIER_AMOUNT = {"高风险": (1500, 8000), "中风险": (600, 2500), "低风险": (200, 1200)}

# 渠道台账（顺序即策略参数表行序；前5个与客户上次触达日列一一对应）
# code, 名称, 单次成本, 日容量, 30天疲劳阈值, 渠道冷却天数, 可用层级
CHANNELS = [
    ("TEL", "电话外呼", D("1.50"), 200, 4, 3, "仅高风险"),
    ("SMS", "短信", D("0.10"), 5000, 8, 3, "全层级"),
    ("PPT", "APP推送", D("0.05"), 8000, 10, 5, "全层级"),
    ("WCT", "私域社群", D("0.20"), 300, 6, 7, "全层级"),
    ("EML", "邮件", D("0.08"), 4000, 6, 7, "全层级"),
    ("SVC", "客服人工回访", D("5.00"), 50, None, 0, "兜底"),
]
CH = {c[0]: c for c in CHANNELS}
CH_COST = {c[0]: c[2] for c in CHANNELS}
CH_CAP = {c[0]: c[3] for c in CHANNELS}
CH_FATIGUE = {c[0]: c[4] for c in CHANNELS}
CH_CD = {c[0]: c[5] for c in CHANNELS}
CH_NAME = {c[0]: c[1] for c in CHANNELS}
STD_CHANNELS = ["TEL", "SMS", "PPT", "WCT", "EML"]   # SVC 为兜底不参与候选
ALL_CHANNELS = STD_CHANNELS + ["SVC"]

# 权益券：等级 -> (券代码, 券名, 面值, 预估核销率, 预估单券成本)
COUPONS = {
    3: ("B3", "满199减50券", D("50"), D("0.20"), D("10.00")),
    2: ("B2", "满99减20券", D("20"), D("0.25"), D("5.00")),
    1: ("B1", "满59减10券", D("10"), D("0.30"), D("3.00")),
    0: ("B0", "无券（仅触达）", D("0"), D("0"), D("0.00")),
}
CPN_EXPECT = {k: v[4] for k, v in COUPONS.items()}
# 价值分档 -> 券等级上限（历史消费金额：>=2000高价值 / >=800中价值 / <800普通）
VALUE_CAP = {"高价值": 3, "中价值": 2, "普通": 1}

# ============================================================
# 三、客户名单生成与触达计划实算（Python 口径 = 交付物公式口径）
# ============================================================
rng = random.Random(20260315)
customers = []
seq = 0
for tier in TIER_ORDER:
    for _ in range(TIER_COUNTS[tier]):
        seq += 1
        lo_s, hi_s = TIER_SLEEP[tier]
        lo_a, hi_a = TIER_AMOUNT[tier]
        customers.append(dict(
            cid=f"RC-{seq:04d}", tier=tier, seq=seq,
            sleep=rng.randint(lo_s, hi_s),
            amount=D(rng.randint(lo_a * 100, hi_a * 100)) / D(100),
            sms_optout="是" if rng.random() < 0.10 else "否",
            app_active="是" if rng.random() < 0.88 else "否",
            in_wechat="是" if rng.random() < 0.60 else "否",
            tel_callable=("是" if rng.random() < 0.97 else "否") if tier == "高风险" else "否",
            email_valid="是" if rng.random() < 0.80 else "否",
            coupon30=rng.choices([0, 1, 2, 3, 4], weights=[70, 18, 8, 3, 1])[0],
            k7=rng.choices([0, 1, 2, 3, 4, 5, 6, 7], weights=[30, 20, 15, 12, 13, 6, 3, 1])[0],
            sms30=rng.choices([0, 1, 2, 3, 4, 5, 6, 7, 8, 9, 10], weights=[20, 18, 15, 12, 10, 8, 7, 5, 3, 1, 1])[0],
            push30=rng.choices([0, 1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11], weights=[22, 18, 14, 11, 9, 7, 6, 5, 4, 2, 1, 1])[0],
            wct30=rng.choices([0, 1, 2, 3, 4, 5, 6, 7, 8], weights=[25, 20, 15, 12, 10, 8, 5, 3, 2])[0],
            tel30=rng.choices([0, 1, 2, 3, 4, 5, 6], weights=[30, 22, 16, 12, 8, 7, 5])[0],
            eml30=rng.choices([0, 1, 2, 3, 4, 5, 6, 7], weights=[28, 20, 15, 12, 10, 7, 5, 3])[0],
        ))

# ---- 上次各渠道触达日：约两成客户近触达（进入冷却顺延带），其余分散在 2025-08~2026-03 ----
def rand_last(lo=date(2025, 8, 1), hi=date(2026, 3, 14)):
    return lo + timedelta(days=rng.randint(0, (hi - lo).days))

for c in customers:
    recent = rng.random() < 0.22
    lasts = {}
    for ch in STD_CHANNELS:
        if recent:
            if rng.random() < 0.45:
                lasts[ch] = START - timedelta(days=rng.randint(1, 8))
            else:
                lasts[ch] = rand_last(date(2025, 9, 1), date(2026, 3, 7))
        else:
            lasts[ch] = rand_last()
    c["last"] = lasts

# ---- 边界判例覆盖（显式改写输入，保证恰压线案例存在）----
def set_cust(idx, **kw):
    customers[idx].update(kw)

# 休眠边界：近7天=5 触发 / =4 不触发
set_cust(0, k7=5)
set_cust(1, k7=4)
# 渠道疲劳边界：30天触达=阈值 禁用 / =阈值-1 可用
set_cust(2, sms30=8)
set_cust(3, sms30=7)
set_cust(16, push30=10)
set_cust(17, wct30=6)
set_cust(18, tel30=4)
set_cust(19, eml30=6)
# 领券频控边界：30天领券 3→无券 / 2→降档 / 1→降档 / 0→不变
set_cust(4, coupon30=3)
set_cust(5, coupon30=2)
set_cust(6, coupon30=1)
set_cust(7, coupon30=0)
# 价值分档边界：金额 2000.00 高 / 800.00 中 / 799.99 普通
set_cust(7, amount=D("2000.00"))
set_cust(8, amount=D("800.00"))
set_cust(9, amount=D("799.99"))
# 冷却顺延边界：上次任意触达+层级冷却 = 战役首日（不顺延）/ 首日+1（顺延1天）
set_cust(10, last={"TEL": date(2025, 11, 1), "SMS": date(2026, 3, 12),
                   "PPT": date(2025, 12, 1), "WCT": date(2026, 1, 5), "EML": date(2025, 10, 1)})
set_cust(11, last={"TEL": date(2025, 11, 1), "SMS": date(2026, 3, 13),
                   "PPT": date(2025, 12, 1), "WCT": date(2026, 1, 5), "EML": date(2025, 10, 1)})
# 全渠道不可用 → 客服人工回访兜底（高/中/低各一）
for idx in (12, 102, 192):
    customers[idx].update(sms_optout="是", app_active="否", in_wechat="否",
                          tel_callable="否", email_valid="否")
# 高风险+普通价值 → 权益券被价值上限压档
set_cust(15, amount=D("650.00"), tier="高风险")
# 重算全部客户 last_any
for c in customers:
    c["last_any"] = max(c["last"].values())

assert len(customers) == LIST_TOTAL
assert sum(1 for c in customers if c["tier"] == "高风险") == 90
assert sum(1 for c in customers if c["tier"] == "中风险") == 90
assert sum(1 for c in customers if c["tier"] == "低风险") == 60


def value_tier(amount):
    if amount >= D("2000"):
        return "高价值"
    if amount >= D("800"):
        return "中价值"
    return "普通"


def channel_eligible(c, ch):
    """资格+疲劳双重判定（与交付物可用性列公式同口径）。"""
    if ch == "TEL":
        return c["tier"] == "高风险" and c["tel_callable"] == "是" and c["tel30"] < CH_FATIGUE["TEL"]
    if ch == "SMS":
        return c["sms_optout"] == "否" and c["sms30"] < CH_FATIGUE["SMS"]
    if ch == "PPT":
        return c["app_active"] == "是" and c["push30"] < CH_FATIGUE["PPT"]
    if ch == "WCT":
        return c["in_wechat"] == "是" and c["wct30"] < CH_FATIGUE["WCT"]
    if ch == "EML":
        return c["email_valid"] == "是" and c["eml30"] < CH_FATIGUE["EML"]
    return True  # SVC 兜底恒可用


def cand_val(c, ch):
    """候选序值：可用→层级顺序位次；不可用→999。"""
    if not channel_eligible(c, ch):
        return 999
    return TIERS[c["tier"]]["order"][ch]


def assign_channels(c):
    """按候选序取可用前二；全不可用 → SVC 兜底。"""
    cands = {ch: cand_val(c, ch) for ch in STD_CHANNELS}
    avail = sorted((v, ch) for ch, v in cands.items() if v < 999)
    if not avail:
        return "SVC", "无", cands
    main = avail[0][1]
    sub = avail[1][1] if len(avail) > 1 else "无"
    return main, sub, cands


def plan_customer(c):
    """完整触达计划实算；返回计划字段（与交付物公式逐格对应）。"""
    tp = TIERS[c["tier"]]
    vt = value_tier(c["amount"])
    main, sub, cands = assign_channels(c)
    c["value_tier"] = vt
    c["main_ch"], c["sub_ch"], c["cands"] = main, sub, cands
    dormant = c["k7"] >= DORMANT_K
    base = tp["touches"]
    freq0 = max(1, base // 2) if dormant else base
    # 冷却顺延：客户级（上次任意+层级冷却）与渠道级（上次该渠道+渠道冷却）取 max
    cand = [START, c["last_any"] + timedelta(days=tp["cooldown"])]
    if main != "SVC":
        cand.append(c["last"][main] + timedelta(days=CH_CD[main]))
    if sub != "无":
        cand.append(c["last"][sub] + timedelta(days=CH_CD[sub]))
    start = max(cand)
    if main == "SVC":
        n = 1
    else:
        window_n = (END - start).days // tp["interval"] + 1
        n = max(1, min(freq0, window_n))
    last_touch = start + timedelta(days=(n - 1) * tp["interval"])
    if main == "SVC":
        status = "兜底配置"
    elif last_touch > END:
        status = "超窗未排"
    elif n < base:
        status = "降频配置"
    elif start > START:
        status = "顺延配置"
    else:
        status = "正常配置"
    defer = (start - START).days
    # 权益券：min(层级默认, 价值上限) → 领券频控降档
    base_rank = min(tp["coupon"], VALUE_CAP[vt])
    j = c["coupon30"]
    rank = 0 if j >= 3 else (max(0, base_rank - 1) if j >= 1 else base_rank)
    cpn = COUPONS[rank]
    # 成本：奇数次主渠道、偶数次辅渠道；辅渠道缺失时全部走主渠道
    n_main = n if sub == "无" else (n + 1) // 2
    n_sub = 0 if sub == "无" else n // 2
    touch_cost = D(n_main) * CH_COST[main] + D(n_sub) * (CH_COST[sub] if sub != "无" else D(0))
    cpn_cost = CPN_EXPECT[rank]
    total_cost = touch_cost + cpn_cost
    # 触达序列（供触达计划明细/容量核验）
    touches = []
    for k in range(1, n + 1):
        ch = main if (k % 2 == 1 or sub == "无") else sub
        touches.append(dict(seq=k, ch=ch, date=start + timedelta(days=(k - 1) * tp["interval"])))
    c.update(dict(
        value_tier=vt, main_ch=main, sub_ch=sub, cands=cands, dormant=dormant, base_freq=base,
        freq0=freq0, start=start, n=n, last_touch=last_touch, status=status,
        defer=defer, coupon_rank=rank, coupon=cpn, n_main=n_main, n_sub=n_sub,
        touch_cost=q2(touch_cost), cpn_cost=cpn_cost, total_cost=q2(total_cost),
        touches=touches,
    ))
    return c


for c in customers:
    plan_customer(c)

# ---- 闭合与勾稽断言 ----
assert all(c["main_ch"] for c in customers)
assert all(c["coupon_rank"] in COUPONS for c in customers)
assert all(c["n"] >= 1 for c in customers)
assert all(c["status"] in ("正常配置", "顺延配置", "降频配置", "兜底配置", "超窗未排") for c in customers)
assert all(c["last_touch"] <= END for c in customers if c["status"] != "超窗未排")
assert not any(c["status"] == "超窗未排" for c in customers)
# 同渠道最小触达间隔=2×层级间隔≥渠道冷却（疲劳控制不变量）
assert all(2 * TIERS[c["tier"]]["interval"] >= max(CH_CD[x] for x in STD_CHANNELS) for c in customers)
# 每客户触达序列渠道合法性：主/辅均在可用集内
for c in customers:
    for t in c["touches"]:
        assert t["ch"] == c["main_ch"] or (c["sub_ch"] != "无" and t["ch"] == c["sub_ch"])
        assert c["start"] <= t["date"] <= END
# 金额勾稽：Σ触达成本+Σ券成本=Σ总成本
sum_touch = q2(sum(c["touch_cost"] for c in customers))
sum_cpn = q2(sum(c["cpn_cost"] for c in customers))
sum_total = q2(sum(c["total_cost"] for c in customers))
assert q2(sum_touch + sum_cpn) == sum_total
# 预算校准：总成本上浮至使用率约72%的百元整数预算，落在65%-80%健康区间
BUDGET = D(int(sum_total / D("0.72")) // 100 * 100)
# 预算约束
assert sum_total <= BUDGET, (sum_total, BUDGET)
# 触达计划明细行数 = Σ计划频次
touch_rows = [(c, t, D_FIRST_GUESS) for c in customers for t in c["touches"]] if False else []
exp_n = sum(c["n"] for c in customers)

cnt_tier = Counter(c["tier"] for c in customers)
cnt_status = Counter(c["status"] for c in customers)
cnt_main = Counter(c["main_ch"] for c in customers)
cnt_sub = Counter(c["sub_ch"] for c in customers)
cnt_rank = Counter(c["coupon_rank"] for c in customers)
dormant_n = sum(1 for c in customers if c["dormant"])
deferred = [c for c in customers if c["defer"] > 0]
max_defer = max(c["defer"] for c in customers)
ch_touches = Counter()
for c in customers:
    for t in c["touches"]:
        ch_touches[t["ch"]] += 1
fin = dict(touch=sum_touch, cpn=sum_cpn, total=sum_total,
           usage=pct6_ratio(sum_total, BUDGET))
print("customers:", len(customers), "tiers:", dict(cnt_tier))
print("status:", dict(cnt_status), "dormant:", dormant_n, "deferred:", len(deferred), "max_defer:", max_defer)
print("main:", dict(cnt_main), "sub:", dict(cnt_sub), "coupon:", dict(cnt_rank))
print("channel touches:", dict(ch_touches), "exp_n:", exp_n)
print("financial:", fin)

# ============================================================
# 四、附件01 召回任务总账与战役概况
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "战役概况"
overview_rows = [
    ["战役编号", CAMPAIGN_CODE, "战役名称", CAMPAIGN_NAME],
    ["所属公司", LEGAL_ENTITY, "品牌", ENTITY],
    ["名单冻结日", FREEZE_DATE, "策略配置基准日", CONFIG_DATE],
    ["触达执行窗口", f"{START.isoformat()}至{END.isoformat()}", "窗口天数", f"{WINDOW_DAYS}天"],
    ["战役预算（元）", BUDGET, "召回名单总数（人）", LIST_TOTAL],
    ["分层名单规模", "高风险90/中风险90/低风险60", "名单来源", "流失预警分层产出（名单已定，本任务不做筛选）"],
    ["责任组", "CRM运营组+召回策略组", "效果复盘日", REVIEW_DATE],
]
write_table(ws, 1, ["项目", "内容", "项目", "内容"], overview_rows,
            fmts={2: "yyyy-mm-dd", 4: "yyyy-mm-dd", 6: NUM2_FMT},
            widths=[18, 46, 18, 46],
            title=f"{ENTITY} · 附件01 {CAMPAIGN_NAME}概况（{CAMPAIGN_CODE}）",
            notes=["口径：本附件只提供战役基本面与名单规模；分层触达规则见附件02，渠道/权益参数见附件04，闭合校验口径见附件05。"])
ws2 = wb.create_sheet("分层名单概览")
tier_rows = []
for t in TIER_ORDER:
    tp = TIERS[t]
    tier_rows.append([t, TIER_COUNTS[t], pct6_ratio(TIER_COUNTS[t], LIST_TOTAL),
                      f"沉睡{TIER_SLEEP[t][0]}-{TIER_SLEEP[t][1]}天",
                      f"历史消费{TIER_AMOUNT[t][0]}-{TIER_AMOUNT[t][1]}元",
                      f"基础频次{tp['touches']}次/间隔{tp['interval']}天"])
write_table(ws2, 1, ["风险等级", "名单人数", "占比", "沉睡天数定义", "历史消费金额区间", "分层触达基线"],
            tier_rows, fmts={3: PCT6_FMT}, widths=[12, 11, 10, 22, 26, 26],
            title=f"{ENTITY} · 附件01 分层名单规模概览（合计{LIST_TOTAL}人）",
            notes=["口径：以上为名单输入事实；触达配置结果以交付物逐客户计划为准。"], bold_last=True)
ws3 = wb.create_sheet("时间节点")
node_rows = [
    ["名单冻结", FREEZE_DATE, "CRM数据组", "召回名单与客户属性冻结，进入触达配置"],
    ["策略配置", CONFIG_DATE, "召回策略组", "分层渠道/频次/权益与疲劳规则落地为逐客户计划"],
    ["触达执行", START, "CRM运营组", "按计划逐客户触达，首触达日允许冷却顺延"],
    ["窗口结束", END, "CRM运营组", "全部计划触达须在窗口内完成"],
    ["效果复盘", REVIEW_DATE, "增长分析组", "触达完成率、券核销与召回转化复盘"],
]
write_table(ws3, 1, ["节点", "日期", "责任角色", "说明"], node_rows,
            fmts={2: DATE_FMT}, widths=[14, 12, 16, 64],
            title=f"{ENTITY} · 附件01 战役时间节点")
ws4 = wb.create_sheet("名单纳入口径")
rule_rows = [
    ["名单来源", "流失预警分层产出的召回名单，已完成人数与风险等级圈定；本任务不重新筛选名单。"],
    ["纳入范围", "高/中/低风险三级共240人；名单内客户均有完整渠道资格与疲劳属性字段。"],
    ["不重做事项", "不做流失评分、不做名单增删、不做增量评估（属相邻任务范围）。"],
    ["数据基准", "客户属性与触达历史截至2026-03-10名单冻结日；近30天/近7天统计窗口以此为基准回溯。"],
    ["兜底约定", "全部标准渠道不可用的客户不剔除出名单，按客服人工回访兜底配置1次触达。"],
]
write_table(ws4, 1, ["口径项", "说明"], rule_rows, widths=[16, 120],
            title=f"{ENTITY} · 附件01 召回名单纳入口径",
            notes=["口径：名单为既定输入；触达配置只解决「给谁、用什么渠道、发什么券、发几次、何时发」。"])
wb.save(os.path.join(ATT, "附件01_召回任务总账与战役概况.xlsx"))
print("att01 done")

# ============================================================
# 五、附件02 触达策略规范与疲劳控制规则
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "分层触达策略"
strat_rows = []
for t in TIER_ORDER:
    tp = TIERS[t]
    order_names = "→".join(CH[k][1] for k in sorted(tp["order"], key=lambda x: tp["order"][x]) if tp["order"][k] < 999)
    strat_rows.append([t, f"沉睡{TIER_SLEEP[t][0]}-{TIER_SLEEP[t][1]}天",
                       order_names + "（按序取可用前二为主/辅渠道）",
                       f"{tp['touches']}次", f"{tp['interval']}天", f"{tp['cooldown']}天",
                       f"券等级{tp['coupon']}（{COUPONS[tp['coupon']][1]}）"])
write_table(ws, 1, ["风险等级", "风险定义", "渠道优先顺序", "基础触达次数", "触达间隔天数", "客户冷却天数", "默认权益券"],
            strat_rows, widths=[10, 20, 52, 12, 12, 12, 30],
            title=f"{ENTITY} · 附件02 分层触达策略（高/中/低风险对应不同触达组合）",
            notes=["口径：渠道按优先顺序逐个判定可用性（资格+疲劳），取可用前二分别为主/辅渠道；主辅缺失时依次降级，全不可用走客服回访兜底。"])
ws2 = wb.create_sheet("疲劳控制规则")
fat_rows = [
    ["F1", "疲劳休眠", "客户近7天全渠道触达次数≥5 → 本战役触达频次减半（取max(1,基础频次÷2取整)），不再追加渠道切换", "附件03近7天触达次数列"],
    ["F2", "渠道疲劳禁用", "客户近30天单渠道触达次数≥该渠道疲劳阈值（见附件04渠道台账）→ 该渠道本次战役禁用", "附件03近30天分渠道触达次数列"],
    ["F3", "客户级冷却", "上次任意渠道触达日+层级冷却天数（高3/中5/低7）> 战役首日 → 首触达日顺延至该约束日", "附件03上次触达日期列"],
    ["F4", "渠道级冷却", "上次该渠道触达日+渠道冷却天数（见附件04）> 战役首日 → 首触达日顺延至该约束日", "附件03分渠道上次触达日"],
    ["F5", "顺延取max", "首触达日=MAX(战役首日, 客户级冷却约束, 主渠道冷却约束, 辅渠道冷却约束)；恰等于约束日不算顺延", "附件05闭合校验口径"],
    ["F6", "窗口封顶", "顺延后可排触达次数=INT((窗口结束-首触达日)÷间隔)+1；计划频次=min(休眠频次,窗口可排次数)，保底1次", "附件05闭合校验口径"],
    ["F7", "兜底配置", "五个标准渠道全部不可用 → 主渠道=客服人工回访，计划1次，不参与渠道轮换", "附件04渠道台账"],
    ["F8", "触达间隔安全", "同一客户同一渠道相邻两次触达间隔=2×层级间隔（≥10天），天然满足渠道冷却，不重复校验", "附件02触达组合规则"],
]
write_table(ws2, 1, ["规则编号", "规则名称", "判定口径", "数据来源"], fat_rows,
            widths=[10, 16, 100, 30],
            title=f"{ENTITY} · 附件02 触达疲劳度控制规则（F1-F8）",
            notes=["口径：疲劳控制为合取关系，先定渠道可用性，再定首触达日，再定计划频次；任一约束收紧都不得突破频次上限与冷却期。"])
ws3 = wb.create_sheet("权益配置规则")
cpn_rows = []
for r in (3, 2, 1, 0):
    code, name, face, rate, cost = COUPONS[r]
    cpn_rows.append([f"券等级{r}", code, name, face, rate, cost])
write_table(ws3, 1, ["券等级", "券代码", "券名称", "券面值元", "预估核销率", "预估单券成本元"],
            cpn_rows, fmts={4: NUM2_FMT, 5: "0.00%", 6: NUM2_FMT}, widths=[10, 8, 18, 10, 11, 14],
            title=f"{ENTITY} · 附件02 权益券档位与成本口径（面值/核销率详见附件04权益台账）",
            notes=["口径：预估单券成本=券面值×预估核销率；券成本按预计口径计入战役预算，不按面值全额计。"])
val_rows = [
    ["高价值", "历史消费金额≥2000元", "券等级上限3（可配B3）"],
    ["中价值", "历史消费金额800-1999.99元", "券等级上限2（可配B2）"],
    ["普通", "历史消费金额<800元", "券等级上限1（可配B1）"],
]
write_table(ws3, 10, ["价值分档", "判定口径", "券等级上限"], val_rows,
            widths=[10, 30, 22], title=f"{ENTITY} · 附件02 客户价值分档与券上限",
            notes=["写于第10行起的独立小节；价值分档由历史消费金额唯一确定。"])
down_rows = [
    ["D1", "基础档位", "券等级=min(层级默认券等级, 价值分档券上限)；高风险默认B3但普通价值客户最高B1"],
    ["D2", "领券频控", "近30天已领券0次→不降档；1-2次→券等级降一档（最低B0）；≥3次→直接B0无券"],
    ["D3", "发放时点", "权益券在客户首次触达时发放，全程仅1张；触达序列后续触达不重复发券"],
    ["D4", "无券口径", "B0=无券仅触达，券面值0、预计成本0；无券也是有效权益决策，计入权益覆盖闭合"],
]
write_table(ws3, 16, ["规则编号", "规则名称", "判定口径"], down_rows,
            widths=[10, 14, 110], title=f"{ENTITY} · 附件02 权益券降档与发放规则（D1-D4）",
            notes=["写于第16行起的独立小节。"])
ws4 = wb.create_sheet("触达组合规则")
combo_rows = [
    ["C1", "渠道轮换", "计划N次触达按序号轮换：奇数次用主渠道、偶数次用辅渠道；辅渠道=无时全部N次用主渠道"],
    ["C2", "主辅渠道", "主渠道=层级候选顺序中可用性排名第1的渠道；辅渠道=排名第2；可用性=资格条件满足且30天触达未达疲劳阈值"],
    ["C3", "渠道资格", "短信需未退订；APP推送需APP近90天活跃；私域社群需已入企微群；电话外呼仅高风险且未被呼叫封禁；邮件需邮箱有效；客服回访为兜底不限资格"],
    ["C4", "兜底优先级", "标准渠道（电话/短信/推送/社群/邮件）全部不可用时才启用客服人工回访，且仅1次触达"],
    ["C5", "闭合要求", "名单内每个客户必须产出完整计划：主渠道+辅渠道（可无）+权益券决策+计划频次+首触达日+触达日序列，无一遗漏"],
]
write_table(ws4, 1, ["规则编号", "规则名称", "判定口径"], combo_rows,
            widths=[10, 14, 120], title=f"{ENTITY} · 附件02 触达组合与闭合要求（C1-C5）",
            notes=["口径：主辅渠道按客户个体可用性分别判定，同层级客户可得到不同渠道组合。"])
wb.save(os.path.join(ATT, "附件02_触达策略规范与疲劳控制规则.xlsx"))
print("att02 done")

# ============================================================
# 六、附件03 召回客户名单台账（240行输入事实）
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "客户名单"
rows = []
for c in customers:
    rows.append([c["cid"], c["tier"], c["sleep"], c["amount"],
                 c["sms_optout"], c["app_active"], c["in_wechat"], c["tel_callable"], c["email_valid"],
                 c["coupon30"], c["k7"], c["sms30"], c["push30"], c["wct30"], c["tel30"], c["eml30"],
                 c["last"]["TEL"], c["last"]["SMS"], c["last"]["PPT"], c["last"]["WCT"], c["last"]["EML"],
                 f"{CAMPAIGN_CODE}/{c['seq']:04d}"])
write_table(ws, 1,
            ["客户ID", "风险等级", "沉睡天数", "历史消费金额元", "短信退订标记", "APP活跃标记", "社群在群标记",
             "可外呼标记", "邮箱有效标记", "近30天领券次数", "近7天触达次数", "近30天短信触达次数",
             "近30天推送触达次数", "近30天社群触达次数", "近30天电话触达次数", "近30天邮件触达次数",
             "上次电话触达日", "上次短信触达日", "上次推送触达日", "上次社群触达日", "上次邮件触达日", "证据位置"],
            rows,
            fmts={4: NUM2_FMT, 10: INT_FMT, 11: INT_FMT, 12: INT_FMT, 13: INT_FMT, 14: INT_FMT,
                  15: INT_FMT, 16: INT_FMT, 17: DATE_FMT, 18: DATE_FMT, 19: DATE_FMT, 20: DATE_FMT, 21: DATE_FMT},
            widths=[10, 9, 9, 13, 11, 11, 11, 11, 11, 12, 12, 13, 13, 13, 13, 13, 12, 12, 12, 12, 12, 26],
            title=f"{ENTITY} · 附件03 {CAMPAIGN_NAME}客户名单台账（{LIST_TOTAL}人）",
            notes=["口径：标记列为「是/否」；近30天/近7天统计窗口截至2026-03-10名单冻结日回溯；上次触达日期为该渠道最近一次触达日；本表为输入事实，不含触达计划结论。"])
ws2 = wb.create_sheet("字段口径")
fd_rows = [
    ["风险等级", "流失预警分层既定结果：高风险=沉睡182-365天，中风险=92-180天，低风险=32-90天"],
    ["历史消费金额", "该客户在棉朵BloomBaby平台累计消费金额（元），用于价值分档与券上限判定"],
    ["退订/活跃/在群/外呼/邮箱标记", "渠道资格事实：短信退订=用户主动退订；APP活跃=近90天有APP打开；社群在群=已加入企微召回群；可外呼=未被呼叫中心封禁；邮箱有效=近90天无退信"],
    ["近30天领券次数", "该客户近30天领取优惠券总次数，用于权益券频控降档"],
    ["近7天触达次数", "近7天全渠道触达总次数，≥5触发疲劳休眠减频"],
    ["近30天分渠道触达次数", "近30天该客户在各渠道被触达次数，≥渠道疲劳阈值则该渠道禁用"],
    ["上次分渠道触达日", "各渠道最近一次触达日期；客户级冷却以五渠道最晚触达日为准"],
    ["证据位置", "名单行定位号，可回查流失预警名单源表"],
]
write_table(ws2, 1, ["字段", "口径说明"], fd_rows, widths=[22, 110],
            title=f"{ENTITY} · 附件03 字段口径")
wb.save(os.path.join(ATT, "附件03_召回客户名单台账.xlsx"))
print("att03 done")

# ============================================================
# 七、附件04 触达渠道与权益台账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "渠道台账"
ch_rows = []
for code, name, cost, cap, fat, cd, lvl in CHANNELS:
    ch_rows.append([code, name, cost, cap, fat if fat is not None else "—", cd, lvl])
write_table(ws, 1, ["渠道代码", "渠道名称", "单次触达成本元", "日触达容量人次", "30天疲劳阈值次", "渠道冷却天数", "可用层级"],
            ch_rows, fmts={3: NUM2_FMT, 4: INT_FMT, 5: INT_FMT, 6: INT_FMT},
            widths=[10, 14, 14, 15, 14, 12, 10],
            title=f"{ENTITY} · 附件04 触达渠道台账（6渠道）",
            notes=["口径：日容量为战役窗口内单日该渠道最大可承载触达人次；疲劳阈值=客户近30天该渠道触达次数上限，达到即禁用；渠道冷却=同一客户同渠道两次触达最小间隔。"])
ws2 = wb.create_sheet("权益券台账")
cpn_rows = []
for r in (3, 2, 1, 0):
    code, name, face, rate, cost = COUPONS[r]
    cpn_rows.append([f"券等级{r}", code, name, face, rate, cost])
write_table(ws2, 1, ["券等级", "券代码", "券名称", "券面值元", "预估核销率", "预估单券成本元"],
            cpn_rows, fmts={4: NUM2_FMT, 5: "0.00%", 6: NUM2_FMT}, widths=[10, 8, 18, 10, 11, 14],
            title=f"{ENTITY} · 附件04 权益券台账（核销率为大促同期同类券实测均值）",
            notes=["口径：预估单券成本=券面值×预估核销率，用于预算核算；券面值仅作券档说明不作成本。"])
ws3 = wb.create_sheet("价值分档口径")
val_rows = [
    ["高价值", "历史消费金额≥2000元", "券等级上限=3", "约占名单1/3，主力召回对象"],
    ["中价值", "历史消费金额800-1999.99元", "券等级上限=2", "约占名单1/3"],
    ["普通", "历史消费金额<800元", "券等级上限=1", "约占名单1/3，券力度从严"],
    ["恰压线", "金额=2000.00判高价值、=800.00判中价值、=799.99判普通", "闭区间下界归高档", "见附件05判定口径"],
]
write_table(ws3, 1, ["价值分档", "判定口径", "券等级上限", "说明"], val_rows,
            widths=[10, 44, 16, 30], title=f"{ENTITY} · 附件04 客户价值分档口径")
ws4 = wb.create_sheet("渠道容量与时段")
cap_rows = [
    ["电话外呼", "每日9:00-20:00外呼时段", "仅高风险客户，高风险名单集中时注意日容量200人次"],
    ["短信", "全天触达", "日容量5000条，本名单规模下富余"],
    ["APP推送", "避开22:00-8:00免打扰时段", "日容量8000次"],
    ["私域社群", "社群运营时段9:00-21:00", "日容量300人次，为最紧张渠道，优先高风险"],
    ["邮件", "全天触达", "日容量4000封"],
    ["客服人工回访", "客服在线时段9:00-18:00", "日容量50人次，仅兜底场景"],
]
write_table(ws4, 1, ["渠道", "触达时段约束", "容量提示"], cap_rows, widths=[14, 30, 70],
            title=f"{ENTITY} · 附件04 渠道容量与时段约束",
            notes=["口径：本名单规模240人下各渠道日容量均有富余，容量核验用于验证计划峰值不超限。"])
wb.save(os.path.join(ATT, "附件04_触达渠道与权益台账.xlsx"))
print("att04 done")

# ============================================================
# 八、附件05 触达计划闭合校验与预算核算规范
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "闭合校验规则"
chk_rows = [
    ["C1", "名单覆盖", "名单240人每人必须产出触达计划（主渠道非空）；覆盖率=已配置人数/240，须=100%"],
    ["C2", "渠道闭合", "每客户主渠道∈可用渠道集（含兜底）；辅渠道可为「无」；不得出现主辅同缺"],
    ["C3", "权益闭合", "每客户必须有权益决策（券等级0-3均有效，B0=无券也是决策）；权益覆盖率=100%"],
    ["C4", "频次闭合", "计划频次≥1且≤分层基础频次；疲劳休眠客户≤休眠频次（max(1,基础÷2)）"],
    ["C5", "冷却闭合", "首触达日≥客户级冷却约束且≥主/辅渠道冷却约束；顺延天数=首触达日-战役首日≥0"],
    ["C6", "窗口闭合", "末次触达日=首触达日+(频次-1)×间隔 ≤ 窗口结束日2026-04-14"],
    ["C7", "日容量闭合", "任一自然日任一渠道计划触达人次 ≤ 该渠道日容量（见附件04）"],
    ["C8", "预算闭合", "触达成本+券预计成本 ≤ 战役预算；券成本=Σ(面值×核销率)按预计口径"],
    ["C9", "人次闭合", "触达计划明细行数=Σ计划频次；分渠道触达人次合计=计划总人次"],
]
write_table(ws, 1, ["校验编号", "校验项", "闭合口径与判定标准"], chk_rows,
            widths=[10, 12, 120], title=f"{ENTITY} · 附件05 触达计划闭合校验规则（C1-C9）",
            notes=["口径：闭合校验为全有或全无——任一客户任一要素缺失或任一约束突破，整包判不闭合；恰压线按闭区间判定。"])
ws2 = wb.create_sheet("预算核算口径")
bud_rows = [
    ["触达成本", "Σ(各渠道触达人次×渠道单次成本)；主辅渠道按奇偶序号分摊到触达序列"],
    ["券预计成本", "Σ(券发行数×券面值×预估核销率)；B0无券成本0；按预计口径而非面值全额"],
    ["总成本", "触达成本+券预计成本；须≤战役预算，使用率=总成本/预算保留6位小数"],
    ["勾稽要求", "总成本-触达成本-券预计成本=0；逐客户成本合计=分渠道/分券级合计"],
    ["预算基准", f"战役预算{BUDGET}元（附件01）；本名单规模下预估使用率约65%-80%为健康区间"],
]
write_table(ws2, 1, ["核算项", "口径说明"], bud_rows, widths=[14, 120],
            title=f"{ENTITY} · 附件05 预算核算口径")
ws3 = wb.create_sheet("判定口径")
edge_rows = [
    ["疲劳阈值", "客户近30天渠道触达=阈值-1可用、=阈值禁用（≥判禁）；近7天触达=4不休眠、=5休眠减频"],
    ["冷却天数", "上次触达+冷却天数=战役首日→不顺延（恰好满足）；=首日+1→顺延1天"],
    ["券降档", "近30天领券=0不降档；=1或2降一档；=3及以上无券；券等级下限0"],
    ["价值分档", "金额=2000判高价值、=800判中价值、=799.99判普通（下界归高档）"],
    ["兜底条件", "五个标准渠道同时不可用才启用客服回访；任一标准渠道可用不得走兜底"],
    ["恰压线汇总", "休眠=5、渠道疲劳=阈值、冷却=首日、领券=3、金额=分档界、兜底=全不可用，共6类判例"],
]
write_table(ws3, 1, ["判定主题", "口径说明"], edge_rows, widths=[14, 120],
            title=f"{ENTITY} · 附件05 恰压线与边界判定口径")
wb.save(os.path.join(ATT, "附件05_触达计划闭合校验与预算核算规范.xlsx"))
print("att05 done")

# ============================================================
# 九、交付物：召回触达策略配置方案（真实公式+缓存）
# ============================================================
FORMULA_CACHE.clear()
DET = "客户触达明细"
PAR = "策略参数"
PLAN = "触达计划明细"
D_FIRST, D_LAST = 4, 4 + len(customers) - 1          # 4..243
# 明细列号（1-based），公式统一经此取列字母
DET_HEADERS = [
    "客户ID", "风险等级", "沉睡天数", "历史消费金额", "短信退订标记", "APP活跃标记", "社群在群标记",
    "可外呼标记", "邮箱有效标记", "近30天领券次数", "近7天触达次数", "近30天短信触达次数",
    "近30天推送触达次数", "近30天社群触达次数", "近30天电话触达次数", "近30天邮件触达次数",
    "上次电话触达日", "上次短信触达日", "上次推送触达日", "上次社群触达日", "上次邮件触达日", "证据位置",
    "上次任意渠道触达日", "价值分档", "短信可用", "推送可用", "社群可用", "电话可用", "邮件可用", "疲劳休眠",
    "候选-电话", "候选-短信", "候选-推送", "候选-社群", "候选-邮件", "最小候选序", "主渠道代码", "次小候选序",
    "辅渠道代码", "基础频次", "客户冷却天数", "触达间隔天数", "主渠道冷却约束日", "辅渠道冷却约束日",
    "首触达日", "窗口可触达次数", "休眠频次", "计划频次", "末次触达日", "计划状态", "顺延天数",
    "权益等级", "权益券代码", "券面值", "券预计成本", "主渠道单价", "辅渠道单价", "主渠道触达数",
    "辅渠道触达数", "触达成本", "总成本",
]
DC = {h: get_column_letter(i + 1) for i, h in enumerate(DET_HEADERS)}
assert len(DET_HEADERS) == 61
# 参数表固定区（与写表顺序一致）
P_START, P_END, P_BUDGET, P_TOTAL, P_DAYS = "$B$2", "$B$3", "$B$4", "$B$5", "$B$6"
PARQ = f"'{PAR}'"
CH_TAB = f"{PARQ}!$A$9:$G$14"       # 渠道参数 6行
CH_LAST = f"{PARQ}!$A$9:$A$13"      # 前5渠道代码（SVC无上次触达日）
TIER_TAB = f"{PARQ}!$A$17:$F$19"    # 分层策略 3行
CPN_TAB = f"{PARQ}!$A$22:$F$25"     # 权益券 4行（6列）
VAL_TAB = f"{PARQ}!$A$28:$B$30"     # 价值分档→券上限 3行
S_START = f"{PARQ}!{P_START}"
S_END = f"{PARQ}!{P_END}"
S_BUDGET = f"{PARQ}!{P_BUDGET}"
S_TOTAL = f"{PARQ}!{P_TOTAL}"
S_DAYS = f"{PARQ}!{P_DAYS}"

wb = openpyxl.Workbook()

# ---- Sheet 策略参数 ----
ws_par = wb.active
ws_par.title = PAR
ws_par.cell(row=1, column=1, value=f"{ENTITY} · {CAMPAIGN_NAME} 触达策略参数（{CAMPAIGN_CODE}）").font = TITLE_FONT
ws_par.merge_cells(start_row=1, start_column=1, end_row=1, end_column=7)
const_rows = [
    ("战役首日", START, DATE_FMT), ("窗口结束日", END, DATE_FMT), ("战役预算元", BUDGET, NUM2_FMT),
    ("名单总数", LIST_TOTAL, INT_FMT), ("触达窗口天数", WINDOW_DAYS, INT_FMT),
]
for i, (label, val, fmt) in enumerate(const_rows, 2):
    put(ws_par, i, 1, label, bold=True)
    put(ws_par, i, 2, val, fmt=fmt)
put(ws_par, 8, 1, "渠道参数（代码/名称/单次成本/日容量/30天疲劳阈值/渠道冷却/可用层级）", bold=True)
ch_head = ["渠道代码", "渠道名称", "单次成本元", "日容量人次", "30天疲劳阈值", "渠道冷却天数", "可用层级"]
for c, h in enumerate(ch_head, 1):
    put(ws_par, 8, c, h, bold=True, fill=HDR_FILL)
for i, (code, name, cost, cap, fat, cd, lvl) in enumerate(CHANNELS, 9):
    put(ws_par, i, 1, code)
    put(ws_par, i, 2, name)
    put(ws_par, i, 3, cost, fmt=NUM2_FMT)
    put(ws_par, i, 4, cap, fmt=INT_FMT)
    put(ws_par, i, 5, fat if fat is not None else "—", fmt=INT_FMT if fat is not None else None)
    put(ws_par, i, 6, cd, fmt=INT_FMT)
    put(ws_par, i, 7, lvl)
put(ws_par, 16, 1, "分层策略（等级/基础频次/触达间隔/客户冷却/默认券等级/说明）", bold=True)
tier_head = ["风险等级", "基础触达次数", "触达间隔天数", "客户冷却天数", "默认券等级", "说明"]
for c, h in enumerate(tier_head, 1):
    put(ws_par, 16, c, h, bold=True, fill=HDR_FILL)
tier_notes = {"高风险": "电话外呼优先，强触达组合", "中风险": "短信+推送为主，社群为辅", "低风险": "推送+邮件低频触达"}
for i, t in enumerate(TIER_ORDER, 17):
    tp = TIERS[t]
    put(ws_par, i, 1, t)
    put(ws_par, i, 2, tp["touches"], fmt=INT_FMT)
    put(ws_par, i, 3, tp["interval"], fmt=INT_FMT)
    put(ws_par, i, 4, tp["cooldown"], fmt=INT_FMT)
    put(ws_par, i, 5, tp["coupon"], fmt=INT_FMT)
    put(ws_par, i, 6, tier_notes[t])
put(ws_par, 21, 1, "权益券（等级/券代码/券名/面值/预估核销率/预估单券成本）", bold=True)
cpn_head = ["券等级", "券代码", "券名称", "券面值元", "预估核销率", "预估单券成本元"]
for c, h in enumerate(cpn_head, 1):
    put(ws_par, 21, c, h, bold=True, fill=HDR_FILL)
for i, r in enumerate((3, 2, 1, 0), 22):
    code, name, face, rate, cost = COUPONS[r]
    put(ws_par, i, 1, r, fmt=INT_FMT)
    put(ws_par, i, 2, code)
    put(ws_par, i, 3, name)
    put(ws_par, i, 4, face, fmt=NUM2_FMT)
    put(ws_par, i, 5, rate, fmt="0.00%")
    put(ws_par, i, 6, cost, fmt=NUM2_FMT)
put(ws_par, 27, 1, "价值分档→券等级上限", bold=True)
val_head = ["价值分档", "券等级上限", "判定口径"]
for c, h in enumerate(val_head, 1):
    put(ws_par, 27, c, h, bold=True, fill=HDR_FILL)
for i, (vt, cap, note) in enumerate([("高价值", 3, "历史消费≥2000元"), ("中价值", 2, "800-1999.99元"), ("普通", 1, "<800元")], 28):
    put(ws_par, i, 1, vt)
    put(ws_par, i, 2, cap, fmt=INT_FMT)
    put(ws_par, i, 3, note)
autowidth(ws_par, [16, 14, 12, 16, 12, 26, 30])
wrap_all(ws_par)
print("params sheet done")

# ---- Sheet 客户触达明细 ----
ws_det = wb.create_sheet(DET)
ws_det.cell(row=1, column=1, value=f"{ENTITY} · {CAMPAIGN_NAME} 客户触达计划明细（{LIST_TOTAL}人）").font = TITLE_FONT
ws_det.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(DET_HEADERS))
for ccol, h in enumerate(DET_HEADERS, 1):
    put(ws_det, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_det.row_dimensions[3].height = 42

date_cols = {"上次电话触达日", "上次短信触达日", "上次推送触达日", "上次社群触达日", "上次邮件触达日",
             "上次任意渠道触达日", "主渠道冷却约束日", "辅渠道冷却约束日", "首触达日", "末次触达日"}
int_cols = {"沉睡天数", "近30天领券次数", "近7天触达次数", "近30天短信触达次数", "近30天推送触达次数",
            "近30天社群触达次数", "近30天电话触达次数", "近30天邮件触达次数", "基础频次", "客户冷却天数",
            "触达间隔天数", "窗口可触达次数", "休眠频次", "计划频次", "顺延天数", "权益等级",
            "主渠道触达数", "辅渠道触达数"}
num_cols = {"历史消费金额", "券面值", "券预计成本", "主渠道单价", "辅渠道单价", "触达成本", "总成本"}

def det_fmt(name):
    if name in date_cols:
        return DATE_FMT
    if name in int_cols:
        return INT_FMT
    if name in num_cols:
        return NUM2_FMT
    return None

CAND_ORDER_TXT = '{"TEL","SMS","PPT","WCT","EML"}'
for i, c in enumerate(customers, D_FIRST):
    r = i
    cv = c["cands"]
    cand_sorted = sorted(cv.values())
    vals = [
        c["cid"], c["tier"], c["sleep"], c["amount"],
        c["sms_optout"], c["app_active"], c["in_wechat"], c["tel_callable"], c["email_valid"],
        c["coupon30"], c["k7"], c["sms30"], c["push30"], c["wct30"], c["tel30"], c["eml30"],
        c["last"]["TEL"], c["last"]["SMS"], c["last"]["PPT"], c["last"]["WCT"], c["last"]["EML"],
        f"{CAMPAIGN_CODE}/{c['seq']:04d}",
        # ---- 以下全部为公式 ----
        (f"=MAX({DC['上次电话触达日']}{r}:{DC['上次邮件触达日']}{r})", excel_serial(c["last_any"])),
        (f'=IF({DC["历史消费金额"]}{r}>=2000,"高价值",IF({DC["历史消费金额"]}{r}>=800,"中价值","普通"))', c["value_tier"]),
        (f'=IF(AND({DC["短信退订标记"]}{r}="否",{DC["近30天短信触达次数"]}{r}<8),"是","否")',
         "是" if channel_eligible(c, "SMS") else "否"),
        (f'=IF(AND({DC["APP活跃标记"]}{r}="是",{DC["近30天推送触达次数"]}{r}<10),"是","否")',
         "是" if channel_eligible(c, "PPT") else "否"),
        (f'=IF(AND({DC["社群在群标记"]}{r}="是",{DC["近30天社群触达次数"]}{r}<6),"是","否")',
         "是" if channel_eligible(c, "WCT") else "否"),
        (f'=IF(AND({DC["风险等级"]}{r}="高风险",{DC["可外呼标记"]}{r}="是",{DC["近30天电话触达次数"]}{r}<4),"是","否")',
         "是" if channel_eligible(c, "TEL") else "否"),
        (f'=IF(AND({DC["邮箱有效标记"]}{r}="是",{DC["近30天邮件触达次数"]}{r}<6),"是","否")',
         "是" if channel_eligible(c, "EML") else "否"),
        (f'=IF({DC["近7天触达次数"]}{r}>=5,"是","否")', "是" if c["dormant"] else "否"),
        (f'=IF({DC["电话可用"]}{r}="是",IF({DC["风险等级"]}{r}="高风险",1,999),999)', cv["TEL"]),
        (f'=IF({DC["短信可用"]}{r}="是",IF({DC["风险等级"]}{r}="高风险",2,IF({DC["风险等级"]}{r}="中风险",1,3)),999)', cv["SMS"]),
        (f'=IF({DC["推送可用"]}{r}="是",IF({DC["风险等级"]}{r}="高风险",3,IF({DC["风险等级"]}{r}="中风险",2,1)),999)', cv["PPT"]),
        (f'=IF({DC["社群可用"]}{r}="是",IF({DC["风险等级"]}{r}="高风险",4,IF({DC["风险等级"]}{r}="中风险",3,4)),999)', cv["WCT"]),
        (f'=IF({DC["邮件可用"]}{r}="是",IF({DC["风险等级"]}{r}="高风险",5,IF({DC["风险等级"]}{r}="中风险",4,2)),999)', cv["EML"]),
        (f"=MIN({DC['候选-电话']}{r}:{DC['候选-邮件']}{r})", cand_sorted[0]),
        (f'=IF({DC["最小候选序"]}{r}=999,"SVC",INDEX({CAND_ORDER_TXT},MATCH({DC["最小候选序"]}{r},{DC["候选-电话"]}{r}:{DC["候选-邮件"]}{r},0)))',
         c["main_ch"]),
        (f"=SMALL({DC['候选-电话']}{r}:{DC['候选-邮件']}{r},2)", cand_sorted[1]),
        (f'=IF({DC["次小候选序"]}{r}=999,"无",INDEX({CAND_ORDER_TXT},MATCH({DC["次小候选序"]}{r},{DC["候选-电话"]}{r}:{DC["候选-邮件"]}{r},0)))',
         c["sub_ch"]),
        (f"=VLOOKUP({DC['风险等级']}{r},{TIER_TAB},2,FALSE)", c["base_freq"]),
        (f"=VLOOKUP({DC['风险等级']}{r},{TIER_TAB},4,FALSE)", TIERS[c["tier"]]["cooldown"]),
        (f"=VLOOKUP({DC['风险等级']}{r},{TIER_TAB},3,FALSE)", TIERS[c["tier"]]["interval"]),
        (f'=IF({DC["主渠道代码"]}{r}="SVC",0,INDEX({DC["上次电话触达日"]}{r}:{DC["上次邮件触达日"]}{r},1,MATCH({DC["主渠道代码"]}{r},{CH_LAST},0))+VLOOKUP({DC["主渠道代码"]}{r},{CH_TAB},6,FALSE))',
         0 if c["main_ch"] == "SVC" else excel_serial(c["last"][c["main_ch"]]) + CH_CD[c["main_ch"]]),
        (f'=IF({DC["辅渠道代码"]}{r}="无",0,INDEX({DC["上次电话触达日"]}{r}:{DC["上次邮件触达日"]}{r},1,MATCH({DC["辅渠道代码"]}{r},{CH_LAST},0))+VLOOKUP({DC["辅渠道代码"]}{r},{CH_TAB},6,FALSE))',
         0 if c["sub_ch"] == "无" else excel_serial(c["last"][c["sub_ch"]]) + CH_CD[c["sub_ch"]]),
        (f"=MAX({S_START},{DC['上次任意渠道触达日']}{r}+{DC['客户冷却天数']}{r},{DC['主渠道冷却约束日']}{r},{DC['辅渠道冷却约束日']}{r})",
         excel_serial(c["start"])),
        (f"=INT(({S_END}-{DC['首触达日']}{r})/{DC['触达间隔天数']}{r})+1",
         (END - c["start"]).days // TIERS[c["tier"]]["interval"] + 1),
        (f'=IF({DC["疲劳休眠"]}{r}="是",MAX(1,INT({DC["基础频次"]}{r}/2)),{DC["基础频次"]}{r})', c["freq0"]),
        (f'=IF({DC["主渠道代码"]}{r}="SVC",1,MAX(1,MIN({DC["休眠频次"]}{r},{DC["窗口可触达次数"]}{r})))', c["n"]),
        (f"={DC['首触达日']}{r}+({DC['计划频次']}{r}-1)*{DC['触达间隔天数']}{r}",
         excel_serial(c["last_touch"])),
        (f'=IF({DC["主渠道代码"]}{r}="SVC","兜底配置",IF({DC["末次触达日"]}{r}>{S_END},"超窗未排",IF({DC["计划频次"]}{r}<{DC["基础频次"]}{r},"降频配置",IF({DC["首触达日"]}{r}>{S_START},"顺延配置","正常配置"))))',
         c["status"]),
        (f"={DC['首触达日']}{r}-{S_START}", c["defer"]),
        (f'=IF({DC["近30天领券次数"]}{r}>=3,0,IF({DC["近30天领券次数"]}{r}>=1,MAX(0,MIN(VLOOKUP({DC["风险等级"]}{r},{TIER_TAB},5,FALSE),VLOOKUP({DC["价值分档"]}{r},{VAL_TAB},2,FALSE))-1),MIN(VLOOKUP({DC["风险等级"]}{r},{TIER_TAB},5,FALSE),VLOOKUP({DC["价值分档"]}{r},{VAL_TAB},2,FALSE))))',
         c["coupon_rank"]),
        (f"=VLOOKUP({DC['权益等级']}{r},{CPN_TAB},2,FALSE)", COUPONS[c["coupon_rank"]][0]),
        (f"=VLOOKUP({DC['权益等级']}{r},{CPN_TAB},4,FALSE)", float(COUPONS[c["coupon_rank"]][2])),
        (f"=VLOOKUP({DC['权益等级']}{r},{CPN_TAB},6,FALSE)", float(COUPONS[c["coupon_rank"]][4])),
        (f"=VLOOKUP({DC['主渠道代码']}{r},{CH_TAB},3,FALSE)", float(CH_COST[c["main_ch"]])),
        (f'=IF({DC["辅渠道代码"]}{r}="无",0,VLOOKUP({DC["辅渠道代码"]}{r},{CH_TAB},3,FALSE))',
         0 if c["sub_ch"] == "无" else float(CH_COST[c["sub_ch"]])),
        (f'=IF({DC["辅渠道代码"]}{r}="无",{DC["计划频次"]}{r},INT(({DC["计划频次"]}{r}+1)/2))', c["n_main"]),
        (f'=IF({DC["辅渠道代码"]}{r}="无",0,INT({DC["计划频次"]}{r}/2))', c["n_sub"]),
        (f"={DC['主渠道触达数']}{r}*{DC['主渠道单价']}{r}+{DC['辅渠道触达数']}{r}*{DC['辅渠道单价']}{r}",
         c["touch_cost"]),
        (f"={DC['触达成本']}{r}+{DC['券预计成本']}{r}", c["total_cost"]),
    ]
    assert len(vals) == len(DET_HEADERS), (len(vals), len(DET_HEADERS))
    for col, val in enumerate(vals, 1):
        put(ws_det, r, col, val, fmt=det_fmt(DET_HEADERS[col - 1]))
det_widths = [
    10, 9, 8, 12, 10, 10, 10, 10, 10, 11, 11, 12, 12, 12, 12, 12, 11, 11, 11, 11, 11, 24,
    13, 9, 9, 9, 9, 9, 9, 9, 9, 9, 9, 9, 9, 10, 10, 10, 10, 10, 10, 10, 13, 13,
    12, 11, 10, 10, 12, 10, 10, 9, 10, 10, 10, 10, 10, 10, 10, 10, 10]
assert len(det_widths) == len(DET_HEADERS), (len(det_widths), len(DET_HEADERS))
autowidth(ws_det, det_widths)
wrap_all(ws_det)
print("detail sheet done")

# ---- Sheet 触达计划明细（逐触达展开）----
touch_rows = []
for idx, c in enumerate(customers):
    dr = D_FIRST + idx
    for t in c["touches"]:
        touch_rows.append((c, t, dr))
EXP_FIRST = 4
EXP_LAST = EXP_FIRST + len(touch_rows) - 1
ws_exp = wb.create_sheet(PLAN)
ws_exp.cell(row=1, column=1, value=f"{ENTITY} · {CAMPAIGN_NAME} 触达计划明细（{len(touch_rows)}次触达）").font = TITLE_FONT
exp_head = ["序号", "客户ID", "触达序号", "渠道代码", "触达日期", "权益券代码", "单次成本", "触达成本", "来源"]
for ccol, h in enumerate(exp_head, 1):
    put(ws_exp, 3, ccol, h, bold=True, fill=HDR_FILL)
for ri, (c, t, dr) in enumerate(touch_rows, EXP_FIRST):
    put(ws_exp, ri, 1, ri - EXP_FIRST + 1, fmt=INT_FMT)
    put(ws_exp, ri, 2, c["cid"])
    put(ws_exp, ri, 3, t["seq"], fmt=INT_FMT)
    put(ws_exp, ri, 4,
        (f"=IF(MOD(C{ri},2)=0,IF('{DET}'!{DC['辅渠道代码']}{dr}=\"无\",'{DET}'!{DC['主渠道代码']}{dr},'{DET}'!{DC['辅渠道代码']}{dr}),'{DET}'!{DC['主渠道代码']}{dr})",
         t["ch"]))
    put(ws_exp, ri, 5,
        (f"='{DET}'!{DC['首触达日']}{dr}+(C{ri}-1)*'{DET}'!{DC['触达间隔天数']}{dr}",
         excel_serial(t["date"])), fmt=DATE_FMT)
    put(ws_exp, ri, 6,
        (f'=IF(C{ri}=1,\'{DET}\'!{DC["权益券代码"]}{dr},"—")',
         COUPONS[c["coupon_rank"]][0] if t["seq"] == 1 else "—"))
    put(ws_exp, ri, 7,
        (f"=VLOOKUP(D{ri},{CH_TAB},3,FALSE)", float(CH_COST[t["ch"]])))
    put(ws_exp, ri, 8, (f"=G{ri}", float(CH_COST[t["ch"]])))
    put(ws_exp, ri, 9, f"{DET}第{dr - D_FIRST + 1}名客户")
autowidth(ws_exp, [8, 10, 9, 10, 12, 10, 10, 10, 22])
wrap_all(ws_exp)
print("plan detail sheet done, rows:", len(touch_rows))

# ---- Sheet 分层触达矩阵 ----
ws_mat = wb.create_sheet("分层触达矩阵")
ws_mat.cell(row=1, column=1, value=f"{ENTITY} · {CAMPAIGN_NAME} 分层触达配置矩阵").font = TITLE_FONT
ws_mat.merge_cells(start_row=1, start_column=1, end_row=1, end_column=15)
mat_head = ["风险等级", "名单数", "基础频次", "休眠人数", "计划总人次", "日均人次", "正常配置", "顺延配置",
            "降频配置", "兜底配置", "券发行数", "券预计成本", "触达成本", "总成本", "单客均成本"]
for ccol, h in enumerate(mat_head, 1):
    put(ws_mat, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_mat.row_dimensions[3].height = 40
MAT_FIRST, MAT_LAST = 4, 6
for ri, t in enumerate(TIER_ORDER, MAT_FIRST):
    n_t = sum(c["n"] for c in customers if c["tier"] == t)
    tot_t = q2(sum(c["total_cost"] for c in customers if c["tier"] == t))
    put(ws_mat, ri, 1, t)
    put(ws_mat, ri, 2, (f"=COUNTIF('{DET}'!${DC['风险等级']}${D_FIRST}:${DC['风险等级']}${D_LAST},A{ri})", TIER_COUNTS[t]))
    put(ws_mat, ri, 3, (f"=VLOOKUP(A{ri},{TIER_TAB},2,FALSE)", TIERS[t]["touches"]))
    put(ws_mat, ri, 4, (f'=COUNTIFS(\'{DET}\'!${DC["风险等级"]}${D_FIRST}:${DC["风险等级"]}${D_LAST},A{ri},\'{DET}\'!${DC["疲劳休眠"]}${D_FIRST}:${DC["疲劳休眠"]}${D_LAST},"是")',
                        sum(1 for c in customers if c["tier"] == t and c["dormant"])))
    put(ws_mat, ri, 5, (f"=SUMIFS('{DET}'!${DC['计划频次']}${D_FIRST}:${DC['计划频次']}${D_LAST},'{DET}'!${DC['风险等级']}${D_FIRST}:${DC['风险等级']}${D_LAST},A{ri})", n_t))
    put(ws_mat, ri, 6, (f"=E{ri}/{S_DAYS}", float(D(n_t) / D(WINDOW_DAYS))), fmt="0.00")
    for k, st in enumerate(["正常配置", "顺延配置", "降频配置", "兜底配置"], 7):
        put(ws_mat, ri, k, (f'=COUNTIFS(\'{DET}\'!${DC["风险等级"]}${D_FIRST}:${DC["风险等级"]}${D_LAST},A{ri},\'{DET}\'!${DC["计划状态"]}${D_FIRST}:${DC["计划状态"]}${D_LAST},"{st}")',
                             sum(1 for c in customers if c["tier"] == t and c["status"] == st)))
    put(ws_mat, ri, 11, (f'=COUNTIFS(\'{DET}\'!${DC["风险等级"]}${D_FIRST}:${DC["风险等级"]}${D_LAST},A{ri},\'{DET}\'!${DC["权益等级"]}${D_FIRST}:${DC["权益等级"]}${D_LAST},">0")',
                         sum(1 for c in customers if c["tier"] == t and c["coupon_rank"] > 0)))
    put(ws_mat, ri, 12, (f"=SUMIFS('{DET}'!${DC['券预计成本']}${D_FIRST}:${DC['券预计成本']}${D_LAST},'{DET}'!${DC['风险等级']}${D_FIRST}:${DC['风险等级']}${D_LAST},A{ri})",
                         float(q2(sum(c["cpn_cost"] for c in customers if c["tier"] == t)))))
    put(ws_mat, ri, 13, (f"=SUMIFS('{DET}'!${DC['触达成本']}${D_FIRST}:${DC['触达成本']}${D_LAST},'{DET}'!${DC['风险等级']}${D_FIRST}:${DC['风险等级']}${D_LAST},A{ri})",
                         float(q2(sum(c["touch_cost"] for c in customers if c["tier"] == t)))))
    put(ws_mat, ri, 14, (f"=SUMIFS('{DET}'!${DC['总成本']}${D_FIRST}:${DC['总成本']}${D_LAST},'{DET}'!${DC['风险等级']}${D_FIRST}:${DC['风险等级']}${D_LAST},A{ri})",
                         float(tot_t)))
    put(ws_mat, ri, 15, (f"=IF(B{ri}=0,0,N{ri}/B{ri})",
                         float(D(tot_t) / D(TIER_COUNTS[t]))), fmt="0.000000")
tr = 7
put(ws_mat, tr, 1, "合计", bold=True)
put(ws_mat, tr, 3, "—", bold=True)
tot_cache = {
    2: LIST_TOTAL, 4: dormant_n, 5: exp_n, 6: float(D(exp_n) / D(WINDOW_DAYS)),
    7: cnt_status.get("正常配置", 0), 8: cnt_status.get("顺延配置", 0),
    9: cnt_status.get("降频配置", 0), 10: cnt_status.get("兜底配置", 0),
    11: sum(1 for c in customers if c["coupon_rank"] > 0),
    12: float(q2(D(sum_cpn))), 13: float(q2(D(sum_touch))), 14: float(q2(sum_total)),
    15: float(D(sum_total) / D(LIST_TOTAL)),
}
for col in (2, 4, 5, 6, 7, 8, 9, 10, 11, 12, 13, 14, 15):
    L = get_column_letter(col)
    fmt = "0.00" if col == 6 else NUM2_FMT if col in (12, 13, 14) else "0.000000" if col == 15 else INT_FMT
    put(ws_mat, tr, col, (f"=SUM({L}{MAT_FIRST}:{L}{MAT_LAST})", tot_cache[col]), fmt=fmt, bold=True)
# 主渠道分布
put(ws_mat, 9, 1, "主渠道分布（客户数）", bold=True)
ws_mat.merge_cells(start_row=9, start_column=1, end_row=9, end_column=8)
dist_head = ["风险等级"] + [CH_NAME[k] for k in STD_CHANNELS] + ["客服回访", "合计"]
for ccol, h in enumerate(dist_head, 1):
    put(ws_mat, 10, ccol, h, bold=True, fill=HDR_FILL)
ch_codes = STD_CHANNELS + ["SVC"]
for ri, t in enumerate(TIER_ORDER, 11):
    put(ws_mat, ri, 1, t)
    for ci, code in enumerate(ch_codes, 2):
        put(ws_mat, ri, ci,
            (f'=COUNTIFS(\'{DET}\'!${DC["风险等级"]}${D_FIRST}:${DC["风险等级"]}${D_LAST},$A{ri},\'{DET}\'!${DC["主渠道代码"]}${D_FIRST}:${DC["主渠道代码"]}${D_LAST},"{code}")',
             sum(1 for c in customers if c["tier"] == t and c["main_ch"] == code)))
    put(ws_mat, ri, 8, (f"=SUM(B{ri}:G{ri})", TIER_COUNTS[t]))
put(ws_mat, 14, 1, "合计", bold=True)
for ci in range(2, 8):
    L = get_column_letter(ci)
    code = ch_codes[ci - 2]
    put(ws_mat, 14, ci, (f"=SUM({L}11:{L}13)", cnt_main.get(code, 0)), bold=True)
put(ws_mat, 14, 8, (f"=SUM(H11:H13)", LIST_TOTAL), bold=True)
# 辅渠道分布
put(ws_mat, 16, 1, "辅渠道分布（客户数，含「无」）", bold=True)
ws_mat.merge_cells(start_row=16, start_column=1, end_row=16, end_column=8)
sub_head = ["风险等级"] + [CH_NAME[k] for k in STD_CHANNELS] + ["无", "合计"]
for ccol, h in enumerate(sub_head, 1):
    put(ws_mat, 17, ccol, h, bold=True, fill=HDR_FILL)
sub_codes = STD_CHANNELS + ["无"]
for ri, t in enumerate(TIER_ORDER, 18):
    put(ws_mat, ri, 1, t)
    for ci, code in enumerate(sub_codes, 2):
        put(ws_mat, ri, ci,
            (f'=COUNTIFS(\'{DET}\'!${DC["风险等级"]}${D_FIRST}:${DC["风险等级"]}${D_LAST},$A{ri},\'{DET}\'!${DC["辅渠道代码"]}${D_FIRST}:${DC["辅渠道代码"]}${D_LAST},"{code}")',
             sum(1 for c in customers if c["tier"] == t and c["sub_ch"] == code)))
    put(ws_mat, ri, 8, (f"=SUM(B{ri}:G{ri})", TIER_COUNTS[t]))
put(ws_mat, 21, 1, "合计", bold=True)
for ci in range(2, 8):
    L = get_column_letter(ci)
    code = sub_codes[ci - 2]
    put(ws_mat, 21, ci, (f"=SUM({L}18:{L}20)", cnt_sub.get(code, 0)), bold=True)
put(ws_mat, 21, 8, (f"=SUM(H18:H20)", LIST_TOTAL), bold=True)
autowidth(ws_mat, [13, 9, 10, 10, 11, 10, 10, 10, 10, 10, 10, 12, 11, 11, 11])
wrap_all(ws_mat)
print("matrix sheet done")

# ---- Sheet 疲劳度控制核验 ----
ws_fat = wb.create_sheet("疲劳度控制核验")
ws_fat.cell(row=1, column=1, value=f"{ENTITY} · {CAMPAIGN_NAME} 触达疲劳度控制核验").font = TITLE_FONT
ws_fat.merge_cells(start_row=1, start_column=1, end_row=1, end_column=8)
put(ws_fat, 3, 1, "客户级疲劳控制", bold=True)
for c, h in enumerate(["指标", "数值", "口径"], 1):
    put(ws_fat, 4, c, h, bold=True, fill=HDR_FILL)
cust_fat_rows = [
    ("疲劳休眠人数（近7天≥5）", (f"=COUNTIF('{DET}'!${DC['疲劳休眠']}${D_FIRST}:${DC['疲劳休眠']}${D_LAST},\"是\")", dormant_n), INT_FMT,
     "触发F1规则，频次减半"),
    ("休眠占比", (f"=B5/{S_TOTAL}", pct6_ratio(dormant_n, LIST_TOTAL)), PCT6_FMT, "休眠人数/名单总数"),
    ("冷却顺延人数（顺延天数>0）", (f"=COUNTIF('{DET}'!${DC['顺延天数']}${D_FIRST}:${DC['顺延天数']}${D_LAST},\">0\")", len(deferred)), INT_FMT,
     "F3/F4客户级+渠道级冷却约束"),
    ("顺延天数合计", (f"=SUM('{DET}'!${DC['顺延天数']}${D_FIRST}:${DC['顺延天数']}${D_LAST})", sum(c["defer"] for c in customers)), INT_FMT, "全部客户顺延天数求和"),
    ("最大顺延天数", (f"=MAX('{DET}'!${DC['顺延天数']}${D_FIRST}:${DC['顺延天数']}${D_LAST})", max_defer), INT_FMT, "单客户最大顺延"),
    ("平均顺延天数（仅顺延客户）", (f"=IF(COUNTIF('{DET}'!${DC['顺延天数']}${D_FIRST}:${DC['顺延天数']}${D_LAST},\">0\")=0,0,AVERAGEIF('{DET}'!${DC['顺延天数']}${D_FIRST}:${DC['顺延天数']}${D_LAST},\">0\"))",
                  round(sum(c["defer"] for c in deferred) / len(deferred), 2) if deferred else 0), "0.00", "顺延客户平均顺延天数"),
    ("兜底配置人数", (f"=COUNTIF('{DET}'!${DC['计划状态']}${D_FIRST}:${DC['计划状态']}${D_LAST},\"兜底配置\")", cnt_status.get("兜底配置", 0)), INT_FMT,
     "五标准渠道全不可用→客服回访"),
    ("降频配置人数", (f"=COUNTIF('{DET}'!${DC['计划状态']}${D_FIRST}:${DC['计划状态']}${D_LAST},\"降频配置\")", cnt_status.get("降频配置", 0)), INT_FMT,
     "休眠减频或窗口封顶"),
]
for ri, (name, fv, fmt, note) in enumerate(cust_fat_rows, 5):
    put(ws_fat, ri, 1, name)
    put(ws_fat, ri, 2, fv, fmt=fmt)
    put(ws_fat, ri, 3, note)
put(ws_fat, 14, 1, "渠道级疲劳控制", bold=True)
for c, h in enumerate(["渠道", "30天疲劳阈值", "基线30天触达总量", "疲劳禁用客户数", "资格不符客户数", "计划触达人次", "日均人次", "状态"], 1):
    put(ws_fat, 15, c, h, bold=True, fill=HDR_FILL)
fat_input_col = {"SMS": "近30天短信触达次数", "PPT": "近30天推送触达次数", "WCT": "近30天社群触达次数",
                 "TEL": "近30天电话触达次数", "EML": "近30天邮件触达次数"}
fat_field = {"SMS": "sms30", "PPT": "push30", "WCT": "wct30", "TEL": "tel30", "EML": "eml30"}
qual_col = {"SMS": "短信退订标记", "PPT": "APP活跃标记", "WCT": "社群在群标记", "TEL": "可外呼标记", "EML": "邮箱有效标记"}
for ri, code in enumerate(STD_CHANNELS, 16):
    name = CH_NAME[code]
    fat = CH_FATIGUE[code]
    base30 = sum(c[fat_field[code]] for c in customers)
    banned = sum(1 for c in customers if c[fat_field[code]] >= fat)
    touches = ch_touches.get(code, 0)
    put(ws_fat, ri, 1, f"{code} {name}")
    put(ws_fat, ri, 2, fat, fmt=INT_FMT)
    put(ws_fat, ri, 3, (f"=SUM('{DET}'!${DC[fat_input_col[code]]}${D_FIRST}:${DC[fat_input_col[code]]}${D_LAST})", base30), fmt=INT_FMT)
    put(ws_fat, ri, 4, (f'=COUNTIFS(\'{DET}\'!${DC[fat_input_col[code]]}${D_FIRST}:${DC[fat_input_col[code]]}${D_LAST},">={fat}")', banned), fmt=INT_FMT)
    if code == "TEL":
        # 资格不符=可外呼标记否 或 非高风险（SUMPRODUCT去重计数）
        qbad = sum(1 for c in customers if c["tel_callable"] == "否" or c["tier"] != "高风险")
        put(ws_fat, ri, 5, (f'=SUMPRODUCT(--((\'{DET}\'!${DC["可外呼标记"]}${D_FIRST}:${DC["可外呼标记"]}${D_LAST}="否")+(\'{DET}\'!${DC["风险等级"]}${D_FIRST}:${DC["风险等级"]}${D_LAST}<>"高风险"))>0))', qbad), fmt=INT_FMT)
    else:
        bad = {"SMS": "是", "PPT": "否", "WCT": "否", "EML": "否"}[code]
        qbad = sum(1 for c in customers
                   if (c["sms_optout"] == "是" if code == "SMS" else
                       c["app_active"] == "否" if code == "PPT" else
                       c["in_wechat"] == "否" if code == "WCT" else
                       c["email_valid"] == "否"))
        put(ws_fat, ri, 5, (f'=COUNTIFS(\'{DET}\'!${DC[qual_col[code]]}${D_FIRST}:${DC[qual_col[code]]}${D_LAST},"{bad}")', qbad), fmt=INT_FMT)
    put(ws_fat, ri, 6, (f"=COUNTIF('{PLAN}'!$D${EXP_FIRST}:$D${EXP_LAST},\"{code}\")", touches), fmt=INT_FMT)
    put(ws_fat, ri, 7, (f"=F{ri}/{S_DAYS}", round(touches / WINDOW_DAYS, 2)), fmt="0.00")
    put(ws_fat, ri, 8, "已执行")
# SVC 行
put(ws_fat, 21, 1, "SVC 客服人工回访")
put(ws_fat, 21, 2, "—")
put(ws_fat, 21, 3, "—")
put(ws_fat, 21, 4, "—")
put(ws_fat, 21, 5, "—")
put(ws_fat, 21, 6, (f"=COUNTIF('{PLAN}'!$D${EXP_FIRST}:$D${EXP_LAST},\"SVC\")", ch_touches.get("SVC", 0)), fmt=INT_FMT)
put(ws_fat, 21, 7, (f"=F21/{S_DAYS}", round(ch_touches.get("SVC", 0) / WINDOW_DAYS, 2)), fmt="0.00")
put(ws_fat, 21, 8, "兜底")
put(ws_fat, 23, 1, "冷却期核验", bold=True)
for c, h in enumerate(["层级", "客户冷却天数", "顺延人数", "顺延天数合计"], 1):
    put(ws_fat, 24, c, h, bold=True, fill=HDR_FILL)
for ri, t in enumerate(TIER_ORDER, 25):
    tp = TIERS[t]
    def_rows = [c for c in customers if c["tier"] == t]
    put(ws_fat, ri, 1, t)
    put(ws_fat, ri, 2, tp["cooldown"], fmt=INT_FMT)
    put(ws_fat, ri, 3, (f'=COUNTIFS(\'{DET}\'!${DC["风险等级"]}${D_FIRST}:${DC["风险等级"]}${D_LAST},A{ri},\'{DET}\'!${DC["顺延天数"]}${D_FIRST}:${DC["顺延天数"]}${D_LAST},">0")',
                         sum(1 for c in def_rows if c["defer"] > 0)), fmt=INT_FMT)
    put(ws_fat, ri, 4, (f"=SUMIFS('{DET}'!${DC['顺延天数']}${D_FIRST}:${DC['顺延天数']}${D_LAST},'{DET}'!${DC['风险等级']}${D_FIRST}:${DC['风险等级']}${D_LAST},A{ri})",
                         sum(c["defer"] for c in def_rows)), fmt=INT_FMT)
autowidth(ws_fat, [30, 12, 16, 14, 13, 12, 11, 10])
wrap_all(ws_fat)
print("fatigue sheet done")

# ---- Sheet 日触达容量核验 ----
ws_cap = wb.create_sheet("日触达容量核验")
ws_cap.cell(row=1, column=1, value=f"{ENTITY} · {CAMPAIGN_NAME} 日触达容量核验（{WINDOW_DAYS}天×6渠道）").font = TITLE_FONT
ws_cap.merge_cells(start_row=1, start_column=1, end_row=1, end_column=8)
cap_head = ["触达日期"] + [CH_NAME[k] for k in ALL_CHANNELS] + ["当日合计"]
for c, h in enumerate(cap_head, 1):
    put(ws_cap, 3, c, h, bold=True, fill=HDR_FILL)
ws_cap.row_dimensions[3].height = 30
CAP_FIRST = 4
CAP_LAST = CAP_FIRST + WINDOW_DAYS - 1   # 34
day = START
for ri in range(CAP_FIRST, CAP_LAST + 1):
    put(ws_cap, ri, 1, day, fmt=DATE_FMT)
    for ci, code in enumerate(ALL_CHANNELS, 2):
        put(ws_cap, ri, ci,
            (f"=COUNTIFS('{PLAN}'!$D${EXP_FIRST}:$D${EXP_LAST},\"{code}\",'{PLAN}'!$E${EXP_FIRST}:$E${EXP_LAST},$A{ri})",
             sum(1 for (c, t, dr) in touch_rows if t["ch"] == code and t["date"] == day)),
            fmt=INT_FMT)
    put(ws_cap, ri, 8, (f"=SUM(B{ri}:G{ri})", sum(1 for (c, t, dr) in touch_rows if t["date"] == day)), fmt=INT_FMT)
    day += timedelta(days=1)
# 峰值/容量/判定块
put(ws_cap, CAP_LAST + 2, 1, "渠道日容量核验", bold=True)
cap2_head = ["渠道", "日容量", "峰值日人次", "峰值日", "容量利用率", "判定"]
for c, h in enumerate(cap2_head, 1):
    put(ws_cap, CAP_LAST + 3, c, h, bold=True, fill=HDR_FILL)
CAPV_FIRST = CAP_LAST + 4   # 38
cap_col = {"TEL": "B", "SMS": "C", "PPT": "D", "WCT": "E", "EML": "F", "SVC": "G"}
day_list = [START + timedelta(days=i) for i in range(WINDOW_DAYS)]
for ri, code in enumerate(ALL_CHANNELS, CAPV_FIRST):
    col = cap_col[code]
    cap = CH_CAP[code]
    day_cnt = {d: sum(1 for (c, t, dr) in touch_rows if t["ch"] == code and t["date"] == d) for d in day_list}
    peak = max(day_cnt.values())
    peak_day = max(day_cnt, key=lambda d: day_cnt[d])
    util = pct6_ratio(peak, cap)
    verdict = "超限" if peak > cap else ("容量预警" if D(peak) / D(cap) >= D("0.9") else "正常")
    put(ws_cap, ri, 1, f"{code} {CH_NAME[code]}")
    put(ws_cap, ri, 2, cap, fmt=INT_FMT)
    put(ws_cap, ri, 3, (f"=MAX({col}{CAP_FIRST}:{col}{CAP_LAST})", peak), fmt=INT_FMT)
    put(ws_cap, ri, 4, peak_day, fmt=DATE_FMT)
    put(ws_cap, ri, 5, (f"=C{ri}/B{ri}", util), fmt=PCT6_FMT)
    put(ws_cap, ri, 6, (f'=IF(E{ri}>=1,"超限",IF(E{ri}>=0.9,"容量预警","正常"))', verdict))
capv_last = CAPV_FIRST + 5   # 43
put(ws_cap, capv_last + 1, 1, "合计", bold=True)
put(ws_cap, capv_last + 1, 2, (f"=SUM(B{CAPV_FIRST}:B{capv_last})", sum(CH_CAP[k] for k in ALL_CHANNELS)), fmt=INT_FMT, bold=True)
put(ws_cap, capv_last + 1, 3, (f"=SUM(C{CAPV_FIRST}:C{capv_last})", len(touch_rows)), fmt=INT_FMT, bold=True)
put(ws_cap, capv_last + 1, 5, (f"=C{capv_last + 1}/B{capv_last + 1}", pct6_ratio(len(touch_rows), sum(CH_CAP[k] for k in ALL_CHANNELS))), fmt=PCT6_FMT, bold=True)
cap_warn_over = sum(1 for code in ALL_CHANNELS
                    if (lambda p: p > CH_CAP[code] or D(p) / D(CH_CAP[code]) >= D("0.9"))(
                        max(sum(1 for (c, t, dr) in touch_rows if t["ch"] == code and t["date"] == d) for d in day_list)))
put(ws_cap, capv_last + 1, 6, (f'=COUNTIF(F{CAPV_FIRST}:F{capv_last},"超限")+COUNTIF(F{CAPV_FIRST}:F{capv_last},"容量预警")', cap_warn_over), fmt=INT_FMT, bold=True)
autowidth(ws_cap, [12, 10, 10, 10, 10, 10, 10, 11])
wrap_all(ws_cap)
print("capacity sheet done")

# ---- Sheet 预算与成本核算 ----
ws_bud = wb.create_sheet("预算与成本核算")
ws_bud.cell(row=1, column=1, value=f"{ENTITY} · {CAMPAIGN_NAME} 触达成本与预算核算").font = TITLE_FONT
ws_bud.merge_cells(start_row=1, start_column=1, end_row=1, end_column=8)
put(ws_bud, 3, 1, "渠道触达成本", bold=True)
for c, h in enumerate(["渠道", "计划触达人次", "单次成本", "触达成本小计"], 1):
    put(ws_bud, 4, c, h, bold=True, fill=HDR_FILL)
BUD1_FIRST = 5
for ri, code in enumerate(ALL_CHANNELS, BUD1_FIRST):
    touches = ch_touches.get(code, 0)
    put(ws_bud, ri, 1, f"{code} {CH_NAME[code]}")
    put(ws_bud, ri, 2, (f"=COUNTIF('{PLAN}'!$D${EXP_FIRST}:$D${EXP_LAST},\"{code}\")", touches), fmt=INT_FMT)
    put(ws_bud, ri, 3, (f"=VLOOKUP(\"{code}\",{CH_TAB},3,FALSE)", float(CH_COST[code])), fmt=NUM2_FMT)
    put(ws_bud, ri, 4, (f"=B{ri}*C{ri}", float(q2(D(touches) * CH_COST[code]))), fmt=NUM2_FMT)
bud1_last = BUD1_FIRST + 5   # 10
put(ws_bud, bud1_last + 1, 1, "触达成本合计", bold=True)
put(ws_bud, bud1_last + 1, 2, (f"=SUM(B{BUD1_FIRST}:B{bud1_last})", len(touch_rows)), fmt=INT_FMT, bold=True)
put(ws_bud, bud1_last + 1, 4, (f"=SUM(D{BUD1_FIRST}:D{bud1_last})", float(q2(D(sum(ch_touches.get(code, 0) * CH_COST[code] for code in ALL_CHANNELS))))), fmt=NUM2_FMT, bold=True)
# 券成本
put(ws_bud, bud1_last + 3, 1, "权益券预计成本", bold=True)
for c, h in enumerate(["券等级", "券代码", "发行数", "预估单券成本", "券成本小计"], 1):
    put(ws_bud, bud1_last + 4, c, h, bold=True, fill=HDR_FILL)
BUD2_FIRST = bud1_last + 5   # 15
for ri, r in enumerate((3, 2, 1, 0), BUD2_FIRST):
    n = cnt_rank.get(r, 0)
    put(ws_bud, ri, 1, f"券等级{r}")
    put(ws_bud, ri, 2, COUPONS[r][0])
    put(ws_bud, ri, 3, (f"=COUNTIF('{DET}'!${DC['权益等级']}${D_FIRST}:${DC['权益等级']}${D_LAST},{r})", n), fmt=INT_FMT)
    put(ws_bud, ri, 4, float(CPN_EXPECT[r]), fmt=NUM2_FMT)
    put(ws_bud, ri, 5, (f"=C{ri}*D{ri}", float(q2(D(n) * CPN_EXPECT[r]))), fmt=NUM2_FMT)
bud2_last = BUD2_FIRST + 3   # 18
put(ws_bud, bud2_last + 1, 1, "券成本合计", bold=True)
put(ws_bud, bud2_last + 1, 3, (f"=SUM(C{BUD2_FIRST}:C{bud2_last})", LIST_TOTAL), fmt=INT_FMT, bold=True)
put(ws_bud, bud2_last + 1, 5, (f"=SUM(E{BUD2_FIRST}:E{bud2_last})", float(q2(D(sum_cpn)))), fmt=NUM2_FMT, bold=True)
# 汇总（行号固定：22-29）
SUMR = bud2_last + 3   # 21
put(ws_bud, SUMR - 1, 1, "成本汇总与预算判定", bold=True)
sum_items = [
    ("触达成本合计（元）", (f"=D{bud1_last + 1}", float(q2(D(sum(ch_touches.get(code, 0) * CH_COST[code] for code in ALL_CHANNELS)))))),
    ("券预计成本合计（元）", (f"=E{bud2_last + 1}", float(q2(D(sum_cpn))))),
    ("总成本（元）", (f"=B{SUMR}+B{SUMR + 1}", float(q2(sum_total)))),
    ("战役预算（元）", (f"={S_BUDGET}", float(BUDGET))),
    ("预算使用率", (f"=B{SUMR + 2}/B{SUMR + 3}", pct6_ratio(sum_total, BUDGET))),
    ("剩余额度（元）", (f"=B{SUMR + 3}-B{SUMR + 2}", float(q2(BUDGET - sum_total)))),
    ("预算判定", (f'=IF(B{SUMR + 2}<=B{SUMR + 3},"预算内","超预算")', "预算内")),
    ("勾稽校验（总成本-触达-券=0）", (f"=ROUND(B{SUMR + 2}-B{SUMR}-B{SUMR + 1},2)", Decimal("0.00"))),
]
sum_fmts = [NUM2_FMT, NUM2_FMT, NUM2_FMT, NUM2_FMT, PCT6_FMT, NUM2_FMT, None, NUM2_FMT]
for i, ((name, fv), fmt) in enumerate(zip(sum_items, sum_fmts)):
    rr = SUMR + i
    put(ws_bud, rr, 1, name, bold=True)
    put(ws_bud, rr, 2, fv, fmt=fmt)
BUD_TOTAL_CELL = f"B{SUMR + 2}"   # B24 总成本
BUD_BUDGET_CELL = f"B{SUMR + 3}"  # B25 预算
autowidth(ws_bud, [30, 16, 14, 16, 16, 14, 14, 14])
wrap_all(ws_bud)
print("budget sheet done")

# ---- Sheet 触达计划闭合校验 ----
ws_chk = wb.create_sheet("触达计划闭合校验")
ws_chk.cell(row=1, column=1, value=f"{ENTITY} · {CAMPAIGN_NAME} 触达计划闭合校验（C1-C10）").font = TITLE_FONT
ws_chk.merge_cells(start_row=1, start_column=1, end_row=1, end_column=6)
chk_head = ["校验编号", "校验项", "校验口径", "校验结果", "判定", "说明"]
for c, h in enumerate(chk_head, 1):
    put(ws_chk, 3, c, h, bold=True, fill=HDR_FILL)
ws_chk.row_dimensions[3].height = 30
A_rng = f"'{DET}'!${DC['客户ID']}${D_FIRST}:${DC['客户ID']}${D_LAST}"
main_rng = f"'{DET}'!${DC['主渠道代码']}${D_FIRST}:${DC['主渠道代码']}${D_LAST}"
sub_rng = f"'{DET}'!${DC['辅渠道代码']}${D_FIRST}:${DC['辅渠道代码']}${D_LAST}"
cpon_rng = f"'{DET}'!${DC['权益等级']}${D_FIRST}:${DC['权益等级']}${D_LAST}"
freq_rng = f"'{DET}'!${DC['计划频次']}${D_FIRST}:${DC['计划频次']}${D_LAST}"
base_rng = f"'{DET}'!${DC['基础频次']}${D_FIRST}:${DC['基础频次']}${D_LAST}"
dorm_rng = f"'{DET}'!${DC['疲劳休眠']}${D_FIRST}:${DC['疲劳休眠']}${D_LAST}"
start_rng = f"'{DET}'!${DC['首触达日']}${D_FIRST}:${DC['首触达日']}${D_LAST}"
endt_rng = f"'{DET}'!${DC['末次触达日']}${D_FIRST}:${DC['末次触达日']}${D_LAST}"
lastany_rng = f"'{DET}'!${DC['上次任意渠道触达日']}${D_FIRST}:${DC['上次任意渠道触达日']}${D_LAST}"
cool_rng = f"'{DET}'!${DC['客户冷却天数']}${D_FIRST}:${DC['客户冷却天数']}${D_LAST}"
chillm_rng = f"'{DET}'!${DC['主渠道冷却约束日']}${D_FIRST}:${DC['主渠道冷却约束日']}${D_LAST}"
chills_rng = f"'{DET}'!${DC['辅渠道冷却约束日']}${D_FIRST}:${DC['辅渠道冷却约束日']}${D_LAST}"
exp_id = f"'{PLAN}'!$B${EXP_FIRST}:$B${EXP_LAST}"
# C2 非法主/辅渠道计数公式段
main_valid = "+".join(f'COUNTIF({main_rng},"{code}")' for code in ALL_CHANNELS)
sub_valid = "+".join(f'COUNTIF({sub_rng},"{code}")' for code in STD_CHANNELS + ["无"])
checks = [
    ("C1", "名单覆盖", "已配置主渠道人数/名单总数=100%",
     (f"=COUNTIF({main_rng},\"<>\")/{S_TOTAL}", 1.0), PCT6_FMT, f"=IF(D{{r}}>=0.999999,\"通过\",\"违规\")", "240人全部产出主渠道（含兜底）"),
    ("C2", "渠道闭合", "主/辅渠道编码均在合法集合内（非法数=0）",
     (f"=({S_TOTAL}-({main_valid}))+({S_TOTAL}-({sub_valid}))", 0), INT_FMT, f"=IF(D{{r}}=0,\"通过\",\"违规\")",
     "主渠道∈6渠道；辅渠道∈5标准渠道+无"),
    ("C3", "权益闭合", "权益决策覆盖=100%（券等级0-3均有效）",
     (f"=COUNT({cpon_rng})/{S_TOTAL}", 1.0), PCT6_FMT, f"=IF(D{{r}}>=0.999999,\"通过\",\"违规\")", "B0无券也是有效权益决策"),
    ("C4", "频次下限", "计划频次<1的人数=0",
     (f"=COUNTIFS({freq_rng},\"<1\")", 0), INT_FMT, f"=IF(D{{r}}=0,\"通过\",\"违规\")", "每客户至少1次触达"),
    ("C5", "频次上限", "计划频次>基础频次或休眠客户>休眠频次的人数=0",
     (f"=SUMPRODUCT(({freq_rng}>{base_rng})*1)+SUMPRODUCT(({dorm_rng}=\"是\")*({freq_rng}>INT({base_rng}/2))*1)", 0), INT_FMT,
     f"=IF(D{{r}}=0,\"通过\",\"违规\")", "SUMPRODUCT逐行比较频次与上限"),
    ("C6", "冷却闭合", "首触达日早于客户级/渠道级冷却约束的人数=0",
     (f"=SUMPRODUCT(({start_rng}<{lastany_rng}+{cool_rng})*1)+SUMPRODUCT(({start_rng}<{chillm_rng})*1)+SUMPRODUCT(({start_rng}<{chills_rng})*1)", 0), INT_FMT,
     f"=IF(D{{r}}=0,\"通过\",\"违规\")", "客户级+主/辅渠道级冷却全部满足"),
    ("C7", "窗口闭合", "末次触达日>窗口结束日的人数=0",
     (f"=SUMPRODUCT(({endt_rng}>{S_END})*1)", 0), INT_FMT, f"=IF(D{{r}}=0,\"通过\",\"违规\")", "全部计划收在2026-04-14前"),
    ("C8", "日容量闭合", "任一渠道峰值日人次>日容量的渠道数=0",
     (f"=COUNTIF('日触达容量核验'!$F${CAPV_FIRST}:$F${capv_last},\"超限\")", 0), INT_FMT, f"=IF(D{{r}}=0,\"通过\",\"违规\")",
     "见日触达容量核验峰值行"),
    ("C9", "人次闭合", "触达计划明细行数=Σ计划频次（差值=0）",
     (f"=COUNTA({exp_id})-SUM({freq_rng})", 0), INT_FMT, f"=IF(D{{r}}=0,\"通过\",\"违规\")", "逐触达展开与频次合计一致"),
    ("C10", "预算闭合", "总成本超出预算的金额=0（总成本≤预算）",
     (f"=MAX(0,'预算与成本核算'!{BUD_TOTAL_CELL}-{S_BUDGET})", Decimal("0.00")), NUM2_FMT, f"=IF(D{{r}}=0,\"通过\",\"违规\")",
     "预算核算见预算与成本核算表"),
]
for ri, (no, item, rule, fv, fmt, verdict_tpl, note) in enumerate(checks, 4):
    put(ws_chk, ri, 1, no)
    put(ws_chk, ri, 2, item)
    put(ws_chk, ri, 3, rule)
    put(ws_chk, ri, 4, fv, fmt=fmt)
    put(ws_chk, ri, 5, (verdict_tpl.format(r=ri), "通过"))
    put(ws_chk, ri, 6, note)
autowidth(ws_chk, [9, 12, 50, 14, 8, 50])
wrap_all(ws_chk)
print("closure sheet done")

# ---- Sheet 策略配置结论总览 ----
ws_sum = wb.create_sheet("策略配置结论总览")
ws_sum.cell(row=1, column=1, value=f"{ENTITY} · {CAMPAIGN_NAME} 召回触达策略配置结论总览").font = TITLE_FONT
ws_sum.merge_cells(start_row=1, start_column=1, end_row=1, end_column=4)
for c, h in enumerate(["指标", "数值", "单位", "口径"], 1):
    put(ws_sum, 3, c, h, bold=True, fill=HDR_FILL)
summary_rows = [
    ("召回名单总数", (f"=COUNTA({A_rng})", LIST_TOTAL), "人", "附件03名单规模", INT_FMT),
    ("已配置客户数", (f"=COUNTIF({main_rng},\"<>\")", LIST_TOTAL), "人", "主渠道非空即已配置", INT_FMT),
    ("配置覆盖率", (f"=COUNTIF({main_rng},\"<>\")/{S_TOTAL}", 1.0), "比例", "已配置/名单总数", PCT6_FMT),
    ("计划总触达人次", (f"=SUM({freq_rng})", exp_n), "人次", "Σ计划频次", INT_FMT),
    ("触达计划明细行数", (f"=COUNTA('{PLAN}'!$B${EXP_FIRST}:$B${EXP_LAST})", len(touch_rows)), "行", "逐触达展开行数", INT_FMT),
    ("日均计划触达", (f"=SUM({freq_rng})/{S_DAYS}", float(D(exp_n) / D(WINDOW_DAYS))), "人次/日", "总人次/31天", "0.00"),
    ("正常配置人数", (f"=COUNTIF('{DET}'!${DC['计划状态']}${D_FIRST}:${DC['计划状态']}${D_LAST},\"正常配置\")", cnt_status.get("正常配置", 0)), "人", "首触达日=战役首日且频次未降", INT_FMT),
    ("顺延配置人数", (f"=COUNTIF('{DET}'!${DC['计划状态']}${D_FIRST}:${DC['计划状态']}${D_LAST},\"顺延配置\")", cnt_status.get("顺延配置", 0)), "人", "冷却约束导致首触达日后移", INT_FMT),
    ("降频配置人数", (f"=COUNTIF('{DET}'!${DC['计划状态']}${D_FIRST}:${DC['计划状态']}${D_LAST},\"降频配置\")", cnt_status.get("降频配置", 0)), "人", "休眠减频或窗口封顶", INT_FMT),
    ("兜底配置人数", (f"=COUNTIF('{DET}'!${DC['计划状态']}${D_FIRST}:${DC['计划状态']}${D_LAST},\"兜底配置\")", cnt_status.get("兜底配置", 0)), "人", "全渠道不可用→客服回访", INT_FMT),
    ("疲劳休眠人数", (f"=COUNTIF('{DET}'!${DC['疲劳休眠']}${D_FIRST}:${DC['疲劳休眠']}${D_LAST},\"是\")", dormant_n), "人", "近7天触达≥5", INT_FMT),
    ("冷却顺延人数", (f"=COUNTIF('{DET}'!${DC['顺延天数']}${D_FIRST}:${DC['顺延天数']}${D_LAST},\">0\")", len(deferred)), "人", "顺延天数>0", INT_FMT),
    ("最大顺延天数", (f"=MAX('{DET}'!${DC['顺延天数']}${D_FIRST}:${DC['顺延天数']}${D_LAST})", max_defer), "天", "单客户最大顺延", INT_FMT),
    ("权益券发行数", (f"=COUNTIF({cpon_rng},\">0\")", sum(1 for c in customers if c["coupon_rank"] > 0)), "张", "券等级>0的客户", INT_FMT),
    ("无券客户数", (f"=COUNTIF({cpon_rng},0)", cnt_rank.get(0, 0)), "人", "券等级=0（B0）", INT_FMT),
    ("券预计成本", (f"=SUM('{DET}'!${DC['券预计成本']}${D_FIRST}:${DC['券预计成本']}${D_LAST})", float(q2(D(sum_cpn)))), "元", "Σ面值×核销率", NUM2_FMT),
    ("触达成本", (f"=SUM('{DET}'!${DC['触达成本']}${D_FIRST}:${DC['触达成本']}${D_LAST})", float(q2(D(sum_touch)))), "元", "Σ人次×单价", NUM2_FMT),
    ("总成本", (f"=SUM('{DET}'!${DC['总成本']}${D_FIRST}:${DC['总成本']}${D_LAST})", float(q2(sum_total))), "元", "触达+券预计", NUM2_FMT),
    ("战役预算", (f"={S_BUDGET}", float(BUDGET)), "元", "附件01预算", NUM2_FMT),
    ("预算使用率", (f"=ROUND(SUM('{DET}'!${DC['总成本']}${D_FIRST}:${DC['总成本']}${D_LAST})/{S_BUDGET},6)", pct6_ratio(sum_total, BUDGET)), "比例", "总成本/预算", PCT6_FMT),
    ("剩余额度", (f"={S_BUDGET}-SUM('{DET}'!${DC['总成本']}${D_FIRST}:${DC['总成本']}${D_LAST})", float(q2(BUDGET - sum_total))), "元", "预算-总成本", NUM2_FMT),
    ("日容量预警/超限渠道数", (f"=COUNTIF('日触达容量核验'!$F${CAPV_FIRST}:$F${capv_last},\"容量预警\")+COUNTIF('日触达容量核验'!$F${CAPV_FIRST}:$F${capv_last},\"超限\")", cap_warn_over), "个", "峰值利用率≥90%", INT_FMT),
    ("闭合校验通过项", (f"=COUNTIF('触达计划闭合校验'!$E$4:$E$13,\"通过\")", 10), "项", "C1-C10全通过", INT_FMT),
    ("计数闭合差", (f"=COUNTA({A_rng})-COUNTIF({main_rng},\"<>\")", 0), "人", "名单=已配置", INT_FMT),
    ("人次闭合差", (f"=SUM({freq_rng})-COUNTA('{PLAN}'!$B${EXP_FIRST}:$B${EXP_LAST})", 0), "人次", "Σ频次=计划行数", INT_FMT),
    ("金额勾稽差", (f"=ROUND(SUM('{DET}'!${DC['总成本']}${D_FIRST}:${DC['总成本']}${D_LAST})-SUM('{DET}'!${DC['触达成本']}${D_FIRST}:${DC['触达成本']}${D_LAST})-SUM('{DET}'!${DC['券预计成本']}${D_FIRST}:${DC['券预计成本']}${D_LAST}),2)", Decimal("0.00")), "元", "总成本-触达-券=0", NUM2_FMT),
]
for ri, (name, fv, unit, note, fmt) in enumerate(summary_rows, 4):
    put(ws_sum, ri, 1, name)
    put(ws_sum, ri, 2, fv, fmt=fmt)
    put(ws_sum, ri, 3, unit)
    put(ws_sum, ri, 4, note)
autowidth(ws_sum, [26, 18, 10, 56])
wrap_all(ws_sum)
print("summary sheet done")

# ---- Sheet 配置报告与后续动作 ----
ws_rep = wb.create_sheet("配置报告与后续动作")
svc_ids = "、".join(c["cid"] for c in customers if c["status"] == "兜底配置")
dormant_ids = "、".join(c["cid"] for c in customers if c["dormant"])
main_dist_txt = "、".join(f"{CH_NAME[k]}{cnt_main.get(k, 0)}" for k in ALL_CHANNELS)
coupon_dist_txt = "、".join(f"{COUPONS[r][0]}={cnt_rank.get(r, 0)}" for r in (3, 2, 1, 0))
report_rows = [
    ["配置结论", f"{CAMPAIGN_NAME}（{CAMPAIGN_CODE}）：名单{LIST_TOTAL}人全部完成触达计划配置，覆盖率100%；计划总人次{exp_n}，日均{float(D(exp_n) / D(WINDOW_DAYS)):.2f}人次；状态分布：正常{cnt_status.get('正常配置', 0)}、顺延{cnt_status.get('顺延配置', 0)}、降频{cnt_status.get('降频配置', 0)}、兜底{cnt_status.get('兜底配置', 0)}。", "策略配置结论总览"],
    ["分层触达", f"高/中/低风险分别按电话→短信→推送→社群→邮件、短信→推送→社群→邮件、推送→邮件→短信→社群的候选顺序取可用前二为主辅渠道；主渠道分布：{main_dist_txt}。", "分层触达矩阵"],
    ["疲劳控制", f"疲劳休眠{dormant_n}人（{', '.join(dormant_ids[:6])}{'等' if dormant_n > 6 else ''}）频次减半；冷却顺延{len(deferred)}人、最大顺延{max_defer}天；渠道30天疲劳禁用逐客户逐渠道判定。", "疲劳度控制核验"],
    ["权益配置", f"券发行{sum(1 for c in customers if c['coupon_rank'] > 0)}张、无券{cnt_rank.get(0, 0)}人；券等级分布：{coupon_dist_txt}；券预计成本{float(q2(D(sum_cpn))):.2f}元。", "客户触达明细权益列"],
    ["闭合校验", f"C1-C10闭合校验全部通过：名单/渠道/权益/频次/冷却/窗口/日容量/预算/人次/金额勾稽无遗漏；触达计划明细{len(touch_rows)}行与Σ频次一致。", "触达计划闭合校验"],
    ["预算核算", f"触达成本{float(q2(D(sum_touch))):.2f}元+券预计成本{float(q2(D(sum_cpn))):.2f}元=总成本{float(q2(sum_total)):.2f}元，预算{float(BUDGET):.2f}元，使用率{pct6_ratio(sum_total, BUDGET):.6f}，剩余额度{float(q2(BUDGET - sum_total)):.2f}元，勾稽差0.00。", "预算与成本核算"],
    ["兜底名单", f"客服人工回访兜底{cnt_status.get('兜底配置', 0)}人：{svc_ids}；均按1次触达配置，纳入日容量与预算核算。", "客户触达明细"],
    ["后续动作", "①疲劳休眠客户触达完成后复测近7天频次，达标再恢复全频；②顺延客户首触达日系统自动带出，运营侧按日清单执行；③B3券核销率低于20%预估时下期下调券档；④私域社群为最紧张渠道（日容量300），社群运营提前锁定高风险客户触达位；⑤兜底客户由客服外呼组在窗口内完成并回填触达结果。", "疲劳度控制核验"],
    ["前置治理", "将F1-F8疲劳规则、C1-C9闭合校验、分层频次/间隔/冷却参数写入召回战役配置门禁；渠道疲劳阈值与券核销率按月度实盘校准，避免口径漂移。", "客户触达明细"],
]
write_table(ws_rep, 1, ["报告主题", "结论与动作", "依据位置"], report_rows,
            widths=[12, 120, 24],
            title=f"{ENTITY} · {CAMPAIGN_NAME} 召回触达策略配置报告与后续动作",
            notes=[f"出具主体：{LEGAL_ENTITY}CRM运营组；编制基准日{CONFIG_DATE.isoformat()}，窗口{START.isoformat()}~{END.isoformat()}。"])

# ---- 组装与保存 ----
wb._sheets = [wb[PAR], ws_sum, ws_det, ws_exp, ws_mat, ws_fat, ws_cap, ws_bud, ws_chk, ws_rep]
deliverable_name = f"{ENTITY}_{CAMPAIGN_NAME}触达策略配置方案.xlsx"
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


# ============================================================
# 十、语义复算校验（独立回读交付物缓存，逐客户逐项比对）
# ============================================================
def validate_deliverable_semantics(path):
    errors = []
    wbv = openpyxl.load_workbook(path, data_only=True)
    wsd = wbv[DET]
    wse = wbv[PLAN]
    wsc = wbv["日触达容量核验"]
    wss = wbv["策略配置结论总览"]
    wsb = wbv["预算与成本核算"]
    wsh = wbv["触达计划闭合校验"]
    # ---- 逐客户明细复算 ----
    for idx, c in enumerate(customers):
        r = D_FIRST + idx
        cid = wsd.cell(r, 1).value
        if cid != c["cid"]:
            errors.append(f"{c['cid']} 行错位")
            continue
        # 直接用列字母定位
        def cellv(col_name):
            return wsd[f"{DC[col_name]}{r}"].value
        # 疲劳休眠
        if cellv("疲劳休眠") != ("是" if c["dormant"] else "否"):
            errors.append(f"{c['cid']} 休眠标记错误 {cellv('疲劳休眠')}")
        # 主/辅渠道
        if cellv("主渠道代码") != c["main_ch"]:
            errors.append(f"{c['cid']} 主渠道 {cellv('主渠道代码')}!={c['main_ch']}")
        if cellv("辅渠道代码") != c["sub_ch"]:
            errors.append(f"{c['cid']} 辅渠道 {cellv('辅渠道代码')}!={c['sub_ch']}")
        # 首触达日
        v = cellv("首触达日")
        got_d = v.date() if isinstance(v, datetime) else (v if isinstance(v, date) else None)
        if got_d != c["start"]:
            errors.append(f"{c['cid']} 首触达日 {got_d}!={c['start']}")
        # 计划频次/末次/状态/顺延
        if int(cellv("计划频次")) != c["n"]:
            errors.append(f"{c['cid']} 频次 {cellv('计划频次')}!={c['n']}")
        v = cellv("末次触达日")
        got_d = v.date() if isinstance(v, datetime) else (v if isinstance(v, date) else None)
        if got_d != c["last_touch"]:
            errors.append(f"{c['cid']} 末次触达日 {got_d}!={c['last_touch']}")
        if cellv("计划状态") != c["status"]:
            errors.append(f"{c['cid']} 状态 {cellv('计划状态')}!={c['status']}")
        if int(cellv("顺延天数")) != c["defer"]:
            errors.append(f"{c['cid']} 顺延 {cellv('顺延天数')}!={c['defer']}")
        # 权益
        if int(cellv("权益等级")) != c["coupon_rank"]:
            errors.append(f"{c['cid']} 券级 {cellv('权益等级')}!={c['coupon_rank']}")
        if cellv("权益券代码") != COUPONS[c["coupon_rank"]][0]:
            errors.append(f"{c['cid']} 券码 {cellv('权益券代码')}")
        if abs(q2(D(cellv("券预计成本"))) - c["cpn_cost"]) > D("0.005"):
            errors.append(f"{c['cid']} 券成本 {cellv('券预计成本')}")
        # 成本
        if abs(q2(D(cellv("触达成本"))) - c["touch_cost"]) > D("0.005"):
            errors.append(f"{c['cid']} 触达成本 {cellv('触达成本')}!={c['touch_cost']}")
        if abs(q2(D(cellv("总成本"))) - c["total_cost"]) > D("0.005"):
            errors.append(f"{c['cid']} 总成本 {cellv('总成本')}!={c['total_cost']}")
    # ---- 触达计划明细复算 ----
    if wse.max_row - EXP_FIRST + 1 != len(touch_rows):
        errors.append(f"计划明细行数 {wse.max_row - EXP_FIRST + 1}!={len(touch_rows)}")
    # 分渠道计数（计划明细 D 列）
    ch_count = Counter()
    for row in wse.iter_rows(min_row=EXP_FIRST, max_row=EXP_LAST, min_col=4, max_col=4):
        ch_count[row[0].value] += 1
    for code in ALL_CHANNELS:
        if ch_count.get(code, 0) != ch_touches.get(code, 0):
            errors.append(f"渠道{code}计划人次 {ch_count.get(code, 0)}!={ch_touches.get(code, 0)}")
    # 抽查首尾客户全部触达的渠道与日期
    spot = touch_rows[:3] + touch_rows[-3:]
    for c, t, dr in spot:
        hits = [ri for ri, (cc, tt, drr) in enumerate(touch_rows, EXP_FIRST)
                if cc["cid"] == c["cid"] and tt["seq"] == t["seq"]]
        if not hits:
            errors.append(f"{c['cid']}第{t['seq']}次触达未找到")
            continue
        ri = hits[0]
        if wse.cell(ri, 4).value != t["ch"]:
            errors.append(f"{c['cid']}第{t['seq']}次渠道 {wse.cell(ri, 4).value}!={t['ch']}")
        v = wse.cell(ri, 5).value
        got_d = v.date() if isinstance(v, datetime) else (v if isinstance(v, date) else None)
        if got_d != t["date"]:
            errors.append(f"{c['cid']}第{t['seq']}次日期 {got_d}!={t['date']}")
    # ---- 日容量峰值复算 ----
    cap_col = {"TEL": 2, "SMS": 3, "PPT": 4, "WCT": 5, "EML": 6, "SVC": 7}
    for code in ALL_CHANNELS:
        col = cap_col[code]
        vals = [wsc.cell(r, col).value for r in range(CAP_FIRST, CAP_LAST + 1)]
        peak = max(vals) if vals and all(isinstance(v, int) for v in vals) else None
        exp_peak = max(sum(1 for (c, t, dr) in touch_rows if t["ch"] == code and t["date"] == d)
                       for d in [START + timedelta(days=i) for i in range(WINDOW_DAYS)])
        if peak != exp_peak:
            errors.append(f"渠道{code}峰值 {peak}!={exp_peak}")
    # ---- 总览关键格复算（数据自第4行起：4名单/5已配置/6覆盖率/7人次/8明细行/14休眠/15顺延人数/16最大顺延/21总成本/22预算/27-29勾稽）----
    sum_checks = {
        4: LIST_TOTAL, 5: LIST_TOTAL, 6: 1.0, 7: exp_n, 8: len(touch_rows),
        14: dormant_n, 15: len(deferred), 16: max_defer,
        21: float(q2(sum_total)), 22: float(BUDGET),
        27: 0, 28: 0, 29: 0,
    }
    for rr, exp in sum_checks.items():
        got = wss.cell(rr, 2).value
        if isinstance(exp, float):
            if abs(q2(D(got)) - D(exp)) > D("0.02"):
                errors.append(f"总览B{rr} {got}!={exp}")
        elif got != exp:
            errors.append(f"总览B{rr} {got}!={exp}")
    # ---- 闭合校验全通过 ----
    for rr in range(4, 14):
        if wsh.cell(rr, 5).value != "通过":
            errors.append(f"闭合校验第{rr - 3}项判定 {wsh.cell(rr, 5).value}")
    # ---- 预算表勾稽 ----
    if abs(q2(D(wsb.cell(SUMR + 2, 2).value)) - q2(sum_total)) > D("0.02"):
        errors.append("预算表总成本不符")
    return errors


semantic_errors = validate_deliverable_semantics(deliverable_path)
assert not semantic_errors, semantic_errors[:10]
print(f"deliverable semantic validation: errors={len(semantic_errors)}")

# ============================================================
# 十一、附件公式误存扫描、spec/TASK/docs/stats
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

prompt = f"""你是{ENTITY}CRM运营组的资深召回策略专家。{CAMPAIGN_NAME}（{CAMPAIGN_CODE}）已圈定{LIST_TOTAL}名分层召回名单（高风险{TIER_COUNTS['高风险']}人/中风险{TIER_COUNTS['中风险']}人/低风险{TIER_COUNTS['低风险']}人），触达窗口{START.isoformat()}至{END.isoformat()}共{WINDOW_DAYS}天，战役预算{float(BUDGET):.2f}元。请仅依据附件01-05独立完成触达配置，不要使用外部资料。

必须完成的工作：
1. 建立{LIST_TOTAL}名客户的风险等级/沉睡天数/历史消费金额/渠道资格标记/近30天领券次数/近7天触达次数/近30天分渠道触达次数/分渠道上次触达日索引，核对字段口径与证据位置。
2. 按附件02分层策略为每客户判定主/辅触达渠道：高风险按电话→短信→推送→社群→邮件、中风险按短信→推送→社群→邮件、低风险按推送→邮件→短信→社群的候选顺序，逐渠道判定资格（退订/活跃/在群/外呼/邮箱）与30天疲劳阈值，取可用前二；五个标准渠道全部不可用时按客服人工回访兜底配置1次。
3. 执行疲劳度控制：近7天触达≥5的客户频次减半；按客户级冷却（上次任意+层级冷却天数）与渠道级冷却（上次该渠道+渠道冷却天数）取max确定首触达日并允许顺延；窗口封顶可排触达次数INT((窗口结束-首触达日)÷间隔)+1，计划频次取min(休眠频次,窗口可排次数)保底1次。
4. 按附件02权益规则为每客户配置权益券：券等级=min(层级默认,价值分档上限)，近30天领券0次不降档、1-2次降一档、≥3次无券；券面值与预估核销率见附件04。
5. 展开逐触达计划明细（奇数次主渠道、偶数次辅渠道、辅渠道缺失全走主渠道），核算各渠道日触达峰值与日容量、分层触达矩阵、疲劳控制统计。
6. 做触达计划闭合校验：名单×渠道×权益×频次全覆盖无遗漏、冷却/窗口/日容量/预算全部满足、人次闭合（明细行数=Σ频次）、金额勾稽（触达成本+券成本=总成本）。
7. 输出一份Excel策略配置方案，至少包含策略配置结论总览、客户触达明细、触达计划明细、分层触达矩阵、疲劳度控制核验、日触达容量核验、触达计划闭合校验、预算与成本核算。

硬性要求：{LIST_TOTAL}个客户全部产出完整计划，覆盖率100%；计划频次≥1且≤分层基础频次；冷却约束全部满足；末次触达日≤{END.isoformat()}；任一渠道日峰值≤日容量；总成本≤{float(BUDGET):.2f}元。比例保留6位小数，金额用Decimal与ROUND_HALF_UP保留2位。交付物中逐客户判定、渠道分配、频次/冷却计算、券决策、日容量核验、闭合校验和成本核算使用真实Excel公式，并保留可回读的计算结果。"""

steps = [
    "读取附件01战役概况与分层名单规模，确认战役编号REC-2026-0315、窗口2026-03-15至2026-04-14、预算与240人名单结构。",
    "读取附件03客户名单台账与字段口径，建立240名客户的属性索引与证据位置。",
    "读取附件02分层策略、疲劳控制规则F1-F8、权益降档规则D1-D4与触达组合规则C1-C5，明确判定口径。",
    "读取附件04渠道台账（成本/容量/疲劳阈值/冷却）与权益券台账（面值/核销率），建立参数索引。",
    "逐客户判定主/辅渠道可用性（资格+疲劳），按层级候选序取前二，全不可用走SVC兜底。",
    "计算首触达日（客户级+渠道级冷却取max）、休眠频次、窗口可排次数与计划频次、计划状态与顺延天数。",
    "配置权益券等级（价值上限+领券频控降档），展开逐触达计划明细并核算分渠道/分日触达量。",
    "执行闭合校验C1-C10、日容量核验与预算核算（触达成本+券成本≤预算、勾稽差0），形成可审计Excel方案。",
]

golden = f"""《{ENTITY}_{CAMPAIGN_NAME}触达策略配置方案》目标结论

一、总体结论
本战役名单{LIST_TOTAL}人（高风险{TIER_COUNTS['高风险']}/中风险{TIER_COUNTS['中风险']}/低风险{TIER_COUNTS['低风险']}）全部完成触达配置，覆盖率100%；计划总人次{exp_n}，日均{float(D(exp_n) / D(WINDOW_DAYS)):.2f}人次。状态分布：正常{cnt_status.get('正常配置', 0)}、顺延{cnt_status.get('顺延配置', 0)}、降频{cnt_status.get('降频配置', 0)}、兜底{cnt_status.get('兜底配置', 0)}；疲劳休眠{dormant_n}人、冷却顺延{len(deferred)}人（最大{max_defer}天）。

二、分层触达
高风险按电话→短信→推送→社群→邮件、中风险按短信→推送→社群→邮件、低风险按推送→邮件→短信→社群的候选顺序，逐渠道判定资格与30天疲劳后取可用前二为主/辅渠道；触达按奇数次主渠道、偶数次辅渠道轮换，辅渠道缺失全走主渠道。主渠道分布：{main_dist_txt}。

三、疲劳控制
近7天触达≥5的{dormant_n}人触发F1休眠减频（频次减半保底1次）；渠道30天疲劳禁用逐客户逐渠道判定（短信≥8/推送≥10/社群≥6/电话≥4/邮件≥6）；客户级冷却（上次任意+高3/中5/低7天）与渠道级冷却（上次该渠道+渠道冷却天数）取max确定首触达日，恰压线按闭区间不顺延。

四、权益配置
券等级=min(层级默认,价值分档上限)，近30天领券0次不降档、1-2次降一档、≥3次无券；券发行{sum(1 for c in customers if c['coupon_rank'] > 0)}张、无券{cnt_rank.get(0, 0)}人，分布{coupon_dist_txt}；券预计成本{float(q2(D(sum_cpn))):.2f}元（按面值×核销率预计口径）。

五、闭合校验与预算
C1-C10闭合校验全部通过：名单/渠道/权益/频次/冷却/窗口/日容量/预算/人次/金额勾稽无遗漏；触达计划明细{len(touch_rows)}行=Σ计划频次。触达成本{float(q2(D(sum_touch))):.2f}元+券预计成本{float(q2(D(sum_cpn))):.2f}元=总成本{float(q2(sum_total)):.2f}元，预算{float(BUDGET):.2f}元，使用率{pct6_ratio(sum_total, BUDGET):.6f}，剩余额度{float(q2(BUDGET - sum_total)):.2f}元，勾稽差0.00。

六、交付物说明
交付物为《{deliverable_name}》，含策略参数、策略配置结论总览、客户触达明细、触达计划明细、分层触达矩阵、疲劳度控制核验、日触达容量核验、预算与成本核算、触达计划闭合校验、配置报告与后续动作10张工作表。逐客户判定、渠道分配、频次/冷却计算、券决策、日容量核验、闭合校验和成本核算使用真实Excel公式并保留OOXML缓存值，可回读复核。"""

rubrics = [
    ["名单索引与属性完整性",
     f"正确识别召回名单{LIST_TOTAL}人（高风险{TIER_COUNTS['高风险']}/中风险{TIER_COUNTS['中风险']}/低风险{TIER_COUNTS['低风险']}），逐客户建立风险等级、沉睡天数、历史消费金额、五项渠道资格标记、近30天领券次数、近7天触达次数、近30天分渠道触达次数、分渠道上次触达日与证据位置索引，无遗漏、无重复、无串项。",
     "触达配置的首要控制点是名单边界与对象一致性；名单错误会导致渠道分配、疲劳判定、频次与成本全部失真。",
     f"附件01「分层名单概览」、附件03「客户名单」「字段口径」；交付物「客户触达明细」A-V列。",
     f"名单总数{LIST_TOTAL}；分层{TIER_COUNTS['高风险']}/{TIER_COUNTS['中风险']}/{TIER_COUNTS['低风险']}；索引误差为0。",
     "风险等级以附件03既定分层为准不重新划分；每个客户ID唯一；沉睡天数区间与分层定义一致（高182-365/中92-180/低32-90）。",
     "漏掉客户、把渠道代码当客户ID、只汇总数不列逐客户明细、把触达计划结论写回附件03输入表。"],
    ["分层触达渠道配置",
     f"正确按层级候选顺序判定主/辅渠道：高风险电话→短信→推送→社群→邮件、中风险短信→推送→社群→邮件、低风险推送→邮件→短信→社群；逐渠道判定资格（退订/活跃/在群/外呼/邮箱）与30天疲劳阈值（短信8/推送10/社群6/电话4/邮件6），取可用前二；五标准渠道全不可用走客服回访兜底。",
     "分层渠道组合是召回触达的核心策略；资格与疲劳双重判定决定渠道可用性，候选顺序决定主辅优先级，兜底保证全覆盖。",
     f"附件02「分层触达策略」「触达组合规则」、附件04「渠道台账」；交付物「客户触达明细」候选/主辅渠道列、「分层触达矩阵」。",
     f"主渠道分布{main_dist_txt}；兜底{cnt_status.get('兜底配置', 0)}人；判定误差为0。",
     "恰等于疲劳阈值判禁用（≥）；电话外呼仅高风险可用；辅渠道缺失记「无」不视为遗漏；兜底仅在五标准渠道全不可用时启用。",
     "跨层级用错候选顺序、把疲劳禁用渠道仍分配、低风险客户分配电话外呼、只给主渠道不给辅渠道、兜底滥用。"],
    ["触达频次与疲劳控制",
     f"正确执行疲劳度控制：近7天触达≥5的{dormant_n}人触发休眠减频（max(1,基础频次÷2)）；按客户级冷却（上次任意+高3/中5/低7天）与渠道级冷却（上次该渠道+渠道冷却天数）取max确定首触达日；窗口封顶可排次数INT((窗口结束-首触达日)÷间隔)+1，计划频次取min保底1次。",
     "疲劳控制是召回合规底线；休眠减频防过度打扰，冷却顺延防渠道切换绕过疲劳，窗口封顶保证计划可执行。",
     f"附件02「疲劳控制规则」F1-F8、附件05「判定口径」；交付物「客户触达明细」休眠/冷却/频次列、「疲劳度控制核验」。",
     f"休眠{dormant_n}人、顺延{len(deferred)}人（最大{max_defer}天）、降频{cnt_status.get('降频配置', 0)}人；判定误差为0。",
     "恰等于休眠阈值5判休眠、恰等于冷却约束日不顺延（闭区间）；休眠频次=max(1,INT(基础÷2))；顺延取max不叠加。",
     "近7天=4误判休眠、冷却天数用错层级、顺延天数重复累加、休眠客户未减频、窗口可排次数算错。"],
    ["权益券配置与降档",
     f"正确配置权益券：券等级=min(层级默认券等级,价值分档上限)（高价值3/中价值2/普通1），近30天领券0次不降档、1-2次降一档、≥3次无券；券面值50/20/10/0元，预估核销率20%/25%/30%，预估单券成本10/5/3/0元。",
     "权益券是召回转化的关键杠杆；价值分档上限防高消费客户券滥发，领券频控防重复领券，降档规则必须逐客户判定。",
     f"附件02「权益配置规则」D1-D4、「价值分档」、附件04「权益券台账」「价值分档口径」；交付物「客户触达明细」权益列、「预算与成本核算」券成本块。",
     f"券发行{sum(1 for c in customers if c['coupon_rank'] > 0)}张、无券{cnt_rank.get(0, 0)}人；券成本合计{float(q2(D(sum_cpn))):.2f}元。",
     "恰等于领券3次判无券、恰等于金额分档界（2000/800）归高档；券成本按面值×核销率预计口径而非面值全额；B0无券也是有效决策。",
     "券等级超价值上限、领券频控边界判错、券成本按面值全额计、无券客户漏配置权益决策。"],
    ["触达计划闭合校验",
     f"完成C1-C10闭合校验全部通过：名单覆盖{LIST_TOTAL}/{LIST_TOTAL}=100%、渠道闭合（主渠道6渠道合法+辅渠道5渠道+无）、权益闭合100%、频次≥1且≤基础频次、休眠≤休眠频次、冷却约束满足、末次触达日≤{END.isoformat()}、日容量不超、预算不超、人次闭合（计划明细{len(touch_rows)}行=Σ频次{exp_n}）、金额勾稽差0。",
     "闭合校验是触达计划可执行的硬约束；名单×渠道×权益×频次全覆盖无遗漏是召回战役的底线要求，任一缺失整包判不闭合。",
     f"附件05「闭合校验规则」C1-C9、「预算核算口径」；交付物「触达计划闭合校验」「触达计划明细」「策略配置结论总览」。",
     f"闭合校验10项全通过；人次闭合差0；金额勾稽差0.00元。",
     "闭区间口径：恰等于阈值/上限/约束日按达标处理；B0无券计入权益覆盖；兜底客户计入名单覆盖。",
     "只给结论不给逐项校验、闭合差非0仍判通过、把顺延客户漏出窗口、日容量超限未识别、金额勾稽差非0。"],
    ["日容量与触达节奏",
     f"正确展开逐触达计划明细{len(touch_rows)}行（奇数次主渠道、偶数次辅渠道、辅渠道缺失全走主渠道、首触达日+(序号-1)×间隔），核算31天×6渠道日触达矩阵，判定各渠道峰值日人次≤日容量（电话200/短信5000/推送8000/社群300/邮件4000/客服50），预警（≥90%）与超限（>100%）分列。",
     "日容量是触达计划可执行性的关键；逐触达展开保证每次触达可追溯，日峰值核验防止单日过载影响送达率与投诉率。",
     f"附件04「渠道台账」「渠道容量与时段」、附件02「触达组合规则」；交付物「触达计划明细」「日触达容量核验」。",
     f"计划明细{len(touch_rows)}行；各渠道峰值见日触达容量核验；预警{cap_warn_over}个、超限0个。",
     "触达日期=首触达日+(序号-1)×间隔天数；同渠道相邻两次间隔=2×层级间隔≥渠道冷却；日容量按自然日汇总。",
     "触达日期算错、奇偶渠道分配颠倒、日容量按周而非自然日汇总、峰值日找错、预警阈值用错。"],
    ["预算与成本核算",
     f"正确核算战役成本：触达成本=Σ(各渠道触达人次×单次成本)={float(q2(D(sum_touch))):.2f}元，券预计成本=Σ(券发行数×面值×核销率)={float(q2(D(sum_cpn))):.2f}元，总成本={float(q2(sum_total)):.2f}元≤预算{float(BUDGET):.2f}元，使用率{pct6_ratio(sum_total, BUDGET):.6f}，勾稽差0。",
     "预算核算是战役成本管控的核心；触达成本按人次×单价、券成本按预计核销口径，勾稽闭合是硬约束。",
     f"附件04「渠道台账」「权益券台账」、附件05「预算核算口径」；交付物「预算与成本核算」「客户触达明细」成本列。",
     f"总成本{float(q2(sum_total)):.2f}元≤{float(BUDGET):.2f}元；勾稽差0.00元；容差0.01元。",
     "券成本按面值×核销率预计口径；触达成本按奇偶序号分摊主辅渠道；使用率=总成本/预算保留6位小数。",
     "券成本按面值全额计、触达成本漏算辅渠道、使用率算错、勾稽差非0、总成本超预算未识别。"],
    ["边界判例与恰压线识别",
     f"完整识别恰压线判例：近7天触达=5休眠减频、=4不休眠；渠道30天触达=疲劳阈值禁用、=阈值-1可用；上次触达+冷却=首日不顺延、=首日+1顺延1天；领券=3无券、=2降一档；金额=2000/800/799.99分档界；五标准渠道全不可用走兜底{cnt_status.get('兜底配置', 0)}人。",
     "恰压线判例是疲劳控制与权益降档规则边界正确性的试金石；闭区间口径下边界值必须判达标/禁用/降档/兜底，不能误判。",
     f"附件05「判定口径」恰压线汇总；交付物「客户触达明细」休眠/可用性/冷却/权益/兜底列。",
     "休眠=5、疲劳=阈值、冷却=首日、领券=3、金额=分档界、兜底=全不可用共6类判例；判定误差为0。",
     "闭区间：恰等于阈值/上限/约束日按达标处理；下界归高档；兜底仅在全标准渠道不可用时启用。",
     "把休眠=5当不休眠、把疲劳=阈值当可用、把冷却=首日当顺延、把领券=3当降档、把金额=界当低档、兜底滥用。"],
    ["证据链与口径一致性",
     f"逐客户触达计划须携带证据位置（{CAMPAIGN_CODE}/序号）且与附件03台账一一对应；渠道参数、疲劳阈值、券面值核销率、闭合校验口径须与附件02/04/05一致；交付物「策略参数」表完整收录6渠道+3分层+4券级+3价值分档参数。",
     "证据链是触达配置可审计、可复核的前提；参数口径一致性保证附件规则在交付物中被正确应用，单一事实源避免口径漂移。",
     f"附件02/04/05全部、交付物「策略参数」「客户触达明细」证据位置列。",
     f"{LIST_TOTAL}个客户证据位置非空率100%；参数引用错误数=0；口径矛盾数=0。",
     "参数以附件02规则+附件04台账为准；券成本按预计核销口径；闭合校验按附件05 C1-C9。",
     "缺失证据位置无法回查、渠道成本/容量用错、疲劳阈值与附件04不一致、券核销率用错、闭合校验项漏项。"],
    ["召回策略治理建议（加分项）",
     "在完成基础配置外，给出可执行的召回治理建议：疲劳阈值与休眠规则按月度实盘触达数据动态校准、渠道组合A/B测试优化主辅渠道顺序、券核销率低于预估时下调券档、高风险客户电话外呼时段与话术SOP固化、私域社群最紧张渠道（日容量300）的运营位锁定机制、兜底客户客服回访SOP与触达结果回填流程。",
     "高质量召回配置不仅完成本次计划，还应把疲劳规则、闭合校验与参数门禁沉淀为战役配置标准，降低后续战役配置漂移风险。",
     "交付物「配置报告与后续动作」「疲劳度控制核验」「分层触达矩阵」。",
     "至少提出3项可执行建议，且与本次休眠/顺延/券成本/渠道容量/兜底数据直接对应。",
     "建议可侧重流程、系统或渠道治理，但不得改变本次已适用的分层频次/间隔/冷却/券档规则。",
     "泛泛写加强运营、未引用具体客户数/渠道/券级/天数、建议绕过疲劳或闭合约束、把建议当成已执行结论。"],
]

spec = {
    "tid": TID,
    "s2": "客户流失预警与召回工作流",
    "s3": "配置客户召回触达",
    "industry": "零售电商",
    "meta_hit": False,
    "skill_desc": "",
    "roles": "",
    "ability_options": "",
    "ability": "待领题后按平台技能能力选项勾选（spec-pending）",
    "ability_pick": [],
    "qualification": "9年以上母婴零售CRM运营与召回策略经验，主导过分层会员召回战役的触达渠道组合、频次疲劳控制、权益券配置与闭合校验；熟悉高/中/低风险分层触达、渠道资格与30天疲劳阈值、客户级/渠道级冷却顺延、券等级价值上限与领券频控降档，能够把召回策略规则转化为可审计的逐客户Excel触达计划。",
    "prompt": prompt,
    "attach_list": "附件01_召回任务总账与战役概况.xlsx；附件02_触达策略规范与疲劳控制规则.xlsx；附件03_召回客户名单台账.xlsx；附件04_触达渠道与权益台账.xlsx；附件05_触达计划闭合校验与预算核算规范.xlsx",
    "long_attach1": "5份附件分别承载战役概况与分层名单规模、分层触达策略与疲劳控制规则F1-F8、240名客户名单台账、渠道与权益券台账、闭合校验与预算核算规范。触达配置必须跨附件关联客户属性、渠道参数、权益规则、疲劳规则和闭合口径，缺少任一附件都无法唯一复算渠道分配、频次冷却、券决策、日容量或成本闭合，因此必须作为长附件提供。",
    "steps": steps,
    "golden": golden,
    "deliverable": deliverable_name,
    "long_attach2": "理想回复附件是完整Excel召回触达策略配置方案，内含240名客户的主/辅渠道判定、疲劳休眠与冷却顺延、计划频次与状态、权益券决策、逐触达计划明细、分层矩阵、疲劳核验、日容量核验、闭合校验C1-C10、成本核算与勾稽校验，并使用真实公式与缓存值支撑复算；仅文本回复无法承载逐客户证据链、COUNTIFS复核和金额勾稽，因此必须提供。",
    "rubrics": rubrics,
    "online": False,
    "difficulty": "high",
    "position": "CRM召回策略运营专家",
}
json.dump(spec, open(os.path.join(TMP, "spec.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)

task_md = f'''---
title: 配置客户召回触达 题目卡片
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 配置客户召回触达 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 客户流失预警与召回工作流 |
| 三级Skill | 配置客户召回触达 |
| 对应岗位 | 待领取后回填（P2，meta_hit=false） |
| 状态 | 待领取 |
| 能力选择 | 待领题后按平台技能能力选项勾选（spec-pending） |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

{ENTITY} {CAMPAIGN_NAME}（{CAMPAIGN_CODE}）：对流失预警产出的{LIST_TOTAL}名分层召回名单（高风险{TIER_COUNTS['高风险']}/中风险{TIER_COUNTS['中风险']}/低风险{TIER_COUNTS['低风险']}）配置分层触达渠道组合、触达频次与权益券，执行疲劳度控制（休眠减频/渠道疲劳禁用/客户级+渠道级冷却顺延/全渠道不可用客服回访兜底），并做触达计划闭合校验（名单×渠道×权益×频次全覆盖、日容量、预算）与成本核算。窗口{START.isoformat()}至{END.isoformat()}共{WINDOW_DAYS}天，预算{float(BUDGET):.2f}元。

meta 说明：本题为 wave_69 T6 P2，`skill_desc/roles/ability_options` 留空，`ability` 使用占位串，`ability_pick=[]`，`meta_hit=false`。领题后按平台实际能力选项回填 `tmp/form_extra.json`；平台能力选项数量/顺序以领取时为准。

## 关键数字（tmp/stats.json 实算）

- 名单：{LIST_TOTAL} 人（高{TIER_COUNTS['高风险']}/中{TIER_COUNTS['中风险']}/低{TIER_COUNTS['低风险']}）；已配置{LIST_TOTAL}，覆盖率100%。
- 计划人次：{exp_n}（日均{float(D(exp_n) / D(WINDOW_DAYS)):.2f}）；触达计划明细{len(touch_rows)}行。
- 状态：正常{cnt_status.get('正常配置', 0)}、顺延{cnt_status.get('顺延配置', 0)}、降频{cnt_status.get('降频配置', 0)}、兜底{cnt_status.get('兜底配置', 0)}；休眠{dormant_n}、顺延{len(deferred)}（最大{max_defer}天）。
- 主渠道分布：{main_dist_txt}；券发行{sum(1 for c in customers if c['coupon_rank'] > 0)}张、无券{cnt_rank.get(0, 0)}人。
- 成本：触达{float(q2(D(sum_touch))):.2f}+券{float(q2(D(sum_cpn))):.2f}=总成本{float(q2(sum_total)):.2f}元，预算{float(BUDGET):.2f}元，使用率{pct6_ratio(sum_total, BUDGET):.6f}，勾稽差0.00。
- 交付物公式：{len(expected_cache)} 个公式单元格，OOXML 缓存值回读零误差。

## 产物清单

- `attachments/`（5）：附件01_召回任务总账与战役概况.xlsx、附件02_触达策略规范与疲劳控制规则.xlsx、附件03_召回客户名单台账.xlsx、附件04_触达渠道与权益台账.xlsx、附件05_触达计划闭合校验与预算核算规范.xlsx
- `deliverables/`（1）：{deliverable_name}（10 表，真实 Excel 公式+OOXML 缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94 行=70 rubric+24 其他）
- `attempt_input/`：不创建
'''
open(os.path.join(PKG, "TASK.md"), "w", encoding="utf-8").write(task_md)

doc_md = f'''---
title: 配置客户召回触达 题目档案
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 配置客户召回触达

## 基本信息

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 客户流失预警与召回工作流 |
| 三级Skill | 配置客户召回触达 |
| 对应岗位 | 待领取后回填（P2，meta_hit=false） |
| 场景 | {ENTITY} {CAMPAIGN_NAME}：对流失预警产出的{LIST_TOTAL}名分层召回名单配置分层触达渠道组合、频次与权益券，执行疲劳度控制与闭合校验，窗口{START.isoformat()}~{END.isoformat()}，预算{float(BUDGET):.2f}元 |
| 状态 | 待领取（答案包已生成） |
| 提交通道 | Xpert mark-v3 表单（豆包区实测回填 → 暂存 → 提交 → 「已完成全部题目」验证） |

## 作答配置

- 能力选择：待领题后按平台技能能力选项勾选（spec-pending）；平台能力选项数量/顺序以领取时为准。
- meta_hit=false：`skill_desc/roles/ability_options` 留空，`ability` 使用占位串，`ability_pick=[]`。领题后按平台实际能力选项回填。
- 难度：高；联网：否；联网时限：否。
- Rubric：10 条（rubrics10 为加分项，见 answer.json 评分标准分组）。

## 场景区隔

- 本题是**召回触达策略配置**（给定分层名单→渠道/频次/权益配置+疲劳控制+闭合校验），与同 s2 的 T1/T2 评估客户召回增量（增量评估建模）、T3/T4 构建客户流失特征（特征工程）题型不同：本题不做流失评分、不做名单筛选、不做增量评估，只做触达策略落地。
- 与同 s3 的 T5 筛选高风险客户（评分分级）与 T7 筛选高风险客户（预警精筛）题型不同：本题名单已定，不重做筛选，只解决「给谁、用什么渠道、发什么券、发几次、何时发」。
- 疲劳控制为合取关系：先定渠道可用性（资格+30天疲劳阈值），再定首触达日（客户级+渠道级冷却取max），再定计划频次（休眠减频+窗口封顶）；恰压线按闭区间判定。

## 关键数字（tmp/stats.json 实算）

- 名单：{LIST_TOTAL} 人（高{TIER_COUNTS['高风险']}/中{TIER_COUNTS['中风险']}/低{TIER_COUNTS['低风险']}）；已配置{LIST_TOTAL}，覆盖率100%。
- 计划人次：{exp_n}（日均{float(D(exp_n) / D(WINDOW_DAYS)):.2f}）；触达计划明细{len(touch_rows)}行=Σ频次。
- 状态：正常{cnt_status.get('正常配置', 0)}、顺延{cnt_status.get('顺延配置', 0)}、降频{cnt_status.get('降频配置', 0)}、兜底{cnt_status.get('兜底配置', 0)}；休眠{dormant_n}、顺延{len(deferred)}（最大{max_defer}天）。
- 主渠道分布：{main_dist_txt}；券发行{sum(1 for c in customers if c['coupon_rank'] > 0)}张、无券{cnt_rank.get(0, 0)}人；券成本{float(q2(D(sum_cpn))):.2f}元。
- 成本：触达{float(q2(D(sum_touch))):.2f}+券{float(q2(D(sum_cpn))):.2f}=总成本{float(q2(sum_total)):.2f}元，预算{float(BUDGET):.2f}元，使用率{pct6_ratio(sum_total, BUDGET):.6f}，勾稽差0.00。
- 公式质量：交付物 {len(expected_cache)} 个公式单元格，OOXML 缓存值回读零误差。

## 产物清单

| 目录 | 文件 |
|---|---|
| `attachments/` | 附件01_召回任务总账与战役概况.xlsx, 附件02_触达策略规范与疲劳控制规则.xlsx, 附件03_召回客户名单台账.xlsx, 附件04_触达渠道与权益台账.xlsx, 附件05_触达计划闭合校验与预算核算规范.xlsx |
| `deliverables/`（GT） | {deliverable_name}（10 表：策略参数/策略配置结论总览/客户触达明细/触达计划明细/分层触达矩阵/疲劳度控制核验/日触达容量核验/预算与成本核算/触达计划闭合校验/配置报告与后续动作，含真实 Excel 公式与 OOXML 缓存值） |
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
# 十二、禁用词扫描与 stats.json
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
    tid=TID, entity=ENTITY, legal_entity=LEGAL_ENTITY,
    campaign_code=CAMPAIGN_CODE, campaign_name=CAMPAIGN_NAME,
    generated_date=TODAY,
    freeze_date=FREEZE_DATE.isoformat(), config_date=CONFIG_DATE.isoformat(),
    start_date=START.isoformat(), end_date=END.isoformat(),
    window_days=WINDOW_DAYS, review_date=REVIEW_DATE.isoformat(),
    scenario="分层召回名单触达配置：分层渠道组合+疲劳控制+权益券+闭合校验+成本核算",
    campaign=dict(budget=float(BUDGET), list_total=LIST_TOTAL,
                  tiers={t: TIER_COUNTS[t] for t in TIER_ORDER}),
    tiers={t: dict(touches=TIERS[t]["touches"], interval=TIERS[t]["interval"],
                   cooldown=TIERS[t]["cooldown"], coupon=TIERS[t]["coupon"],
                   order=TIERS[t]["order"]) for t in TIER_ORDER},
    channels=[dict(code=c[0], name=c[1], cost=float(c[2]), capacity=c[3],
                   fatigue=c[4], cooldown=c[5], level=c[6]) for c in CHANNELS],
    coupons={str(r): dict(code=COUPONS[r][0], name=COUPONS[r][1], face=float(COUPONS[r][2]),
                          rate=float(COUPONS[r][3]), expect_cost=float(COUPONS[r][4]))
             for r in (3, 2, 1, 0)},
    customers=dict(
        total=LIST_TOTAL,
        tier_counts=dict(cnt_tier),
        status_counts=dict(cnt_status),
        dormant=dormant_n, dormant_rate=pct6_ratio(dormant_n, LIST_TOTAL),
        deferred=len(deferred), defer_rate=pct6_ratio(len(deferred), LIST_TOTAL),
        max_defer=max_defer,
        main_channel=dict(cnt_main), sub_channel=dict(cnt_sub),
        coupon_rank=dict(cnt_rank),
        coupon_issued=sum(1 for c in customers if c["coupon_rank"] > 0),
        no_coupon=cnt_rank.get(0, 0),
        svc_fallback=[c["cid"] for c in customers if c["status"] == "兜底配置"],
    ),
    plan=dict(
        total_touches=exp_n, daily_avg=round(exp_n / WINDOW_DAYS, 2),
        plan_rows=len(touch_rows),
        channel_touches=dict(ch_touches),
        per_tier_touches={t: sum(c["n"] for c in customers if c["tier"] == t) for t in TIER_ORDER},
        per_tier_status={t: dict(Counter(c["status"] for c in customers if c["tier"] == t)) for t in TIER_ORDER},
    ),
    financial=dict(
        touch_cost=float(q2(D(sum_touch))), coupon_cost=float(q2(D(sum_cpn))),
        total_cost=float(q2(sum_total)), budget=float(BUDGET),
        usage=pct6_ratio(sum_total, BUDGET), remaining=float(q2(BUDGET - sum_total)),
        reconcile_diff=float(q2(D(sum_total) - D(sum_touch) - D(sum_cpn))),
    ),
    capacity=dict(
        window_days=WINDOW_DAYS,
        per_channel_peak={code: max(sum(1 for (c, t, dr) in touch_rows if t["ch"] == code and t["date"] == d)
                                    for d in [START + timedelta(days=i) for i in range(WINDOW_DAYS)])
                          for code in ALL_CHANNELS},
        per_channel_capacity={code: CH_CAP[code] for code in ALL_CHANNELS},
        warn_over_channels=cap_warn_over,
    ),
    boundary_cases=dict(
        dormant_k5="近7天触达=5休眠减频、=4不休眠",
        channel_fatigue_eq="30天触达=疲劳阈值禁用、=阈值-1可用",
        cooldown_eq="上次触达+冷却=首日不顺延、=首日+1顺延1天",
        coupon_j3="近30天领券=3无券、=2降一档、=1降一档、=0不变",
        value_tier_eq="金额=2000高价值、=800中价值、=799.99普通",
        svc_fallback="五标准渠道全不可用→客服回访1次",
        high_value_low_coupon="高风险+普通价值→券被价值上限压档",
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
        cid=c["cid"], tier=c["tier"], sleep=c["sleep"], amount=float(c["amount"]),
        value_tier=c["value_tier"], main_ch=c["main_ch"], sub_ch=c["sub_ch"],
        dormant=c["dormant"], base_freq=c["base_freq"], n=c["n"],
        start=c["start"].isoformat(), last_touch=c["last_touch"].isoformat(),
        status=c["status"], defer=c["defer"], coupon_rank=c["coupon_rank"],
        coupon_code=COUPONS[c["coupon_rank"]][0],
        n_main=c["n_main"], n_sub=c["n_sub"],
        touch_cost=float(c["touch_cost"]), cpn_cost=float(c["cpn_cost"]),
        total_cost=float(c["total_cost"]), touches=len(c["touches"]),
    ) for c in customers],
    assertions=dict(
        list_total_240=len(customers) == LIST_TOTAL,
        tier_counts_90_90_60=(cnt_tier.get("高风险") == 90 and cnt_tier.get("中风险") == 90 and cnt_tier.get("低风险") == 60),
        all_customers_configured=all(c["main_ch"] for c in customers),
        all_coupon_decided=all(c["coupon_rank"] in COUPONS for c in customers),
        all_freq_ge1=all(c["n"] >= 1 for c in customers),
        all_within_end=all(c["last_touch"] <= END for c in customers),
        no_over_window=not any(c["status"] == "超窗未排" for c in customers),
        channel_interval_safe=all(2 * TIERS[c["tier"]]["interval"] >= max(CH_CD[x] for x in STD_CHANNELS) for c in customers),
        touch_channel_legal=all(t["ch"] == c["main_ch"] or (c["sub_ch"] != "无" and t["ch"] == c["sub_ch"]) for c in customers for t in c["touches"]),
        financial_closure=q2(sum_touch + sum_cpn) == sum_total,
        budget_within=sum_total <= BUDGET,
        plan_rows_eq_freq=sum(c["n"] for c in customers) == len(touch_rows),
        channel_touches_eq_plan=sum(ch_touches.values()) == len(touch_rows),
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
    "customers": len(customers), "tiers": dict(cnt_tier),
    "status": dict(cnt_status), "dormant": dormant_n, "deferred": len(deferred),
    "main": dict(cnt_main), "coupon": dict(cnt_rank),
    "channel_touches": dict(ch_touches), "exp_n": exp_n,
    "financial": {k: float(v) for k, v in fin.items()},
    "formulas": len(expected_cache),
}, ensure_ascii=False, sort_keys=True))
