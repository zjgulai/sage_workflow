#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037451486793526 经销商经营工作流 > 核验经销商价格执行（P2，meta_hit=false）
场景：棉朵BloomBaby 经销商价格执行核验——8 家经销商 × 10 个核心 SKU × 3 个价格执行渠道
      （平台电商/直播专享/经销商门店），核验期 2026-04-01~2026-06-30。
      输入授权价盘价、最低零售价、经销商出货价、平台挂牌价、优惠券、满减、直播专享价、
      发票成交价八类口径；按 SKU×经销商×渠道计算实际到手价、价盘偏离率、低价违规次数
      与跨区串价风险，输出违规清单、证据链字段与整改建议。
产出：attachments/ 5 份 xlsx + deliverables/ 1 份含真实 Excel 公式与 OOXML 缓存值的 xlsx
      + tmp/stats.json
"""
import json
import os
import random
import sys
import zipfile
import xml.etree.ElementTree as ET
from collections import defaultdict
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

TID = "7709037451486793526"
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
TMP = HERE
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ENTITY = "棉朵BloomBaby"
LEGAL_ENTITY = "棉朵（上海）母婴科技有限公司"
PERIOD_START = date(2026, 4, 1)
PERIOD_END = date(2026, 6, 30)
PERIOD_DAYS = (PERIOD_END - PERIOD_START).days + 1   # 91
AUDIT_DATE = date(2026, 7, 2)
REVIEW_DATE = date(2026, 7, 10)

STRAX_RATIO = Decimal("0.95")     # 串价线 = ROUND(跨区中位到手价×0.95, 2)，严格小于判风险
TIER_MID = 4                      # 违规记录数>=4 判重点整改
TIER_HIGH = 10                    # 违规记录数>=10 判高风险经销商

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
# 二、经销商、SKU、渠道主数据
# ============================================================
# 经销商：code, 名称, 所属大区, 城市, 出货折扣率(出货价=授权价×(1-rate)±jitter), 价格倾向bias
DEALERS = [
    ("SHD01", "上海棉贝商贸有限公司", "华东大区", "上海", Decimal("0.32"), Decimal("0.005")),
    ("HZD02", "杭州康宜母婴连锁有限公司", "华东大区", "杭州", Decimal("0.30"), Decimal("0.015")),
    ("GZD01", "广州婴尚商贸有限公司", "华南大区", "广州", Decimal("0.33"), Decimal("-0.005")),
    ("SZD02", "深圳迅婴供应链管理有限公司", "华南大区", "深圳", Decimal("0.36"), Decimal("-0.040")),
    ("BJD01", "北京优母婴商贸有限公司", "华北大区", "北京", Decimal("0.31"), Decimal("-0.015")),
    ("TJD02", "天津贝康商贸有限公司", "华北大区", "天津", Decimal("0.34"), Decimal("0.000")),
    ("CDD01", "成都蜀棉商贸有限公司", "西南大区", "成都", Decimal("0.35"), Decimal("-0.030")),
    ("CQD02", "重庆渝婴供应链有限公司", "西南大区", "重庆", Decimal("0.33"), Decimal("-0.020")),
]
DEALER_BY_CODE = {d[0]: d for d in DEALERS}
DEALER_CODES = [d[0] for d in DEALERS]
REGIONS = ["华东大区", "华南大区", "华北大区", "西南大区"]

# SKU：code, 名称, 品类, 授权价盘价, 最低零售价
SKUS = [
    ("BB-P01", "云柔纸尿裤XL码128片装", "纸尿裤与湿巾", Decimal("168.00"), Decimal("158.00")),
    ("BB-M01", "优博幼儿配方奶粉3段800g", "配方奶粉", Decimal("358.00"), Decimal("338.00")),
    ("BB-C01", "婴童洗发沐浴二合一500ml", "婴童洗护", Decimal("89.00"), Decimal("84.00")),
    ("BB-F01", "宽口径玻璃奶瓶240ml", "喂养用品", Decimal("128.00"), Decimal("121.00")),
    ("BB-F02", "婴儿原味米粉225g", "喂养用品", Decimal("68.00"), Decimal("64.00")),
    ("BB-S01", "四季婴儿连体睡袋", "寝居用品", Decimal("219.00"), Decimal("206.00")),
    ("BB-A01", "纯棉婴儿连体衣3件装", "棉品服饰", Decimal("139.00"), Decimal("131.00")),
    ("BB-T01", "早教积木102粒", "益智玩具", Decimal("199.00"), Decimal("188.00")),
    ("BB-T02", "婴儿认知布书套装", "益智玩具", Decimal("79.00"), Decimal("75.00")),
    ("BB-MT01", "孕妇全护托腹裤", "孕产用品", Decimal("118.00"), Decimal("111.00")),
]
SKU_BY_CODE = {s[0]: s for s in SKUS}
SKU_CODES = [s[0] for s in SKUS]
CAT_CODES = ["纸尿裤与湿巾", "配方奶粉", "婴童洗护", "喂养用品", "寝居用品", "棉品服饰", "益智玩具", "孕产用品"]

# 渠道：code, 名称, 价格倾向bias, 到手价口径说明
CHANNELS = [
    ("CHP", "平台电商渠道", Decimal("-0.015"), "平台挂牌价-优惠券-满减"),
    ("CHL", "直播专享渠道", Decimal("-0.025"), "直播专享价"),
    ("CHI", "经销商门店渠道", Decimal("0.005"), "发票成交价"),
]
CHAN_BY_CODE = {c[0]: c for c in CHANNELS}
CHAN_CODES = [c[0] for c in CHANNELS]

N_SKU, N_DEALER, N_CHAN = len(SKUS), len(DEALERS), len(CHANNELS)
N_RECORDS = N_SKU * N_DEALER * N_CHAN
assert N_RECORDS == 240

# SKU 人气权重（销量）、渠道销量系数、经销商体量系数
SKU_POP = {"BB-P01": 1.30, "BB-M01": 1.40, "BB-C01": 1.00, "BB-F01": 1.10,
           "BB-F02": 0.90, "BB-S01": 0.80, "BB-A01": 1.00, "BB-T01": 1.10,
           "BB-T02": 0.70, "BB-MT01": 0.90}
CHAN_QTY = {"CHP": 1.00, "CHL": 0.65, "CHI": 0.40}
DEALER_SIZE = {"SHD01": 1.15, "HZD02": 1.00, "GZD01": 0.95, "SZD02": 1.20,
               "BJD01": 1.00, "TJD02": 0.85, "CDD01": 0.90, "CQD02": 0.80}

# ============================================================
# 三、经销商出货价（SKU×经销商合同成本价）
# ============================================================
def gen_ship_prices():
    """出货价 = 授权价盘价 × (1 - 经销商出货折扣率 - SKU级微调)，ROUND_HALF_UP 2位。"""
    ship = {}
    for si, s in enumerate(SKUS):
        rng = random.Random(7709037 + si * 131)
        for di, d in enumerate(DEALERS):
            jitter = D(str(round(rng.uniform(-0.008, 0.008), 4)))
            rate = d[4] + jitter
            ship[(s[0], d[0])] = q2(D(s[3]) * (D(1) - rate))
    # 断言：出货价必须显著低于最低零售价（毛利空间为正）
    for (sc, dc), v in ship.items():
        assert v < D(SKU_BY_CODE[sc][4]) * D("0.98"), (sc, dc, v)
    return ship


SHIP_PRICE = gen_ship_prices()

# ============================================================
# 四、价格执行记录生成（SKU×经销商×渠道，含恰压线/零值/舍入判例）
# ============================================================
# 记录键：(dealer_idx, sku_idx, chan_idx)；行序 sku→channel→dealer，
# 每个 SKU×渠道 恰为连续 8 行（跨区中位价按块计算）。
T01_IDX = SKU_CODES.index("BB-T01")
CHI_IDX = CHAN_CODES.index("CHI")
C01_IDX = SKU_CODES.index("BB-C01")
CHP_IDX = CHAN_CODES.index("CHP")
F02_IDX = SKU_CODES.index("BB-F02")
CHL_IDX = CHAN_CODES.index("CHL")

# ---- 判例清单 ----
# B_PASS_MSRP: HZD02×BB-C01×CHP 到手价恰=最低零售价84.00 → 不违规（恰压线判合规）
# B_UNDER_MSRP: TJD02×BB-F02×CHL 到手价=63.99=最低零售价-0.01 → 违规（压线下1分）
# B_STAX_LINE: CDD01×BB-T01×CHI 到手价=190.00=串价线 → 不判串价（恰压线判合规）
# B_STAX_UNDER: SZD02×BB-T01×CHI 到手价=189.99<串价线190.00 → 串价风险（且>最低零售价188 → 纯串价）
LOW_TARGET = {"SHD01": 2, "HZD02": 0, "GZD01": 2, "SZD02": 9,
              "BJD01": 3, "TJD02": 1, "CDD01": 5, "CQD02": 4}
assert sum(LOW_TARGET.values()) == 26

# 串价风险专属判例（纯串价：到手价>最低零售价但<跨区串价线），全部落在门店渠道
STRAX_DESIG_KEYS = {
    ("GZD01", "BB-A01", "CHI"), ("BJD01", "BB-S01", "CHI"),
    ("CQD02", "BB-P01", "CHI"), ("SHD01", "BB-T02", "CHI"),
    ("TJD02", "BB-MT01", "CHI"), ("CDD01", "BB-C01", "CHI"),
}
# BB-T01×CHI 工程化价序（8家经销商到手价），median=200.00，串价线=190.00
T01_CHI_NETS = {"HZD02": "212.00", "SHD01": "208.00", "TJD02": "205.00",
                "GZD01": "202.00", "BJD01": "198.00", "CQD02": "195.00",
                "CDD01": "190.00", "SZD02": "189.99"}
T01_CHI_KEYS = {(d, "BB-T01", "CHI") for d in T01_CHI_NETS}
BOUNDARY_KEYS = {
    ("HZD02", "BB-C01", "CHP"): ("msrp", Decimal("84.00")),       # 恰=最低零售价 → 合规
    ("TJD02", "BB-F02", "CHL"): ("msrp_minus", Decimal("0.01")),  # 恰=最低零售价-0.01 → 违规
}
EXCLUDE_KEYS = {(d, "BB-T01", "CHI") for d, *_ in DEALERS}       # 工程化块不参与抽签
EXCLUDE_KEYS |= set(BOUNDARY_KEYS) | STRAX_DESIG_KEYS
EXCLUDE_KEYS |= {(d, s, c) for d, n in LOW_TARGET.items()
                 for s, c in []}  # placeholder, filled below


def pick_low_pairs(di, n, rng):
    """为经销商 di 抽 n 个 (sku_idx, chan_idx) 低价违规判例，避开工程化块/判例/串价专属键。"""
    dcode = DEALERS[di][0]
    cand = []
    for si in range(N_SKU):
        for ci in range(N_CHAN):
            key = (dcode, SKU_CODES[si], CHAN_CODES[ci])
            if key in EXCLUDE_KEYS or key in STRAX_DESIG_KEYS:
                continue
            if si == T01_IDX and ci == CHI_IDX:
                continue
            cand.append((si, ci))
    rng.shuffle(cand)
    return cand[:n]


LOW_KEYS = set()
LOW_PAIR_BY_DEALER = {}
for di, d in enumerate(DEALERS):
    dcode = d[0]
    n = LOW_TARGET[dcode]
    if dcode == "TJD02":
        # TJD02 唯一低价违规即恰压线判例 msrp-0.01，不参与随机抽签
        LOW_PAIR_BY_DEALER[dcode] = [(F02_IDX, CHL_IDX)]
        LOW_KEYS.add((dcode, "BB-F02", "CHL"))
        continue
    pairs = pick_low_pairs(di, n, random.Random(880000 + di))
    LOW_PAIR_BY_DEALER[dcode] = pairs
    for si, ci in pairs:
        LOW_KEYS.add((dcode, SKU_CODES[si], CHAN_CODES[ci]))
assert len(LOW_KEYS) == 26, len(LOW_KEYS)


def model_net(sku, dealer, chan, rng):
    """常规记录到手价目标：授权价×(1+经销商bias+渠道bias+噪声)，夹在[最低零售×1.03, 授权价×1.08]。"""
    noise = D(str(round(rng.uniform(-0.012, 0.012), 6)))
    t = D(sku[3]) * (D(1) + dealer[5] + chan[2] + noise)
    lo = D(sku[4]) * D("1.03")
    hi = D(sku[3]) * D("1.08")
    return min(max(t, lo), hi)


def derive_inputs(rec, rng):
    """按渠道口径由到手价目标反推原始价格字段（保证 net=公式结果 精确成立）。"""
    net = rec["net"]
    c = rec["chan"]
    if c == "CHP":
        # 平台电商：挂牌价-优惠券-满减=到手价；约四成无券、约三成无满减
        if rng.random() < 0.40:
            coupon = Decimal("0.00")
        else:
            coupon = D(rng.choice(["5.00", "8.00", "10.00", "12.00", "15.00", "20.00", "25.00", "30.00"]))
        if rng.random() < 0.30:
            red = Decimal("0.00")
        else:
            red = D(rng.choice(["15.00", "20.00", "30.00", "50.00"]))
        listed = q2(net + coupon + red)
        rec.update(mlisted=listed, mcoupon=coupon, mred=red, mlive=D("0"), minv=D("0"))
    elif c == "CHL":
        # 到手价公式 =P{r} 无 ROUND 包裹，原始字段必须先落 2 位小数
        rec.update(mlisted=D("0"), mcoupon=D("0"), mred=D("0"),
                   mlive=q2(net), minv=D("0"))
    else:  # CHI
        rec.update(mlisted=D("0"), mcoupon=D("0"), mred=D("0"),
                   mlive=D("0"), minv=q2(net))
    # 非适用口径字段记0.00，口径说明见附件02/04


def net_from_inputs(rec):
    """按渠道公式由原始字段回算到手价（与交付物公式一致）。"""
    if rec["chan"] == "CHP":
        return q2(rec["mlisted"] - rec["mcoupon"] - rec["mred"])
    if rec["chan"] == "CHL":
        return q2(rec["mlive"])
    return q2(rec["minv"])


def rand_obs_date(rng):
    return PERIOD_START + timedelta(days=rng.randrange(PERIOD_DAYS))


EVIDENCE_SRC = {
    "CHP": ["平台后台价盘截图+订单实付截图", "平台价格监控系统导出+客服工单"],
    "CHL": ["直播回放切片+主播口播报价记录", "直播间商品卡截图+场控留痕"],
    "CHI": ["经销商发票扫描件+终端小票", "经销商报价单+到货验收单"],
}
CHECK_METHOD = {"CHP": "系统抓取", "CHL": "人工录入", "CHI": "发票核验"}
REVIEWERS = ["价格核验组-01", "价格核验组-02", "价格核验组-03"]

# ---- 生成全部 240 条记录骨架 ----
records = []
for si, sku in enumerate(SKUS):
    for ci, chan in enumerate(CHANNELS):
        for di, dealer in enumerate(DEALERS):
            key3 = (dealer[0], sku[0], chan[0])
            rng = random.Random(7709037 + si * 1009 + ci * 9176 + di * 37)
            rec = dict(
                sku=sku[0], sku_name=sku[1], cat=sku[2], auth=D(sku[3]), msrp=D(sku[4]),
                chan=chan[0], chan_name=chan[1],
                dealer=dealer[0], dealer_name=dealer[1], region=dealer[2],
                ship=SHIP_PRICE[(sku[0], dealer[0])],
            )
            # 到手价目标
            designated = (key3 in T01_CHI_KEYS or key3 in BOUNDARY_KEYS
                          or key3 in LOW_KEYS or key3 in STRAX_DESIG_KEYS)
            if key3 in T01_CHI_KEYS:
                rec["net"] = D(T01_CHI_NETS[key3[0]])
            elif key3 in BOUNDARY_KEYS:
                kind, val = BOUNDARY_KEYS[key3]
                rec["net"] = val if kind == "msrp" else D(sku[4]) - val
            elif key3 in LOW_KEYS:
                # 低价违规：最低零售价 - 随机差额（0.05~12.00），保证仍为正价
                delta = q2(D(str(round(rng.uniform(0.05, 12.00), 2))))
                rec["net"] = q2(D(sku[4]) - delta)
                assert rec["net"] < D(sku[4]) and rec["net"] > D("10")
            elif key3 in STRAX_DESIG_KEYS:
                rec["net"] = q2(D(sku[4]) * D("1.004"))   # 占位，迭代定价后按串价线回填
            else:
                rec["net"] = model_net(sku, dealer, chan, rng)
            rec["designated"] = designated
            # 销量
            qty = (SKU_POP[sku[0]] * CHAN_QTY[chan[0]] * DEALER_SIZE[dealer[0]]
                   * rng.uniform(0.80, 1.25) * 100)
            rec["qty"] = max(10, min(1500, int(round(qty))))
            # 证据链字段
            rec["ev_id"] = f"{ {'CHP':'PT','CHL':'ZB','CHI':'MD'}[chan[0]] }-2026-{si * 24 + ci * 8 + di + 1:04d}"
            rec["ev_src"] = rng.choice(EVIDENCE_SRC[chan[0]])
            rec["obs_date"] = rand_obs_date(rng)
            rec["check"] = CHECK_METHOD[chan[0]]
            rec["reviewer"] = rng.choice(REVIEWERS)
            records.append(rec)

assert len(records) == N_RECORDS
# 行序索引：(si,ci,di) -> rec；组键 (si,ci) -> 8条
def rec_key(rec):
    return (DEALER_CODES.index(rec["dealer"]), SKU_CODES.index(rec["sku"]),
            CHAN_CODES.index(rec["chan"]))

REC = {(rec_key(r)): r for r in records}
GROUPS = defaultdict(list)   # (si,ci) -> [rec x8]
for r in records:
    GROUPS[(SKU_CODES.index(r["sku"]), CHAN_CODES.index(r["chan"]))].append(r)
assert all(len(v) == N_DEALER for v in GROUPS.values()) and len(GROUPS) == N_SKU * N_CHAN

# ---- 迭代定价：跨区中位价→串价线→判定收敛 ----
def compute_flags():
    """计算每组跨区中位到手价、串价线与逐条判定；返回 (viol_keys, stats)。"""
    stats = {}
    for gkey, recs in GROUPS.items():
        nets = sorted(r["net"] for r in recs)
        med = (nets[3] + nets[4]) / D(2)      # 8个值中位数=第4、5均值
        thr = q2(med * STRAX_RATIO)
        stats[gkey] = dict(median=med, thr=thr)
        for r in recs:
            r["_median"] = med
            r["_thr"] = thr
            r["_low"] = r["net"] < r["msrp"]
            r["_strax"] = r["net"] < r["_thr"]
    return stats


# STRAX_DESIG 回填 + 非判例串价回升，迭代至收敛
# designated=True 的记录（工程化价序/恰压线/低价判例/串价专属）不参与回升，
# 允许其自然呈现低价+串价双重违规。
for it in range(40):
    # 1) 回填串价专属判例：msrp<thr 时取 (msrp,thr) 中点（纯串价）；
    #    msrp>=thr 时纯串价不可达（net>msrp 必 >thr），取 thr-0.01 呈双重违规
    st = compute_flags()
    for key in STRAX_DESIG_KEYS:
        di, si, ci = DEALER_CODES.index(key[0]), SKU_CODES.index(key[1]), CHAN_CODES.index(key[2])
        r = REC[(di, si, ci)]
        g = st[(si, ci)]
        msrp, thr = r["msrp"], g["thr"]
        if msrp < thr:
            r["net"] = q2((msrp + thr) / D(2))
        else:
            r["net"] = q2(thr - D("0.01"))
    # 2) 非判例串价标记回升到串价线上方
    st = compute_flags()
    bumped = 0
    for r in records:
        if r["_strax"] and not r["designated"]:
            new_net = q2(r["_thr"] + D("0.15"))
            if new_net != r["net"]:
                r["net"] = new_net
                bumped += 1
    if bumped == 0:
        break
else:
    raise AssertionError("串价判定未收敛")

# 终态复核：全部记录回填输入字段并复算
for r in records:
    derive_inputs(r, random.Random(7709037 + rec_key(r)[0] * 31 + rec_key(r)[1] * 7 + rec_key(r)[2]))
    r["net"] = net_from_inputs(r)          # 以输入字段回算为准
    assert r["net"] > 0
GROUP_STATS = compute_flags()

# 断言：低价违规=26条定向判例 + 串价专属判例中 msrp>=thr 组的双重违规低价部分
low_recs = [r for r in records if r["_low"]]
_dual_desig = 0
for _key in STRAX_DESIG_KEYS:
    _di, _si, _ci = (DEALER_CODES.index(_key[0]), SKU_CODES.index(_key[1]),
                     CHAN_CODES.index(_key[2]))
    if REC[(_di, _si, _ci)]["_low"]:
        _dual_desig += 1
assert len(low_recs) == len(LOW_KEYS) + _dual_desig, (len(low_recs), len(LOW_KEYS), _dual_desig)
strax_recs = [r for r in records if r["_strax"]]
viol_recs = [r for r in records if r["_low"] or r["_strax"]]
# 判例核验
b_pass = REC[(DEALER_CODES.index("HZD02"), SKU_CODES.index("BB-C01"), CHAN_CODES.index("CHP"))]
assert b_pass["net"] == D("84.00") and not b_pass["_low"]
b_under = REC[(DEALER_CODES.index("TJD02"), SKU_CODES.index("BB-F02"), CHAN_CODES.index("CHL"))]
assert b_under["net"] == D("63.99") and b_under["_low"]
b_stax_line = REC[(DEALER_CODES.index("CDD01"), T01_IDX, CHI_IDX)]
assert b_stax_line["net"] == D("190.00") and not b_stax_line["_strax"] and not b_stax_line["_low"]
b_stax_under = REC[(DEALER_CODES.index("SZD02"), T01_IDX, CHI_IDX)]
assert b_stax_under["net"] == D("189.99") and b_stax_under["_strax"] and not b_stax_under["_low"]
# 串价专属判例必须全部命中（msrp>=thr 的组呈低价+串价双重违规，属预期）
for key in STRAX_DESIG_KEYS:
    di, si, ci = DEALER_CODES.index(key[0]), SKU_CODES.index(key[1]), CHAN_CODES.index(key[2])
    r = REC[(di, si, ci)]
    assert r["_strax"], (key, r["net"], r["_thr"], r["msrp"], r["_low"])
# HZD02 合规标杆：零违规零串价
hz_recs = [r for r in records if r["dealer"] == "HZD02"]
assert all(not r["_low"] and not r["_strax"] for r in hz_recs)
print("records:", N_RECORDS, "| low:", len(low_recs), "| strax:", len(strax_recs),
      "| viol distinct:", len(viol_recs))

# ---- 派生指标 ----
for r in records:
    r["dev"] = q6((r["net"] - r["auth"]) / r["auth"]) if r["auth"] > 0 else Decimal("0")
    r["net_amt"] = q2(r["net"] * D(r["qty"]))
    r["ship_amt"] = q2(r["ship"] * D(r["qty"]))
    r["gross_amt"] = q2(r["net_amt"] - r["ship_amt"])
    r["viol_rec"] = 1 if (r["_low"] or r["_strax"]) else 0
    r["low_flag"] = "低价违规" if r["_low"] else "正常"
    r["strax_flag"] = "跨区串价风险" if r["_strax"] else "正常"
    if r["_low"] and r["_strax"]:
        r["viol_type"] = "低价违规+跨区串价风险"
    elif r["_low"]:
        r["viol_type"] = "低价违规"
    else:
        r["viol_type"] = "跨区串价风险"

# 违规清单整改建议文本
for r in viol_recs:
    if r["_low"] and r["_strax"]:
        r["fix"] = (f"双重违规：责令{r['dealer']}将该SKU到手价恢复至不低于最低零售价"
                    f"{r['msrp']}元，并核查跨区串货流向，限期7日整改")
    elif r["_low"]:
        r["fix"] = (f"低价违规：责令{r['dealer']}将该SKU到手价恢复至不低于最低零售价"
                    f"{r['msrp']}元，核查促销审批，违规差价按协议追偿")
    else:
        r["fix"] = (f"跨区串价风险：核查{r['dealer']}在{r['region']}的串货流向，"
                    f"启动区域价格保护，限制向高价区域发货")

# ============================================================
# 五、多维聚合（经销商×SKU / 经销商 / SKU / 渠道 / 大区）
# ============================================================
def agg_records(recs):
    return dict(
        count=len(recs),
        qty=sum(r["qty"] for r in recs),
        net_amt=q2(sum(r["net_amt"] for r in recs)),
        ship_amt=q2(sum(r["ship_amt"] for r in recs)),
        gross_amt=q2(sum(r["gross_amt"] for r in recs)),
        low=sum(1 for r in recs if r["_low"]),
        strax=sum(1 for r in recs if r["_strax"]),
        viol=sum(r["viol_rec"] for r in recs),
        dev_sum=q6(sum(r["dev"] for r in recs)),
    )


def agg_dealer_sku():
    out = {}
    for d in DEALER_CODES:
        for s in SKU_CODES:
            recs = [r for r in records if r["dealer"] == d and r["sku"] == s]
            assert len(recs) == N_CHAN
            out[(d, s)] = agg_records(recs)
    return out


DS_AGG = agg_dealer_sku()
DEALER_AGG = {d: agg_records([r for r in records if r["dealer"] == d]) for d in DEALER_CODES}
SKU_AGG = {s: agg_records([r for r in records if r["sku"] == s]) for s in SKU_CODES}
CHAN_AGG = {c: agg_records([r for r in records if r["chan"] == c]) for c in CHAN_CODES}
REGION_AGG = {g: agg_records([r for r in records if r["region"] == g]) for g in REGIONS}
TOTAL = agg_records(records)

# 平均价盘偏离率（记录级算术平均）与平均到手价（金额/销量）
def with_rates(a):
    a["avg_dev"] = pct6_ratio(a["dev_sum"], a["count"]) if a["count"] else 0.0
    a["avg_net"] = float(q2(a["net_amt"] / D(a["qty"]))) if a["qty"] else 0.0
    return a


for k in DS_AGG:
    with_rates(DS_AGG[k])
for d in DEALER_AGG:
    with_rates(DEALER_AGG[d])
for s in SKU_AGG:
    with_rates(SKU_AGG[s])
for c in CHAN_AGG:
    with_rates(CHAN_AGG[c])
with_rates(TOTAL)

# 经销商判定等级（按违规记录数）
def dealer_tier(n):
    if n == 0:
        return "合规标杆"
    if n < TIER_MID:
        return "一般关注"
    if n < TIER_HIGH:
        return "重点整改"
    return "高风险经销商"


for d in DEALER_CODES:
    DEALER_AGG[d]["tier"] = dealer_tier(DEALER_AGG[d]["viol"])
for s in SKU_CODES:
    n = SKU_AGG[s]["viol"]
    SKU_AGG[s]["verdict"] = "价格管控良好" if n == 0 else ("局部违规需关注" if n <= 5 else "全渠道治理")
for c in CHAN_CODES:
    a = CHAN_AGG[c]
    rate = pct6_ratio(a["viol"], a["count"])
    CHAN_AGG[c]["viol_rate"] = rate
    if a["viol"] == 0:
        CHAN_AGG[c]["verdict"] = "渠道价格合规"
    elif D(rate) > D("0.10"):
        CHAN_AGG[c]["verdict"] = "违规率偏高需治理"
    else:
        CHAN_AGG[c]["verdict"] = "存在违规记录需关注"

# 闭合断言：各层合计必须等于明细层
assert q2(sum(a["net_amt"] for a in DEALER_AGG.values())) == TOTAL["net_amt"]
assert q2(sum(a["net_amt"] for a in SKU_AGG.values())) == TOTAL["net_amt"]
assert q2(sum(a["net_amt"] for a in CHAN_AGG.values())) == TOTAL["net_amt"]
assert q2(sum(a["net_amt"] for a in DS_AGG.values())) == TOTAL["net_amt"]
assert sum(a["count"] for a in DEALER_AGG.values()) == N_RECORDS
assert sum(a["count"] for a in SKU_AGG.values()) == N_RECORDS
assert sum(a["count"] for a in CHAN_AGG.values()) == N_RECORDS
assert sum(a["count"] for a in DS_AGG.values()) == N_RECORDS
assert sum(a["low"] for a in DEALER_AGG.values()) == len(low_recs)
assert sum(a["strax"] for a in CHAN_AGG.values()) == len(strax_recs)
assert sum(a["viol"] for a in DEALER_AGG.values()) == len(viol_recs)
assert sum(a["viol"] for a in SKU_AGG.values()) == len(viol_recs)
assert sum(a["viol"] for a in CHAN_AGG.values()) == len(viol_recs)
assert sum(a["viol"] for a in DS_AGG.values()) == len(viol_recs)

print("totals: qty", TOTAL["qty"], "| net_amt", TOTAL["net_amt"],
      "| ship_amt", TOTAL["ship_amt"], "| gross", TOTAL["gross_amt"])
print("dealers:", {d: (DEALER_AGG[d]["viol"], DEALER_AGG[d]["low"], DEALER_AGG[d]["strax"],
                      DEALER_AGG[d]["tier"]) for d in DEALER_CODES})
print("skus:", {s: (SKU_AGG[s]["viol"], SKU_AGG[s]["verdict"]) for s in SKU_CODES})
print("channels:", {c: (CHAN_AGG[c]["viol"], CHAN_AGG[c]["verdict"]) for c in CHAN_CODES})

# ============================================================
# 六、附件01 价格执行核验任务总账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "经销商清单"
dealer_rows = [[d[0], d[1], d[2], d[3], "授权经销商", "纳入本期价格执行核验"] for d in DEALERS]
write_table(ws, 1, ["经销商编码", "经销商名称", "所属大区", "所在城市", "合作类型", "核验状态"],
            dealer_rows, widths=[10, 32, 10, 8, 14, 22],
            title=f"{ENTITY} · 附件01 经销商价格执行核验经销商清单（{N_DEALER}家）",
            notes=["口径：核验期2026-04-01至2026-06-30；全部经销商授权价盘、出货价与渠道价格执行记录已归集待核验。"])
ws2 = wb.create_sheet("渠道口径")
chan_rows = [[c[0], c[1], c[3], {"CHP": "平台挂牌价/优惠券/满减", "CHL": "直播专享价",
                                 "CHI": "发票成交价"}[c[0]], "终端消费者实付口径"] for c in CHANNELS]
write_table(ws2, 1, ["渠道编码", "渠道名称", "到手价计算口径", "适用价格字段", "价格性质"], chan_rows,
            widths=[10, 16, 40, 30, 18],
            title=f"{ENTITY} · 附件01 三个价格执行渠道口径",
            notes=["口径：同一SKU×经销商在三个渠道分别形成独立价格执行记录；授权价盘价与最低零售价为全渠道统一政策价。"])
ws3 = wb.create_sheet("SKU清单")
sku_rows = [[s[0], s[1], s[2]] for s in SKUS]
write_table(ws3, 1, ["SKU编码", "SKU名称", "商品品类"], sku_rows,
            widths=[12, 34, 14],
            title=f"{ENTITY} · 附件01 核验SKU清单（{N_SKU}个核心SKU）",
            notes=["口径：授权价盘价与最低零售价见附件03；经销商出货价见附件03经销商出货价表。"])
ws4 = wb.create_sheet("核算任务")
task_rows = [
    ["核验期间", "2026-04-01 至 2026-06-30（共91天，季度核验）", "核验对象", f"{N_DEALER}家经销商 × {N_SKU}个SKU × {N_CHAN}个渠道 = {N_RECORDS}条价格执行记录"],
    ["核验基准日", AUDIT_DATE.isoformat(), "价格口径", "八类：授权价盘价/最低零售价/经销商出货价/平台挂牌价/优惠券/满减/直播专享价/发票成交价"],
    ["核算指标", "实际到手价、价盘偏离率、低价违规次数、跨区串价风险", "判定规范", "低价违规：到手价<最低零售价（恰等判合规）；串价风险：到手价<跨区中位价×95%（恰等判合规）"],
    ["复核节点", f"经销商自查{date(2026,6,20).isoformat()}→区部复核{date(2026,6,27).isoformat()}→总部终审{REVIEW_DATE.isoformat()}", "金额精度", "Decimal+ROUND_HALF_UP保留2位；比率保留6位小数"],
    ["责任部门", "渠道价格合规组牵头，财务共享中心复核", "归集要求", "明细→经销商×SKU→经销商/SKU/渠道五级闭合，差异必须为0"],
]
write_table(ws4, 1, ["项目", "内容", "项目", "内容"], task_rows,
            fmts={2: DATE_FMT}, widths=[14, 70, 14, 52],
            title=f"{ENTITY} · 附件01 价格执行核验任务总账",
            notes=["口径：本附件只提供核验范围与任务安排；价格口径与判定阈值见附件02，授权价盘与出货价见附件03，采集台账见附件04，跨区与证据规范见附件05。"])
wb.save(os.path.join(ATT, "附件01_价格执行核验任务总账.xlsx"))
print("att01 done")

# ============================================================
# 七、附件02 价格口径与判定规范
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "价格口径定义"
cal_rows = [
    ["授权价盘价", "公司核定的全渠道统一授权销售价（元）", "全部渠道", "政策基准价，不随渠道变化", "SKU级"],
    ["最低零售价", "终端零售价格下限（元），任何渠道到手价不得低于此", "全部渠道", "违规判定下限", "SKU级"],
    ["经销商出货价", "公司核定的经销商进货结算价（元）", "经销商×SKU", "毛利测算成本口径", "合同价"],
    ["平台挂牌价", "平台电商渠道商品页面标示价格（元）", "平台电商", "券/满减前的标价", "经销商自设"],
    ["优惠券金额", "平台渠道单笔可用优惠券抵扣金额（元）", "平台电商", "到手价抵扣项1", "活动口径"],
    ["满减金额", "平台渠道满额减免的实际抵扣金额（元）", "平台电商", "到手价抵扣项2", "活动口径"],
    ["直播专享价", "直播专享渠道主播/间报出的专享成交价（元）", "直播专享", "即到手价", "场次口径"],
    ["发票成交价", "经销商门店渠道开票成交的终端实付价（元）", "经销商门店", "即到手价", "发票口径"],
]
write_table(ws, 1, ["价格口径", "口径定义", "适用范围", "价格性质", "取值层级"], cal_rows,
            widths=[14, 56, 12, 30, 12],
            title=f"{ENTITY} · 附件02 八类价格口径定义",
            notes=["口径：非本渠道适用的价格字段在台账中记0.00；授权价盘价与最低零售价对同一SKU全渠道一致。"])
ws2 = wb.create_sheet("到手价与指标口径")
calc_rows = [
    ["实际到手价-平台电商", "平台挂牌价-优惠券金额-满减金额，ROUND_HALF_UP保留2位（元）"],
    ["实际到手价-直播专享", "直播专享价（已是终端实付口径），保留2位（元）"],
    ["实际到手价-经销商门店", "发票成交价（开票实付口径），保留2位（元）"],
    ["价盘偏离率", "(实际到手价-授权价盘价)/授权价盘价，保留6位小数；负值表示低于授权价"],
    ["到手金额", "实际到手价×核验销量，ROUND_HALF_UP保留2位（元）"],
    ["出货金额", "经销商出货价×核验销量，ROUND_HALF_UP保留2位（元）"],
    ["毛利额", "到手金额-出货金额，ROUND_HALF_UP保留2位（元）"],
    ["跨区基准到手价", "同一SKU×渠道全部经销商到手价的中位数（8个观测值取第4、5位均值）"],
    ["跨区串价线", "ROUND(跨区基准到手价×0.95,2)（元）；到手价严格小于该线判串价风险"],
]
write_table(ws2, 1, ["指标", "计算口径"], calc_rows, widths=[20, 110],
            title=f"{ENTITY} · 附件02 到手价与核验指标计算口径")
ws3 = wb.create_sheet("判定阈值")
thr_rows = [
    ["低价违规判定", "实际到手价<最低零售价 → 判低价违规；到手价恰=最低零售价判合规（恰压线低档）", "违规记录计入低价违规次数；差额=最低零售价-到手价"],
    ["跨区串价判定", "实际到手价<ROUND(跨区基准到手价×0.95,2) → 判跨区串价风险；恰=串价线判合规", "同一SKU×渠道跨区价差>5%即存在低价串货空间"],
    ["双重违规", "同一记录同时满足低价违规与串价风险两条件", "违规清单中标注双重违规并优先整改"],
    ["经销商分级", "违规记录数=0合规标杆；1~3一般关注；4~9重点整改；≥10高风险经销商", "按核验期违规记录数（去重）分级"],
    ["SKU分级", "违规记录数=0价格管控良好；1~5局部违规需关注；>5全渠道治理", "按核验期违规记录数分级"],
    ["恰压线口径", "所有阈值判定一律严格小于才触发；恰等于阈值按合规/低档判定", "金额边界按2位小数闭区间处理"],
]
write_table(ws3, 1, ["判定主题", "判定规则", "处置口径"], thr_rows,
            widths=[16, 80, 50],
            title=f"{ENTITY} · 附件02 违规判定阈值与分级标准",
            notes=["口径：跨区基准到手价按SKU×渠道分组取中位数；经销商分级以违规记录数（同一记录只计一次）为准。"])
wb.save(os.path.join(ATT, "附件02_价格口径与判定规范.xlsx"))
print("att02 done")

# ============================================================
# 八、附件03 授权价盘与经销商出货价
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "SKU授权价盘"
price_rows = [[s[0], s[1], s[2], s[3], s[4]] for s in SKUS]
write_table(ws, 1, ["SKU编码", "SKU名称", "商品品类", "授权价盘价元", "最低零售价元"], price_rows,
            fmts={4: NUM2_FMT, 5: NUM2_FMT}, widths=[12, 34, 14, 15, 15],
            title=f"{ENTITY} · 附件03 SKU授权价盘与最低零售价（{N_SKU}个SKU）",
            notes=["口径：授权价盘价为公司核定的全渠道统一授权销售价；最低零售价为终端零售下限，任何渠道到手价不得低于此。"],
            bold_last=True)
ws2 = wb.create_sheet("经销商出货价")
ship_rows = []
for d in DEALERS:
    for s in SKUS:
        ship_rows.append([d[0], d[1], d[2], s[0], s[1], s[2], SHIP_PRICE[(s[0], d[0])]])
write_table(ws2, 1, ["经销商编码", "经销商名称", "所属大区", "SKU编码", "SKU名称", "商品品类",
                     "经销商出货价元"], ship_rows,
            fmts={7: NUM2_FMT}, widths=[10, 30, 10, 12, 32, 12, 15],
            title=f"{ENTITY} · 附件03 经销商出货价表（{N_DEALER}家×{N_SKU}个SKU={len(ship_rows)}条）",
            notes=["口径：出货价为公司核定的经销商进货结算价，按经销商合同折扣与SKU微调确定；用于毛利额测算，不作为终端到手价。"],
            bold_last=True)
wb.save(os.path.join(ATT, "附件03_授权价盘与经销商出货价.xlsx"))
print("att03 done")

# ============================================================
# 九、附件04 渠道价格执行采集台账（240行输入事实，不含计算结果）
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "价格执行采集台账"
led_rows = []
for idx, r in enumerate(records, 1):
    led_rows.append([
        f"PE-{idx:04d}", r["sku"], r["sku_name"], r["cat"],
        r["chan"], r["chan_name"], r["dealer"], r["dealer_name"], r["region"],
        r["auth"], r["msrp"], r["ship"],
        r["mlisted"], r["mcoupon"], r["mred"], r["mlive"], r["minv"],
        r["qty"], r["ev_id"], r["ev_src"], r["obs_date"], r["check"], r["reviewer"],
    ])
write_table(ws, 1,
            ["单据号", "SKU编码", "SKU名称", "商品品类", "渠道编码", "渠道名称",
             "经销商编码", "经销商名称", "所属大区", "授权价盘价元", "最低零售价元",
             "经销商出货价元", "平台挂牌价元", "优惠券金额元", "满减金额元",
             "直播专享价元", "发票成交价元", "核验销量件", "证据编号", "证据来源",
             "采集日期", "核验方式", "复核人"], led_rows,
            fmts={10: NUM2_FMT, 11: NUM2_FMT, 12: NUM2_FMT, 13: NUM2_FMT, 14: NUM2_FMT,
                  15: NUM2_FMT, 16: NUM2_FMT, 17: NUM2_FMT, 18: INT_FMT, 21: DATE_FMT},
            widths=[10, 11, 30, 11, 9, 15, 10, 28, 9, 12, 12, 12, 12, 11, 11, 12, 12, 10, 16, 40, 11, 11, 13],
            title=f"{ENTITY} · 附件04 渠道价格执行采集台账（{N_RECORDS}条，{PERIOD_DAYS}天核验期）",
            notes=["口径：本表为原始采集事实，不含到手价/偏离率/违规判定等计算结果；"
                   "非本渠道适用价格字段记0.00；授权价盘价、最低零售价、经销商出货价为政策与合同口径。"])
ws2 = wb.create_sheet("字段口径")
fd_rows = [
    ["单据号", "价格执行观测单号，全局唯一，按SKU→渠道→经销商排序编号"],
    ["授权价盘价", "公司核定全渠道统一授权销售价（元），同一SKU各渠道一致"],
    ["最低零售价", "终端零售价格下限（元），到手价低于此值判低价违规"],
    ["经销商出货价", "经销商进货结算价（元），用于毛利测算，不作终端到手价"],
    ["平台挂牌价", "平台电商渠道标示价（元）；非平台渠道记0.00"],
    ["优惠券金额", "平台渠道单笔优惠券抵扣额（元）；非平台渠道记0.00"],
    ["满减金额", "平台渠道满减实际抵扣额（元）；非平台渠道记0.00"],
    ["直播专享价", "直播渠道专享成交价（元），即到手价；非直播渠道记0.00"],
    ["发票成交价", "门店渠道开票实付价（元），即到手价；非门店渠道记0.00"],
    ["核验销量件", "该SKU×经销商×渠道核验期内核验销量（件）"],
    ["证据编号", "证据链唯一编号，可回查原始凭证"],
    ["证据来源", "价格证据载体：截图/系统导出/发票/回放/验收单"],
    ["采集日期", "价格实际采集日期，全部落在核验期2026-04-01~2026-06-30内"],
    ["核验方式", "系统抓取/人工录入/发票核验"],
    ["复核人", "价格核验组复核人员编号"],
]
write_table(ws2, 1, ["字段", "口径说明"], fd_rows, widths=[14, 110],
            title=f"{ENTITY} · 附件04 采集台账字段口径")
wb.save(os.path.join(ATT, "附件04_渠道价格执行采集台账.xlsx"))
print("att04 done")

# ============================================================
# 十、附件05 跨区分区与证据链规范
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "大区经销商分布"
reg_rows = []
for g in REGIONS:
    ds = [d for d in DEALERS if d[2] == g]
    reg_rows.append([g, "、".join(d[0] for d in ds), "、".join(d[3] for d in ds),
                     "、".join(d[1] for d in ds)])
write_table(ws, 1, ["所属大区", "经销商编码", "所在城市", "经销商名称"], reg_rows,
            widths=[12, 24, 16, 70],
            title=f"{ENTITY} · 附件05 经销商大区分布（{N_DEALER}家×{len(REGIONS)}大区）",
            notes=["口径：跨区串价判定以大区为比较单元；同一SKU×渠道取全部经销商到手价中位数为跨区基准。"])
ws2 = wb.create_sheet("串价判定口径")
sx_rows = [
    ["跨区基准到手价", "同一SKU×渠道全部经销商（8家）到手价的中位数：排序后第4、5位取均值", "元"],
    ["跨区串价线", "ROUND(跨区基准到手价×0.95, 2)", "元"],
    ["串价风险判定", "记录到手价严格小于跨区串价线 → 判跨区串价风险；恰=串价线判合规", "二元判定"],
    ["价差含义", "跨区最低到手价较中位价低5%以上，存在由低价大区向高价大区串货套利空间", "风险解释"],
    ["与低价违规关系", "两判定独立：低价违规对最低零售价负责，串价风险对跨区价差负责；同一记录可双重命中", "口径关系"],
    ["恰压线处理", "串价线恰=到手价按合规判定（严格小于才触发）", "边界约定"],
]
write_table(ws2, 1, ["判定要素", "口径说明", "单位/性质"], sx_rows, widths=[16, 100, 14],
            title=f"{ENTITY} · 附件05 跨区串价判定口径",
            notes=["口径：中位数对极端值稳健，单个低价经销商不直接拉低基准；基准按SKU×渠道分组，渠道间不混算。"])
ws3 = wb.create_sheet("证据链规范")
ev_rows = [
    ["证据编号", "全局唯一编号，格式为渠道前缀+年份+序号（PT/ZB/MD-2026-XXXX）", "必填"],
    ["证据来源", "价格证据载体：平台截图/系统导出/发票扫描/直播回放/验收单", "必填"],
    ["采集日期", "价格实际采集日期，须落在核验期内", "必填"],
    ["核验方式", "系统抓取/人工录入/发票核验，须与证据来源匹配", "必填"],
    ["复核人", "价格核验组复核人员编号，双人复核留痕", "必填"],
    ["证据链完整性", "违规记录必须五字段齐全；缺项记录退回经销商补证后重新核验", "校验规则"],
]
write_table(ws3, 1, ["证据字段", "规范说明", "要求"], ev_rows, widths=[14, 90, 16],
            title=f"{ENTITY} · 附件05 证据链字段规范",
            notes=["口径：证据链用于支撑违规认定，编号可回查原始凭证系统；整改闭环须引用同一证据编号。"])
ws4 = wb.create_sheet("整改分层标准")
fix_rows = [
    ["合规标杆", "核验期违规记录数=0", "纳入季度常规复核，保持价格政策执行", "渠道价格合规组", "季度"],
    ["一般关注", "违规记录数1~3条", "约谈经销商负责人，30日内完成价格回归整改并书面承诺", "渠道价格合规组+区部", "30日"],
    ["重点整改", "违规记录数4~9条", "限期15日整改，暂停返利与陈列支持，逐SKU核查促销审批单", "渠道价格合规组+区部+财务", "15日"],
    ["高风险经销商", "违规记录数≥10条", "专项审计，暂停新SKU发货，评估渠道合作策略与违约责任", "渠道价格合规组+合规部+管理层", "立即"],
    ["SKU层面", "违规记录数>5条的SKU", "全渠道价格治理：统一促销审批、复核价盘执行、必要时调整授权价", "商品中心+渠道价格合规组", "30日"],
]
write_table(ws4, 1, ["分级", "判定标准", "整改措施", "责任部门", "时限"], fix_rows,
            widths=[14, 26, 66, 26, 10],
            title=f"{ENTITY} · 附件05 经销商整改分层标准",
            notes=["口径：分级按核验期违规记录数（同一记录只计一次）确定；整改完成后复核通过方可恢复支持。"])
wb.save(os.path.join(ATT, "附件05_跨区分区与证据链规范.xlsx"))
print("att05 done")

# ============================================================
# 十一、交付物：经销商价格执行核验底稿（真实公式+OOXML缓存）
# ============================================================
FORMULA_CACHE.clear()
wb = openpyxl.Workbook()
ws_sum = wb.active
ws_sum.title = "价格核验结论总览"
ws_det = wb.create_sheet("价格执行明细归集")
ws_ds = wb.create_sheet("经销商×SKU价格测算")
ws_d = wb.create_sheet("经销商价格执行测算")
ws_s = wb.create_sheet("SKU价格执行测算")
ws_c = wb.create_sheet("渠道价格口径分析")
ws_v = wb.create_sheet("低价违规与跨区串价清单")
ws_fx = wb.create_sheet("整改建议与归集闭合校验")

DET = "'价格执行明细归集'"
DSX = "'经销商×SKU价格测算'"
DSG = "'经销商价格执行测算'"
SSH = "'SKU价格执行测算'"
CSH = "'渠道价格口径分析'"
VSH = "'低价违规与跨区串价清单'"
D_FIRST, D_LAST = 4, 4 + N_RECORDS - 1          # 4..243
DS_FIRST, DS_LAST = 4, 4 + N_DEALER * N_SKU - 1  # 4..83
D_FIRST_S, D_LAST_S = 4, 4 + N_DEALER - 1        # 4..11
S_FIRST_S, S_LAST_S = 4, 4 + N_SKU - 1           # 4..13
C_FIRST_S, C_LAST_S = 4, 4 + N_CHAN - 1          # 4..6
R = lambda col: f"{DET}!${col}${D_FIRST}:${col}${D_LAST}"

# ---- Sheet2 价格执行明细归集（240行，含全部计算列公式）----
det_head = ["单据号", "SKU编码", "SKU名称", "品类", "渠道编码", "渠道名称",
            "经销商编码", "经销商名称", "所属大区", "授权价盘价", "最低零售价",
            "经销商出货价", "平台挂牌价", "优惠券金额", "满减金额", "直播专享价",
            "发票成交价", "核验销量件", "实际到手价", "价盘偏离率", "低价违规判定",
            "跨区基准到手价", "串价风险判定", "到手金额", "出货金额", "毛利额",
            "违规记录标记", "证据编号", "证据来源", "采集日期", "核验方式", "复核人"]
for ccol, h in enumerate(det_head, 1):
    put(ws_det, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_det.cell(row=1, column=1,
            value=f"{ENTITY} · 价格执行明细归集（{N_RECORDS}条，{PERIOD_DAYS}天核验期）").font = TITLE_FONT
ws_det.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(det_head))

ri = D_FIRST
for si, sku in enumerate(SKUS):
    for ci, chan in enumerate(CHANNELS):
        b0 = ri
        for di, dealer in enumerate(DEALERS):
            r = REC[(di, si, ci)]
            # 到手价公式按渠道口径
            if chan[0] == "CHP":
                f_net = f"=ROUND(M{ri}-N{ri}-O{ri},2)"
            elif chan[0] == "CHL":
                f_net = f"=P{ri}"
            else:
                f_net = f"=Q{ri}"
            vals = [
                f"PE-{ri - D_FIRST + 1:04d}", r["sku"], r["sku_name"], r["cat"],
                r["chan"], r["chan_name"], r["dealer"], r["dealer_name"], r["region"],
                r["auth"], r["msrp"], r["ship"],
                r["mlisted"], r["mcoupon"], r["mred"], r["mlive"], r["minv"],
                r["qty"],
                (f_net, r["net"]),
                (f"=IF(J{ri}>0,ROUND((S{ri}-J{ri})/J{ri},6),0)", r["dev"]),
                (f'=IF(S{ri}<K{ri},"低价违规","正常")', r["low_flag"]),
                (f"=MEDIAN($S${b0}:$S${b0 + N_DEALER - 1})", float(r["_median"])),
                (f'=IF(S{ri}<ROUND(V{ri}*0.95,2),"跨区串价风险","正常")', r["strax_flag"]),
                (f"=ROUND(S{ri}*R{ri},2)", r["net_amt"]),
                (f"=ROUND(L{ri}*R{ri},2)", r["ship_amt"]),
                (f"=ROUND(X{ri}-Y{ri},2)", r["gross_amt"]),
                (f'=IF(OR(U{ri}="低价违规",W{ri}="跨区串价风险"),1,0)', r["viol_rec"]),
                r["ev_id"], r["ev_src"], r["obs_date"], r["check"], r["reviewer"],
            ]
            fmts = {10: NUM2_FMT, 11: NUM2_FMT, 12: NUM2_FMT, 13: NUM2_FMT, 14: NUM2_FMT,
                    15: NUM2_FMT, 16: NUM2_FMT, 17: NUM2_FMT, 18: INT_FMT,
                    19: NUM2_FMT, 20: RATIO6_FMT, 22: NUM2_FMT,
                    24: NUM2_FMT, 25: NUM2_FMT, 26: NUM2_FMT, 30: DATE_FMT}
            for col, val in enumerate(vals, 1):
                put(ws_det, ri, col, val, fmt=fmts.get(col))
            ri += 1
        assert ri == b0 + N_DEALER
# V 列（跨区基准）公式块校验：每8行同一区间
for si in range(N_SKU):
    for ci in range(N_CHAN):
        b0 = D_FIRST + (si * N_CHAN + ci) * N_DEALER
        for k in range(N_DEALER):
            assert ws_det.cell(row=b0 + k, column=22).value == f"=MEDIAN($S${b0}:$S${b0 + 7})"
autowidth(ws_det, [10, 11, 28, 11, 9, 15, 10, 28, 9, 11, 11, 11, 11, 10, 10, 11, 11,
                    9, 11, 10, 10, 12, 10, 11, 11, 11, 9, 15, 38, 11, 11, 13])
wrap_all(ws_det)
print("detail sheet done")

# ---- Sheet3 经销商×SKU价格测算（80行）----
ds_head = ["经销商编码", "经销商名称", "所属大区", "SKU编码", "SKU名称", "品类",
           "授权价盘价", "最低零售价", "经销商出货价", "执行记录数", "核验销量合计",
           "到手金额合计", "出货金额合计", "毛利额合计", "平均到手价", "平均价盘偏离率",
           "低价违规次数", "串价风险次数", "违规记录数", "判定"]
for ccol, h in enumerate(ds_head, 1):
    put(ws_ds, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_ds.cell(row=1, column=1,
           value=f"{ENTITY} · 经销商×SKU价格执行测算（{N_DEALER}家×{N_SKU}个SKU={N_DEALER * N_SKU}组合）").font = TITLE_FONT
ws_ds.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(ds_head))
ri = DS_FIRST
for di, d in enumerate(DEALERS):
    for si, s in enumerate(SKUS):
        a = DS_AGG[(d[0], s[0])]
        vals = [
            d[0], d[1], d[2], s[0], s[1], s[2], s[3], s[4], SHIP_PRICE[(s[0], d[0])],
            (f"=COUNTIFS({DET}!$G${D_FIRST}:$G${D_LAST},$A{ri},{DET}!$B${D_FIRST}:$B${D_LAST},$D{ri})", a["count"]),
            (f"=SUMIFS({DET}!$R${D_FIRST}:$R${D_LAST},{DET}!$G${D_FIRST}:$G${D_LAST},$A{ri},{DET}!$B${D_FIRST}:$B${D_LAST},$D{ri})", a["qty"]),
            (f"=SUMIFS({DET}!$X${D_FIRST}:$X${D_LAST},{DET}!$G${D_FIRST}:$G${D_LAST},$A{ri},{DET}!$B${D_FIRST}:$B${D_LAST},$D{ri})", a["net_amt"]),
            (f"=SUMIFS({DET}!$Y${D_FIRST}:$Y${D_LAST},{DET}!$G${D_FIRST}:$G${D_LAST},$A{ri},{DET}!$B${D_FIRST}:$B${D_LAST},$D{ri})", a["ship_amt"]),
            (f"=SUMIFS({DET}!$Z${D_FIRST}:$Z${D_LAST},{DET}!$G${D_FIRST}:$G${D_LAST},$A{ri},{DET}!$B${D_FIRST}:$B${D_LAST},$D{ri})", a["gross_amt"]),
            (f"=IF(K{ri}>0,ROUND(L{ri}/K{ri},2),0)", a["avg_net"]),
            (f"=IF(J{ri}>0,ROUND(AVERAGEIFS({DET}!$T${D_FIRST}:$T${D_LAST},{DET}!$G${D_FIRST}:$G${D_LAST},$A{ri},{DET}!$B${D_FIRST}:$B${D_LAST},$D{ri}),6),0)", a["avg_dev"]),
            (f'=COUNTIFS({DET}!$G${D_FIRST}:$G${D_LAST},$A{ri},{DET}!$B${D_FIRST}:$B${D_LAST},$D{ri},{DET}!$U${D_FIRST}:$U${D_LAST},"低价违规")', a["low"]),
            (f'=COUNTIFS({DET}!$G${D_FIRST}:$G${D_LAST},$A{ri},{DET}!$B${D_FIRST}:$B${D_LAST},$D{ri},{DET}!$W${D_FIRST}:$W${D_LAST},"跨区串价风险")', a["strax"]),
            (f"=SUMIFS({DET}!$AA${D_FIRST}:$AA${D_LAST},{DET}!$G${D_FIRST}:$G${D_LAST},$A{ri},{DET}!$B${D_FIRST}:$B${D_LAST},$D{ri})", a["viol"]),
            (f'=IF(S{ri}=0,"价格合规","存在违规记录")', "存在违规记录" if a["viol"] else "价格合规"),
        ]
        fmts = {7: NUM2_FMT, 8: NUM2_FMT, 9: NUM2_FMT, 10: INT_FMT, 11: INT_FMT,
                12: NUM2_FMT, 13: NUM2_FMT, 14: NUM2_FMT, 15: NUM2_FMT, 16: RATIO6_FMT}
        for col, val in enumerate(vals, 1):
            put(ws_ds, ri, col, val, fmt=fmts.get(col))
        ri += 1
ds_tr = DS_LAST + 1
for col, (f, cache, fmt) in enumerate([
        (None, None, None), (None, None, None), (None, None, None), (None, None, None),
        (None, None, None), (None, None, None), (None, None, None), (None, None, None),
        (None, None, None),
        (f"=SUM(J{DS_FIRST}:J{DS_LAST})", N_RECORDS, INT_FMT),
        (f"=SUM(K{DS_FIRST}:K{DS_LAST})", TOTAL["qty"], INT_FMT),
        (f"=SUM(L{DS_FIRST}:L{DS_LAST})", TOTAL["net_amt"], NUM2_FMT),
        (f"=SUM(M{DS_FIRST}:M{DS_LAST})", TOTAL["ship_amt"], NUM2_FMT),
        (f"=SUM(N{DS_FIRST}:N{DS_LAST})", TOTAL["gross_amt"], NUM2_FMT),
        (None, "—", None), (None, "—", None),
        (f"=SUM(Q{DS_FIRST}:Q{DS_LAST})", len(low_recs), INT_FMT),
        (f"=SUM(R{DS_FIRST}:R{DS_LAST})", len(strax_recs), INT_FMT),
        (f"=SUM(S{DS_FIRST}:S{DS_LAST})", len(viol_recs), INT_FMT),
        (None, "—", None),
], 1):
    if f:
        put(ws_ds, ds_tr, col, (f, cache), fmt=fmt, bold=True)
    else:
        put(ws_ds, ds_tr, col, cache if cache is not None else "", bold=True)
put(ws_ds, ds_tr, 1, "合计", bold=True)
autowidth(ws_ds, [10, 30, 9, 11, 30, 11, 11, 11, 11, 9, 11, 14, 14, 14, 11, 11, 11, 11, 10, 12])
wrap_all(ws_ds)
print("dealer-sku sheet done")

# ---- Sheet4 经销商价格执行测算（8家+合计）----
d_head = ["经销商编码", "经销商名称", "所属大区", "覆盖SKU数", "执行记录数", "核验销量合计",
          "到手金额合计", "出货金额合计", "毛利额合计", "平均到手价", "平均价盘偏离率",
          "低价违规次数", "串价风险次数", "违规标记次数", "违规记录数", "违规记录占比",
          "判定等级", "整改建议"]
for ccol, h in enumerate(d_head, 1):
    put(ws_d, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_d.cell(row=1, column=1,
          value=f"{ENTITY} · 经销商价格执行测算与分级判定（{N_DEALER}家，经销商×SKU×渠道明细归集）").font = TITLE_FONT
ws_d.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(d_head))
DEALER_FIX = {
    "合规标杆": "纳入季度常规复核，保持价格政策执行",
    "一般关注": "约谈经销商负责人，30日内完成价格回归整改并书面承诺",
    "重点整改": "限期15日整改，暂停返利与陈列支持，逐SKU核查促销审批单",
    "高风险经销商": "专项审计，暂停新SKU发货，评估渠道合作策略与违约责任",
}
ri = D_FIRST_S
for d in DEALERS:
    a = DEALER_AGG[d[0]]
    tier = a["tier"]
    vals = [
        d[0], d[1], d[2], N_SKU,
        (f"=COUNTIFS({DET}!$G${D_FIRST}:$G${D_LAST},$A{ri})", a["count"]),
        (f"=SUMIFS({DET}!$R${D_FIRST}:$R${D_LAST},{DET}!$G${D_FIRST}:$G${D_LAST},$A{ri})", a["qty"]),
        (f"=SUMIFS({DET}!$X${D_FIRST}:$X${D_LAST},{DET}!$G${D_FIRST}:$G${D_LAST},$A{ri})", a["net_amt"]),
        (f"=SUMIFS({DET}!$Y${D_FIRST}:$Y${D_LAST},{DET}!$G${D_FIRST}:$G${D_LAST},$A{ri})", a["ship_amt"]),
        (f"=SUMIFS({DET}!$Z${D_FIRST}:$Z${D_LAST},{DET}!$G${D_FIRST}:$G${D_LAST},$A{ri})", a["gross_amt"]),
        (f"=IF(F{ri}>0,ROUND(G{ri}/F{ri},2),0)", a["avg_net"]),
        (f"=IF(E{ri}>0,ROUND(AVERAGEIFS({DET}!$T${D_FIRST}:$T${D_LAST},{DET}!$G${D_FIRST}:$G${D_LAST},$A{ri}),6),0)", a["avg_dev"]),
        (f'=COUNTIFS({DET}!$G${D_FIRST}:$G${D_LAST},$A{ri},{DET}!$U${D_FIRST}:$U${D_LAST},"低价违规")', a["low"]),
        (f'=COUNTIFS({DET}!$G${D_FIRST}:$G${D_LAST},$A{ri},{DET}!$W${D_FIRST}:$W${D_LAST},"跨区串价风险")', a["strax"]),
        (f"=L{ri}+M{ri}", a["low"] + a["strax"]),
        (f"=SUMIFS({DET}!$AA${D_FIRST}:$AA${D_LAST},{DET}!$G${D_FIRST}:$G${D_LAST},$A{ri})", a["viol"]),
        (f"=IF(E{ri}>0,ROUND(O{ri}/E{ri},6),0)", pct6_ratio(a["viol"], a["count"])),
        (f'=IF(O{ri}=0,"合规标杆",IF(O{ri}<=3,"一般关注",IF(O{ri}<=9,"重点整改","高风险经销商")))', tier),
        (f'=IF(Q{ri}="合规标杆","{DEALER_FIX["合规标杆"]}",'
         f'IF(Q{ri}="一般关注","{DEALER_FIX["一般关注"]}",'
         f'IF(Q{ri}="重点整改","{DEALER_FIX["重点整改"]}","{DEALER_FIX["高风险经销商"]}")))', DEALER_FIX[tier]),
    ]
    fmts = {4: INT_FMT, 5: INT_FMT, 6: INT_FMT, 7: NUM2_FMT, 8: NUM2_FMT, 9: NUM2_FMT,
            10: NUM2_FMT, 11: RATIO6_FMT, 12: INT_FMT, 13: INT_FMT, 14: INT_FMT,
            15: INT_FMT, 16: RATIO6_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_d, ri, col, val, fmt=fmts.get(col))
    ri += 1
d_tr = D_LAST_S + 1
for col, (f, cache, fmt) in enumerate([
        (None, None, None), (None, None, None), (None, None, None),
        (f"=SUM(D{D_FIRST_S}:D{D_LAST_S})", N_DEALER * N_SKU, INT_FMT),
        (f"=SUM(E{D_FIRST_S}:E{D_LAST_S})", N_RECORDS, INT_FMT),
        (f"=SUM(F{D_FIRST_S}:F{D_LAST_S})", TOTAL["qty"], INT_FMT),
        (f"=SUM(G{D_FIRST_S}:G{D_LAST_S})", TOTAL["net_amt"], NUM2_FMT),
        (f"=SUM(H{D_FIRST_S}:H{D_LAST_S})", TOTAL["ship_amt"], NUM2_FMT),
        (f"=SUM(I{D_FIRST_S}:I{D_LAST_S})", TOTAL["gross_amt"], NUM2_FMT),
        (f"=IF(F{d_tr}>0,ROUND(G{d_tr}/F{d_tr},2),0)", TOTAL["avg_net"], NUM2_FMT),
        (f"=IF(E{d_tr}>0,ROUND(AVERAGE({DET}!$T${D_FIRST}:$T${D_LAST}),6),0)", TOTAL["avg_dev"], RATIO6_FMT),
        (f"=SUM(L{D_FIRST_S}:L{D_LAST_S})", len(low_recs), INT_FMT),
        (f"=SUM(M{D_FIRST_S}:M{D_LAST_S})", len(strax_recs), INT_FMT),
        (f"=SUM(N{D_FIRST_S}:N{D_LAST_S})", len(low_recs) + len(strax_recs), INT_FMT),
        (f"=SUM(O{D_FIRST_S}:O{D_LAST_S})", len(viol_recs), INT_FMT),
        (f"=IF(E{d_tr}>0,ROUND(O{d_tr}/E{d_tr},6),0)", pct6_ratio(len(viol_recs), N_RECORDS), RATIO6_FMT),
        (None, "—", None), (None, "—", None),
], 1):
    if f:
        put(ws_d, d_tr, col, (f, cache), fmt=fmt, bold=True)
    else:
        put(ws_d, d_tr, col, cache if cache is not None else "", bold=True)
put(ws_d, d_tr, 1, "合计", bold=True)
autowidth(ws_d, [10, 30, 9, 9, 10, 12, 14, 14, 14, 11, 12, 10, 10, 10, 10, 11, 10, 60])
wrap_all(ws_d)
print("dealer sheet done")

# ---- Sheet5 SKU价格执行测算（10个+合计，块行直接引用）----
s_head = ["SKU编码", "SKU名称", "品类", "授权价盘价", "最低零售价", "经销商覆盖数",
          "执行记录数", "核验销量合计", "到手金额合计", "出货金额合计", "毛利额合计",
          "平均到手价", "平均价盘偏离率", "低价违规次数", "串价风险次数", "违规记录数", "判定"]
for ccol, h in enumerate(s_head, 1):
    put(ws_s, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_s.cell(row=1, column=1,
          value=f"{ENTITY} · SKU价格执行测算（{N_SKU}个核心SKU，跨{N_DEALER}家经销商×{N_CHAN}渠道）").font = TITLE_FONT
ws_s.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(s_head))
ri = S_FIRST_S
for si, s in enumerate(SKUS):
    a = SKU_AGG[s[0]]
    r0 = D_FIRST + si * N_DEALER * N_CHAN
    r1 = r0 + N_DEALER * N_CHAN - 1
    vals = [
        s[0], s[1], s[2], s[3], s[4], N_DEALER,
        (f"=COUNTA({DET}!$A${r0}:$A${r1})", a["count"]),
        (f"=SUM({DET}!$R${r0}:$R${r1})", a["qty"]),
        (f"=SUM({DET}!$X${r0}:$X${r1})", a["net_amt"]),
        (f"=SUM({DET}!$Y${r0}:$Y${r1})", a["ship_amt"]),
        (f"=SUM({DET}!$Z${r0}:$Z${r1})", a["gross_amt"]),
        (f"=IF(H{ri}>0,ROUND(I{ri}/H{ri},2),0)", a["avg_net"]),
        (f"=IF(G{ri}>0,ROUND(AVERAGE({DET}!$T${r0}:$T${r1}),6),0)", a["avg_dev"]),
        (f'=COUNTIF({DET}!$U${r0}:$U${r1},"低价违规")', a["low"]),
        (f'=COUNTIF({DET}!$W${r0}:$W${r1},"跨区串价风险")', a["strax"]),
        (f"=SUM({DET}!$AA${r0}:$AA${r1})", a["viol"]),
        (f'=IF(P{ri}=0,"价格管控良好",IF(P{ri}<=5,"局部违规需关注","全渠道治理"))', a["verdict"]),
    ]
    fmts = {4: NUM2_FMT, 5: NUM2_FMT, 6: INT_FMT, 7: INT_FMT, 8: INT_FMT,
            9: NUM2_FMT, 10: NUM2_FMT, 11: NUM2_FMT, 12: NUM2_FMT, 13: RATIO6_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_s, ri, col, val, fmt=fmts.get(col))
    ri += 1
s_tr = S_LAST_S + 1
for col, (f, cache, fmt) in enumerate([
        (None, None, None), (None, None, None), (None, None, None),
        (None, None, None), (None, None, None),
        (f"=SUM(F{S_FIRST_S}:F{S_LAST_S})", N_DEALER * N_SKU, INT_FMT),
        (f"=SUM(G{S_FIRST_S}:G{S_LAST_S})", N_RECORDS, INT_FMT),
        (f"=SUM(H{S_FIRST_S}:H{S_LAST_S})", TOTAL["qty"], INT_FMT),
        (f"=SUM(I{S_FIRST_S}:I{S_LAST_S})", TOTAL["net_amt"], NUM2_FMT),
        (f"=SUM(J{S_FIRST_S}:J{S_LAST_S})", TOTAL["ship_amt"], NUM2_FMT),
        (f"=SUM(K{S_FIRST_S}:K{S_LAST_S})", TOTAL["gross_amt"], NUM2_FMT),
        (f"=IF(H{s_tr}>0,ROUND(I{s_tr}/H{s_tr},2),0)", TOTAL["avg_net"], NUM2_FMT),
        (f"=IF(G{s_tr}>0,ROUND(AVERAGE({DET}!$T${D_FIRST}:$T${D_LAST}),6),0)", TOTAL["avg_dev"], RATIO6_FMT),
        (f"=SUM(N{S_FIRST_S}:N{S_LAST_S})", len(low_recs), INT_FMT),
        (f"=SUM(O{S_FIRST_S}:O{S_LAST_S})", len(strax_recs), INT_FMT),
        (f"=SUM(P{S_FIRST_S}:P{S_LAST_S})", len(viol_recs), INT_FMT),
        (None, "—", None),
], 1):
    if f:
        put(ws_s, s_tr, col, (f, cache), fmt=fmt, bold=True)
    else:
        put(ws_s, s_tr, col, cache if cache is not None else "", bold=True)
put(ws_s, s_tr, 1, "合计", bold=True)
autowidth(ws_s, [11, 32, 12, 12, 12, 10, 10, 12, 14, 14, 14, 11, 12, 10, 10, 10, 14])
wrap_all(ws_s)
print("sku sheet done")

# ---- Sheet6 渠道价格口径分析（3个+合计）----
c_head = ["渠道编码", "渠道名称", "到手价口径", "执行记录数", "核验销量合计",
          "到手金额合计", "出货金额合计", "毛利额合计", "平均到手价", "平均价盘偏离率",
          "低价违规次数", "串价风险次数", "违规记录数", "判定"]
for ccol, h in enumerate(c_head, 1):
    put(ws_c, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_c.cell(row=1, column=1,
          value=f"{ENTITY} · 渠道价格口径分析（{N_CHAN}个价格执行渠道）").font = TITLE_FONT
ws_c.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(c_head))
ri = C_FIRST_S
for c in CHANNELS:
    a = CHAN_AGG[c[0]]
    vals = [
        c[0], c[1], c[3],
        (f"=COUNTIFS({DET}!$E${D_FIRST}:$E${D_LAST},$A{ri})", a["count"]),
        (f"=SUMIFS({DET}!$R${D_FIRST}:$R${D_LAST},{DET}!$E${D_FIRST}:$E${D_LAST},$A{ri})", a["qty"]),
        (f"=SUMIFS({DET}!$X${D_FIRST}:$X${D_LAST},{DET}!$E${D_FIRST}:$E${D_LAST},$A{ri})", a["net_amt"]),
        (f"=SUMIFS({DET}!$Y${D_FIRST}:$Y${D_LAST},{DET}!$E${D_FIRST}:$E${D_LAST},$A{ri})", a["ship_amt"]),
        (f"=SUMIFS({DET}!$Z${D_FIRST}:$Z${D_LAST},{DET}!$E${D_FIRST}:$E${D_LAST},$A{ri})", a["gross_amt"]),
        (f"=IF(E{ri}>0,ROUND(F{ri}/E{ri},2),0)", a["avg_net"]),
        (f"=IF(D{ri}>0,ROUND(AVERAGEIFS({DET}!$T${D_FIRST}:$T${D_LAST},{DET}!$E${D_FIRST}:$E${D_LAST},$A{ri}),6),0)", a["avg_dev"]),
        (f'=COUNTIFS({DET}!$E${D_FIRST}:$E${D_LAST},$A{ri},{DET}!$U${D_FIRST}:$U${D_LAST},"低价违规")', a["low"]),
        (f'=COUNTIFS({DET}!$E${D_FIRST}:$E${D_LAST},$A{ri},{DET}!$W${D_FIRST}:$W${D_LAST},"跨区串价风险")', a["strax"]),
        (f"=SUMIFS({DET}!$AA${D_FIRST}:$AA${D_LAST},{DET}!$E${D_FIRST}:$E${D_LAST},$A{ri})", a["viol"]),
        (f'=IF(M{ri}=0,"渠道价格合规",IF(M{ri}/D{ri}>0.1,"违规率偏高需治理","存在违规记录需关注"))', a["verdict"]),
    ]
    fmts = {4: INT_FMT, 5: INT_FMT, 6: NUM2_FMT, 7: NUM2_FMT, 8: NUM2_FMT,
            9: NUM2_FMT, 10: RATIO6_FMT, 11: INT_FMT, 12: INT_FMT, 13: INT_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_c, ri, col, val, fmt=fmts.get(col))
    ri += 1
c_tr = C_LAST_S + 1
for col, (f, cache, fmt) in enumerate([
        (None, None, None), (None, None, None), (None, None, None),
        (f"=SUM(D{C_FIRST_S}:D{C_LAST_S})", N_RECORDS, INT_FMT),
        (f"=SUM(E{C_FIRST_S}:E{C_LAST_S})", TOTAL["qty"], INT_FMT),
        (f"=SUM(F{C_FIRST_S}:F{C_LAST_S})", TOTAL["net_amt"], NUM2_FMT),
        (f"=SUM(G{C_FIRST_S}:G{C_LAST_S})", TOTAL["ship_amt"], NUM2_FMT),
        (f"=SUM(H{C_FIRST_S}:H{C_LAST_S})", TOTAL["gross_amt"], NUM2_FMT),
        (f"=IF(E{c_tr}>0,ROUND(F{c_tr}/E{c_tr},2),0)", TOTAL["avg_net"], NUM2_FMT),
        (f"=IF(D{c_tr}>0,ROUND(AVERAGE({DET}!$T${D_FIRST}:$T${D_LAST}),6),0)", TOTAL["avg_dev"], RATIO6_FMT),
        (f"=SUM(K{C_FIRST_S}:K{C_LAST_S})", len(low_recs), INT_FMT),
        (f"=SUM(L{C_FIRST_S}:L{C_LAST_S})", len(strax_recs), INT_FMT),
        (f"=SUM(M{C_FIRST_S}:M{C_LAST_S})", len(viol_recs), INT_FMT),
        (None, "—", None),
], 1):
    if f:
        put(ws_c, c_tr, col, (f, cache), fmt=fmt, bold=True)
    else:
        put(ws_c, c_tr, col, cache if cache is not None else "", bold=True)
put(ws_c, c_tr, 1, "合计", bold=True)
autowidth(ws_c, [10, 16, 30, 10, 12, 14, 14, 14, 11, 12, 10, 10, 10, 18])
wrap_all(ws_c)
print("channel sheet done")

# ---- Sheet7 低价违规与跨区串价清单 ----
v_head = ["序号", "单据号", "SKU编码", "SKU名称", "经销商编码", "经销商名称", "所属大区",
          "渠道编码", "渠道名称", "违规类型", "实际到手价", "最低零售价", "授权价盘价",
          "价盘偏离率", "跨区基准到手价", "低于最低零售价差额", "低于串价判定线差额",
          "证据编号", "证据来源", "采集日期", "核验方式", "复核人", "整改建议"]
for ccol, h in enumerate(v_head, 1):
    put(ws_v, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_v.cell(row=1, column=1,
          value=f"{ENTITY} · 低价违规与跨区串价风险清单（{len(viol_recs)}条违规记录）").font = TITLE_FONT
ws_v.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(v_head))
# 违规记录排序：双重违规优先→低价违规→串价风险；组内按经销商+SKU
viol_sorted = sorted(viol_recs, key=lambda r: (
    0 if r["viol_type"] == "低价违规+跨区串价风险" else (1 if r["_low"] else 2),
    r["dealer"], r["sku"], r["chan"]))
ri = 4
for r in viol_sorted:
    k = rec_key(r)
    s2row = D_FIRST + (k[1] * N_CHAN + k[2]) * N_DEALER + k[0]
    vals = [
        ri - 3, f"PE-{s2row - D_FIRST + 1:04d}", r["sku"], r["sku_name"],
        r["dealer"], r["dealer_name"], r["region"], r["chan"], r["chan_name"],
        (f"=IF(AND({DET}!U{s2row}=\"低价违规\",{DET}!W{s2row}=\"跨区串价风险\"),"
          f"\"低价违规+跨区串价风险\",IF({DET}!U{s2row}=\"低价违规\",\"低价违规\",\"跨区串价风险\"))",
         r["viol_type"]),
        (f"={DET}!S{s2row}", r["net"]),
        (f"={DET}!K{s2row}", r["msrp"]),
        (f"={DET}!J{s2row}", r["auth"]),
        (f"={DET}!T{s2row}", r["dev"]),
        (f"={DET}!V{s2row}", float(r["_median"])),
        (f"=ROUND(L{ri}-K{ri},2)", q2(r["msrp"] - r["net"])),
        (f"=ROUND(ROUND(O{ri}*0.95,2)-K{ri},2)", q2(r["_thr"] - r["net"])),
        r["ev_id"], r["ev_src"], r["obs_date"], r["check"], r["reviewer"], r["fix"],
    ]
    fmts = {11: NUM2_FMT, 12: NUM2_FMT, 13: NUM2_FMT, 14: RATIO6_FMT, 15: NUM2_FMT,
            16: NUM2_FMT, 17: NUM2_FMT, 20: DATE_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_v, ri, col, val, fmt=fmts.get(col))
    ri += 1
V_LAST = ri - 1
v_tr = V_LAST + 1
vtype_counts = defaultdict(int)
for r in viol_recs:
    vtype_counts[r["viol_type"]] += 1
# 合计行：违规类型分布说明（静态文本）
put(ws_v, v_tr, 1, "违规类型分布", bold=True)
put(ws_v, v_tr, 10, f"双重违规{vtype_counts.get('低价违规+跨区串价风险', 0)}条 / "
                     f"低价违规{vtype_counts.get('低价违规', 0)}条 / "
                     f"跨区串价风险{vtype_counts.get('跨区串价风险', 0)}条")
put(ws_v, v_tr + 1, 1, "涉及经销商", bold=True)
_vdealers = sorted(set(r["dealer"] for r in viol_recs))
put(ws_v, v_tr + 1, 10, f"{len(_vdealers)}家：{'、'.join(_vdealers)}")
put(ws_v, v_tr + 2, 1, "涉及SKU", bold=True)
_vskus = sorted(set(r["sku"] for r in viol_recs))
put(ws_v, v_tr + 2, 10, f"{len(_vskus)}个")
autowidth(ws_v, [7, 10, 11, 30, 10, 28, 9, 9, 15, 20, 11, 11, 11, 10, 13, 14, 14,
                 15, 38, 11, 11, 13, 60])
wrap_all(ws_v)
print("violation sheet done")

# ---- Sheet8 整改建议与归集闭合校验 ----
fx_head = ["经销商编码", "经销商名称", "所属大区", "违规记录数", "判定等级", "违规记录占比",
           "整改措施", "责任部门", "整改时限"]
for ccol, h in enumerate(fx_head, 1):
    put(ws_fx, 8, ccol, h, bold=True, fill=HDR_FILL)
ws_fx.cell(row=1, column=1,
           value=f"{ENTITY} · 经销商价格执行整改建议（按违规记录数分级）").font = TITLE_FONT
ws_fx.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(fx_head))
FIX_DEPT = {"合规标杆": "渠道价格合规组", "一般关注": "渠道价格合规组+区部",
            "重点整改": "渠道价格合规组+区部+财务共享中心", "高风险经销商": "渠道价格合规组+合规部+管理层"}
FIX_DUE = {"合规标杆": "季度常规复核", "一般关注": "30日", "重点整改": "15日", "高风险经销商": "立即"}
ri = 9
for di, d in enumerate(DEALERS):
    s4row = D_FIRST_S + di
    a = DEALER_AGG[d[0]]
    tier = a["tier"]
    vals = [
        d[0], d[1], d[2],
        (f"={DSG}!O{s4row}", a["viol"]),
        (f"={DSG}!Q{s4row}", tier),
        (f"={DSG}!P{s4row}", pct6_ratio(a["viol"], a["count"])),
        (f"={DSG}!R{s4row}", DEALER_FIX[tier]),
        FIX_DEPT[tier], FIX_DUE[tier],
    ]
    fmts = {4: INT_FMT, 6: RATIO6_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_fx, ri, col, val, fmt=fmts.get(col))
    ri += 1
FX_LAST = ri - 1
# SKU层治理建议（违规记录数>5的SKU）
ws_fx.cell(row=FX_LAST + 2, column=1,
           value="SKU层面治理：违规记录数>5的SKU启动全渠道价格治理（统一促销审批、复核价盘执行、必要时调整授权价）").font = NOTE_FONT
ws_fx.merge_cells(start_row=FX_LAST + 2, start_column=1, end_row=FX_LAST + 2, end_column=9)
SKU_FIX_LIST = [s for s in SKUS if SKU_AGG[s[0]]["viol"] > 5]
put(ws_fx, FX_LAST + 3, 1, "需全渠道治理SKU：" +
    ("、".join(f"{s[0]}({SKU_AGG[s[0]]['viol']}条)" for s in SKU_FIX_LIST) if SKU_FIX_LIST else "无"),
    bold=True)
ws_fx.merge_cells(start_row=FX_LAST + 3, start_column=1, end_row=FX_LAST + 3, end_column=9)

# ---- 归集闭合校验表 ----
CLS_ROW = FX_LAST + 5
ws_fx.cell(row=CLS_ROW - 1, column=1, value="归集闭合校验（五级归集差异必须为0）").font = TITLE_FONT
cls_head = ["校验项目", "明细归集层", "经销商×SKU层", "经销商层", "SKU层", "渠道层", "最大绝对差", "判定"]
for ccol, h in enumerate(cls_head, 1):
    put(ws_fx, CLS_ROW, ccol, h, bold=True, fill=HDR_FILL)
def cls_row(rr, name, money, forms):
    """forms: dict level->(formula_str, cache)。五级差异取与明细层的最大绝对差。"""
    put(ws_fx, rr, 1, name, bold=True)
    for li, lv in enumerate(["det", "ds", "d", "s", "c"], 2):
        f, c = forms[lv]
        put(ws_fx, rr, li, (f, c), fmt=(NUM2_FMT if money else INT_FMT), bold=True)
    mx = (f'=MAX(ABS(B{rr}-C{rr}),ABS(B{rr}-D{rr}),ABS(B{rr}-E{rr}),ABS(B{rr}-F{rr}))')
    gcache = 0.0 if money else 0
    put(ws_fx, rr, 7, (f"=ROUND({mx},2)" if money else mx, gcache),
        fmt=(NUM2_FMT if money else INT_FMT), bold=True)
    put(ws_fx, rr, 8, ('=IF(G{0}=0,"闭合","不闭合")'.format(rr), "闭合"), bold=True)

CLS_FIRST = CLS_ROW + 1
# 指标定义：(名称, 金额?, {层:公式})
M = {}
# 1 价格执行记录数
M["价格执行记录数"] = (False, {
    "det": (f"=COUNTA({DET}!$A${D_FIRST}:$A${D_LAST})", N_RECORDS),
    "ds":  (f"=SUM({DSX}!$J${DS_FIRST}:$J${DS_LAST})", N_RECORDS),
    "d":   (f"=SUM({DSG}!$E${D_FIRST_S}:$E${D_LAST_S})", N_RECORDS),
    "s":   (f"=SUM({SSH}!$G${S_FIRST_S}:$G${S_LAST_S})", N_RECORDS),
    "c":   (f"=SUM({CSH}!$D${C_FIRST_S}:$D${C_LAST_S})", N_RECORDS)})
# 2 核验销量合计
M["核验销量合计"] = (False, {
    "det": (f"=SUM({DET}!$R${D_FIRST}:$R${D_LAST})", TOTAL["qty"]),
    "ds":  (f"=SUM({DSX}!$K${DS_FIRST}:$K${DS_LAST})", TOTAL["qty"]),
    "d":   (f"=SUM({DSG}!$F${D_FIRST_S}:$F${D_LAST_S})", TOTAL["qty"]),
    "s":   (f"=SUM({SSH}!$H${S_FIRST_S}:$H${S_LAST_S})", TOTAL["qty"]),
    "c":   (f"=SUM({CSH}!$E${C_FIRST_S}:$E${C_LAST_S})", TOTAL["qty"])})
# 3 到手金额合计
M["到手金额合计"] = (True, {
    "det": (f"=SUM({DET}!$X${D_FIRST}:$X${D_LAST})", TOTAL["net_amt"]),
    "ds":  (f"=SUM({DSX}!$L${DS_FIRST}:$L${DS_LAST})", TOTAL["net_amt"]),
    "d":   (f"=SUM({DSG}!$G${D_FIRST_S}:$G${D_LAST_S})", TOTAL["net_amt"]),
    "s":   (f"=SUM({SSH}!$I${S_FIRST_S}:$I${S_LAST_S})", TOTAL["net_amt"]),
    "c":   (f"=SUM({CSH}!$F${C_FIRST_S}:$F${C_LAST_S})", TOTAL["net_amt"])})
# 4 出货金额合计
M["出货金额合计"] = (True, {
    "det": (f"=SUM({DET}!$Y${D_FIRST}:$Y${D_LAST})", TOTAL["ship_amt"]),
    "ds":  (f"=SUM({DSX}!$M${DS_FIRST}:$M${DS_LAST})", TOTAL["ship_amt"]),
    "d":   (f"=SUM({DSG}!$H${D_FIRST_S}:$H${D_LAST_S})", TOTAL["ship_amt"]),
    "s":   (f"=SUM({SSH}!$J${S_FIRST_S}:$J${S_LAST_S})", TOTAL["ship_amt"]),
    "c":   (f"=SUM({CSH}!$G${C_FIRST_S}:$G${C_LAST_S})", TOTAL["ship_amt"])})
# 5 毛利额合计
M["毛利额合计"] = (True, {
    "det": (f"=SUM({DET}!$Z${D_FIRST}:$Z${D_LAST})", TOTAL["gross_amt"]),
    "ds":  (f"=SUM({DSX}!$N${DS_FIRST}:$N${DS_LAST})", TOTAL["gross_amt"]),
    "d":   (f"=SUM({DSG}!$I${D_FIRST_S}:$I${D_LAST_S})", TOTAL["gross_amt"]),
    "s":   (f"=SUM({SSH}!$K${S_FIRST_S}:$K${S_LAST_S})", TOTAL["gross_amt"]),
    "c":   (f"=SUM({CSH}!$H${C_FIRST_S}:$H${C_LAST_S})", TOTAL["gross_amt"])})
# 6 低价违规次数
M["低价违规次数"] = (False, {
    "det": (f"=COUNTIF({DET}!$U${D_FIRST}:$U${D_LAST},\"低价违规\")", len(low_recs)),
    "ds":  (f"=SUM({DSX}!$Q${DS_FIRST}:$Q${DS_LAST})", len(low_recs)),
    "d":   (f"=SUM({DSG}!$L${D_FIRST_S}:$L${D_LAST_S})", len(low_recs)),
    "s":   (f"=SUM({SSH}!$N${S_FIRST_S}:$N${S_LAST_S})", len(low_recs)),
    "c":   (f"=SUM({CSH}!$K${C_FIRST_S}:$K${C_LAST_S})", len(low_recs))})
# 7 跨区串价风险次数
M["跨区串价风险次数"] = (False, {
    "det": (f"=COUNTIF({DET}!$W${D_FIRST}:$W${D_LAST},\"跨区串价风险\")", len(strax_recs)),
    "ds":  (f"=SUM({DSX}!$R${DS_FIRST}:$R${DS_LAST})", len(strax_recs)),
    "d":   (f"=SUM({DSG}!$M${D_FIRST_S}:$M${D_LAST_S})", len(strax_recs)),
    "s":   (f"=SUM({SSH}!$O${S_FIRST_S}:$O${S_LAST_S})", len(strax_recs)),
    "c":   (f"=SUM({CSH}!$L${C_FIRST_S}:$L${C_LAST_S})", len(strax_recs))})
# 8 违规记录数
M["违规记录数"] = (False, {
    "det": (f"=SUM({DET}!$AA${D_FIRST}:$AA${D_LAST})", len(viol_recs)),
    "ds":  (f"=SUM({DSX}!$S${DS_FIRST}:$S${DS_LAST})", len(viol_recs)),
    "d":   (f"=SUM({DSG}!$O${D_FIRST_S}:$O${D_LAST_S})", len(viol_recs)),
    "s":   (f"=SUM({SSH}!$P${S_FIRST_S}:$P${S_LAST_S})", len(viol_recs)),
    "c":   (f"=SUM({CSH}!$M${C_FIRST_S}:$M${C_LAST_S})", len(viol_recs))})

ri = CLS_FIRST
for name, (money, forms) in M.items():
    cls_row(ri, name, money, forms)
    ri += 1
CLS_LAST = ri - 1
# 闭合结论行
put(ws_fx, CLS_LAST + 2, 1, "闭合结论", bold=True)
put(ws_fx, CLS_LAST + 2, 7,
    (f'=IF(COUNTIF(H{CLS_FIRST}:H{CLS_LAST},"不闭合")=0,"全部指标五级归集闭合，差异=0","存在不闭合项")',
     "全部指标五级归集闭合，差异=0"), bold=True)
autowidth(ws_fx, [16, 14, 30, 10, 12, 10, 12, 14, 40])
wrap_all(ws_fx)
print("fix+closure sheet done")

# ---- Sheet1 价格核验结论总览 ----
ws_sum.cell(row=1, column=1,
            value=f"{ENTITY} · 经销商价格执行核验结论总览（{PERIOD_START}~{PERIOD_END}）").font = TITLE_FONT
ws_sum.merge_cells(start_row=1, start_column=1, end_row=1, end_column=4)

# 一、核验概况
ws_sum.cell(row=3, column=1, value="一、核验概况").font = TITLE_FONT
overview = [
    ("核验期间", "2026-04-01 至 2026-06-30（共91天，季度核验）", "价格执行观察期"),
    ("核验范围", f"{N_DEALER}家经销商 × {N_SKU}个核心SKU × {N_CHAN}个价格执行渠道 = {N_RECORDS}条价格执行记录",
     "SKU×经销商×渠道三级全覆盖"),
    ("价格口径", "八类：授权价盘价/最低零售价/经销商出货价/平台挂牌价/优惠券/满减/直播专享价/发票成交价",
     "详见附件02口径定义"),
    ("核验基准日", AUDIT_DATE.isoformat(), "总部价格合规组终审"),
    ("复核节点", "经销商自查2026-06-20→区部复核2026-06-27→总部终审2026-07-10", "三级复核留痕"),
]
ri = 4
for a, b, c in overview:
    put(ws_sum, ri, 1, a, bold=True)
    put(ws_sum, ri, 2, b)
    put(ws_sum, ri, 3, c)
    ws_sum.merge_cells(start_row=ri, start_column=3, end_row=ri, end_column=4)
    ri += 1

# 二、核心核验指标
ws_sum.cell(row=ri + 1, column=1, value="二、核心核验指标").font = TITLE_FONT
ri += 2
for ccol, h in enumerate(["指标", "数值", "口径说明"], 1):
    put(ws_sum, ri, ccol, h, bold=True, fill=HDR_FILL)
ri += 1
KPI_FIRST = ri
kpi_rows = [
    ("价格执行记录数（条）",
     (f"=COUNTA({DET}!$A${D_FIRST}:$A${D_LAST})", N_RECORDS),
     "明细归集层记录条数", INT_FMT),
    ("核验销量合计（件）",
     (f"=SUM({DET}!$R${D_FIRST}:$R${D_LAST})", TOTAL["qty"]),
     "各记录核验销量加总", INT_FMT),
    ("到手金额合计（元）",
     (f"=SUM({DET}!$X${D_FIRST}:$X${D_LAST})", TOTAL["net_amt"]),
     "实际到手价×销量", NUM2_FMT),
    ("出货金额合计（元）",
     (f"=SUM({DET}!$Y${D_FIRST}:$Y${D_LAST})", TOTAL["ship_amt"]),
     "经销商出货价×销量", NUM2_FMT),
    ("毛利额合计（元）",
     (f"=SUM({DET}!$Z${D_FIRST}:$Z${D_LAST})", TOTAL["gross_amt"]),
     "到手金额-出货金额", NUM2_FMT),
    ("平均到手价（元）",
     ("=IF(B{qty}>0,ROUND(B{net}/B{qty},2),0)", TOTAL["avg_net"]),
     "到手金额/销量", NUM2_FMT),
    ("平均价盘偏离率",
     (f"=ROUND(AVERAGE({DET}!$T${D_FIRST}:$T${D_LAST}),6)", TOTAL["avg_dev"]),
     "到手价相对授权价盘价偏离", RATIO6_FMT),
    ("低价违规次数（条）",
     (f"=COUNTIF({DET}!$U${D_FIRST}:$U${D_LAST},\"低价违规\")", len(low_recs)),
     "到手价<最低零售价", INT_FMT),
    ("跨区串价风险次数（条）",
     (f"=COUNTIF({DET}!$W${D_FIRST}:$W${D_LAST},\"跨区串价风险\")", len(strax_recs)),
     "到手价<跨区中位价×95%", INT_FMT),
    ("违规记录数（条，去重）",
     (f"=SUM({DET}!$AA${D_FIRST}:$AA${D_LAST})", len(viol_recs)),
     "同一记录只计一次", INT_FMT),
    ("违规记录占比",
     ("=IF(B{cnt}>0,ROUND(B{viol}/B{cnt},6),0)", pct6_ratio(len(viol_recs), N_RECORDS)),
     "违规记录数/执行记录数", RATIO6_FMT),
]
# 行号映射：KPI_FIRST 起，指标行内 B 列引用需回填
qty_row = KPI_FIRST + 1
net_row = KPI_FIRST + 2
cnt_row = KPI_FIRST
viol_row = KPI_FIRST + 9
for name, (f, cache), note, fmt in kpi_rows:
    if "{qty}" in f:
        f = f.format(qty=qty_row, net=net_row)
    if "{cnt}" in f:
        f = f.format(cnt=cnt_row, viol=viol_row)
    put(ws_sum, ri, 1, name, bold=True)
    put(ws_sum, ri, 2, (f, cache), fmt=fmt, bold=True)
    put(ws_sum, ri, 3, note)
    ws_sum.merge_cells(start_row=ri, start_column=3, end_row=ri, end_column=4)
    ri += 1
KPI_LAST = ri - 1
put(ws_sum, ri, 1, "恰压线判例数", bold=True)
put(ws_sum, ri, 2, 4, fmt=INT_FMT, bold=True)
put(ws_sum, ri, 3, "恰=最低零售价合规1/恰=最低零售价-0.01违规1/恰=串价线合规1/恰=串价线下0.01串价1")
ws_sum.merge_cells(start_row=ri, start_column=3, end_row=ri, end_column=4)
ri += 2

# 三、经销商分级分布
tier_names = ["合规标杆", "一般关注", "重点整改", "高风险经销商"]
tier_counts = {t: sum(1 for d in DEALER_CODES if DEALER_AGG[d]["tier"] == t) for t in tier_names}
ws_sum.cell(row=ri, column=1, value="三、经销商分级分布").font = TITLE_FONT
ri += 1
for ccol, h in enumerate(["判定等级", "经销商数", "占比", "说明"], 1):
    put(ws_sum, ri, ccol, h, bold=True, fill=HDR_FILL)
ri += 1
TIER_FIRST = ri
for t in tier_names:
    put(ws_sum, ri, 1, t, bold=True)
    put(ws_sum, ri, 2, (f'=COUNTIF({DSG}!$Q${D_FIRST_S}:$Q${D_LAST_S},"{t}")', tier_counts[t]),
        fmt=INT_FMT, bold=True)
    put(ws_sum, ri, 3, (f"=IF($B${TIER_FIRST + 4}>0,ROUND(B{ri}/$B${TIER_FIRST + 4},6),0)",
                        pct6_ratio(tier_counts[t], N_DEALER)), fmt=RATIO6_FMT, bold=True)
    put(ws_sum, ri, 4, DEALER_FIX[t])
    ri += 1
put(ws_sum, ri, 1, "合计", bold=True)
put(ws_sum, ri, 2, (f"=SUM(B{TIER_FIRST}:B{TIER_FIRST + 3})", N_DEALER), fmt=INT_FMT, bold=True)
put(ws_sum, ri, 3, (f"=IF(B{ri}>0,ROUND(B{ri}/B{ri},6),0)", 1.0), fmt=RATIO6_FMT, bold=True)
put(ws_sum, ri, 4, "分级依据：核验期违规记录数（0/1-3/4-9/≥10）")
ri += 2

# 四、渠道违规分布
ws_sum.cell(row=ri, column=1, value="四、渠道违规分布").font = TITLE_FONT
ri += 1
for ccol, h in enumerate(["渠道编码", "渠道名称", "执行记录数", "违规记录数", "违规记录占比"], 1):
    put(ws_sum, ri, ccol, h, bold=True, fill=HDR_FILL)
ri += 1
CHAN_TAB_FIRST = ri
for ci2, c in enumerate(CHANNELS):
    a = CHAN_AGG[c[0]]
    s6row = C_FIRST_S + ci2
    put(ws_sum, ri, 1, c[0], bold=True)
    put(ws_sum, ri, 2, c[1])
    put(ws_sum, ri, 3, (f"={CSH}!D{s6row}", a["count"]), fmt=INT_FMT, bold=True)
    put(ws_sum, ri, 4, (f"={CSH}!M{s6row}", a["viol"]), fmt=INT_FMT, bold=True)
    put(ws_sum, ri, 5, (f"=IF(C{ri}>0,ROUND(D{ri}/C{ri},6),0)",
                        pct6_ratio(a["viol"], a["count"])), fmt=RATIO6_FMT, bold=True)
    ri += 1
put(ws_sum, ri, 1, "合计", bold=True)
put(ws_sum, ri, 3, (f"=SUM(C{CHAN_TAB_FIRST}:C{CHAN_TAB_FIRST + 2})", N_RECORDS), fmt=INT_FMT, bold=True)
put(ws_sum, ri, 4, (f"=SUM(D{CHAN_TAB_FIRST}:D{CHAN_TAB_FIRST + 2})", len(viol_recs)), fmt=INT_FMT, bold=True)
put(ws_sum, ri, 5, (f"=IF(C{ri}>0,ROUND(D{ri}/C{ri},6),0)",
                    pct6_ratio(len(viol_recs), N_RECORDS)), fmt=RATIO6_FMT, bold=True)
ri += 2

# 五、核验结论
ws_sum.cell(row=ri, column=1, value="五、核验结论").font = TITLE_FONT
ri += 1
_tnames = {t: tier_counts[t] for t in tier_names}
_high_risk = [d for d in DEALER_CODES if DEALER_AGG[d]["tier"] == "高风险经销商"]
_mid = [d for d in DEALER_CODES if DEALER_AGG[d]["tier"] == "重点整改"]
_chan_rank = sorted(CHANNELS, key=lambda c: -CHAN_AGG[c[0]]["viol"])
concl = [
    f"本期核验{N_RECORDS}条价格执行记录：低价违规{len(low_recs)}条、跨区串价风险{len(strax_recs)}条，"
    f"违规记录{len(viol_recs)}条（去重），违规记录占比{pct6_ratio(len(viol_recs), N_RECORDS):.6f}。",
    f"经销商分级：合规标杆{_tnames['合规标杆']}家、一般关注{_tnames['一般关注']}家、"
    f"重点整改{_tnames['重点整改']}家（{'、'.join(_mid) if _mid else '无'}）、"
    f"高风险经销商{_tnames['高风险经销商']}家（{'、'.join(_high_risk) if _high_risk else '无'}）。",
    f"渠道分布：违规记录最多渠道为{_chan_rank[0][1]}（{CHAN_AGG[_chan_rank[0][0]]['viol']}条），"
    f"其次{_chan_rank[1][1]}（{CHAN_AGG[_chan_rank[1][0]]['viol']}条）、"
    f"{_chan_rank[2][1]}（{CHAN_AGG[_chan_rank[2][0]]['viol']}条）。",
    "整改要求：高风险/重点整改经销商限期整改并暂停相关支持；违规SKU启动全渠道价格治理；"
    "证据链字段齐全后纳入季度常规复核。",
]
for txt in concl:
    put(ws_sum, ri, 1, txt)
    ws_sum.merge_cells(start_row=ri, start_column=1, end_row=ri, end_column=4)
    ri += 1
put(ws_sum, ri + 1, 1, "数据来源：附件04采集台账；计算口径：附件02判定规范；明细见本底稿各测算表。",
    )
ws_sum.cell(row=ri + 1, column=1).font = NOTE_FONT
ws_sum.merge_cells(start_row=ri + 1, start_column=1, end_row=ri + 1, end_column=4)
autowidth(ws_sum, [30, 14, 46, 30])
wrap_all(ws_sum)
print("summary sheet done")

# ============================================================
# 十二、保存交付物 + OOXML 缓存注入 + 回读校验
# ============================================================
deliv_name = "棉朵BloomBaby_经销商价格执行核验底稿.xlsx"
deliv_path = os.path.join(DEL, deliv_name)
expected = save_with_cache(wb, deliv_path)
errors = verify_formula_cache(deliv_path, expected)
if errors:
    for e in errors[:30]:
        print("CACHE-ERR:", e)
    raise SystemExit(f"公式缓存回读 {len(errors)} 处不一致")
print("deliverable saved:", deliv_name, "| formula cells:", len(expected))

# ============================================================
# 十三、语义复核（openpyxl 复算关键勾稽）
# ============================================================
wbk = openpyxl.load_workbook(deliv_path, data_only=True)
errs = []
def cellv(sheet, coord):
    return wbk[sheet][coord].value
# 抽查缓存值与 Python 聚合一致性：
# 抽查明细层最后一行与 Python records[-1]
last = records[-1]
row_last = D_LAST
checks = [
    ("价格执行明细归集", f"S{row_last}", float(last["net"])),
    ("价格执行明细归集", f"T{row_last}", float(last["dev"])),
    ("价格执行明细归集", f"X{row_last}", float(last["net_amt"])),
    ("价格执行明细归集", f"Z{row_last}", float(last["gross_amt"])),
    ("经销商价格执行测算", "O11", float(DEALER_AGG["CQD02"]["viol"])),
    ("SKU价格执行测算", "P13", float(SKU_AGG["BB-MT01"]["viol"])),
    ("渠道价格口径分析", "M6", float(CHAN_AGG["CHI"]["viol"])),
    ("低价违规与跨区串价清单", "J4", viol_sorted[0]["viol_type"] if isinstance(viol_sorted[0]["viol_type"], str) else None),
]
for sh, coord, exp in checks:
    v = cellv(sh, coord)
    if isinstance(exp, float):
        if v is None or abs(float(v) - exp) > 1e-6:
            errs.append(f"{sh}!{coord}={v} != {exp}")
    elif exp is not None:
        if v != exp:
            errs.append(f"{sh}!{coord}={v} != {exp}")
# 2) 闭合校验行全为0
for i in range(CLS_FIRST, CLS_LAST + 1):
    gv = cellv("整改建议与归集闭合校验", f"G{i}")
    if gv is None or abs(float(gv)) > 0.005:
        errs.append(f"闭合校验行{i} G={gv}")
        break
# 3) 经销商×SKU 层合计=明细合计（抽查到手金额）
ds_sum = sum(float(DS_AGG[k]["net_amt"]) for k in DS_AGG)
if abs(ds_sum - float(TOTAL["net_amt"])) > 0.005:
    errs.append("经销商×SKU层到手金额合计与总计不符")
assert not errs, "语义复核失败: " + "; ".join(errs)
print("semantic recheck OK")

# ============================================================
# 十四、统计与断言
# ============================================================
stats = {
    "tid": TID,
    "entity": ENTITY,
    "legal_entity": LEGAL_ENTITY,
    "period": {"start": PERIOD_START.isoformat(), "end": PERIOD_END.isoformat(),
               "days": PERIOD_DAYS},
    "audit_date": AUDIT_DATE.isoformat(),
    "review_date": REVIEW_DATE.isoformat(),
    "dealers": len(DEALERS),
    "skus": len(SKUS),
    "channels": len(CHANNELS),
    "records": N_RECORDS,
    "total_qty": int(TOTAL["qty"]),
    "total_net_amount": float(TOTAL["net_amt"]),
    "total_ship_amount": float(TOTAL["ship_amt"]),
    "total_gross_amount": float(TOTAL["gross_amt"]),
    "avg_net_price": float(TOTAL["avg_net"]),
    "avg_price_deviation": float(TOTAL["avg_dev"]),
    "low_price_violations": len(low_recs),
    "cross_region_undercut_risks": len(strax_recs),
    "violation_records_distinct": len(viol_recs),
    "violation_record_rate": pct6_ratio(len(viol_recs), N_RECORDS),
    "violation_type_counts": {k: v for k, v in vtype_counts.items()},
    "dealer_tiers": {t: tier_counts[t] for t in tier_names},
    "dealer_violations": {d: DEALER_AGG[d]["viol"] for d in DEALER_CODES},
    "dealer_tier_detail": {d: DEALER_AGG[d]["tier"] for d in DEALER_CODES},
    "sku_violations": {s: SKU_AGG[s]["viol"] for s in SKU_CODES},
    "channel_violations": {c: CHAN_AGG[c]["viol"] for c in CHAN_CODES},
    "region_violations": {g: REGION_AGG[g]["viol"] for g in REGIONS},
    "boundary_cases": {
        "msrp_equal_pass": "HZD02×BB-C01×CHP 到手价84.00=最低零售价84.00 判合规",
        "msrp_minus_001_fail": "TJD02×BB-F02×CHL 到手价63.99=最低零售价-0.01 判违规",
        "strax_line_pass": "CDD01×BB-T01×CHI 到手价190.00=串价线190.00 判合规",
        "strax_minus_001_flag": "SZD02×BB-T01×CHI 到手价189.99<串价线190.00 判串价风险",
    },
    "attachments": [
        "附件01_价格执行核验任务总账.xlsx",
        "附件02_价格口径与判定规范.xlsx",
        "附件03_授权价盘与经销商出货价.xlsx",
        "附件04_渠道价格执行采集台账.xlsx",
        "附件05_跨区分区与证据链规范.xlsx",
    ],
    "deliverable": deliv_name,
    "assertions": {
        "records_eq_240": N_RECORDS == 240,
        "dealers_eq_8": len(DEALERS) == 8,
        "skus_eq_10": len(SKUS) == 10,
        "channels_eq_3": len(CHANNELS) == 3,
        "low_eq_target_plus_dual": len(low_recs) == len(LOW_KEYS) + _dual_desig,
        "hz_dealer_clean": all(not r["_low"] and not r["_strax"] for r in hz_recs),
        "dealer_layer_net_eq_total": abs(q2(sum(a["net_amt"] for a in DEALER_AGG.values())) - TOTAL["net_amt"]) == 0,
        "sku_layer_net_eq_total": abs(q2(sum(a["net_amt"] for a in SKU_AGG.values())) - TOTAL["net_amt"]) == 0,
        "channel_layer_net_eq_total": abs(q2(sum(a["net_amt"] for a in CHAN_AGG.values())) - TOTAL["net_amt"]) == 0,
        "ds_layer_net_eq_total": abs(q2(sum(a["net_amt"] for a in DS_AGG.values())) - TOTAL["net_amt"]) == 0,
        "closure_rows_all_zero": all(
            abs(D(cellv("整改建议与归集闭合校验", f"G{i}") or 0)) <= D("0.005")
            for i in range(CLS_FIRST, CLS_LAST + 1)),
        "period_days_eq_91": PERIOD_DAYS == 91,
        "boundary_cases_hold": (
            b_pass["net"] == D("84.00") and not b_pass["_low"]
            and b_under["net"] == D("63.99") and b_under["_low"]
            and b_stax_line["net"] == D("190.00") and not b_stax_line["_strax"]
            and b_stax_under["net"] == D("189.99") and b_stax_under["_strax"]),
    },
}
# 公式缓存核对（节点计数 + 回读缓存值比对）
wb2 = openpyxl.load_workbook(deliv_path, data_only=False)
wbv = openpyxl.load_workbook(deliv_path, data_only=True)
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
}
assert formula_nodes == cached_formula_nodes, f"公式缓存缺失 {formula_nodes - cached_formula_nodes}"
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
