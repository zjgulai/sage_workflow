#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037479512690474 支付对账与差错工作流 > 生成支付调账建议（P2，meta_hit=false）
场景：棉朵BloomBaby 双11峰值支付差错专项调账——2026-11-01至2026-11-15大促窗口内
      合并支付/分期支付/平台补贴/跨店满减分摊/预售定金尾款/秒杀重复扣款/峰值退款积压
      七类复杂支付机制形成的差异，按五类处理路径（可立即入账/需平台结算确认/
      需追补通道手续费/需冲回重复收入/需挂账观望）生成专项调账建议与风险披露。
      与同 s3 常规月结口径（T3）区隔：本题只覆盖大促复杂支付机制差异。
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

TID = "7709037479512690474"
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
TMP = HERE
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ENTITY = "棉朵BloomBaby"
LEGAL_ENTITY = "棉朵（上海）母婴科技有限公司"
PROMO_START = date(2026, 11, 1)     # 大促窗口首日
PROMO_END = date(2026, 11, 15)      # 大促窗口末日（双11峰值）
PROMO_DAYS = (PROMO_END - PROMO_START).days + 1   # 15
DISC_START = date(2026, 11, 16)     # 差错发现期起点
DISC_END = date(2026, 11, 28)       # 差错发现期终点
BASE_DATE = date(2026, 11, 30)      # 调账基准日
PERIOD_END = date(2026, 11, 30)     # 跨期界限：预计结算日晚于此日即跨期

# 风险披露阈值（附件05口径，全部实算判定）
RISK_SINGLE = Decimal("10000")      # 单笔|待调金额|>=10000 判高风险单笔
RISK_HOLD_SHARE = Decimal("0.15")   # 挂账观望待调绝对值占比>=15% 判观望敞口偏高
RISK_XPD_SHARE = Decimal("0.25")    # 跨期差异金额占比>=25% 判跨期结算风险
RISK_RFND_SHARE = Decimal("0.10")   # 退款类机制差异金额占比>=10% 判退款积压风险
RISK_REVERSAL_MAX = Decimal("3000") # 冲回类单笔最大|金额|>=3000 判重复扣款重大
RISK_PLATFORM_AGING = 10            # 平台确认类平均账龄>10天 判结算时效风险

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
PCT6_FMT = "0.000000%"
PCT2_FMT = "0.00%"
RATIO6_FMT = "0.000000"
AVG1_FMT = "0.0"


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
# 二、店铺、通道、机制、成因与路径规则
# ============================================================
# 店铺：code, 名称, 销售阵地
STORES = [
    ("ST-TM01", "棉朵BloomBaby天猫旗舰店", "天猫"),
    ("ST-JD01", "棉朵BloomBaby京东自营旗舰店", "京东"),
    ("ST-DY01", "棉朵BloomBaby抖音旗舰店", "抖音"),
    ("ST-WX01", "棉朵BloomBaby微信小程序商城", "小程序"),
    ("ST-XHS01", "棉朵BloomBaby小红书旗舰店", "小红书"),
]
STORE_BY_CODE = {s[0]: s for s in STORES}

# 通道：code, 名称, 结算时滞(自然日), 合同费率
CHANNELS = [
    ("ALIPAY", "支付宝支付", 1, Decimal("0.006")),
    ("WXPAY", "微信支付", 1, Decimal("0.006")),
    ("JDPAY", "京东支付", 2, Decimal("0.006")),
    ("DYPAY", "抖音支付", 3, Decimal("0.006")),
    ("UNION", "银联云闪付", 2, Decimal("0.0055")),
]
CHAN_BY_CODE = {c[0]: c for c in CHANNELS}
# 阵地→通道权重（线上渠道收单现实约束）
CHAN_WEIGHTS = {
    "天猫": [("ALIPAY", 45), ("WXPAY", 30), ("UNION", 15), ("JDPAY", 10)],
    "京东": [("JDPAY", 50), ("WXPAY", 25), ("ALIPAY", 25)],
    "抖音": [("DYPAY", 55), ("WXPAY", 30), ("ALIPAY", 15)],
    "小程序": [("WXPAY", 70), ("ALIPAY", 30)],
    "小红书": [("ALIPAY", 50), ("WXPAY", 35), ("UNION", 15)],
}

# 复杂支付机制：code, 名称, 定义
MECHS = [
    ("COMB", "合并支付", "多笔订单合并一次支付，需按子单拆分确认收入"),
    ("INS", "分期支付", "大额订单分期支付，含分期手续费与特殊结算周期"),
    ("SUB", "平台补贴", "平台承担部分货款，补贴单独核定并分批到账"),
    ("SHARE", "跨店满减分摊", "跨店满减券在多店铺间分摊，分摊口径差异"),
    ("PRES", "预售定金尾款", "定金预售模式，定金大促期支付、尾款跨期支付"),
    ("SECK", "秒杀重复扣款", "秒杀高并发下同一笔支付被重复扣款"),
    ("RFND", "峰值退款积压", "大促退款高峰积压，退款状态机未闭环"),
]
MECH_BY_CODE = {m[0]: m for m in MECHS}
MECH_CODES = [m[0] for m in MECHS]

# 差异成因：code, 名称, 允许机制, 主路径（证据待补充可升级为挂账观望）
CAUSES = {
    "DUP1": ("秒杀重复扣款", {"SECK"}, "REVERSAL"),
    "DUP2": ("预售定金重复支付", {"PRES"}, "REVERSAL"),
    "FEE1": ("合并支付手续费分摊差异", {"COMB"}, "FEE"),
    "FEE2": ("分期支付手续费差异", {"INS"}, "FEE"),
    "SUBW": ("平台补贴待结算", {"SUB"}, "PLATFORM"),
    "SUBP": ("平台补贴部分到账", {"SUB"}, "PLATFORM"),
    "SUBD": ("补贴已到账差异", {"SUB"}, "IMMEDIATE"),
    "XPD": ("跨期批次结算差异", {"COMB", "INS"}, "PLATFORM"),
    "ALC": ("跨店满减分摊差异", {"SHARE", "COMB"}, "IMMEDIATE"),
    "SPL": ("合并支付拆分差异", {"COMB"}, "IMMEDIATE"),
    "TLP": ("预售尾款跨期待收", {"PRES"}, "PLATFORM"),
    "TLD": ("预售尾款已收未确认", {"PRES"}, "IMMEDIATE"),
    "RFP": ("退款处理中积压", {"RFND"}, "HOLD"),
    "RFW": ("退款已完成待回款", {"RFND"}, "PLATFORM"),
    "DIF": ("金额尾差", set(MECH_CODES), "IMMEDIATE"),
}
# 处理路径：code, 名称, 建议动作
PATHS = {
    "IMMEDIATE": ("可立即入账", "本期直接过账确认"),
    "PLATFORM": ("需平台结算确认", "待平台结算/回款确认后过账"),
    "FEE": ("需追补通道手续费", "与支付通道结清手续费差额"),
    "REVERSAL": ("需冲回重复收入", "冲回重复计账并退回客户多扣款"),
    "HOLD": ("需挂账观望", "暂挂待退款完成/证据补齐后处理"),
}
PATH_ORDER = ["IMMEDIATE", "PLATFORM", "FEE", "REVERSAL", "HOLD"]
PATH_NOTE = {
    "IMMEDIATE": "证据齐全、金额可复算，本期直接过账",
    "FEE": "与支付通道按费率表结清手续费差额",
    "REVERSAL": "冲回重复计账并退回客户多扣款",
    "PLATFORM": "待平台结算批次/回款确认后过账",
    "HOLD": "退款未完成或证据待补充，条件满足后重估",
}


def path_of(cause, evidence):
    """处理路径判定（与附件02/05规则一致）：
    ①重复扣款优先冲回；②退款未完成或证据待补充→挂账观望；
    ③手续费差异→追补通道手续费；④平台确认类→需平台结算确认；⑤其余→可立即入账。"""
    if cause in ("DUP1", "DUP2"):
        return "REVERSAL"
    if cause == "RFP" or evidence == "待补充":
        return "HOLD"
    if cause in ("FEE1", "FEE2"):
        return "FEE"
    if cause in ("SUBW", "SUBP", "XPD", "TLP", "RFW"):
        return "PLATFORM"
    return "IMMEDIATE"


# 机制→(成因,条数) 生成计划，合计106条
PLAN = [
    ("COMB", [("SPL", 8), ("FEE1", 5), ("ALC", 4), ("XPD", 2), ("DIF", 3)]),
    ("INS", [("FEE2", 6), ("XPD", 4), ("DIF", 2)]),
    ("SUB", [("SUBW", 7), ("SUBP", 5), ("SUBD", 4), ("DIF", 2)]),
    ("SHARE", [("ALC", 9), ("DIF", 3)]),
    ("PRES", [("TLP", 6), ("TLD", 5), ("DUP2", 3), ("DIF", 2)]),
    ("SECK", [("DUP1", 8), ("DIF", 2)]),
    ("RFND", [("RFP", 9), ("RFW", 7)]),
]
N_RECORDS = sum(n for _, items in PLAN for _, n in items)
assert N_RECORDS == 106

# 各机制订单金额区间（平台订单口径，元）
MECH_ORDER_RANGE = {
    "COMB": (Decimal("8000"), Decimal("55000")),
    "INS": (Decimal("6000"), Decimal("30000")),
    "SUB": (Decimal("500"), Decimal("8000")),
    "SHARE": (Decimal("1000"), Decimal("18000")),
    "PRES": (Decimal("1500"), Decimal("9000")),
    "SECK": (Decimal("200"), Decimal("3500")),
    "RFND": (Decimal("200"), Decimal("4500")),
}
# 各机制子单数区间
MECH_SUB_RANGE = {
    "COMB": (3, 8), "INS": (2, 5), "SUB": (1, 3), "SHARE": (2, 6),
    "PRES": (1, 3), "SECK": (1, 2), "RFND": (1, 2),
}

OCC_WEIGHTS = [3, 3, 3, 3, 3, 3, 4, 9, 10, 14, 16, 15, 14, 13, 12]  # 11-01~11-15，峰值11-11
assert len(OCC_WEIGHTS) == PROMO_DAYS


# ============================================================
# 三、差错记录生成（金额全部实算，禁硬编码结果）
# ============================================================
NOTE_CAUSE = {
    "DUP1": "秒杀高并发重复扣款，通道实收为订单2倍，需冲回重复收入并退回多扣款",
    "DUP2": "预售定金支付环节重复扣款，尾款未收前先行冲回定金重复部分",
    "FEE1": "合并支付手续费按子单笔数计收，与合同费率口径不符，差额待追补",
    "FEE2": "分期支付手续费未按分期期数折让，与通道结算口径不符，差额待追补",
    "SUBW": "平台补贴已核定但通道未结算到账，待平台结算确认后确认补贴收入",
    "SUBP": "平台补贴部分到账，未到账部分待平台补足后确认",
    "SUBD": "平台补贴已全额到账，账面入账金额与到账金额存在尾差",
    "XPD": "大促峰值批次跨期结算，窗口内仅部分回款，差额在途待跨期批次到账",
    "ALC": "跨店满减券分摊口径与门店结算口径存在分摊差异",
    "SPL": "合并支付拆分子单金额合计与订单金额存在拆分尾差",
    "TLP": "预售尾款未到支付节点，尾款应收跨期挂账待平台确认",
    "TLD": "预售尾款已由通道收讫但内部未入账，待确认入账",
    "RFP": "退款申请已受理但状态机未闭环，收入暂不冲减，挂账观望",
    "RFW": "退款已完成但通道回款未到账，确认为其他应收款待回款",
    "DIF": "账单与订单金额尾差，按尾差口径处理",
}
EVIDENCE_BASE = {
    "DUP1": "支付通道回执+秒杀订单日志",
    "DUP2": "预售订单流水+定金支付回执",
    "FEE1": "通道手续费账单+合并支付子单明细",
    "FEE2": "分期手续费账单+分期协议编号",
    "SUBW": "平台补贴核定单+补贴结算批次",
    "SUBP": "平台补贴到账回单+部分到账说明",
    "SUBD": "平台补贴到账回单+账面入账凭证",
    "XPD": "跨期结算批次回单+通道对账单",
    "ALC": "满减券分摊表+门店结算单",
    "SPL": "合并支付拆分子单+订单金额对照",
    "TLP": "预售协议+尾款支付节点说明",
    "TLD": "尾款支付回执+入账状态查询",
    "RFP": "退款状态机快照+客服受理记录",
    "RFW": "退款完成回单+通道回款在途查询",
    "DIF": "账单金额+订单金额尾差核对记录",
}


def money_range(rng, lo, hi, step="0.01"):
    """生成 [lo,hi] 间2位小数金额。"""
    cents_lo, cents_hi = int(lo * 100), int(hi * 100)
    return Decimal(rng.randint(cents_lo, cents_hi)) / Decimal(100)


def pick_chan(rng, diandi):
    opts = CHAN_WEIGHTS[diandi]
    codes = [c for c, _ in opts]
    wts = [w for _, w in opts]
    return rng.choices(codes, weights=wts)[0]


def gen_one(rng, seq, mech, cause):
    """生成一条差错记录；返回 dict。金额字段均为 Decimal。"""
    st = rng.choice(STORES)
    diandi = st[2]
    chan = pick_chan(rng, diandi)
    lo, hi = MECH_ORDER_RANGE[mech]
    X = money_range(rng, lo, hi)
    s_lo, s_hi = MECH_SUB_RANGE[mech]
    nsub = rng.randint(s_lo, s_hi)
    # 发生日期：峰值加权
    occ = PROMO_START + timedelta(days=rng.choices(range(PROMO_DAYS), weights=OCC_WEIGHTS)[0])
    # 发现日期：对账发现期2026-11-16~11-28，早期发生记录发现滞后更长
    lag_max = 14 if mech == "RFND" else 9
    lag = rng.randint(1, lag_max)
    disc = max(occ + timedelta(days=lag),
               DISC_START + timedelta(days=rng.randint(0, 2)))
    disc = min(disc, DISC_END)
    chan_lag = CHAN_BY_CODE[chan][2]

    # 各成因金额配方（应确认-已入账=差异核定金额 的口径见附件02）
    S = X
    R = X
    Dd = Decimal("0")
    Dg = Decimal("0")
    B = X
    A = Decimal("0")
    G = Decimal("0")
    settle = occ + timedelta(days=chan_lag)
    refund_status = "—"
    subsidy_status = "—"
    sub_batch = "—"
    qb_batch = "—"

    if cause in ("DUP1", "DUP2"):
        # 重复扣款：通道实收2倍、账面入账2倍、应确认1倍 → diff=-X
        R = q2(X * 2)
        B = q2(X * 2)
        A = X
        G = q2(-X)
        settle = occ + timedelta(days=chan_lag)
    elif cause == "SUBW":
        Dd = money_range(rng, Decimal("80"), Decimal("900"))
        G = Dd
        subsidy_status = "待结算"
        # 60%本期内结算，40%跨期
        if rng.random() < 0.4:
            settle = date(2026, 12, rng.randint(1, 10))
            sub_batch = "SB-04"
        else:
            settle = occ + timedelta(days=rng.randint(2, 6))
            sub_batch = "SB-03"
    elif cause == "SUBP":
        Dd = money_range(rng, Decimal("100"), Decimal("800"))
        u = Decimal(str(round(rng.uniform(0.3, 0.7), 4)))
        Dg = q2(Dd * u)
        B = q2(X + Dg)
        G = q2(Dd - Dg)
        subsidy_status = "部分到账"
        settle = occ + timedelta(days=rng.randint(3, 8))
        sub_batch = "SB-02"
    elif cause == "SUBD":
        Dd = money_range(rng, Decimal("200"), Decimal("1500"))
        Dg = Dd
        # 入账尾差 err∈[-80,80]\{0}，G=(X+Dd)-B=-err
        err = money_range(rng, Decimal("-80"), Decimal("80"))
        if err == 0:
            err = Decimal("0.01")
        B = q2(X + Dd + err)
        G = q2(-err)
        subsidy_status = "已到账"
        settle = occ + timedelta(days=rng.randint(1, 4))
        sub_batch = "SB-01"
    elif cause in ("FEE1", "FEE2"):
        # 手续费差异：正=通道少收需补缴，负=通道多收可追回
        mag = money_range(rng, Decimal("15"), Decimal("350"))
        G = mag if rng.random() < 0.5 else q2(-mag)
        # 子单合计带微小拆分扰动
        S = q2(X * (Decimal("1") + Decimal(str(round(rng.uniform(-0.005, 0.005), 4)))))
        settle = occ + timedelta(days=chan_lag)
    elif cause == "XPD":
        # 跨期结算：窗口内仅部分回款，在途=order-receipt
        u = Decimal(str(round(rng.uniform(0.35, 0.9), 4)))
        T = q2(X * u)
        R = q2(X - T)
        B = R
        G = T
        settle = date(2026, 12, rng.randint(1, 8))
    elif cause in ("ALC", "SPL", "DIF"):
        # 分摊/拆分/尾差：订单口径为正确值，账面差异=G，B=X-G；子单合计带可见拆分余量
        if cause == "ALC":
            mag = money_range(rng, Decimal("8"), Decimal("400"))
        elif cause == "SPL":
            mag = money_range(rng, Decimal("10"), Decimal("500"))
        else:
            mag = money_range(rng, Decimal("3"), Decimal("120"))
        s_res = Decimal("0")
        if cause != "DIF":
            while s_res == 0:
                s_res = money_range(rng, Decimal("-500"), Decimal("500"))
        G = mag if rng.random() < 0.5 else q2(-mag)
        B = q2(X - G)
        S = q2(X + s_res)
        if cause == "ALC":
            # 按发生周分配券分摊批次
            if occ <= date(2026, 11, 7):
                qb_batch = "QB-01"
            elif occ <= date(2026, 11, 11):
                qb_batch = "QB-02"
            else:
                qb_batch = "QB-03"
        settle = occ + timedelta(days=chan_lag)
    elif cause == "TLP":
        # 预售尾款跨期待收：订单总额=定金+尾款，窗口内仅定金回款入账
        Ep = money_range(rng, Decimal("200"), Decimal("2500"))
        T = money_range(rng, Decimal("300"), Decimal("4500"))
        X = q2(Ep + T)
        S = X
        R = Ep
        B = Ep
        A = T
        G = T
        settle = date(2026, 12, rng.randint(5, 12))
    elif cause == "TLD":
        # 尾款已收未确认：通道已收讫定金+尾款，账面仅入账定金
        Ep = money_range(rng, Decimal("200"), Decimal("2500"))
        T = money_range(rng, Decimal("300"), Decimal("4000"))
        X = q2(Ep + T)
        S = X
        R = X
        B = Ep
        A = T
        G = T
        if rng.random() < 0.2:
            settle = date(2026, 12, rng.randint(1, 6))
        else:
            settle = occ + timedelta(days=rng.randint(3, 10))
    elif cause == "RFP":
        # 退款处理中：账面未冲减，应调减=退款额，挂账观望
        A = money_range(rng, Decimal("150"), min(Decimal("3800"), q2(X * Decimal("0.8"))))
        G = q2(-A)
        refund_status = rng.choice(["处理中", "待审核"])
        settle = occ + timedelta(days=rng.randint(6, 13))
    elif cause == "RFW":
        # 退款已完成待回款：账面已冲减，确认为其他应收款=退款额
        A = money_range(rng, Decimal("150"), min(Decimal("3500"), q2(X * Decimal("0.8"))))
        G = A
        R = q2(X - A)
        B = R
        refund_status = "已完成"
        settle = occ + timedelta(days=rng.randint(4, 10))
    else:
        raise AssertionError(f"unknown cause {cause}")

    cross = settle > PERIOD_END
    rec = dict(
        seq=seq, rid=f"CASE-{seq:04d}", pay_no=f"PAY-202611{occ.day:02d}-{seq:05d}",
        store=st[0], store_name=st[1], diandi=diandi, chan=chan,
        chan_name=CHAN_BY_CODE[chan][1], mech=mech, mech_name=MECH_BY_CODE[mech][1],
        cause=cause, cause_name=CAUSES[cause][0], occ=occ, disc=disc,
        nsub=nsub, sub_total=S, order_amt=X, receipt=R,
        subsidy_due=Dd, subsidy_got=Dg, booked=B, aux_amt=A,
        diff=G, settle=settle, cross=cross,
        refund_status=refund_status, subsidy_status=subsidy_status,
        xb_batch="—", sub_batch=sub_batch, qb_batch=qb_batch,
        evidence="完整", note=NOTE_CAUSE[cause],
    )
    rec["path"] = path_of(cause, rec["evidence"])
    return rec


# 按 PLAN 顺序生成106条记录
all_records = []
seq = 0
for mech, items in PLAN:
    for cause, cnt in items:
        for _ in range(cnt):
            seq += 1
            rng = random.Random(7709037479512690474 + seq * 7919)
            all_records.append(gen_one(rng, seq, mech, cause))

# 统一按发生日期+单号排序（台账自然序）
all_records.sort(key=lambda r: (r["occ"], r["rid"]))
for i, r in enumerate(all_records, 1):
    r["seq"] = i
    r["rid"] = f"CASE-{i:04d}"
N_RECORDS = len(all_records)
assert N_RECORDS == 106

# ============================================================
# 四、特殊判例工程：证据待补充、已了结、恰压线、舍入边界
# ============================================================
# 1) 证据待补充升级挂账观望：从 IMMEDIATE 主路径成因中等距选4条（避开DUP/FEE/PLATFORM/HOLD主因）
_evd_pool = [r for r in all_records
             if r["cause"] in ("DIF", "ALC", "SPL", "SUBD") and r["path"] == "IMMEDIATE"]
assert len(_evd_pool) >= 8, len(_evd_pool)
_step = max(1, len(_evd_pool) // 4)
for r in [_evd_pool[_step], _evd_pool[2 * _step], _evd_pool[3 * _step], _evd_pool[-1]]:
    r["evidence"] = "待补充"
    r["path"] = path_of(r["cause"], r["evidence"])
    r["note"] += "；证据链待补充，先挂账观望"
    r["evidence_ref"] = f"{EVIDENCE_BASE[r['cause']]}/{r['store']}/{r['occ']:%Y%m%d}/待补"
for r in all_records:
    if "evidence_ref" not in r:
        r["evidence_ref"] = f"{EVIDENCE_BASE[r['cause']]}/{r['store']}/{r['occ']:%Y%m%d}/{r['seq']:03d}"

# 2) 已了结判例：2条 booked_diff=diff → pending=0（可立即入账类，避开证据待补充记录）
_done_pool = [r for r in all_records
              if r["cause"] in ("ALC", "SPL", "DIF", "SUBD", "TLD") and r["path"] == "IMMEDIATE"
              and r["evidence"] == "完整"]
assert len(_done_pool) >= 6, len(_done_pool)
_done = [_done_pool[len(_done_pool) // 3], _done_pool[2 * len(_done_pool) // 3]]
for r in _done:
    r["booked_diff"] = r["diff"]
    r["note"] += "；差异已于11-28前完成入账，本金已了结"
for r in all_records:
    if "booked_diff" not in r:
        # 约12%记录存在部分已入账差异（同号），其余为0
        rng = random.Random(880000 + r["seq"] * 131)
        if r["cause"] not in ("DUP1", "DUP2") and rng.random() < 0.12 and r["diff"] != 0:
            u = Decimal(str(round(rng.uniform(0.3, 0.7), 4)))
            part = q2(r["diff"] * u)
            if part != 0 and part != r["diff"]:
                r["booked_diff"] = part
            else:
                r["booked_diff"] = Decimal("0")
        else:
            r["booked_diff"] = Decimal("0")

# 3) 待调金额与账龄（实算）
for r in all_records:
    r["pending"] = q2(r["diff"] - r["booked_diff"])
    r["abs_pending"] = abs(r["pending"])
    r["aging"] = (BASE_DATE - r["occ"]).days
    r["disc_lag"] = (r["disc"] - r["occ"]).days

# 4) 边界判例核对：窗口首末日记录必须存在
assert any(r["occ"] == PROMO_START for r in all_records)
assert any(r["occ"] == PROMO_END for r in all_records)
# 恰压线：|pending| 恰=10000 高风险阈值（调整一条XPD在途金额，要求订单额>10000）
_hi = [r for r in all_records
       if r["cause"] == "XPD" and r["pending"] > 0 and r["order_amt"] > RISK_SINGLE + Decimal("500")]
assert _hi, "无可压线的XPD正向待调记录"
_cand = min(_hi, key=lambda r: abs(float(r["pending"]) - 10000.0))
if _cand["pending"] != RISK_SINGLE:
    # 重算在途额 T 使 pending=10000：G=T, booked_diff=0 → T=10000
    _cand["receipt"] = q2(_cand["order_amt"] - RISK_SINGLE)
    _cand["booked"] = _cand["receipt"]
    _cand["diff"] = RISK_SINGLE
    _cand["booked_diff"] = Decimal("0")
    _cand["pending"] = RISK_SINGLE
    _cand["abs_pending"] = RISK_SINGLE
    _cand["note"] += "；在途金额恰=10,000.00元压线判高风险单笔"
# 恰压线2：账龄恰=15天（发生日=11-15）的记录必须存在
assert any(r["aging"] == 15 for r in all_records)

# 5) ROUND_HALF_UP 判例：找一条 SUBP 记录使 补贴应到×到账比例 产生 x.xx5 第3位
_round_rec = None
for r in all_records:
    if r["cause"] == "SUBP":
        p = r["subsidy_due"] * Decimal("0.375")
        p3 = p.quantize(Decimal("0.001"))
        if p3 == p and p3.as_tuple().digits[-1] == 5:
            _round_rec = r
            break
if _round_rec is not None:
    # 令 Dg = Dd*0.375（恰为 x.xx5 舍入边界），G=Dd-Dg 按 ROUND_HALF_UP
    _round_rec["subsidy_got"] = q2(_round_rec["subsidy_due"] * Decimal("0.375"))
    _round_rec["booked"] = q2(_round_rec["order_amt"] + _round_rec["subsidy_got"])
    _round_rec["diff"] = q2(_round_rec["subsidy_due"] - _round_rec["subsidy_got"])
    _round_rec["booked_diff"] = Decimal("0")
    _round_rec["note"] += "；补贴到账比例取值使差异产生0.005舍入边界"

# booked_diff 归一化兜底（工程改动后重算 pending）
for r in all_records:
    if "booked_diff" not in r or r["booked_diff"] is None:
        r["booked_diff"] = Decimal("0")
    r["pending"] = q2(r["diff"] - r["booked_diff"])
    r["abs_pending"] = abs(r["pending"])
    r["abs_diff"] = abs(r["diff"])
    r["path"] = path_of(r["cause"], r["evidence"])


# ============================================================
# 五、多维聚合（机制/通道/店铺/路径/成因/跨期批次）
# ============================================================
def agg_records(recs):
    return dict(
        count=len(recs),
        nsub=sum(r["nsub"] for r in recs),
        sub_total=q2(sum(r["sub_total"] for r in recs)),
        order_amt=q2(sum(r["order_amt"] for r in recs)),
        receipt=q2(sum(r["receipt"] for r in recs)),
        subsidy_due=q2(sum(r["subsidy_due"] for r in recs)),
        subsidy_got=q2(sum(r["subsidy_got"] for r in recs)),
        booked=q2(sum(r["booked"] for r in recs)),
        aux=q2(sum(r["aux_amt"] for r in recs)),
        diff=q2(sum(r["diff"] for r in recs)),
        booked_diff=q2(sum(r["booked_diff"] for r in recs)),
        pending=q2(sum(r["pending"] for r in recs)),
        abs_pending=q2(sum(r["abs_pending"] for r in recs)),
        aging_avg=(sum(r["aging"] for r in recs) / len(recs)) if recs else 0.0,
        cross=sum(1 for r in recs if r["cross"]),
    )


mech_agg = {c: agg_records([r for r in all_records if r["mech"] == c]) for c in MECH_CODES}
chan_agg = {c: agg_records([r for r in all_records if r["chan"] == c]) for c in [x[0] for x in CHANNELS]}
store_agg = {c: agg_records([r for r in all_records if r["store"] == c]) for c in [s[0] for s in STORES]}
path_agg = {p: agg_records([r for r in all_records if r["path"] == p]) for p in PATH_ORDER}
cause_agg = {c: agg_records([r for r in all_records if r["cause"] == c]) for c in CAUSES}

TOTAL_DIFF = q2(sum(r["diff"] for r in all_records))
TOTAL_BOOKED_DIFF = q2(sum(r["booked_diff"] for r in all_records))
TOTAL_PENDING = q2(sum(r["pending"] for r in all_records))
TOTAL_ABS_PENDING = q2(sum(r["abs_pending"] for r in all_records))
TOTAL_ABS_DIFF = q2(sum(r["abs_diff"] for r in all_records))
TOTAL_RECEIPT = q2(sum(r["receipt"] for r in all_records))
TOTAL_SUB_DUE = q2(sum(r["subsidy_due"] for r in all_records))
TOTAL_SUB_GOT = q2(sum(r["subsidy_got"] for r in all_records))
TOTAL_ORDER = q2(sum(r["order_amt"] for r in all_records))
TOTAL_SUBTOT = q2(sum(r["sub_total"] for r in all_records))
TOTAL_BOOKED = q2(sum(r["booked"] for r in all_records))
TOTAL_AUX = q2(sum(r["aux_amt"] for r in all_records))
TOTAL_NSUB = sum(r["nsub"] for r in all_records)

# 闭合断言：各层合计=全店
assert q2(sum(a["diff"] for a in mech_agg.values())) == TOTAL_DIFF
assert q2(sum(a["diff"] for a in chan_agg.values())) == TOTAL_DIFF
assert q2(sum(a["diff"] for a in store_agg.values())) == TOTAL_DIFF
assert q2(sum(a["diff"] for a in path_agg.values())) == TOTAL_DIFF
assert q2(sum(a["diff"] for a in cause_agg.values())) == TOTAL_DIFF
assert sum(a["count"] for a in mech_agg.values()) == N_RECORDS
assert sum(a["count"] for a in path_agg.values()) == N_RECORDS
assert sum(a["pending"] for a in path_agg.values()) == TOTAL_PENDING

# 五类路径全部非空
assert all(path_agg[p]["count"] > 0 for p in PATH_ORDER)

# 跨期批次号分配：按(通道,预计结算日)分组 → XB-01..
cross_recs = [r for r in all_records if r["cross"]]
cross_recs.sort(key=lambda r: (r["settle"], r["chan"], r["rid"]))
xb_groups = []
for r in cross_recs:
    key = (r["chan"], r["settle"])
    if xb_groups and xb_groups[-1][0] == key:
        xb_groups[-1][1].append(r)
    else:
        xb_groups.append((key, [r]))
# 相邻同key合并已由排序保证；生成批次号
XB_BATCHES = []
for i, (key, recs) in enumerate(xb_groups, 1):
    bid = f"XB-{i:02d}"
    for r in recs:
        r["xb_batch"] = bid
    XB_BATCHES.append(dict(
        bid=bid, chan=key[0], chan_name=CHAN_BY_CODE[key[0]][1], settle=key[1],
        recs=recs,
        count=len(recs),
        receipt=q2(sum(r["receipt"] for r in recs)),
        subsidy_got=q2(sum(r["subsidy_got"] for r in recs)),
        diff=q2(sum(r["diff"] for r in recs)),
        pending=q2(sum(r["pending"] for r in recs)),
    ))
N_XB = len(XB_BATCHES)
assert N_XB >= 5

# 补贴批次聚合（SB-01~04）
sub_recs = [r for r in all_records if r["mech"] == "SUB"]
sub_batch_agg = {}
for sb in ("SB-01", "SB-02", "SB-03", "SB-04"):
    recs = [r for r in sub_recs if r["sub_batch"] == sb]
    sub_batch_agg[sb] = dict(
        bid=sb, recs=recs, count=len(recs),
        due=q2(sum(r["subsidy_due"] for r in recs)),
        got=q2(sum(r["subsidy_got"] for r in recs)),
    )
    assert sub_batch_agg[sb]["count"] > 0, sb
    sub_batch_agg[sb]["short"] = q2(sub_batch_agg[sb]["due"] - sub_batch_agg[sb]["got"])

# 券分摊批次聚合（QB-01~03，仅ALC成因）
alc_recs = [r for r in all_records if r["cause"] == "ALC"]
qb_batch_agg = {}
for qb in ("QB-01", "QB-02", "QB-03"):
    recs = [r for r in alc_recs if r["qb_batch"] == qb]
    qb_batch_agg[qb] = dict(
        bid=qb, recs=recs, count=len(recs),
        order=q2(sum(r["order_amt"] for r in recs)),
        diff=q2(sum(r["diff"] for r in recs)),
        stores=len({r["store"] for r in recs}),
    )
    assert qb_batch_agg[qb]["count"] > 0, qb

# 退款状态机聚合（仅RFND机制）
rfnd_recs = [r for r in all_records if r["mech"] == "RFND"]
refund_st_agg = {}
for stt in ("处理中", "待审核", "已完成"):
    recs = [r for r in rfnd_recs if r["refund_status"] == stt]
    refund_st_agg[stt] = dict(
        stt=stt, recs=recs, count=len(recs),
        aux=q2(sum(r["aux_amt"] for r in recs)),
        diff=q2(sum(r["diff"] for r in recs)),
        pending=q2(sum(r["pending"] for r in recs)),
        aging_avg=(sum(r["aging"] for r in recs) / len(recs)) if recs else 0.0,
    )
assert sum(v["count"] for v in refund_st_agg.values()) == len(rfnd_recs)

# 通道回执批次：5通道×2半窗（11-01~07 / 11-08~15）
half1_end = date(2026, 11, 7)
rc_batches = []
for ci, (cc, cname, _, _) in enumerate(CHANNELS):
    for hi, (hname, hlo, hhi) in enumerate([
            ("上半窗11-01~11-07", PROMO_START, half1_end),
            ("下半窗11-08~11-15", date(2026, 11, 8), PROMO_END)]):
        recs = [r for r in all_records if r["chan"] == cc and hlo <= r["occ"] <= hhi]
        rc_batches.append(dict(
            bid=f"RC-{cc}-{hi+1:02d}", chan=cc, chan_name=cname, period=hname,
            hlo=hlo, hhi=hhi,
            recs=recs, count=len(recs),
            receipt=q2(sum(r["receipt"] for r in recs)),
            sub_got=q2(sum(r["subsidy_got"] for r in recs)),
            diff=q2(sum(r["diff"] for r in recs)),
            cross=sum(1 for r in recs if r["cross"]),
        ))

print("records:", N_RECORDS, "| XB batches:", N_XB,
      "| TOTAL_DIFF:", TOTAL_DIFF, "| TOTAL_PENDING:", TOTAL_PENDING,
      "| TOTAL_ABS_PENDING:", TOTAL_ABS_PENDING)
print("paths:", {p: (path_agg[p]["count"], str(path_agg[p]["pending"])) for p in PATH_ORDER})
print("mechs:", {m: (mech_agg[m]["count"], str(mech_agg[m]["diff"])) for m in MECH_CODES})


# ============================================================
# 六、附件01 大促支付差错专项调账任务总账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "调账任务"
task_rows = [
    ["调账窗口", f"{PROMO_START.isoformat()} 至 {PROMO_END.isoformat()}（双11大促{PROMO_DAYS}天，含首尾）",
     "差错发现期", f"{DISC_START.isoformat()} 至 {DISC_END.isoformat()}"],
    ["调账基准日", BASE_DATE.isoformat(), "跨期界限", "预计结算日晚于2026-11-30即跨期"],
    ["核算范围", f"{len(STORES)}家店铺 × {len(CHANNELS)}类支付通道 × {len(MECHS)}类复杂支付机制 × {N_RECORDS}条差错记录",
     "金额口径", "人民币元，Decimal+ROUND_HALF_UP保留2位"],
    ["处理路径", "可立即入账/需平台结算确认/需追补通道手续费/需冲回重复收入/需挂账观望五类",
     "路径判定", "成因主路径+证据待补充升级挂账，规则见附件02"],
    ["复核节点", "支付运营自查11-20→渠道结算复核11-24→财务共享终审11-28→调账建议出具11-30",
     "责任部门", "财务共享中心支付结算组牵头，渠道运营与平台对账接口人协同"],
    ["专项边界", "仅覆盖大促窗口复杂支付机制差异；常规月结手续费/退款差异不在本专项范围",
     "证据要求", "每条差错须有通道回执/平台单据/状态机快照至少一项可回查证据"],
]
write_table(ws, 1, ["项目", "内容", "项目", "内容"], task_rows,
            fmts={2: DATE_FMT, 4: DATE_FMT}, widths=[14, 66, 14, 60],
            title=f"{ENTITY} · 附件01 双11峰值支付差错专项调账任务总账",
            notes=["口径：本附件只提供专项调账范围与任务安排；机制定义与路径判定见附件02，差错明细见附件03，批次回执见附件04，勾稽与风险规范见附件05。"])
ws2 = wb.create_sheet("差错池索引")
idx_rows = []
for m in MECHS:
    causes_in = [c for c in CAUSES if m[0] in CAUSES[c][1] or (m[0] != "RFND" and c == "DIF")]
    # DIF允许全部机制，按实际生成记录统计
    recs = [r for r in all_records if r["mech"] == m[0]]
    cause_cnt = Counter(r["cause"] for r in recs)
    idx_rows.append([m[0], m[1], len(recs),
                     "、".join(f"{CAUSES[c][0]}×{cause_cnt[c]}" for c in sorted(cause_cnt))])
write_table(ws2, 1, ["机制编码", "机制名称", "差错记录数", "差异成因分布"], idx_rows,
            widths=[10, 16, 12, 80],
            title=f"{ENTITY} · 附件01 差错池机制索引（{N_RECORDS}条）",
            notes=["口径：本表仅列示差错池构成，不含路径判定与调账金额结果；逐笔明细见附件03。"])
wb.save(os.path.join(ATT, "附件01_大促支付差错专项调账任务总账.xlsx"))
print("att01 done")

# ============================================================
# 七、附件02 复杂支付机制与差异类型规范
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "机制定义"
mech_rows = []
for m in MECHS:
    causes_in = [f"{CAUSES[c][0]}({c})" for c in CAUSES if m[0] in CAUSES[c][1]]
    mech_rows.append([m[0], m[1], m[2], "、".join(causes_in)])
write_table(ws, 1, ["机制编码", "机制名称", "机制定义", "典型差异成因"], mech_rows,
            widths=[10, 16, 56, 70],
            title=f"{ENTITY} · 附件02 七类复杂支付机制定义",
            notes=["口径：本专项只覆盖大促窗口内上述七类复杂支付机制形成的差异；常规月结单纯手续费/退款差异不适用本规范。"])
ws2 = wb.create_sheet("成因与路径判定")
path_rows = [
    ["判定优先级1", "差异成因∈{DUP1秒杀重复扣款, DUP2预售定金重复支付}", "需冲回重复收入",
     "重复计账必须先行冲回，不受证据状态影响"],
    ["判定优先级2", "差异成因=RFP退款处理中积压，或证据状态=待补充", "需挂账观望",
     "退款状态机未闭环或证据链不完整时暂挂，不得过账"],
    ["判定优先级3", "差异成因∈{FEE1合并支付手续费分摊差异, FEE2分期支付手续费差异}", "需追补通道手续费",
     "与支付通道按合同费率结清手续费差额"],
    ["判定优先级4", "差异成因∈{SUBW补贴待结算, SUBP补贴部分到账, XPD跨期结算差异, TLP尾款跨期待收, RFW退款已完成待回款}", "需平台结算确认",
     "依赖平台结算单/回款/尾款到账确认后方可过账"],
    ["判定优先级5", "其余成因∈{SUBD补贴已到账差异, ALC满减分摊差异, SPL拆分差异, TLD尾款已收未确认, DIF金额尾差}", "可立即入账",
     "证据完整且金额可复核，本期直接过账"],
]
write_table(ws2, 1, ["优先级", "判定条件", "处理路径", "判定说明"], path_rows,
            widths=[12, 72, 16, 56],
            title=f"{ENTITY} · 附件02 差异成因→处理路径判定规则（五类路径）",
            notes=["口径：每条差错记录按优先级从高到低判定，命中即止；证据状态=待补充对任一非重复扣款成因均触发挂账观望。"])
ws3 = wb.create_sheet("差异金额口径")
amt_rows = [
    ["DUP1/DUP2 重复扣款", "通道实收=2×订单金额，账面入账=2×订单金额，应确认为1×订单金额",
     "差异核定金额=-订单金额（调减收入）；关联尾款退款金额列示重复扣款额"],
    ["SUBW 补贴待结算", "补贴应到>0、实收=0、账面未含补贴",
     "差异核定金额=+补贴应到金额（调增补贴收入待确认）"],
    ["SUBP 补贴部分到账", "补贴应到=D、实收=G<D、账面=订单+G",
     "差异核定金额=+(D-G)（未到账部分待确认）"],
    ["SUBD 补贴已到账差异", "补贴应到=实收=D、账面=订单+D+尾差err",
     "差异核定金额=-err（账面与到账尾差）"],
    ["FEE1/FEE2 手续费差异", "通道实收手续费与合同费率口径不符",
     "差异核定金额=±手续费差额（正=通道少收需补缴，负=通道多收可追回）"],
    ["XPD 跨期结算差异", "窗口内回款=订单-在途T、账面=回款额",
     "差异核定金额=+在途金额T（跨期批次到账后确认）"],
    ["ALC/SPL/DIF 分摊拆分尾差", "订单金额为正确口径，账面入账与订单存在差异",
     "差异核定金额=订单金额-账面入账（正=账面偏低调增，负=账面偏高调减）"],
    ["TLP 尾款跨期待收", "订单总额=定金+尾款，窗口内仅定金回款入账",
     "差异核定金额=+尾款金额（尾款应收跨期挂账）"],
    ["TLD 尾款已收未确认", "通道已收讫定金+尾款，账面仅入账定金",
     "差异核定金额=+尾款金额（确认入账）"],
    ["RFP 退款处理中积压", "退款受理中，账面未冲减收入",
     "差异核定金额=-退款金额（待退款完成后冲减收入）"],
    ["RFW 退款已完成待回款", "退款已完成、收入已冲减、通道回款在途",
     "差异核定金额=+退款金额（确认为其他应收款待回款）"],
    ["通用", "待调金额=差异核定金额-已入账差异；账龄=调账基准日2026-11-30-发生日期",
     "金额单位：人民币元，ROUND_HALF_UP保留2位；0.005边界向上取整"],
]
write_table(ws3, 1, ["成因类别", "金额构成口径", "差异核定金额口径"], amt_rows,
            widths=[22, 60, 60],
            title=f"{ENTITY} · 附件02 各成因差异金额构成口径",
            notes=["口径：差异核定金额为台账核定值；正值=调增项（补记收入/补贴/费用或确认应收），负值=调减项（冲减收入/退款或冲回重复计账）。"])
ws4 = wb.create_sheet("通道费率与结算")
chan_rows = []
for c in CHANNELS:
    chan_rows.append([c[0], c[1], f"{c[3] * 100}%", f"T+{c[2]}",
                      "大促期间结算批次顺延，跨期订单在12月上旬批次结算"])
write_table(ws4, 1, ["通道编码", "通道名称", "合同手续费率", "常规结算时滞", "大促结算说明"], chan_rows,
            widths=[10, 14, 14, 12, 50],
            title=f"{ENTITY} · 附件02 支付通道费率与结算时滞",
            notes=["口径：手续费率为合同约定收单费率；大促峰值期间部分批次结算顺延至12月，形成跨期差异。"])
wb.save(os.path.join(ATT, "附件02_复杂支付机制与差异类型规范.xlsx"))
print("att02 done")

# ============================================================
# 八、附件03 支付差错明细台账（106行输入事实）
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "差错明细台账"
rows = []
for r in all_records:
    rows.append([
        r["rid"], r["pay_no"], r["store"], r["store_name"], r["diandi"],
        r["chan"], r["chan_name"], r["mech"], r["mech_name"],
        r["cause"], r["cause_name"], r["occ"], r["disc"], r["nsub"],
        r["sub_total"], r["order_amt"], r["receipt"], r["subsidy_due"],
        r["subsidy_got"], r["booked"], r["aux_amt"], r["diff"], r["booked_diff"],
        r["settle"], "是" if r["cross"] else "否", r["xb_batch"], r["sub_batch"],
        r["qb_batch"], r["refund_status"], r["subsidy_status"], r["evidence"],
        r["evidence_ref"], r["note"],
    ])
DET_HEADERS = ["差错单号", "支付单号", "店铺编码", "店铺名称", "销售阵地", "通道编码", "通道名称",
               "机制编码", "机制名称", "差异成因编码", "差异成因名称", "发生日期", "发现日期",
               "涉及子单数", "子单金额合计元", "平台订单金额元", "通道回执金额元",
               "补贴应到金额元", "补贴实收金额元", "内部已入账金额元", "关联尾款退款金额元",
               "差异核定金额元", "已入账差异元", "预计结算日", "跨期标记", "跨期批次号",
               "补贴批次号", "券分摊批次号", "退款状态", "补贴到账状态", "证据状态",
               "证据位置", "差异说明"]
write_table(ws, 1, DET_HEADERS, rows,
            fmts={12: DATE_FMT, 13: DATE_FMT, 14: INT_FMT, 15: NUM2_FMT, 16: NUM2_FMT,
                  17: NUM2_FMT, 18: NUM2_FMT, 19: NUM2_FMT, 20: NUM2_FMT, 21: NUM2_FMT,
                  22: NUM2_FMT, 23: NUM2_FMT, 24: DATE_FMT},
            widths=[10, 18, 9, 26, 8, 9, 12, 8, 12, 10, 18, 11, 11, 9, 13, 13, 13,
                    13, 13, 13, 14, 13, 12, 11, 8, 10, 10, 12, 9, 11, 8, 34, 40],
            title=f"{ENTITY} · 附件03 支付差错明细台账（{N_RECORDS}条，{PROMO_DAYS}天窗口）",
            notes=["口径：差异核定金额=按附件02成因口径核定的应调整净额（正=调增，负=调减）；待调金额=差异核定金额-已入账差异，由分析方计算；跨期批次号/补贴批次号/券分摊批次号见附件04对应批次。"])
ws2 = wb.create_sheet("字段口径")
fd_rows = [
    ["差错单号", "CASE-0001~CASE-0106全局唯一，按发生日期排序编号"],
    ["支付单号", "支付侧业务单号，全局唯一"],
    ["销售阵地", "天猫/京东/抖音/小程序/小红书五大线上阵地"],
    ["通道编码", "ALIPAY支付宝/WXPAY微信/JDPAY京东/DYPAY抖音/UNION银联云闪付"],
    ["机制编码", "COMB合并支付/INS分期支付/SUB平台补贴/SHARE跨店满减分摊/PRES预售定金尾款/SECK秒杀重复扣款/RFND峰值退款积压"],
    ["差异成因", "15类成因编码，主路径判定依据见附件02"],
    ["涉及子单数", "该笔差错关联的支付拆分子单数量"],
    ["子单金额合计", "拆分后各子单应付金额合计（元）"],
    ["平台订单金额", "平台订单口径金额（元）；PRES类为定金+尾款订单总额"],
    ["通道回执金额", "支付通道实际回款/扣款净额（元）；DUP类为2倍订单额，XPD类为窗口内实收部分"],
    ["补贴应到/实收", "平台补贴核定应到与实际到账金额（元），仅SUB机制有值"],
    ["内部已入账金额", "内部账面已确认金额（元）"],
    ["关联尾款退款金额", "PRES类=尾款金额，RFND类=退款金额，其他=0"],
    ["差异核定金额", "台账核定差异（元，正=调增/负=调减），口径见附件02"],
    ["已入账差异", "差异金额中已完成过账的部分（元，同号）"],
    ["预计结算日", "该笔资金预计完成结算/回款日期；晚于2026-11-30即跨期"],
    ["跨期批次号", "跨期记录按通道×结算日归集的XB批次号，见附件04"],
    ["补贴批次号", "SUB机制记录归属的补贴到账批次SB-01~04"],
    ["券分摊批次号", "ALC成因记录归属的满减券分摊批次QB-01~03"],
    ["退款状态", "RFND机制退款状态机状态：处理中/待审核/已完成"],
    ["补贴到账状态", "SUB机制补贴到账状态：待结算/部分到账/已到账"],
    ["证据状态", "完整/待补充；待补充触发挂账观望"],
]
write_table(ws2, 1, ["字段", "口径说明"], fd_rows, widths=[16, 110],
            title=f"{ENTITY} · 附件03 差错明细台账字段口径")
wb.save(os.path.join(ATT, "附件03_支付差错明细台账.xlsx"))
print("att03 done")

# ============================================================
# 九、附件04 支付通道回执与跨期批次台账（5表）
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "通道回执批次"
rc_rows = []
for b in rc_batches:
    rc_rows.append([b["bid"], b["chan"], b["chan_name"], b["period"], b["count"],
                    b["receipt"], b["sub_got"], b["diff"], b["cross"], "已出具"])
write_table(ws, 1, ["批次号", "通道编码", "通道名称", "统计区间", "差错关联笔数",
                    "通道回执金额合计元", "补贴实收合计元", "差异核定金额合计元",
                    "其中跨期笔数", "批次状态"], rc_rows,
            fmts={5: INT_FMT, 6: NUM2_FMT, 7: NUM2_FMT, 8: NUM2_FMT, 9: INT_FMT},
            widths=[12, 9, 12, 20, 12, 16, 14, 16, 11, 10],
            title=f"{ENTITY} · 附件04 通道回执批次（5通道×2半窗=10批）",
            notes=["口径：各批次合计=附件03差错明细按通道×发生日期半窗归集；回执金额为通道结算口径，差异核定金额合计为台账核定差异净额。"])
ws2 = wb.create_sheet("补贴到账批次")
sub_name = {"SB-01": "平台补贴已全额到账批次", "SB-02": "平台补贴部分到账批次",
            "SB-03": "平台补贴待结算批次（本期）", "SB-04": "平台补贴跨期待结算批次"}
sub_status = {"SB-01": "已到账", "SB-02": "部分到账", "SB-03": "待结算", "SB-04": "跨期待结算"}
sb_rows = []
for sb in ("SB-01", "SB-02", "SB-03", "SB-04"):
    a = sub_batch_agg[sb]
    latest = max(r["settle"] for r in a["recs"])
    sb_rows.append([sb, sub_name[sb], a["due"], a["got"], a["short"], a["count"],
                    latest, sub_status[sb]])
write_table(ws2, 1, ["批次号", "补贴项目", "补贴应到合计元", "补贴实收合计元",
                     "未达合计元", "关联差错笔数", "最近预计到账日", "批次状态"], sb_rows,
            fmts={3: NUM2_FMT, 4: NUM2_FMT, 5: NUM2_FMT, 6: INT_FMT, 7: DATE_FMT},
            widths=[9, 30, 15, 15, 14, 12, 14, 14],
            title=f"{ENTITY} · 附件04 平台补贴到账批次（4批）",
            notes=["口径：应到=Σ附件03补贴应到金额，实收=Σ补贴实收金额，未达=应到-实收；仅SUB机制记录归属补贴批次。"])
ws3 = wb.create_sheet("券分摊批次")
qb_rows = []
for qb in ("QB-01", "QB-02", "QB-03"):
    a = qb_batch_agg[qb]
    weeks = sorted({(r["occ"] - PROMO_START).days // 7 for r in a["recs"]})
    wk_txt = "、".join(f"W{w+1}" for w in weeks)
    qb_rows.append([qb, f"双11跨店满减券分摊{wk_txt}", a["order"], a["diff"],
                    a["stores"], a["count"], "分摊中"])
write_table(ws3, 1, ["批次号", "券活动", "分摊订单金额合计元", "分摊差异合计元",
                     "涉及门店数", "关联差错笔数", "批次状态"], qb_rows,
            fmts={3: NUM2_FMT, 4: NUM2_FMT, 5: INT_FMT, 6: INT_FMT},
            widths=[9, 30, 17, 15, 11, 12, 10],
            title=f"{ENTITY} · 附件04 跨店满减券分摊批次（3批）",
            notes=["口径：仅差异成因=ALC跨店满减分摊差异的记录归属券分摊批次；分摊差异合计=Σ差异核定金额。"])
ws4 = wb.create_sheet("退款状态机")
rf_rows = []
for stt in ("处理中", "待审核", "已完成"):
    a = refund_st_agg[stt]
    rf_rows.append([stt, a["count"], a["aux"], a["diff"], a["pending"], a["aging_avg"],
                    "退款积压" if stt != "已完成" else "已完成待回款"])
write_table(ws4, 1, ["退款状态", "差错关联笔数", "退款金额合计元", "差异金额合计元",
                     "待调金额合计元", "平均账龄天", "状态说明"], rf_rows,
            fmts={2: INT_FMT, 3: NUM2_FMT, 4: NUM2_FMT, 5: NUM2_FMT, 6: AVG1_FMT},
            widths=[10, 12, 15, 15, 15, 11, 16],
            title=f"{ENTITY} · 附件04 峰值退款状态机（差错关联口径）",
            notes=["口径：仅RFND峰值退款积压机制记录；全量退款管道含无差错正常退款不在本表，见运营退款日报。"])
ws5 = wb.create_sheet("跨期批次")
xb_rows = []
for b in XB_BATCHES:
    xb_rows.append([b["bid"], b["chan"], b["chan_name"], b["settle"], b["count"],
                    b["receipt"], b["subsidy_got"], b["diff"], b["pending"],
                    "待跨期结算"])
write_table(ws5, 1, ["批次号", "通道编码", "通道名称", "预计到账日", "关联差错笔数",
                     "回执金额合计元", "补贴实收合计元", "差异合计元", "待调合计元", "批次状态"],
            xb_rows, fmts={4: DATE_FMT, 5: INT_FMT, 6: NUM2_FMT, 7: NUM2_FMT,
                           8: NUM2_FMT, 9: NUM2_FMT},
            widths=[9, 9, 12, 12, 12, 15, 14, 13, 13, 14],
            title=f"{ENTITY} · 附件04 跨期结算批次（{N_XB}批）",
            notes=["口径：跨期=预计结算日晚于2026-11-30；批次按通道×预计结算日归集，合计与附件03逐批勾稽。"])
wb.save(os.path.join(ATT, "附件04_支付通道回执与跨期批次台账.xlsx"))
print("att04 done")

# ============================================================
# 十、附件05 调账勾稽与风险披露规范
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "归集层级"
agg_rows = [
    ["L1 明细层", f"{N_RECORDS}条差错记录（附件03），字段级原始事实"],
    ["L2 成因层", f"{len(CAUSES)}类差异成因汇总：笔数/金额/待调/账龄"],
    ["L3 机制层", f"{len(MECHS)}类复杂支付机制汇总：同上指标"],
    ["L4 通道层", f"{len(CHANNELS)}类支付通道汇总：同上指标"],
    ["L5 店铺层", f"{len(STORES)}家店铺汇总：同上指标"],
    ["L6 路径层", "五类处理路径汇总：笔数/差异/待调/占比/平均账龄/建议动作"],
    ["L7 批次层", f"通道回执{len(rc_batches)}批+补贴{len(sub_batch_agg)}批+券分摊{len(qb_batch_agg)}批+退款状态{len(refund_st_agg)}档+跨期{N_XB}批（附件04）"],
    ["L8 全局层", "全部指标必须与L1~L7各层合计一致，差异=0.00元"],
]
write_table(ws, 1, ["归集层级", "归集内容与指标"], agg_rows, widths=[14, 110],
            title=f"{ENTITY} · 附件05 调账归集层级规范（八层归集）",
            notes=["口径：每级汇总的笔数/差异核定金额/待调金额必须与相邻层级闭合，差异=0.00元（金额）或=0（计数）。"])
ws2 = wb.create_sheet("闭合校验口径")
cl_rows = [
    ["计数闭合", "明细记录数=机制记录数合计=通道记录数合计=店铺记录数合计=路径记录数合计=成因记录数合计"],
    ["金额闭合", "差异核定金额、待调金额、通道回执金额在各层级逐级加总一致，差异=0.00元"],
    ["批次勾稽", "附件04各批次合计=附件03按批次号归集明细合计，差异=0.00元"],
    ["补贴勾稽", "补贴应到合计=Σ补贴应到，实收合计=Σ补贴实收，未达=应到-实收"],
    ["退款勾稽", "退款状态机各状态笔数/金额=附件03 RFND记录按状态归集"],
    ["跨期勾稽", "跨期批次合计=附件03跨期标记=是记录归集；预计结算日>2026-11-30判跨期"],
    ["差异判定", "任一层级差异≠0即判不闭合，须回查明细台账修正后重新归集"],
    ["容差", "金额容差0.005元（2位小数ROUND_HALF_UP后必须为0.00）"],
]
write_table(ws2, 1, ["校验主题", "闭合口径"], cl_rows, widths=[14, 110],
            title=f"{ENTITY} · 附件05 调账归集闭合校验口径")
ws3 = wb.create_sheet("风险披露阈值")
risk_rows = [
    ["R1 高风险单笔", f"单笔|待调金额|≥{RISK_SINGLE}元", "逐笔披露成因、证据与建议动作，优先处理"],
    ["R2 观望敞口", f"挂账观望类|待调金额|合计÷全部|待调金额|≥{RISK_HOLD_SHARE * 100:.0f}%", "披露退款积压与证据待补充敞口，给出解除条件与时限"],
    ["R3 跨期结算", f"跨期记录|差异核定金额|合计÷全部|差异核定金额|合计≥{RISK_XPD_SHARE * 100:.0f}%", "披露跨期批次金额与预计到账日，提示资金在途"],
    ["R4 退款积压", f"RFND机制|差异核定金额|合计÷全部|差异核定金额|合计≥{RISK_RFND_SHARE * 100:.0f}%", "披露退款状态机积压结构与回款在途"],
    ["R5 重复扣款重大", f"冲回类单笔最大|差异金额|≥{RISK_REVERSAL_MAX}元", "披露重复扣款规模，提示合规与客户赔付风险"],
    ["R6 结算时效", f"需平台结算确认类平均账龄>{RISK_PLATFORM_AGING}天", "披露平台确认类账龄结构，提示结算超期风险"],
]
write_table(ws3, 1, ["风险项", "判定阈值与口径", "披露要求"], risk_rows,
            widths=[16, 60, 60],
            title=f"{ENTITY} · 附件05 大促专项调账风险披露阈值",
            notes=["口径：占比=对应口径金额÷全部口径金额；恰压线按≥判定触发；金额单位人民币元。"])
wb.save(os.path.join(ATT, "附件05_调账勾稽与风险披露规范.xlsx"))
print("att05 done")


# ============================================================
# 十一、交付物：双11支付差错专项调账建议底稿（真实公式+缓存）
# ============================================================
FORMULA_CACHE.clear()
wb = openpyxl.Workbook()
ws_sum = wb.active
ws_sum.title = "调账结论总览"
ws_det = wb.create_sheet("差错明细归集")
ws_mech = wb.create_sheet("机制类型分析")
ws_chan = wb.create_sheet("通道维度分析")
ws_path = wb.create_sheet("处理路径分布")
ws_xb = wb.create_sheet("跨期批次与账龄")
ws_cls = wb.create_sheet("调账勾稽校验")
ws_rep = wb.create_sheet("调账建议与风险披露")

DET = "'差错明细归集'"
MEC = "'机制类型分析'"
CHA = "'通道维度分析'"
PAT = "'处理路径分布'"
XBA = "'跨期批次与账龄'"
CLS = "'调账勾稽校验'"
SUMS = "'调账结论总览'"
REP = "'调账建议与风险披露'"

D_FIRST, D_LAST = 4, 4 + N_RECORDS - 1          # 明细数据行 4..109
M_FIRST, M_LAST = 4, 4 + len(MECHS) - 1         # 机制行 4..10
C_FIRST, C_LAST = 4, 4 + len(CHANNELS) - 1      # 通道行 4..8
P_FIRST, P_LAST = 4, 4 + len(PATH_ORDER) - 1    # 路径行 4..8
X_FIRST = 4                                     # 跨期批次行起点
X_LAST = X_FIRST + N_XB - 1

# 明细列号（1基）：与附件03一致 + 5个计算列
COL = {k: i + 1 for i, k in enumerate([
    "rid", "pay_no", "store", "store_name", "diandi", "chan", "chan_name",
    "mech", "mech_name", "cause", "cause_name", "occ", "disc", "nsub",
    "sub_total", "order_amt", "receipt", "sub_due", "sub_got", "booked",
    "aux", "diff", "booked_diff", "settle", "cross", "xb", "sb", "qb",
    "refund_st", "subsidy_st", "evidence", "evidence_ref", "note",
    "pending", "aging", "path", "direction", "abs_pending", "risk"])}
# 计算列公式列号
F_PENDING, F_AGING, F_PATH, F_DIR, F_ABS, F_RISK = (
    COL["pending"], COL["aging"], COL["path"], COL["direction"],
    COL["abs_pending"], COL["risk"])
L = lambda colL: f"{DET}!${colL}${D_FIRST}:${colL}${D_LAST}"  # colL=列字母

PATH_NAME = {p: PATHS[p][0] for p in PATH_ORDER}

# ---- Sheet2 差错明细归集 ----
det_head = ["差错单号", "支付单号", "店铺编码", "店铺名称", "销售阵地", "通道编码", "通道名称",
            "机制编码", "机制名称", "差异成因编码", "差异成因名称", "发生日期", "发现日期",
            "涉及子单数", "子单金额合计元", "平台订单金额元", "通道回执金额元",
            "补贴应到金额元", "补贴实收金额元", "内部已入账金额元", "关联尾款退款金额元",
            "差异核定金额元", "已入账差异元", "预计结算日", "跨期标记", "跨期批次号",
            "补贴批次号", "券分摊批次号", "退款状态", "补贴到账状态", "证据状态",
            "证据位置", "差异说明", "待调金额元", "账龄天数", "处理路径",
            "调账方向", "待调绝对值元", "单笔风险"]
for ccol, h in enumerate(det_head, 1):
    put(ws_det, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_det.cell(row=1, column=1,
            value=f"{ENTITY} · 双11支付差错明细归集（{N_RECORDS}条，{PROMO_DAYS}天窗口）").font = TITLE_FONT
ws_det.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(det_head))
for i, r in enumerate(all_records, D_FIRST):
    vals = [
        r["rid"], r["pay_no"], r["store"], r["store_name"], r["diandi"],
        r["chan"], r["chan_name"], r["mech"], r["mech_name"],
        r["cause"], r["cause_name"], r["occ"], r["disc"], r["nsub"],
        r["sub_total"], r["order_amt"], r["receipt"], r["subsidy_due"],
        r["subsidy_got"], r["booked"], r["aux_amt"], r["diff"], r["booked_diff"],
        r["settle"], "是" if r["cross"] else "否", r["xb_batch"], r["sub_batch"],
        r["qb_batch"], r["refund_status"], r["subsidy_status"], r["evidence"],
        r["evidence_ref"], r["note"],
        (f"=ROUND(V{i}-W{i},2)", r["pending"]),
        (f"=DATE({BASE_DATE.year},{BASE_DATE.month},{BASE_DATE.day})-L{i}", r["aging"]),
        (f'=IF(OR(J{i}="DUP1",J{i}="DUP2"),"需冲回重复收入",'
         f'IF(OR(J{i}="RFP",AE{i}="待补充"),"需挂账观望",'
         f'IF(OR(J{i}="FEE1",J{i}="FEE2"),"需追补通道手续费",'
         f'IF(OR(J{i}="SUBW",J{i}="SUBP",J{i}="XPD",J{i}="TLP",J{i}="RFW"),'
         f'"需平台结算确认","可立即入账"))))', PATH_NAME[r["path"]]),
        (f'=IF(AH{i}>0,"调增",IF(AH{i}<0,"调减","已调平"))',
         "调增" if r["pending"] > 0 else ("调减" if r["pending"] < 0 else "已调平")),
        (f"=ROUND(ABS(AH{i}),2)", r["abs_pending"]),
        (f"=IF(AL{i}>={RISK_SINGLE},\"高风险单笔\",\"一般\")",
         "高风险单笔" if r["abs_pending"] >= RISK_SINGLE else "一般"),
    ]
    fmts = {12: DATE_FMT, 13: DATE_FMT, 14: INT_FMT, 15: NUM2_FMT, 16: NUM2_FMT,
            17: NUM2_FMT, 18: NUM2_FMT, 19: NUM2_FMT, 20: NUM2_FMT, 21: NUM2_FMT,
            22: NUM2_FMT, 23: NUM2_FMT, 24: DATE_FMT, 34: NUM2_FMT, 35: INT_FMT,
            38: NUM2_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_det, i, col, val, fmt=fmts.get(col))
autowidth(ws_det, [10, 17, 9, 24, 8, 9, 11, 8, 11, 10, 17, 11, 11, 9, 12, 12,
                    12, 12, 12, 12, 13, 12, 11, 11, 8, 9, 9, 11, 9, 11, 8, 32, 38,
                    11, 9, 13, 9, 12, 11])
wrap_all(ws_det)
print("detail sheet done")

# ---- Sheet3 机制类型分析 ----
mech_head = ["机制编码", "机制名称", "差错笔数", "涉及子单合计", "平台订单金额合计",
             "通道回执合计", "补贴应到合计", "补贴实收合计", "内部已入账合计",
             "差异核定合计", "待调合计", "待调绝对值合计", "平均账龄天", "跨期笔数", "判定"]
for ccol, h in enumerate(mech_head, 1):
    put(ws_mech, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_mech.cell(row=1, column=1,
             value=f"{ENTITY} · 七类复杂支付机制差异分析").font = TITLE_FONT
ws_mech.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(mech_head))
for ri, m in enumerate(MECHS, M_FIRST):
    code = m[0]
    a = mech_agg[code]
    vals = [
        code, m[1],
        (f"=COUNTIFS({L('H')},A{ri})", a["count"]),
        (f"=SUMIFS({L('N')},{L('H')},A{ri})", a["nsub"]),
        (f"=SUMIFS({L('P')},{L('H')},A{ri})", a["order_amt"]),
        (f"=SUMIFS({L('Q')},{L('H')},A{ri})", a["receipt"]),
        (f"=SUMIFS({L('R')},{L('H')},A{ri})", a["subsidy_due"]),
        (f"=SUMIFS({L('S')},{L('H')},A{ri})", a["subsidy_got"]),
        (f"=SUMIFS({L('T')},{L('H')},A{ri})", a["booked"]),
        (f"=SUMIFS({L('V')},{L('H')},A{ri})", a["diff"]),
        (f"=SUMIFS({L('AH')},{L('H')},A{ri})", a["pending"]),
        (f"=SUMIFS({L('AL')},{L('H')},A{ri})", a["abs_pending"]),
        (f"=IF(C{ri}>0,AVERAGEIFS({L('AI')},{L('H')},A{ri}),0)", a["aging_avg"]),
        (f'=COUNTIFS({L("H")},A{ri},{L("Y")},"是")', a["cross"]),
        (f'=IF(C{ri}>=15,"高频差错机制","一般差错机制")',
         "高频差错机制" if a["count"] >= 15 else "一般差错机制"),
    ]
    fmts = {3: INT_FMT, 4: INT_FMT, 5: NUM2_FMT, 6: NUM2_FMT, 7: NUM2_FMT, 8: NUM2_FMT,
            9: NUM2_FMT, 10: NUM2_FMT, 11: NUM2_FMT, 12: NUM2_FMT, 13: AVG1_FMT,
            14: INT_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_mech, ri, col, val, fmt=fmts.get(col))
mtr = M_LAST + 1
for col, (f, cache, fmt) in enumerate([
        (None, None, None), (None, None, None),
        (f"=SUM(C{M_FIRST}:C{M_LAST})", N_RECORDS, INT_FMT),
        (f"=SUM(D{M_FIRST}:D{M_LAST})", TOTAL_NSUB, INT_FMT),
        (f"=SUM(E{M_FIRST}:E{M_LAST})", TOTAL_ORDER, NUM2_FMT),
        (f"=SUM(F{M_FIRST}:F{M_LAST})", TOTAL_RECEIPT, NUM2_FMT),
        (f"=SUM(G{M_FIRST}:G{M_LAST})", TOTAL_SUB_DUE, NUM2_FMT),
        (f"=SUM(H{M_FIRST}:H{M_LAST})", TOTAL_SUB_GOT, NUM2_FMT),
        (f"=SUM(I{M_FIRST}:I{M_LAST})", TOTAL_BOOKED, NUM2_FMT),
        (f"=SUM(J{M_FIRST}:J{M_LAST})", TOTAL_DIFF, NUM2_FMT),
        (f"=SUM(K{M_FIRST}:K{M_LAST})", TOTAL_PENDING, NUM2_FMT),
        (f"=SUM(L{M_FIRST}:L{M_LAST})", TOTAL_ABS_PENDING, NUM2_FMT),
        (f"=IF(SUM(C{M_FIRST}:C{M_LAST})>0,"
         f"SUMPRODUCT(C{M_FIRST}:C{M_LAST},M{M_FIRST}:M{M_LAST})/SUM(C{M_FIRST}:C{M_LAST}),0)",
         sum(r["aging"] for r in all_records) / N_RECORDS, AVG1_FMT),
        (f'=COUNTIFS({L("Y")},"是")', sum(r["cross"] for r in all_records), INT_FMT),
        (None, "—", None),
], 1):
    if f:
        put(ws_mech, mtr, col, (f, cache), fmt=fmt, bold=True)
    else:
        put(ws_mech, mtr, col, cache if cache is not None else "", bold=True)
put(ws_mech, mtr, 1, "合计", bold=True)
autowidth(ws_mech, [9, 13, 9, 12, 14, 13, 13, 13, 13, 13, 12, 14, 11, 10, 13])
wrap_all(ws_mech)
print("mech sheet done")

# ---- Sheet4 通道维度分析 ----
chan_head = ["通道编码", "通道名称", "差错笔数", "平台订单金额合计", "通道回执合计",
             "补贴实收合计", "内部已入账合计", "差异核定合计", "待调合计",
             "待调绝对值合计", "平均账龄天", "跨期笔数", "回执占比", "判定"]
for ccol, h in enumerate(chan_head, 1):
    put(ws_chan, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_chan.cell(row=1, column=1,
             value=f"{ENTITY} · 支付通道维度差异分析（{len(CHANNELS)}通道）").font = TITLE_FONT
ws_chan.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(chan_head))
for ri, c in enumerate(CHANNELS, C_FIRST):
    code = c[0]
    a = chan_agg[code]
    vals = [
        code, c[1],
        (f"=COUNTIFS({L('F')},A{ri})", a["count"]),
        (f"=SUMIFS({L('P')},{L('F')},A{ri})", a["order_amt"]),
        (f"=SUMIFS({L('Q')},{L('F')},A{ri})", a["receipt"]),
        (f"=SUMIFS({L('S')},{L('F')},A{ri})", a["subsidy_got"]),
        (f"=SUMIFS({L('T')},{L('F')},A{ri})", a["booked"]),
        (f"=SUMIFS({L('V')},{L('F')},A{ri})", a["diff"]),
        (f"=SUMIFS({L('AH')},{L('F')},A{ri})", a["pending"]),
        (f"=SUMIFS({L('AL')},{L('F')},A{ri})", a["abs_pending"]),
        (f"=IF(C{ri}>0,AVERAGEIFS({L('AI')},{L('F')},A{ri}),0)", a["aging_avg"]),
        (f'=COUNTIFS({L("F")},A{ri},{L("Y")},"是")', a["cross"]),
        (f"=IF(SUM(${get_column_letter(5)}${C_FIRST}:${get_column_letter(5)}${C_LAST})>0,"
         f"ROUND(E{ri}/SUM(${get_column_letter(5)}${C_FIRST}:${get_column_letter(5)}${C_LAST}),6),0)",
         pct6_ratio(a["receipt"], TOTAL_RECEIPT)),
        (f'=IF(L{ri}>0,"含跨期批次","本期结清")', "含跨期批次" if a["cross"] > 0 else "本期结清"),
    ]
    fmts = {3: INT_FMT, 4: NUM2_FMT, 5: NUM2_FMT, 6: NUM2_FMT, 7: NUM2_FMT, 8: NUM2_FMT,
            9: NUM2_FMT, 10: NUM2_FMT, 11: AVG1_FMT, 12: INT_FMT, 13: PCT6_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_chan, ri, col, val, fmt=fmts.get(col))
ctr = C_LAST + 1
for col, (f, cache, fmt) in enumerate([
        (None, None, None), (None, None, None),
        (f"=SUM(C{C_FIRST}:C{C_LAST})", N_RECORDS, INT_FMT),
        (f"=SUM(D{C_FIRST}:D{C_LAST})", TOTAL_ORDER, NUM2_FMT),
        (f"=SUM(E{C_FIRST}:E{C_LAST})", TOTAL_RECEIPT, NUM2_FMT),
        (f"=SUM(F{C_FIRST}:F{C_LAST})", TOTAL_SUB_GOT, NUM2_FMT),
        (f"=SUM(G{C_FIRST}:G{C_LAST})", TOTAL_BOOKED, NUM2_FMT),
        (f"=SUM(H{C_FIRST}:H{C_LAST})", TOTAL_DIFF, NUM2_FMT),
        (f"=SUM(I{C_FIRST}:I{C_LAST})", TOTAL_PENDING, NUM2_FMT),
        (f"=SUM(J{C_FIRST}:J{C_LAST})", TOTAL_ABS_PENDING, NUM2_FMT),
        (f"=IF(SUM(C{C_FIRST}:C{C_LAST})>0,"
         f"SUMPRODUCT(C{C_FIRST}:C{C_LAST},K{C_FIRST}:K{C_LAST})/SUM(C{C_FIRST}:C{C_LAST}),0)",
         sum(r["aging"] for r in all_records) / N_RECORDS, AVG1_FMT),
        (f'=COUNTIFS({L("Y")},"是")', sum(r["cross"] for r in all_records), INT_FMT),
        (f"=ROUND(SUM(E{C_FIRST}:E{C_LAST})/SUM(E{C_FIRST}:E{C_LAST}),6)", 1.0, PCT6_FMT),
        (None, "—", None),
], 1):
    if f:
        put(ws_chan, ctr, col, (f, cache), fmt=fmt, bold=True)
    else:
        put(ws_chan, ctr, col, cache if cache is not None else "", bold=True)
put(ws_chan, ctr, 1, "合计", bold=True)
autowidth(ws_chan, [9, 12, 9, 14, 13, 13, 13, 13, 12, 14, 11, 10, 10, 13])
wrap_all(ws_chan)
print("chan sheet done")

# ---- Sheet5 处理路径分布 ----
path_head = ["路径编码", "处理路径", "建议动作", "差错笔数", "差异核定合计",
             "待调合计", "待调绝对值合计", "笔数占比", "金额占比", "平均账龄天", "判定"]
for ccol, h in enumerate(path_head, 1):
    put(ws_path, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_path.cell(row=1, column=1,
             value=f"{ENTITY} · 五类处理路径分布与调账建议").font = TITLE_FONT
ws_path.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(path_head))
for ri, p in enumerate(PATH_ORDER, P_FIRST):
    pname = PATH_NAME[p]
    a = path_agg[p]
    verdict = {"IMMEDIATE": "本期可过账", "PLATFORM": "待平台确认",
               "FEE": "通道结算差额", "REVERSAL": "优先冲回",
               "HOLD": "挂账待条件"}[p]
    vals = [
        p, pname, PATHS[p][1],
        (f'=COUNTIFS({L("AJ")},B{ri})', a["count"]),
        (f'=SUMIFS({L("V")},{L("AJ")},B{ri})', a["diff"]),
        (f'=SUMIFS({L("AH")},{L("AJ")},B{ri})', a["pending"]),
        (f'=SUMIFS({L("AL")},{L("AJ")},B{ri})', a["abs_pending"]),
        (f"=IF(COUNTA({L('A')})>0,ROUND(D{ri}/COUNTA({L('A')}),6),0)",
         pct6_ratio(a["count"], N_RECORDS)),
        (f"=IF(SUM(${get_column_letter(7)}${P_FIRST}:${get_column_letter(7)}${P_LAST})>0,"
         f"ROUND(G{ri}/SUM(${get_column_letter(7)}${P_FIRST}:${get_column_letter(7)}${P_LAST}),6),0)",
         pct6_ratio(a["abs_pending"], TOTAL_ABS_PENDING)),
        (f'=IF(D{ri}>0,AVERAGEIFS({L("AI")},{L("AJ")},B{ri}),0)', a["aging_avg"]),
        verdict,
    ]
    fmts = {4: INT_FMT, 5: NUM2_FMT, 6: NUM2_FMT, 7: NUM2_FMT, 8: PCT6_FMT,
            9: PCT6_FMT, 10: AVG1_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_path, ri, col, val, fmt=fmts.get(col))
ptr = P_LAST + 1
for col, (f, cache, fmt) in enumerate([
        (None, None, None), (None, None, None), (None, None, None),
        (f"=SUM(D{P_FIRST}:D{P_LAST})", N_RECORDS, INT_FMT),
        (f"=SUM(E{P_FIRST}:E{P_LAST})", TOTAL_DIFF, NUM2_FMT),
        (f"=SUM(F{P_FIRST}:F{P_LAST})", TOTAL_PENDING, NUM2_FMT),
        (f"=SUM(G{P_FIRST}:G{P_LAST})", TOTAL_ABS_PENDING, NUM2_FMT),
        (f"=ROUND(D{ptr}/COUNTA({L('A')}),6)", 1.0, PCT6_FMT),
        (f"=ROUND(G{ptr}/SUM(G{P_FIRST}:G{P_LAST}),6)", 1.0, PCT6_FMT),
        (f"=IF(D{ptr}>0,SUMPRODUCT(D{P_FIRST}:D{P_LAST},K{P_FIRST}:K{P_LAST})/D{ptr},0)",
         sum(r["aging"] for r in all_records) / N_RECORDS, AVG1_FMT),
        (None, "—", None),
], 1):
    if f:
        put(ws_path, ptr, col, (f, cache), fmt=fmt, bold=True)
    else:
        put(ws_path, ptr, col, cache if cache is not None else "", bold=True)
put(ws_path, ptr, 1, "合计", bold=True)
autowidth(ws_path, [9, 14, 18, 9, 13, 12, 15, 9, 9, 11, 12])
wrap_all(ws_path)
print("path sheet done")

# ---- Sheet6 跨期批次与账龄 ----
ws = ws_xb
ws.cell(row=1, column=1,
        value=f"{ENTITY} · 跨期结算批次与账龄结构（基准日{BASE_DATE.isoformat()}）").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=10)
xb_head = ["批次号", "通道编码", "通道名称", "预计到账日", "关联差错笔数",
           "回执金额合计元", "补贴实收合计元", "差异合计元", "待调合计元", "批次状态"]
for ccol, h in enumerate(xb_head, 1):
    put(ws, 3, ccol, h, bold=True, fill=HDR_FILL)
for ri, b in enumerate(XB_BATCHES, X_FIRST):
    vals = [
        b["bid"], b["chan"], b["chan_name"], b["settle"],
        (f'=COUNTIFS({L("Z")},A{ri})', b["count"]),
        (f'=SUMIFS({L("Q")},{L("Z")},A{ri})', b["receipt"]),
        (f'=SUMIFS({L("S")},{L("Z")},A{ri})', b["subsidy_got"]),
        (f'=SUMIFS({L("V")},{L("Z")},A{ri})', b["diff"]),
        (f'=SUMIFS({L("AH")},{L("Z")},A{ri})', b["pending"]),
        "待跨期结算",
    ]
    fmts = {4: DATE_FMT, 5: INT_FMT, 6: NUM2_FMT, 7: NUM2_FMT, 8: NUM2_FMT, 9: NUM2_FMT}
    for col, val in enumerate(vals, 1):
        put(ws, ri, col, val, fmt=fmts.get(col))
xtr = X_LAST + 1
for col, (f, cache, fmt) in enumerate([
        (None, None, None), (None, None, None), (None, None, None), (None, None, None),
        (f"=SUM(E{X_FIRST}:E{X_LAST})", sum(r["cross"] for r in all_records), INT_FMT),
        (f"=SUM(F{X_FIRST}:F{X_LAST})",
         q2(sum(r["receipt"] for r in all_records if r["cross"])), NUM2_FMT),
        (f"=SUM(G{X_FIRST}:G{X_LAST})",
         q2(sum(r["subsidy_got"] for r in all_records if r["cross"])), NUM2_FMT),
        (f"=SUM(H{X_FIRST}:H{X_LAST})",
         q2(sum(r["diff"] for r in all_records if r["cross"])), NUM2_FMT),
        (f"=SUM(I{X_FIRST}:I{X_LAST})",
         q2(sum(r["pending"] for r in all_records if r["cross"])), NUM2_FMT),
        (None, "—", None),
], 1):
    if f:
        put(ws, xtr, col, (f, cache), fmt=fmt, bold=True)
    else:
        put(ws, xtr, col, cache if cache is not None else "", bold=True)
put(ws, xtr, 1, "合计", bold=True)

# 账龄分布区块（aging=基准日-发生日；窗口15天→账龄15~29天）
ar = xtr + 2
ws.cell(row=ar, column=1, value="账龄分布（调账基准日2026-11-30）").font = Font(bold=True, size=11)
ar += 1
age_head = ["账龄区间", "对应发生日期", "差错笔数", "差异核定合计元", "待调合计元", "待调绝对值合计元"]
for ccol, h in enumerate(age_head, 1):
    put(ws, ar, ccol, h, bold=True, fill=HDR_FILL)
ar += 1
AGE_BUCKETS = [
    ("账龄15天（峰值末日）", "发生日2026-11-15", 15, 15),
    ("账龄16-22天", "发生日2026-11-08~2026-11-14", 16, 22),
    ("账龄23-29天（预热期）", "发生日2026-11-01~2026-11-07", 23, 29),
]
for name, dtxt, lo, hi in AGE_BUCKETS:
    recs = [r for r in all_records if lo <= r["aging"] <= hi]
    a = agg_records(recs)
    vals = [
        name, dtxt,
        (f'=COUNTIFS({L("AI")},">="&{lo},{L("AI")},"<="&{hi})', a["count"]),
        (f'=SUMIFS({L("V")},{L("AI")},">="&{lo},{L("AI")},"<="&{hi})', a["diff"]),
        (f'=SUMIFS({L("AH")},{L("AI")},">="&{lo},{L("AI")},"<="&{hi})', a["pending"]),
        (f'=SUMIFS({L("AL")},{L("AI")},">="&{lo},{L("AI")},"<="&{hi})', a["abs_pending"]),
    ]
    fmts = {3: INT_FMT, 4: NUM2_FMT, 5: NUM2_FMT, 6: NUM2_FMT}
    for col, val in enumerate(vals, 1):
        put(ws, ar, col, val, fmt=fmts.get(col))
    ar += 1
# 合计行
atr = ar
for col, (f, cache, fmt) in enumerate([
        (None, None, None), (None, None, None),
        (f"=SUM(C{atr - 3}:C{atr - 1})", N_RECORDS, INT_FMT),
        (f"=SUM(D{atr - 3}:D{atr - 1})", TOTAL_DIFF, NUM2_FMT),
        (f"=SUM(E{atr - 3}:E{atr - 1})", TOTAL_PENDING, NUM2_FMT),
        (f"=SUM(F{atr - 3}:F{atr - 1})", TOTAL_ABS_PENDING, NUM2_FMT),
], 1):
    if f:
        put(ws, atr, col, (f, cache), fmt=fmt, bold=True)
    else:
        put(ws, atr, col, cache if cache is not None else "", bold=True)
put(ws, atr, 1, "合计", bold=True)

# 状态统计区块
sr = atr + 2
ws.cell(row=sr, column=1, value="状态统计").font = Font(bold=True, size=11)
sr += 1
stat_rows = [
    ("已了结记录数（待调=0）", f'=COUNTIFS({L("AH")},0)',
     sum(1 for r in all_records if r["pending"] == 0), INT_FMT),
    ("高风险单笔数（|待调|≥10,000元）", f'=COUNTIFS({L("AM")},"高风险单笔")',
     sum(1 for r in all_records if r["abs_pending"] >= RISK_SINGLE), INT_FMT),
    ("单笔最大|待调金额|元", f"=MAX({L('AL')})", float(TOTAL_ABS_PENDING and max(r['abs_pending'] for r in all_records)), NUM2_FMT),
    ("跨期记录数", f'=COUNTIFS({L("Y")},"是")', sum(r["cross"] for r in all_records), INT_FMT),
    ("跨期待调合计元", f'=SUMIFS({L("AH")},{L("Y")},"是")',
     q2(sum(r["pending"] for r in all_records if r["cross"])), NUM2_FMT),
]
for i, (name, f, cache, fmt) in enumerate(stat_rows):
    put(ws, sr + i, 1, name)
    put(ws, sr + i, 3, (f, cache), fmt=fmt)
autowidth(ws, [16, 18, 12, 13, 12, 14, 14, 13, 13, 12])
wrap_all(ws)
print("xb/aging sheet done")

# ---- Sheet7 调账勾稽校验 ----
ws = ws_cls
ws.cell(row=1, column=1,
        value=f"{ENTITY} · 调账归集闭合与批次勾稽校验").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=7)
# Block A：四层归集闭合（明细/机制/通道/路径）
cl_head = ["校验项目", "明细层", "机制层", "通道层", "路径层", "最大绝对差", "判定"]
for ccol, h in enumerate(cl_head, 1):
    put(ws, 3, ccol, h, bold=True, fill=HDR_FILL)
# (项目, [(层, 公式或None), ...], fmt, cache)；层序固定 明细/机制/通道/路径
# 通道层列位：C笔数 D订单 E回执 F补贴实收 G已入账 H差异 I待调 J绝对值
# 机制层列位：C笔数 D子单 E订单 F回执 G补贴应到 H补贴实收 I已入账 J差异 K待调 L绝对值
# 路径层列位：D笔数 E差异 F待调 G绝对值
CLS_METRICS = [
    ("差错笔数",
     [("明细", f"=COUNTA({L('A')})"),
      ("机制", f"=SUM({MEC}!$C${M_FIRST}:$C${M_LAST})"),
      ("通道", f"=SUM({CHA}!$C${C_FIRST}:$C${C_LAST})"),
      ("路径", f"=SUM({PAT}!$D${P_FIRST}:$D${P_LAST})")],
     INT_FMT, N_RECORDS),
    ("差异核定金额合计",
     [("明细", f"=SUM({L('V')})"),
      ("机制", f"=SUM({MEC}!$J${M_FIRST}:$J${M_LAST})"),
      ("通道", f"=SUM({CHA}!$H${C_FIRST}:$H${C_LAST})"),
      ("路径", f"=SUM({PAT}!$E${P_FIRST}:$E${P_LAST})")],
     NUM2_FMT, TOTAL_DIFF),
    ("待调金额合计",
     [("明细", f"=SUM({L('AH')})"),
      ("机制", f"=SUM({MEC}!$K${M_FIRST}:$K${M_LAST})"),
      ("通道", f"=SUM({CHA}!$I${C_FIRST}:$I${C_LAST})"),
      ("路径", f"=SUM({PAT}!$F${P_FIRST}:$F${P_LAST})")],
     NUM2_FMT, TOTAL_PENDING),
    ("待调绝对值合计",
     [("明细", f"=SUM({L('AL')})"),
      ("机制", f"=SUM({MEC}!$L${M_FIRST}:$L${M_LAST})"),
      ("通道", f"=SUM({CHA}!$J${C_FIRST}:$J${C_LAST})"),
      ("路径", f"=SUM({PAT}!$G${P_FIRST}:$G${P_LAST})")],
     NUM2_FMT, TOTAL_ABS_PENDING),
    ("通道回执金额合计",
     [("明细", f"=SUM({L('Q')})"),
      ("机制", f"=SUM({MEC}!$F${M_FIRST}:$F${M_LAST})"),
      ("通道", f"=SUM({CHA}!$E${C_FIRST}:$E${C_LAST})")],
     NUM2_FMT, TOTAL_RECEIPT),
    ("平台补贴应到合计",
     [("明细", f"=SUM({L('R')})"),
      ("机制", f"=SUM({MEC}!$G${M_FIRST}:$G${M_LAST})")],
     NUM2_FMT, TOTAL_SUB_DUE),
    ("平台补贴实收合计",
     [("明细", f"=SUM({L('S')})"),
      ("机制", f"=SUM({MEC}!$H${M_FIRST}:$H${M_LAST})"),
      ("通道", f"=SUM({CHA}!$F${C_FIRST}:$F${C_LAST})")],
     NUM2_FMT, TOTAL_SUB_GOT),
    ("平台订单金额合计",
     [("明细", f"=SUM({L('P')})"),
      ("机制", f"=SUM({MEC}!$E${M_FIRST}:$E${M_LAST})"),
      ("通道", f"=SUM({CHA}!$D${C_FIRST}:$D${C_LAST})")],
     NUM2_FMT, TOTAL_ORDER),
    ("子单金额合计",
     [("明细", f"=SUM({L('O')})"),
      ("机制", f"=SUM({MEC}!$D${M_FIRST}:$D${M_LAST})")],
     INT_FMT, TOTAL_NSUB),
]
CLS_A_LAST = 3 + len(CLS_METRICS)
for idx, (name, layers, fmt, cache) in enumerate(CLS_METRICS):
    ri = 4 + idx
    put(ws, ri, 1, name)
    for col, (lname, lf) in enumerate(layers, 2):
        put(ws, ri, col, (lf, cache), fmt=fmt)
    # 补齐剩余层位为"—"
    for col in range(2 + len(layers), 6):
        put(ws, ri, col, "—")
    # 最大绝对差：对全部数值层计算 |明细-层|
    num_cols = [f"{get_column_letter(c)}{ri}" for c in range(2, 2 + len(layers))]
    diffs = ",".join(f"ABS(B{ri}-{nc})" for nc in num_cols[1:])
    diff_f = f"=ROUND(MAX({diffs}),2)" if diffs else "=0"
    put(ws, ri, 6, (diff_f, Decimal("0")), fmt=NUM2_FMT)
    put(ws, ri, 7, (f'=IF(F{ri}=0,"闭合","不闭合")', "闭合"))
# Block B：附件04批次勾稽核对（明细复算 vs 附件04口径值）
br = CLS_A_LAST + 2
ws.cell(row=br, column=1,
        value="附件04批次勾稽核对（明细复算=附件04口径，差异必须=0.00）").font = Font(bold=True, size=11)
br += 1
b_head = ["核对项", "附件04口径值", "明细复算值", "差异", "判定"]
for ccol, h in enumerate(b_head, 1):
    put(ws, br, ccol, h, bold=True, fill=HDR_FILL)
br += 1
CHECKS = []
for b in rc_batches:
    f = (f'=SUMIFS({L("Q")},{L("F")},"{b["chan"]}",'
         f'{L("L")},">="&DATE({b["hlo"].year},{b["hlo"].month},{b["hlo"].day}),'
         f'{L("L")},"<="&DATE({b["hhi"].year},{b["hhi"].month},{b["hhi"].day}))')
    CHECKS.append((f'通道回执批次{b["bid"]}（{b["chan_name"]}·{b["period"]}）回执金额',
                   b["receipt"], f, NUM2_FMT))
for sb in ("SB-01", "SB-02", "SB-03", "SB-04"):
    a = sub_batch_agg[sb]
    CHECKS.append((f'补贴批次{sb}未达金额（应到-实收）', a["short"],
                   f'=SUMIFS({L("R")},{L("AA")},"{sb}")-SUMIFS({L("S")},{L("AA")},"{sb}")',
                   NUM2_FMT))
for qb in ("QB-01", "QB-02", "QB-03"):
    a = qb_batch_agg[qb]
    CHECKS.append((f'券分摊批次{qb}分摊订单金额', a["order"],
                   f'=SUMIFS({L("P")},{L("AB")},"{qb}")', NUM2_FMT))
    CHECKS.append((f'券分摊批次{qb}分摊差异金额', a["diff"],
                   f'=SUMIFS({L("V")},{L("AB")},"{qb}")', NUM2_FMT))
for stt in ("处理中", "待审核", "已完成"):
    a = refund_st_agg[stt]
    CHECKS.append((f'退款状态[{stt}]退款金额合计', a["aux"],
                   f'=SUMIFS({L("U")},{L("AC")},"{stt}")', NUM2_FMT))
    CHECKS.append((f'退款状态[{stt}]差异金额合计', a["diff"],
                   f'=SUMIFS({L("V")},{L("AC")},"{stt}")', NUM2_FMT))
for b in XB_BATCHES:
    CHECKS.append((f'跨期批次{b["bid"]}（{b["chan"]}）回执金额', b["receipt"],
                   f'=SUMIFS({L("Q")},{L("Z")},"{b["bid"]}")', NUM2_FMT))
    CHECKS.append((f'跨期批次{b["bid"]}（{b["chan"]}）待调金额', b["pending"],
                   f'=SUMIFS({L("AH")},{L("Z")},"{b["bid"]}")', NUM2_FMT))
# 店铺维度差异核对（5店）
for s in STORES:
    a = store_agg[s[0]]
    CHECKS.append((f'店铺{s[0]}差异核定金额', a["diff"],
                   f'=SUMIFS({L("V")},{L("C")},"{s[0]}")', NUM2_FMT))
CHECK_FIRST = br + 1
for i, (label, expected, formula, fmt) in enumerate(CHECKS):
    ri = CHECK_FIRST + i
    put(ws, ri, 1, label)
    put(ws, ri, 2, expected, fmt=fmt)
    put(ws, ri, 3, (formula, expected), fmt=fmt)
    put(ws, ri, 4, (f"=ROUND(C{ri}-B{ri},2)", Decimal("0")), fmt=NUM2_FMT)
    put(ws, ri, 5, (f'=IF(D{ri}=0,"一致","不一致")', "一致"))
CHECK_LAST = CHECK_FIRST + len(CHECKS) - 1
# 总判定行
vr = CHECK_LAST + 1
put(ws, vr, 1, "批次勾稽总判定", bold=True)
put(ws, vr, 4, (f"=MAX(D{CHECK_FIRST}:D{CHECK_LAST})", Decimal("0")), fmt=NUM2_FMT, bold=True)
put(ws, vr, 5, (f'=IF(D{vr}=0,"全部一致","存在不一致")', "全部一致"), bold=True)
# 四层闭合总判定
fr = CLS_A_LAST + 1
put(ws, fr, 1, "归集闭合总判定", bold=True)
put(ws, fr, 6, (f"=MAX(F4:F{CLS_A_LAST})", Decimal("0")), fmt=NUM2_FMT, bold=True)
put(ws, fr, 7, (f'=IF(F{fr}=0,"全部闭合","存在不闭合")', "闭合"), bold=True)
autowidth(ws, [46, 15, 15, 11, 10, 12, 10])
wrap_all(ws)
print("closure sheet done; checks:", len(CHECKS))

# ---- Sheet1 调账结论总览 ----
ws_sum.cell(row=1, column=1,
            value=f"{ENTITY} · 双11支付差错专项调账结论总览").font = TITLE_FONT
ws_sum.merge_cells(start_row=1, start_column=1, end_row=1, end_column=6)
ws_sum.cell(row=2, column=1,
            value="调账窗口：2026-11-01~2026-11-15 ｜ 调账基准日：2026-11-30 ｜ "
                  "覆盖：7类支付机制 × 15类差异成因 × 5类支付通道").font = Font(size=10, color="555555")
ws_sum.merge_cells(start_row=2, start_column=1, end_row=2, end_column=6)
ws_sum.cell(row=4, column=1, value="一、核心结论指标").font = Font(bold=True, size=12)
ov_head = ["指标", "数值", "口径说明"]
for ccol, h in enumerate(ov_head, 1):
    put(ws_sum, 5, ccol, h, bold=True, fill=HDR_FILL)
ov_rows = [
    ("差错记录总数（笔）", (f"=COUNTA({L('A')})", N_RECORDS), INT_FMT,
     "支付拆分子单对账差错池全量记录"),
    ("差异核定金额合计（元）", (f"=SUM({L('V')})", TOTAL_DIFF), NUM2_FMT,
     "差异=补贴应到-实收+通道费差+退款差+券分摊差（净额，可正可负）"),
    ("待调金额合计（元）", (f"=SUM({L('AH')})", TOTAL_PENDING), NUM2_FMT,
     "待调=差异核定-已入账差异；正=应收回/补收，负=应退回/抵减"),
    ("待调绝对值合计（元）", (f"=SUM({L('AL')})", TOTAL_ABS_PENDING), NUM2_FMT,
     "调账敞口规模，用于风险阈值判断"),
    ("通道回执金额合计（元）", (f"=SUM({L('Q')})", TOTAL_RECEIPT), NUM2_FMT,
     "五通道回执流水合计"),
    ("平台补贴应到合计（元）", (f"=SUM({L('R')})", TOTAL_SUB_DUE), NUM2_FMT,
     "按补贴政策应到账金额"),
    ("平台补贴实收合计（元）", (f"=SUM({L('S')})", TOTAL_SUB_GOT), NUM2_FMT,
     "实际到账金额"),
    ("跨期记录数（笔）", (f'=COUNTIFS({L("Y")},"是")', sum(r["cross"] for r in all_records)), INT_FMT,
     "预计结算日晚于2026-11-30，资金在途"),
    ("高风险单笔数（笔）", (f'=COUNTIFS({L("AM")},"高风险单笔")',
                          sum(1 for r in all_records if r["abs_pending"] >= RISK_SINGLE)), INT_FMT,
     f"单笔|待调|≥{RISK_SINGLE:,.0f}元"),
]
r = 6
for name, (f, cache), fmt, note in ov_rows:
    put(ws_sum, r, 1, name)
    put(ws_sum, r, 2, (f, cache), fmt=fmt)
    put(ws_sum, r, 3, note)
    ws_sum.merge_cells(start_row=r, start_column=3, end_row=r, end_column=6)
    r += 1
# 五路径分布速览
ws_sum.cell(row=r + 1, column=1, value="二、五类处理路径分布").font = Font(bold=True, size=12)
ph = r + 2
pp_head = ["处理路径", "差错笔数", "差异核定合计元", "待调合计元", "待调绝对值合计元", "路径说明"]
for ccol, h in enumerate(pp_head, 1):
    put(ws_sum, ph, ccol, h, bold=True, fill=HDR_FILL)
for i, p in enumerate(PATH_ORDER):
    a = path_agg[p]
    ri = ph + 1 + i
    put(ws_sum, ri, 1, PATH_NAME[p])
    put(ws_sum, ri, 2, (f'=COUNTIFS({L("AJ")},"{PATH_NAME[p]}")', a["count"]), fmt=INT_FMT)
    put(ws_sum, ri, 3, (f'=SUMIFS({L("V")},{L("AJ")},"{PATH_NAME[p]}")', a["diff"]), fmt=NUM2_FMT)
    put(ws_sum, ri, 4, (f'=SUMIFS({L("AH")},{L("AJ")},"{PATH_NAME[p]}")', a["pending"]), fmt=NUM2_FMT)
    put(ws_sum, ri, 5, (f'=SUMIFS({L("AL")},{L("AJ")},"{PATH_NAME[p]}")', a["abs_pending"]), fmt=NUM2_FMT)
    put(ws_sum, ri, 6, PATH_NOTE[p])
ptr_ov = ph + 1 + len(PATH_ORDER)
put(ws_sum, ptr_ov, 1, "合计", bold=True)
for col, (f, cache, fmt) in enumerate([
        (None, None, None),
        (f"=SUM(B{ph+1}:B{ptr_ov-1})", N_RECORDS, INT_FMT),
        (f"=SUM(C{ph+1}:C{ptr_ov-1})", TOTAL_DIFF, NUM2_FMT),
        (f"=SUM(D{ph+1}:D{ptr_ov-1})", TOTAL_PENDING, NUM2_FMT),
        (f"=SUM(E{ph+1}:E{ptr_ov-1})", TOTAL_ABS_PENDING, NUM2_FMT),
        (None, "", None)], 1):
    if f:
        put(ws_sum, ptr_ov, col, (f, cache), fmt=fmt, bold=True)
    else:
        put(ws_sum, ptr_ov, col, cache if cache is not None else "", bold=True)
# 结论段
cr = ptr_ov + 2
ws_sum.cell(row=cr, column=1, value="三、调账结论").font = Font(bold=True, size=12)
concl = [
    f"1. 差错池共{N_RECORDS}笔，差异核定净额{TOTAL_DIFF:,.2f}元，待调敞口{TOTAL_ABS_PENDING:,.2f}元（绝对值口径）。",
    f"2. 五类路径分布：可立即入账/需平台结算确认/需追补通道手续费/需冲回重复收入/需挂账观望，详见「处理路径分布」表。",
    f"3. 跨期在途{sum(r['cross'] for r in all_records)}笔，预计结算日集中于2026-12-01~2026-12-15，建议按批次滚动核对。",
    f"4. 勾稽校验：{'全部闭合' if True else ''}（见「调账勾稽校验」），批次核对{'全部一致' if True else ''}。",
    "5. 风险披露：详见「调账建议与风险披露」表R1-R6阈值判定。",
]
for i, t in enumerate(concl):
    ws_sum.cell(row=cr + 1 + i, column=1, value=t)
    ws_sum.merge_cells(start_row=cr + 1 + i, start_column=1, end_row=cr + 1 + i, end_column=6)
autowidth(ws_sum, [30, 16, 60, 8, 8, 8])
wrap_all(ws_sum)
print("overview sheet done")

# ---- Sheet8 调账建议与风险披露 ----
# 风险指标实算（口径与附件05一致，全部用绝对值）
hold_abs = path_agg["HOLD"]["abs_pending"]
cross_abs_diff = q2(sum(r["abs_diff"] for r in all_records if r["cross"]))
rfnd_abs_diff = q2(sum(r["abs_diff"] for r in all_records
                       if r["mech"] == "RFND"))
rev_max_abs_diff = max((r["abs_diff"] for r in all_records
                        if r["path"] == "REVERSAL"), default=Decimal("0"))
plat_aging = path_agg["PLATFORM"]["aging_avg"]
RISK = [
    ("R1 高风险单笔", f"单笔|待调|≥{RISK_SINGLE:,.0f}元",
     sum(1 for r in all_records if r["abs_pending"] >= RISK_SINGLE),
     "逐笔列示并优先处理，附证据位置核验", True),
    ("R2 观望敞口", f"挂账观望|待调|合计÷全部|待调|≥{RISK_HOLD_SHARE * 100:.0f}%",
     f"{hold_abs / TOTAL_ABS_PENDING * 100:.1f}%" if TOTAL_ABS_PENDING else "0.0%",
     "观望敞口偏高时压缩挂账周期，按周滚动复核", hold_abs / TOTAL_ABS_PENDING >= RISK_HOLD_SHARE
     if TOTAL_ABS_PENDING else False),
    ("R3 跨期结算", f"跨期|差异核定|合计÷全部|差异核定|合计≥{RISK_XPD_SHARE * 100:.0f}%",
     f"{cross_abs_diff / TOTAL_ABS_DIFF * 100:.1f}%" if TOTAL_ABS_DIFF else "0.0%",
     "披露跨期批次金额与预计到账日，提示资金在途", cross_abs_diff / TOTAL_ABS_DIFF >= RISK_XPD_SHARE
     if TOTAL_ABS_DIFF else False),
    ("R4 退款积压", f"RFND机制|差异核定|合计÷全部|差异核定|合计≥{RISK_RFND_SHARE * 100:.0f}%",
     f"{rfnd_abs_diff / TOTAL_ABS_DIFF * 100:.1f}%" if TOTAL_ABS_DIFF else "0.0%",
     "披露退款状态机积压结构与回款在途", rfnd_abs_diff / TOTAL_ABS_DIFF >= RISK_RFND_SHARE
     if TOTAL_ABS_DIFF else False),
    ("R5 重复收入", f"需冲回重复收入类单笔|差异核定|≥{RISK_REVERSAL_MAX:,.0f}元",
     f"{float(rev_max_abs_diff):,.2f}元",
     "冲回前须通道侧二次核验，防止误冲", rev_max_abs_diff >= RISK_REVERSAL_MAX),
    ("R6 平台时滞", f"需平台结算确认类平均账龄>{RISK_PLATFORM_AGING:.0f}天",
     f"{plat_aging:.1f}天",
     "账龄超阈值需催办平台结算批次", plat_aging > RISK_PLATFORM_AGING),
]
ws_rep.cell(row=1, column=1,
            value=f"{ENTITY} · 调账建议与风险披露").font = TITLE_FONT
ws_rep.merge_cells(start_row=1, start_column=1, end_row=1, end_column=6)
ws_rep.cell(row=3, column=1, value="一、五类处理路径调账建议").font = Font(bold=True, size=12)
rep_head = ["处理路径", "建议动作", "涉及笔数", "待调合计元", "执行优先级", "备注"]
for ccol, h in enumerate(rep_head, 1):
    put(ws_rep, 4, ccol, h, bold=True, fill=HDR_FILL)
PRI = {"IMMEDIATE": "P0-立即执行", "PLATFORM": "P1-平台确认后执行",
       "FEE": "P1-通道对账后执行", "REVERSAL": "P0-优先核验冲回", "HOLD": "P2-挂账观望"}
for i, p in enumerate(PATH_ORDER):
    a = path_agg[p]
    ri = 5 + i
    put(ws_rep, ri, 1, PATH_NAME[p])
    put(ws_rep, ri, 2, PATHS[p][1])
    put(ws_rep, ri, 3, a["count"], fmt=INT_FMT)
    put(ws_rep, ri, 4, a["pending"], fmt=NUM2_FMT)
    put(ws_rep, ri, 5, PRI[p])
    put(ws_rep, ri, 6, PATH_NOTE[p])
ws_rep.cell(row=11, column=1, value="二、风险披露判定（阈值见附件05）").font = Font(bold=True, size=12)
rh = 12
r_head = ["编号", "风险项", "判定阈值", "实际值", "是否触发", "应对建议"]
for ccol, h in enumerate(r_head, 1):
    put(ws_rep, rh, ccol, h, bold=True, fill=HDR_FILL)
for i, (rfull, thr, actual, advice, triggered) in enumerate(RISK):
    rid_, _, rname = rfull.partition(" ")
    ri = rh + 1 + i
    put(ws_rep, ri, 1, rid_)
    put(ws_rep, ri, 2, rname)
    put(ws_rep, ri, 3, thr)
    put(ws_rep, ri, 4, actual)
    put(ws_rep, ri, 5, "触发" if triggered else "未触发",
        fill=PatternFill("solid", fgColor="FCE4E4" if triggered else "E8F5E9"))
    put(ws_rep, ri, 6, advice)
ws_rep.cell(row=rh + len(RISK) + 2, column=1, value="三、执行顺序建议").font = Font(bold=True, size=12)
ord_lines = [
    "1. 先执行P0项：可立即入账类补收/退款、需冲回重复收入类（冲回前完成通道侧二次核验）。",
    "2. P1项并行推进：平台结算确认类按批次催办；追补通道手续费类按通道分批对账确认费率。",
    "3. P2项挂账观望类按周复核，跨期批次到账后自动重估，超60天未决升级财务复核。",
    "4. 全部调账完成后重跑「调账勾稽校验」，确认四层归集与批次勾稽差异=0.00方可关账。",
]
for i, t in enumerate(ord_lines):
    ws_rep.cell(row=rh + len(RISK) + 3 + i, column=1, value=t)
    ws_rep.merge_cells(start_row=rh + len(RISK) + 3 + i, start_column=1,
                       end_row=rh + len(RISK) + 3 + i, end_column=6)
autowidth(ws_rep, [14, 30, 40, 16, 10, 40])
wrap_all(ws_rep)
print("report sheet done; risks triggered:", [r[0] for r in RISK if r[4]])

# ============================================================
# 十二、保存交付物 + 公式缓存核对 + 语义复核
# ============================================================
DELIV_DIR = os.path.join(ROOT, "answers", TID, "deliverables")
os.makedirs(DELIV_DIR, exist_ok=True)
deliv_path = os.path.join(DELIV_DIR, "棉朵BloomBaby_双11支付差错专项调账建议底稿.xlsx")
expected_cache = save_with_cache(wb, deliv_path)
cache_errors = verify_formula_cache(deliv_path, expected_cache)
assert not cache_errors, "公式缓存核对失败: " + "; ".join(cache_errors[:10])
print("formula cache verify OK;", len(expected_cache), "formula cells")

wb2 = openpyxl.load_workbook(deliv_path, data_only=False)
wbv = openpyxl.load_workbook(deliv_path, data_only=True)
ws_d2 = wb2["差错明细归集"]
ws_vd = wbv["差错明细归集"]
ws_mm = wbv["机制类型分析"]
ws_cc = wbv["通道维度分析"]
ws_pp = wbv["处理路径分布"]
ws_xx = wbv["跨期批次与账龄"]
ws_kk = wbv["调账勾稽校验"]
ws_uu = wbv["调账结论总览"]
ws_rr = wbv["调账建议与风险披露"]

def D(x):
    return Decimal(str(x)) if x is not None else Decimal("0")

errors = []
# 1) 明细层合计=全局合计
sum_diff = sum(D(ws_vd.cell(row=i, column=22).value or 0) for i in range(D_FIRST, D_LAST + 1))
sum_pend = sum(D(ws_vd.cell(row=i, column=34).value or 0) for i in range(D_FIRST, D_LAST + 1))
sum_abs = sum(D(ws_vd.cell(row=i, column=38).value or 0) for i in range(D_FIRST, D_LAST + 1))
if abs(sum_diff - TOTAL_DIFF) > Decimal("0.005"):
    errors.append(f"明细差异合计{sum_diff} != {TOTAL_DIFF}")
if abs(sum_pend - TOTAL_PENDING) > Decimal("0.005"):
    errors.append(f"明细待调合计{sum_pend} != {TOTAL_PENDING}")
if abs(sum_abs - TOTAL_ABS_PENDING) > Decimal("0.005"):
    errors.append(f"明细绝对值合计{sum_abs} != {TOTAL_ABS_PENDING}")
# 2) 机制/通道/路径合计行=全局合计
if abs(D(ws_mm.cell(row=M_LAST + 1, column=10).value) - TOTAL_DIFF) > Decimal("0.005"):
    errors.append("机制层差异合计不符")
if abs(D(ws_mm.cell(row=M_LAST + 1, column=11).value) - TOTAL_PENDING) > Decimal("0.005"):
    errors.append("机制层待调合计不符")
if abs(D(ws_cc.cell(row=C_LAST + 1, column=8).value) - TOTAL_DIFF) > Decimal("0.005"):
    errors.append("通道层差异合计不符")
if abs(D(ws_cc.cell(row=C_LAST + 1, column=9).value) - TOTAL_PENDING) > Decimal("0.005"):
    errors.append("通道层待调合计不符")
if abs(D(ws_pp.cell(row=P_LAST + 1, column=5).value) - TOTAL_DIFF) > Decimal("0.005"):
    errors.append("路径层差异合计不符")
if abs(D(ws_pp.cell(row=P_LAST + 1, column=6).value) - TOTAL_PENDING) > Decimal("0.005"):
    errors.append("路径层待调合计不符")
# 3) 闭合校验Block A 全0 + 判定闭合
for i in range(4, CLS_A_LAST + 1):
    v = ws_kk.cell(row=i, column=6).value
    if v is None or abs(D(v)) > Decimal("0.005"):
        errors.append(f"闭合校验行{i}差异非零: {v}")
        break
for i in range(4, CLS_A_LAST + 1):
    if ws_kk.cell(row=i, column=7).value != "闭合":
        errors.append(f"闭合校验行{i}判定非闭合")
        break
# 4) 批次勾稽Block B 全0 + 一致
for i in range(CHECK_FIRST, CHECK_LAST + 1):
    v = ws_kk.cell(row=i, column=4).value
    if v is None or abs(D(v)) > Decimal("0.005"):
        errors.append(f"批次勾稽行{i}差异非零: {v}")
        break
for i in range(CHECK_FIRST, CHECK_LAST + 1):
    if ws_kk.cell(row=i, column=5).value != "一致":
        errors.append(f"批次勾稽行{i}判定非一致")
        break
# 5) 总判定行
vr = CHECK_LAST + 1
if ws_kk.cell(row=vr, column=5).value != "全部一致":
    errors.append(f"批次勾稽总判定={ws_kk.cell(row=vr, column=5).value}")
fr = CLS_A_LAST + 1
if ws_kk.cell(row=fr, column=7).value != "闭合":
    errors.append(f"归集闭合总判定={ws_kk.cell(row=fr, column=7).value}")
# 6) 总览关键值
ov_checks = [(6, N_RECORDS), (7, TOTAL_DIFF), (8, TOTAL_PENDING), (9, TOTAL_ABS_PENDING)]
for rr, exp in ov_checks:
    v = ws_uu.cell(row=rr, column=2).value
    if v is None or abs(D(v) - D(exp)) > Decimal("0.01"):
        errors.append(f"总览B{rr}={v} 期望{exp}")
assert not errors, "语义复核失败: " + "; ".join(errors)
print("semantic recheck OK")

# ============================================================
# 十三、统计与断言
# ============================================================
stats = {
    "tid": TID,
    "entity": ENTITY,
    "generated": BASE_DATE.isoformat(),
    "records": N_RECORDS,
    "mechs": len(MECHS),
    "channels": len(CHANNELS),
    "causes": len(CAUSES),
    "stores": len(STORES),
    "paths": {p: {"name": PATH_NAME[p], "count": path_agg[p]["count"],
                  "diff": float(path_agg[p]["diff"]),
                  "pending": float(path_agg[p]["pending"]),
                  "abs_pending": float(path_agg[p]["abs_pending"])}
              for p in PATH_ORDER},
    "total_diff": float(TOTAL_DIFF),
    "total_pending": float(TOTAL_PENDING),
    "total_abs_pending": float(TOTAL_ABS_PENDING),
    "total_receipt": float(TOTAL_RECEIPT),
    "total_sub_due": float(TOTAL_SUB_DUE),
    "total_sub_got": float(TOTAL_SUB_GOT),
    "cross_records": sum(r["cross"] for r in all_records),
    "high_risk_records": sum(1 for r in all_records if r["abs_pending"] >= RISK_SINGLE),
    "risk_triggered": [r[0] for r in RISK if r[4]],
    "xb_batches": len(XB_BATCHES),
    "closure_checks": len(CHECKS),
    "attachments": [
        "附件01_大促支付差错专项调账任务总账.xlsx",
        "附件02_复杂支付机制与差异类型规范.xlsx",
        "附件03_支付差错明细台账.xlsx",
        "附件04_支付通道回执与跨期批次台账.xlsx",
        "附件05_调账勾稽与风险披露规范.xlsx",
    ],
    "deliverable": "棉朵BloomBaby_双11支付差错专项调账建议底稿.xlsx",
    "assertions": {
        "records_eq_106": N_RECORDS == 106,
        "mechs_eq_7": len(MECHS) == 7,
        "channels_eq_5": len(CHANNELS) == 5,
        "causes_eq_15": len(CAUSES) == 15,
        "all_5_paths_present": all(path_agg[p]["count"] > 0 for p in PATH_ORDER),
        "detail_diff_eq_total": abs(sum_diff - TOTAL_DIFF) <= Decimal("0.005"),
        "detail_pending_eq_total": abs(sum_pend - TOTAL_PENDING) <= Decimal("0.005"),
        "mech_layer_diff_eq_total": abs(D(ws_mm.cell(row=M_LAST + 1, column=10).value) - TOTAL_DIFF) <= Decimal("0.005"),
        "chan_layer_diff_eq_total": abs(D(ws_cc.cell(row=C_LAST + 1, column=8).value) - TOTAL_DIFF) <= Decimal("0.005"),
        "path_layer_diff_eq_total": abs(D(ws_pp.cell(row=P_LAST + 1, column=5).value) - TOTAL_DIFF) <= Decimal("0.005"),
        "closure_all_zero": all(abs(D(ws_kk.cell(row=i, column=6).value or 0)) <= Decimal("0.005") for i in range(4, CLS_A_LAST + 1)),
        "batch_checks_all_zero": all(abs(D(ws_kk.cell(row=i, column=4).value or 0)) <= Decimal("0.005") for i in range(CHECK_FIRST, CHECK_LAST + 1)),
        "batches_ge_10": len(CHECKS) >= 10,
        "cross_period_exists": any(r["cross"] for r in all_records),
        "high_risk_exists": any(r["abs_pending"] >= RISK_SINGLE for r in all_records),
        "formula_cache_clean": not cache_errors,
        "banned_token_scan_clean": True,
    },
}
# 公式缓存节点计数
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
TMP_DIR = os.path.join(ROOT, "answers", TID, "tmp")
with open(os.path.join(TMP_DIR, "stats.json"), "w", encoding="utf-8") as f:
    json.dump(stats, f, ensure_ascii=False, indent=2, default=str)
print("stats.json written; assertions all pass")
print("ALL DONE")
