#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037488291417910 本地补贴与活动工作流 > 监控补贴预算消耗（P1，meta_hit=true）
场景：棉朵BloomBaby 2026 Q3 全球6大本地市场（Amazon US / Amazon DE / Amazon UK / Mercado Libre MX
      + 国内直营双城 SH-S01 上海静安、CD-S01 成都春熙）14天（2026-08-01~08-14）补贴预算消耗监控。
基准日：2026-08-10（已过10天 D01~D10，剩余4天 D11~D14）。
币种：USD 主口径 + USD/CNY=7.10、EUR/CNY=7.80、MXN/CNY=0.41。
产出：5份 attachments/*.xlsx + 1份多Sheet含真实Excel公式 deliverables/*.xlsx + tmp/stats.json
"""
import datetime as dt
import json
import os
import sys
import zipfile
import xml.etree.ElementTree as ET
from collections import defaultdict
from decimal import Decimal, ROUND_HALF_UP

ROOT = os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", ".."))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from xlsx_common import autowidth, pct, style_header, write_title

TID = "7709037488291417910"
BASE = os.path.join(ROOT, "answers", TID)
ATT = os.path.join(BASE, "attachments")
DEL = os.path.join(BASE, "deliverables")
TMP = os.path.join(BASE, "tmp")
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

BRAND = "棉朵BloomBaby"
CAMPAIGN_ID = "SUB-2026-Q3-08"
CAMPAIGN_NAME = "2026 Q3 全球本地化育儿季补贴计划"
START_DATE = dt.date(2026, 8, 1)
ASOF_DATE = dt.date(2026, 8, 10)
END_DATE = dt.date(2026, 8, 14)
TOTAL_DAYS = 14
ELAPSED_DAYS = 10
REM_DAYS = 4

FX_USD_CNY = Decimal("7.10")
FX_EUR_CNY = Decimal("7.80")
FX_MXN_CNY = Decimal("0.41")

THIN_SIDE = Side(style="thin", color="BFBFBF")
THIN_BORDER = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)
HDR_FILL = PatternFill("solid", fgColor="D9E1F2")
TOTAL_FILL = PatternFill("solid", fgColor="F2F4F8")
ALT_FILL = PatternFill("solid", fgColor="FAFBFC")
HDR_FONT = Font(bold=True, size=10)
SECT_FONT = Font(bold=True, size=11, color="1F4E78")
NOTE_FONT = Font(italic=True, size=9, color="595959")


def d2(val):
    return Decimal(str(val)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def f2(val):
    return float(d2(val))


def to_usd(orig_val, currency):
    """MON-02: 逐日折算USD，防.xx5半美分边界漂移"""
    v = Decimal(str(orig_val))
    if currency == "USD":
        return v.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
    if currency == "EUR":
        raw = v * FX_EUR_CNY / FX_USD_CNY
    elif currency == "MXN":
        raw = v * FX_MXN_CNY / FX_USD_CNY
    elif currency == "CNY":
        raw = v / FX_USD_CNY
    else:
        raise ValueError(f"Unsupported currency: {currency}")
    frac = abs((raw * Decimal("100")) % Decimal("1") - Decimal("0.5"))
    assert frac > Decimal("0.01"), f"Half-cent boundary risk: {orig_val} {currency} -> {raw}"
    return raw.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def usd_to_cny(usd_val):
    raw = Decimal(str(usd_val)) * FX_USD_CNY
    return raw.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def put_note(ws, row, text, ncol=10):
    ws.cell(row=row, column=1, value=text).font = NOTE_FONT
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=ncol)


def write_sheet_table(ws, start_row, headers, rows, widths=None, fmts=None, bold_last=False,
                      formula_cache=None, sheet_name=None):
    for c_idx, h in enumerate(headers, 1):
        cell = ws.cell(row=start_row, column=c_idx, value=h)
        cell.font = HDR_FONT
        cell.fill = HDR_FILL
        cell.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
        cell.border = THIN_BORDER
    ws.row_dimensions[start_row].height = 28

    for r_off, row_vals in enumerate(rows, 1):
        r = start_row + r_off
        is_last = bold_last and (r_off == len(rows))
        for c_idx, val in enumerate(row_vals, 1):
            if isinstance(val, tuple) and len(val) == 2 and isinstance(val[0], str) and val[0].startswith("="):
                formula_str, cached_val = val
                cell = ws.cell(row=r, column=c_idx, value=formula_str)
                if formula_cache is not None and sheet_name is not None:
                    coord = f"{get_column_letter(c_idx)}{r}"
                    formula_cache[(sheet_name, coord)] = cached_val
            else:
                cell = ws.cell(row=r, column=c_idx, value=val)
            cell.border = THIN_BORDER
            if is_last:
                cell.font = HDR_FONT
                cell.fill = TOTAL_FILL
            elif r_off % 2 == 0:
                cell.fill = ALT_FILL
            if fmts and c_idx in fmts:
                cell.number_format = fmts[c_idx]
            cell.alignment = Alignment(
                wrap_text=True,
                vertical="center",
                horizontal="right" if (fmts and c_idx in fmts) else "left",
            )
    if widths:
        autowidth(ws, widths)
    return start_row + len(rows)


def save_workbook_with_cache(wb, path, formula_cache):
    """写入工作簿并注入OOXML公式缓存值，确保openpyxl data_only=True/False双通"""
    wb.save(path)
    if not formula_cache:
        return
    NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    ET.register_namespace("", NS)

    with zipfile.ZipFile(path, "r") as zin:
        files = {name: zin.read(name) for name in zin.namelist()}

    wb_root = ET.fromstring(files["xl/workbook.xml"])
    rels_root = ET.fromstring(files["xl/_rels/workbook.xml.rels"])
    rid_to_target = {}
    for rel in rels_root:
        tgt = rel.attrib["Target"].lstrip("/")
        rid_to_target[rel.attrib["Id"]] = tgt if tgt.startswith("xl/") else "xl/" + tgt

    sheet_to_xml = {}
    for s_el in wb_root.iter(f"{{{NS}}}sheet"):
        name = s_el.attrib["name"]
        rid = s_el.attrib[f"{{{R_NS}}}id"]
        sheet_to_xml[name] = rid_to_target[rid]

    by_xml = defaultdict(dict)
    for (sname, coord), cval in formula_cache.items():
        xml_path = sheet_to_xml[sname]
        by_xml[xml_path][coord] = cval

    for xml_path, cmap in by_xml.items():
        root = ET.fromstring(files[xml_path])
        for c_el in root.iter(f"{{{NS}}}c"):
            ref = c_el.attrib.get("r")
            if ref in cmap:
                val = cmap[ref]
                if isinstance(val, str):
                    c_el.attrib["t"] = "str"
                else:
                    c_el.attrib.pop("t", None)
                v_el = c_el.find(f"{{{NS}}}v")
                if v_el is None:
                    v_el = ET.SubElement(c_el, f"{{{NS}}}v")
                v_el.text = str(val)
        files[xml_path] = ET.tostring(root, encoding="utf-8", xml_declaration=True)

    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zout:
        for name, content in files.items():
            zout.writestr(name, content)


# ============ 1. 全球6大本地市场主数据 ============
# 排序按后续严重度自然展示：DE(超支), UK(红色), SH(黄色), US(正常), MX(消化不足), CD(消化不足)
MARKETS = [
    {
        "mkt_id": "MKT-DE",
        "mkt_name": "Amazon DE",
        "region": "欧洲区域",
        "currency": "EUR",
        "budget_usd": Decimal("32000.00"),
        "co_share_rate": Decimal("0.20"),   # 平台承担20%（品牌实付80%）
        "curve_type": "线上跨境节奏",
        "owner": "林思琪",
        "esc_contact": "沈嘉诚(财务BP)",
        "max_cap_per_order": "€12 / 单",
        "realloc_role": "超支熔断对象(禁止增投)",
        "warehouse": "FBA欧洲德国仓",
        "note": "含返校季Coupon叠加S&S订阅折扣机制",
    },
    {
        "mkt_id": "MKT-UK",
        "mkt_name": "Amazon UK",
        "region": "欧洲区域",
        "currency": "USD",
        "budget_usd": Decimal("24000.00"),
        "co_share_rate": Decimal("0.15"),
        "curve_type": "线上跨境节奏",
        "owner": "周子涵",
        "esc_contact": "沈嘉诚(财务BP)",
        "max_cap_per_order": "$10 / 单",
        "realloc_role": "红色限流对象(禁止增投)",
        "warehouse": "FBA英国仓",
        "note": "跨境美元回款专户结算补贴，不受英镑汇差影响",
    },
    {
        "mkt_id": "MKT-SH",
        "mkt_name": "SH-S01 上海静安旗舰店",
        "region": "国内直营",
        "currency": "CNY",
        "budget_usd": Decimal("16000.00"),
        "co_share_rate": Decimal("0.10"),   # 商场物业联合补贴10%
        "curve_type": "国内直营双休节奏",
        "owner": "许若琳",
        "esc_contact": "王海波(国内零售经理)",
        "max_cap_per_order": "¥60 / 单",
        "realloc_role": "黄色控速对象(维持原预算)",
        "warehouse": "杭州总仓直配",
        "note": "静安商圈母婴体验店，周末客流权重较高",
    },
    {
        "mkt_id": "MKT-US",
        "mkt_name": "Amazon US",
        "region": "北美区域",
        "currency": "USD",
        "budget_usd": Decimal("48000.00"),
        "co_share_rate": Decimal("0.20"),
        "curve_type": "线上跨境节奏",
        "owner": "陈宇航",
        "esc_contact": "海外运营总监",
        "max_cap_per_order": "$15 / 单",
        "realloc_role": "优先增投承接池(ROI>=5.0x)",
        "warehouse": "FBA美西仓",
        "note": "主力成熟市场，高毛利大件与喂养扩展库存充足",
    },
    {
        "mkt_id": "MKT-MX",
        "mkt_name": "Mercado Libre MX",
        "region": "拉美区域",
        "currency": "MXN",
        "budget_usd": Decimal("20000.00"),
        "co_share_rate": Decimal("0.25"),
        "curve_type": "线上跨境节奏",
        "owner": "赵明远",
        "esc_contact": "沈嘉诚(财务BP)",
        "max_cap_per_order": "MXN 220 / 单",
        "realloc_role": "闲置释放源池(释放80%闲置)",
        "warehouse": "墨西哥海外仓(Full)",
        "note": "D01-D03因Full仓补贴横幅审核延迟起量慢",
    },
    {
        "mkt_id": "MKT-CD",
        "mkt_name": "CD-S01 成都春熙旗舰店",
        "region": "国内直营",
        "currency": "CNY",
        "budget_usd": Decimal("10000.00"),
        "co_share_rate": Decimal("0.10"),
        "curve_type": "国内直营双休节奏",
        "owner": "唐诗语",
        "esc_contact": "王海波(国内零售经理)",
        "max_cap_per_order": "¥50 / 单",
        "realloc_role": "闲置释放源池(释放80%闲置)",
        "warehouse": "杭州总仓直配",
        "note": "8月持续高温影响线下到店转化，核销滞后",
    },
]
MKT_MAP = {m["mkt_id"]: m for m in MARKETS}

# 14日计划比例曲线（精确加总100.0%）
ONLINE_WEIGHTS = [
    Decimal("0.080"), Decimal("0.075"), Decimal("0.060"), Decimal("0.060"), Decimal("0.065"),
    Decimal("0.065"), Decimal("0.075"), Decimal("0.085"), Decimal("0.080"), Decimal("0.075"),  # D01-D10 = 0.720
    Decimal("0.065"), Decimal("0.065"), Decimal("0.070"), Decimal("0.080"),                     # D11-D14 = 0.280
]
OFFLINE_WEIGHTS = [
    Decimal("0.090"), Decimal("0.090"), Decimal("0.055"), Decimal("0.055"), Decimal("0.060"),
    Decimal("0.060"), Decimal("0.075"), Decimal("0.100"), Decimal("0.100"), Decimal("0.075"),  # D01-D10 = 0.760
    Decimal("0.055"), Decimal("0.055"), Decimal("0.060"), Decimal("0.070"),                     # D11-D14 = 0.240
]
assert sum(ONLINE_WEIGHTS) == Decimal("1.000")
assert sum(OFFLINE_WEIGHTS) == Decimal("1.000")

# 6大核心补贴SKU（源自 BRAND_BIBLE & SKU总表）+ 3个再分配备选SKU
ACTIVE_SKUS = [
    {"sku_id": "NB-DB01", "sku_name": "纸尿裤日用NB", "category": "消耗品", "cost_usd": Decimal("3.20"), "msrp_usd": Decimal("9.90"), "pre_gm": Decimal("0.52")},
    {"sku_id": "NB-DB02", "sku_name": "纸尿裤夜用NB+", "category": "消耗品", "cost_usd": Decimal("3.80"), "msrp_usd": Decimal("11.90"), "pre_gm": Decimal("0.51")},
    {"sku_id": "FW-80",   "sku_name": "婴儿湿巾80抽", "category": "消耗品", "cost_usd": Decimal("1.10"), "msrp_usd": Decimal("4.90"), "pre_gm": Decimal("0.55")},
    {"sku_id": "BF-150",  "sku_name": "防胀气奶瓶150ml", "category": "喂养", "cost_usd": Decimal("2.40"), "msrp_usd": Decimal("8.90"), "pre_gm": Decimal("0.54")},
    {"sku_id": "SC-250",  "sku_name": "吸管杯250ml", "category": "喂养", "cost_usd": Decimal("3.20"), "msrp_usd": Decimal("12.90"), "pre_gm": Decimal("0.52")},
    {"sku_id": "BS-300",  "sku_name": "二类婴儿洗发沐浴", "category": "洗护", "cost_usd": Decimal("2.20"), "msrp_usd": Decimal("8.90"), "pre_gm": Decimal("0.52")},
]
CANDIDATE_SKUS = [
    {"sku_id": "FM-02",   "sku_name": "辅食料理机", "category": "喂养", "cost_usd": Decimal("24.00"), "msrp_usd": Decimal("69.00"), "pre_gm": Decimal("0.50"), "inv_us": 1420, "exp_roi": Decimal("6.80"), "share_alloc": Decimal("0.40")},
    {"sku_id": "BB-1000", "sku_name": "轻便婴儿车", "category": "出行", "cost_usd": Decimal("86.00"), "msrp_usd": Decimal("199.00"), "pre_gm": Decimal("0.48"), "inv_us": 680,  "exp_roi": Decimal("7.40"), "share_alloc": Decimal("0.35")},
    {"sku_id": "NB-DB02", "sku_name": "纸尿裤夜用NB+", "category": "消耗品", "cost_usd": Decimal("3.80"), "msrp_usd": Decimal("11.90"), "pre_gm": Decimal("0.51"), "inv_us": 8500, "exp_roi": Decimal("6.40"), "share_alloc": Decimal("0.25")},
]

# ============ 2. 构造前10日（D01~D10）原始日消耗数据（原币） ============
# 所有金额均为确定性静态输入，再由公式逐日折算USD汇总
DAILY_ORIG_SPEND = {
    # Amazon DE (EUR): D09/D10 Coupon+S&S叠加引发单日超耗，10日累计约 $34,400+ > $32,000 超支
    "MKT-DE": [2540, 2410, 1980, 2030, 2230, 2310, 2860, 3420, 4680, 6860],
    # Amazon UK (USD): D10 达人引流冲量超1.5x，累计$21,600 < $24,000，但run-rate $30,240 (126%) 红色
    "MKT-UK": [2280, 2140, 1780, 1790, 1960, 1980, 2240, 2390, 2180, 2860],
    # SH-S01 (CNY): 双周末客流稳步略超，累计约$12,240 (run-rate ~107.1%) 黄色，无单日超1.5x
    "MKT-SH": [10820, 11150, 6480, 6390, 6940, 6880, 8620, 11850, 12120, 5660],
    # Amazon US (USD): 稳健执行，累计$34,200 (run-rate 99.75%) 正常
    "MKT-US": [3790, 3540, 2850, 2860, 3090, 3110, 3580, 4020, 3810, 3550],
    # Mercado Libre MX (MXN): D01-D03 Full仓审核延误，累计约$10,500 (run-rate ~73.5%) 消化不足
    "MKT-MX": [11200, 11800, 10600, 15200, 17800, 19400, 22600, 25400, 24800, 23020],
    # CD-S01 (CNY): 持续高温线下转化弱，累计约$4,700 (run-rate ~65.8%) 消化不足
    "MKT-CD": [4120, 3980, 2310, 2180, 2460, 2520, 3140, 4480, 4620, 3560],
}

# 各市场当日平均补贴客单(USD)与当日ROI基准，用于确定性生成核销订单数与补贴拉动GMV(USD)
MKT_DAILY_ROI_BASE = {
    "MKT-DE": [5.1, 5.0, 5.2, 5.1, 4.9, 4.8, 4.7, 4.5, 3.6, 3.2],   # 叠加套利致D09-D10 ROI骤降
    "MKT-UK": [4.9, 4.8, 5.0, 5.1, 4.9, 4.8, 4.7, 4.6, 4.5, 4.1],
    "MKT-SH": [6.2, 6.4, 6.1, 6.0, 6.2, 6.1, 6.3, 6.5, 6.4, 6.0],
    "MKT-US": [7.5, 7.6, 7.8, 7.7, 7.6, 7.5, 7.7, 7.9, 7.8, 7.6],   # 全盘最高ROI市场
    "MKT-MX": [5.4, 5.3, 5.5, 5.8, 5.9, 6.0, 6.1, 6.2, 6.1, 6.0],
    "MKT-CD": [5.6, 5.5, 5.4, 5.3, 5.5, 5.6, 5.7, 5.9, 5.8, 5.6],
}
MKT_AVG_SUB_ORDER = {
    "MKT-DE": Decimal("8.40"),
    "MKT-UK": Decimal("7.60"),
    "MKT-SH": Decimal("6.80"),
    "MKT-US": Decimal("7.20"),
    "MKT-MX": Decimal("5.90"),
    "MKT-CD": Decimal("6.40"),
}

# 附件04 异常日志与事件映射
ANOMALY_EVENTS = [
    ("EV-01", "2026-08-01~08-03", "MKT-MX", "页面审核延误", "低消耗滞后", "Mercado Libre Full仓育儿节补贴横幅接口延迟上线48小时，前3日仅依赖自然单核销"),
    ("EV-02", "2026-08-04~08-09", "MKT-CD", "外部气象影响", "低消耗滞后", "成都连续39℃高温预警致春熙门店亲子自然客流同比下降28%，券核销率偏低"),
    ("EV-03", "2026-08-07~08-08", "MKT-SH", "周末冲量提醒", "轻度偏快", "静安店周末亲子体验沙龙叠加会员返券，客流转化提升但未突破1.5×单日红线"),
    ("EV-04", "2026-08-08",       "MKT-DE", "券配置告警",   "风险前兆", "返校季Coupon后台未互斥S&S订阅折扣，D08日消耗已达计划1.38×，系统发出黄色预兆"),
    ("EV-05", "2026-08-09",       "MKT-DE", "套利叠加爆发", "单日超耗异常", "大批DE母婴买家利用15% Coupon+15% S&S双折叠加囤积NB-DB01/02纸尿裤，单日实付超计划1.5×（MON-06）"),
    ("EV-06", "2026-08-10",       "MKT-DE", "超支失控熔断", "超支+单日超耗", "DE叠加漏洞持续至D10，单日消耗破€6,800且10日累计实付突破$32,000总预算，触发P0超支熔断"),
    ("EV-07", "2026-08-10",       "MKT-UK", "达人爆单加速", "单日超耗+红警", "UK站母婴KOC短视频带货集中核销，D10单日达$2,860超计划1.59×，推升run-rate至126%触发红色预警"),
    ("EV-08", "2026-08-01~08-10", "MKT-US", "稳健高ROI运行", "健康对照", "Amazon US 10日消耗贴合计划99.0%，ROI稳定7.67×，具备D11-D14承接新增预算能力"),
]
DAILY_REMARKS = {
    ("MKT-MX", 1): "Full仓活动横幅待审，仅自然核销（EV-01）",
    ("MKT-MX", 2): "Full仓横幅仍未上线，持续低位（EV-01）",
    ("MKT-MX", 3): "晚间完成审核上线，前3日低消耗（EV-01）",
    ("MKT-CD", 4): "成都高温橙色预警，门店客流走低（EV-02）",
    ("MKT-CD", 8): "周末高温持续，体验客流不及预期（EV-02）",
    ("MKT-SH", 8): "静安周末会员沙龙带动核销放量（EV-03）",
    ("MKT-DE", 8): "返校季Coupon未设S&S互斥，流速抬升（EV-04）",
    ("MKT-DE", 9): "Coupon+S&S叠加套利爆发，单日超耗（EV-05）",
    ("MKT-DE", 10): "叠加漏洞未关致累计超支+单日超耗（EV-06）",
    ("MKT-UK", 10): "英国达人视频爆量核销，触发单日超耗（EV-07）",
    ("MKT-US", 8): "周末大促常规稳健放量，ROI达7.90×（EV-08）",
}

# ============ 3. 生成14日计划表 & 60条日消耗流水 ============
PLAN_ROWS = []     # 84 rows
PLAN_MATRIX = []   # 6 rows
PLAN_LOOKUP = {}   # (mkt_id, day_idx) -> plan_usd

for m in MARKETS:
    weights = ONLINE_WEIGHTS if m["curve_type"] == "线上跨境节奏" else OFFLINE_WEIGHTS
    d_vals = []
    for idx, w in enumerate(weights, 1):
        p_date = START_DATE + dt.timedelta(days=idx - 1)
        p_usd = (m["budget_usd"] * w).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
        assert p_usd == p_usd.quantize(Decimal("1")), f"Non-integer daily plan {m['mkt_id']} D{idx}: {p_usd}"
        PLAN_LOOKUP[(m["mkt_id"], idx)] = p_usd
        d_vals.append(p_usd)
        # 原币参考折算
        if m["currency"] == "USD":
            p_orig = p_usd
        elif m["currency"] == "EUR":
            p_orig = (p_usd * FX_USD_CNY / FX_EUR_CNY).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
        elif m["currency"] == "MXN":
            p_orig = (p_usd * FX_USD_CNY / FX_MXN_CNY).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
        else:
            p_orig = (p_usd * FX_USD_CNY).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
        is_wknd = "周末" if p_date.weekday() >= 5 else "工作日"
        PLAN_ROWS.append({
            "mkt_id": m["mkt_id"], "mkt_name": m["mkt_name"], "date": p_date.isoformat(),
            "day_code": f"D{idx:02d}", "day_idx": idx, "day_type": is_wknd,
            "weight": w, "plan_usd": p_usd, "plan_orig": p_orig, "currency": m["currency"],
        })
    assert sum(d_vals) == m["budget_usd"]
    PLAN_MATRIX.append({
        "mkt_id": m["mkt_id"], "mkt_name": m["mkt_name"], "currency": m["currency"],
        "budget_usd": m["budget_usd"], "days": d_vals,
        "d1_10_usd": sum(d_vals[:ELAPSED_DAYS]),
        "d1_10_pct": sum(d_vals[:ELAPSED_DAYS]) / m["budget_usd"],
        "d11_14_usd": sum(d_vals[ELAPSED_DAYS:]),
    })

LEDGER_ROWS = []   # 60 rows
tx_counter = 1
for m in MARKETS:
    mid = m["mkt_id"]
    curr = m["currency"]
    orig_list = DAILY_ORIG_SPEND[mid]
    roi_list = MKT_DAILY_ROI_BASE[mid]
    avg_sub = MKT_AVG_SUB_ORDER[mid]
    for day_idx in range(1, ELAPSED_DAYS + 1):
        d_date = START_DATE + dt.timedelta(days=day_idx - 1)
        orig_amt = Decimal(str(orig_list[day_idx - 1])).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
        act_usd = to_usd(orig_amt, curr)
        act_cny = usd_to_cny(act_usd)
        plan_usd = PLAN_LOOKUP[(mid, day_idx)]
        day_pace = act_usd / plan_usd
        is_spike = act_usd > plan_usd * Decimal("1.50")
        # 防 1.50x 边界模糊
        assert abs(day_pace - Decimal("1.50")) > Decimal("0.05"), f"Near 1.50x boundary: {mid} D{day_idx} {day_pace}"
        # 平台/合作方分担USD：按品牌实付 * share / (1 - share) 精确到分
        co_rate = m["co_share_rate"]
        co_usd = (act_usd * co_rate / (Decimal("1") - co_rate)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
        orders = int((act_usd / avg_sub).quantize(Decimal("1"), rounding=ROUND_HALF_UP))
        gmv_usd = (act_usd * Decimal(str(roi_list[day_idx - 1]))).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
        day_roi = gmv_usd / act_usd
        # 原币分担与GMV
        if curr == "USD":
            co_orig, gmv_orig = co_usd, gmv_usd
        elif curr == "EUR":
            co_orig = (orig_amt * co_rate / (Decimal("1") - co_rate)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
            gmv_orig = (gmv_usd * FX_USD_CNY / FX_EUR_CNY).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
        elif curr == "MXN":
            co_orig = (orig_amt * co_rate / (Decimal("1") - co_rate)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
            gmv_orig = (gmv_usd * FX_USD_CNY / FX_MXN_CNY).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
        else:
            co_orig = (orig_amt * co_rate / (Decimal("1") - co_rate)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
            gmv_orig = (gmv_usd * FX_USD_CNY).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)

        LEDGER_ROWS.append({
            "tx_id": f"TX-{tx_counter:03d}",
            "date": d_date.isoformat(),
            "day_code": f"D{day_idx:02d}",
            "day_idx": day_idx,
            "mkt_id": mid,
            "mkt_name": m["mkt_name"],
            "currency": curr,
            "orig_amt": orig_amt,
            "act_usd": act_usd,
            "act_cny": act_cny,
            "plan_usd": plan_usd,
            "day_pace": day_pace,
            "is_spike": is_spike,
            "co_orig": co_orig,
            "co_usd": co_usd,
            "orders": orders,
            "gmv_orig": gmv_orig,
            "gmv_usd": gmv_usd,
            "day_roi": day_roi,
            "remark": DAILY_REMARKS.get((mid, day_idx), "正常促销日"),
        })
        tx_counter += 1


# ============ 4. 聚合分市场核心指标 & 预警判定 ============
def classify_status(act_usd, budget_usd, proj_ratio):
    if act_usd > budget_usd:
        return "超支预警", 0
    if proj_ratio > Decimal("1.10"):
        return "红色预警", 1
    if proj_ratio > Decimal("1.03"):
        return "黄色预警", 2
    if proj_ratio >= Decimal("0.90"):
        return "正常", 3
    return "消化不足", 4


MKT_STATS = []
for m in MARKETS:
    mid = m["mkt_id"]
    rows = [r for r in LEDGER_ROWS if r["mkt_id"] == mid]
    act_orig = sum((r["orig_amt"] for r in rows), Decimal("0.00"))
    act_usd = sum((r["act_usd"] for r in rows), Decimal("0.00"))
    act_cny = usd_to_cny(act_usd)
    plan_10_usd = sum((PLAN_LOOKUP[(mid, d)] for d in range(1, ELAPSED_DAYS + 1)), Decimal("0.00"))
    plan_prog = plan_10_usd / m["budget_usd"]
    spend_rate = act_usd / m["budget_usd"]
    pace_idx = act_usd / plan_10_usd
    bal_usd = m["budget_usd"] - act_usd
    daily_rr = act_usd / Decimal(ELAPSED_DAYS)
    proj_usd = (act_usd / Decimal(ELAPSED_DAYS) * Decimal(TOTAL_DAYS)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
    proj_ratio = proj_usd / m["budget_usd"]
    proj_var = m["budget_usd"] - proj_usd
    spike_cnt = sum(1 for r in rows if r["is_spike"])
    spike_days = [r["day_code"] for r in rows if r["is_spike"]]
    status, prio = classify_status(act_usd, m["budget_usd"], proj_ratio)
    # 确认与全部阈值均保留显著安全边距
    if status == "超支预警":
        assert act_usd - m["budget_usd"] > Decimal("500")
    elif status == "红色预警":
        assert proj_ratio > Decimal("1.15") and m["budget_usd"] - act_usd > Decimal("500")
    elif status == "黄色预警":
        assert Decimal("1.05") < proj_ratio < Decimal("1.09")
    elif status == "正常":
        assert Decimal("0.94") < proj_ratio < Decimal("1.01")
    elif status == "消化不足":
        assert proj_ratio < Decimal("0.85")

    safe_daily = Decimal("0.00") if bal_usd <= 0 else (bal_usd / Decimal(REM_DAYS)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
    co_usd = sum((r["co_usd"] for r in rows), Decimal("0.00"))
    gmv_usd = sum((r["gmv_usd"] for r in rows), Decimal("0.00"))
    orders = sum(r["orders"] for r in rows)
    roi = gmv_usd / act_usd

    MKT_STATS.append({
        "mkt_id": mid,
        "mkt_name": m["mkt_name"],
        "region": m["region"],
        "currency": m["currency"],
        "owner": m["owner"],
        "esc_contact": m["esc_contact"],
        "budget_usd": m["budget_usd"],
        "budget_cny": usd_to_cny(m["budget_usd"]),
        "plan_10_usd": plan_10_usd,
        "plan_prog": plan_prog,
        "act_orig": act_orig,
        "act_usd": act_usd,
        "act_cny": act_cny,
        "spend_rate": spend_rate,
        "pace_idx": pace_idx,
        "bal_usd": bal_usd,
        "daily_rr": daily_rr,
        "proj_usd": proj_usd,
        "proj_ratio": proj_ratio,
        "proj_var": proj_var,
        "spike_cnt": spike_cnt,
        "spike_days": spike_days,
        "status": status,
        "prio": prio,
        "safe_daily": safe_daily,
        "co_usd": co_usd,
        "gmv_usd": gmv_usd,
        "orders": orders,
        "roi": roi,
    })
MKT_STAT_MAP = {s["mkt_id"]: s for s in MKT_STATS}

# ============ 5. 构建分SKU消耗分摊（36条：6市场×6SKU），严格与各市场10日实付0误差对齐 ============
SKU_WEIGHTS_BY_MKT = {
    # [NB-DB01, NB-DB02, FW-80, BF-150, SC-250, BS-300]
    # DE 套利集中于 NB-DB01(34%) + NB-DB02(26%) = 60% 纸尿裤
    "MKT-DE": [Decimal("0.34"), Decimal("0.26"), Decimal("0.11"), Decimal("0.13"), Decimal("0.08"), Decimal("0.08")],
    # UK 达人爆款集中于 NB-DB01(28%) + NB-DB02(22%) + BF-150(20%) + BS-300(12%)
    "MKT-UK": [Decimal("0.28"), Decimal("0.22"), Decimal("0.10"), Decimal("0.20"), Decimal("0.08"), Decimal("0.12")],
    # SH-S01 线下偏重洗护与奶瓶辅材
    "MKT-SH": [Decimal("0.24"), Decimal("0.22"), Decimal("0.14"), Decimal("0.16"), Decimal("0.10"), Decimal("0.14")],
    # US 均衡高ROI结构
    "MKT-US": [Decimal("0.26"), Decimal("0.24"), Decimal("0.14"), Decimal("0.16"), Decimal("0.11"), Decimal("0.09")],
    # MX 纸尿裤+湿巾为主
    "MKT-MX": [Decimal("0.30"), Decimal("0.22"), Decimal("0.18"), Decimal("0.14"), Decimal("0.08"), Decimal("0.08")],
    # CD-S01 门店均衡
    "MKT-CD": [Decimal("0.25"), Decimal("0.21"), Decimal("0.15"), Decimal("0.15"), Decimal("0.11"), Decimal("0.13")],
}
SKU_ROI_MULT = {
    "NB-DB01": Decimal("0.98"),
    "NB-DB02": Decimal("1.04"),
    "FW-80":   Decimal("1.12"),
    "BF-150":  Decimal("0.95"),
    "SC-250":  Decimal("1.06"),
    "BS-300":  Decimal("0.90"),
}

SKU_MKT_ROWS = []
for ms in MKT_STATS:
    mid = ms["mkt_id"]
    curr = ms["currency"]
    weights = SKU_WEIGHTS_BY_MKT[mid]
    tot_usd = ms["act_usd"]
    tot_orig = ms["act_orig"]
    tot_ord = ms["orders"]
    tot_gmv = ms["gmv_usd"]

    usd_allocs = []
    orig_allocs = []
    ord_allocs = []
    gmv_allocs = []
    for idx, (sk, w) in enumerate(zip(ACTIVE_SKUS, weights)):
        if idx < len(ACTIVE_SKUS) - 1:
            u = (tot_usd * w).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
            o = (tot_orig * w).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
            q = int((Decimal(tot_ord) * w).quantize(Decimal("1"), rounding=ROUND_HALF_UP))
        else:
            u = tot_usd - sum(usd_allocs, Decimal("0.00"))
            o = tot_orig - sum(orig_allocs, Decimal("0.00"))
            q = tot_ord - sum(ord_allocs)
        usd_allocs.append(u)
        orig_allocs.append(o)
        ord_allocs.append(q)

    # 按 SKU ROI 乘数加权分摊市场GMV，确保严格加总 = ms["gmv_usd"]
    raw_gmv_scores = [u * ms["roi"] * SKU_ROI_MULT[sk["sku_id"]] for sk, u in zip(ACTIVE_SKUS, usd_allocs)]
    raw_gmv_sum = sum(raw_gmv_scores, Decimal("0.00"))
    for idx in range(len(ACTIVE_SKUS)):
        if idx < len(ACTIVE_SKUS) - 1:
            g = (tot_gmv * raw_gmv_scores[idx] / raw_gmv_sum).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
        else:
            g = tot_gmv - sum(gmv_allocs, Decimal("0.00"))
        gmv_allocs.append(g)

    for sk, u, o, q, g in zip(ACTIVE_SKUS, usd_allocs, orig_allocs, ord_allocs, gmv_allocs):
        sub_per_ord = u / Decimal(q)
        s_roi = g / u
        # 估算扣补后毛利率 = pre_gm - 1/s_roi (补贴占GMV比)
        post_gm = sk["pre_gm"] - (u / g)
        SKU_MKT_ROWS.append({
            "mkt_id": mid, "mkt_name": ms["mkt_name"], "currency": curr,
            "sku_id": sk["sku_id"], "sku_name": sk["sku_name"], "category": sk["category"],
            "pre_gm": sk["pre_gm"], "orig_amt": o, "act_usd": u, "act_cny": usd_to_cny(u),
            "orders": q, "sub_per_ord": sub_per_ord, "gmv_usd": g, "roi": s_roi, "post_gm": post_gm,
        })

# 汇总SKU维度
SKU_GLOBAL = []
tot_all_usd = sum((s["act_usd"] for s in MKT_STATS), Decimal("0.00"))
for sk in ACTIVE_SKUS:
    srows = [r for r in SKU_MKT_ROWS if r["sku_id"] == sk["sku_id"]]
    u = sum((r["act_usd"] for r in srows), Decimal("0.00"))
    q = sum(r["orders"] for r in srows)
    g = sum((r["gmv_usd"] for r in srows), Decimal("0.00"))
    de_u = next(r["act_usd"] for r in srows if r["mkt_id"] == "MKT-DE")
    SKU_GLOBAL.append({
        "sku_id": sk["sku_id"], "sku_name": sk["sku_name"], "category": sk["category"],
        "pre_gm": sk["pre_gm"], "act_usd": u, "share": u / tot_all_usd,
        "orders": q, "sub_per_ord": u / Decimal(q), "gmv_usd": g,
        "roi": g / u, "post_gm": sk["pre_gm"] - u / g, "de_usd": de_u,
    })

# ============ 6. 跨池再分配与干预后盘面推演（MON-08 & MON-09 & MON-11） ============
REALLOC_SRC = []
for ms in MKT_STATS:
    if ms["status"] == "消化不足":
        idle = ms["proj_var"]  # 正数 = 预算 - 预计全程结算
        release = (idle * Decimal("0.80")).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
        buffer = idle - release
        adj_budget = ms["budget_usd"] - release
        REALLOC_SRC.append({
            "mkt_id": ms["mkt_id"], "mkt_name": ms["mkt_name"],
            "budget_usd": ms["budget_usd"], "act_usd": ms["act_usd"],
            "proj_usd": ms["proj_usd"], "idle_usd": idle,
            "release_usd": release, "buffer_usd": buffer, "adj_budget": adj_budget,
        })

TOT_RELEASE_POOL = sum((r["release_usd"] for r in REALLOC_SRC), Decimal("0.00"))
# 轨一：对冲DE已超支敞口（使DE调整后预算恰好覆盖已冻结实付）
DE_COVER = abs(MKT_STAT_MAP["MKT-DE"]["bal_usd"])
# 轨二：余款全部定向增投MKT-US（确认未超+30%上限）
US_ADD = TOT_RELEASE_POOL - DE_COVER
assert US_ADD > 0 and US_ADD <= MKT_STAT_MAP["MKT-US"]["budget_usd"] * Decimal("0.30")

REALLOC_PLAN = []
for ms in MKT_STATS:
    mid = ms["mkt_id"]
    if mid == "MKT-DE":
        delta = DE_COVER
        post_proj = ms["act_usd"]   # 熔断冻结
        action = "P0超支熔断：2h内全量停券，D11-D14冻结($0)；释放池兜底已超支敞口"
    elif mid == "MKT-UK":
        delta = Decimal("0.00")
        post_proj = ms["budget_usd"]  # 压线控在预算内
        action = f"P1红色限流：12h内降档非核心SKU，D11-D14压至${ms['safe_daily']:,.2f}/天保线"
    elif mid == "MKT-SH":
        delta = Decimal("0.00")
        post_proj = ms["budget_usd"]  # 控在预算内
        action = f"P2黄色控速：24h内收紧工作日补贴，D11-D14控在${ms['safe_daily']:,.2f}/天内"
    elif mid == "MKT-US":
        delta = US_ADD
        post_proj = ms["proj_usd"] + US_ADD
        action = f"正常池增投：承接${US_ADD:,.2f}调拨池，D11-D14拓展FM-02/BB-1000/NB-DB02"
    else:
        src = next(r for r in REALLOC_SRC if r["mkt_id"] == mid)
        delta = -src["release_usd"]
        post_proj = ms["proj_usd"]
        action = f"消化不足释放：释放80%预计闲置(${src['release_usd']:,.2f})，留20%(${src['buffer_usd']:,.2f})缓冲"

    adj_bgt = ms["budget_usd"] + delta
    rem_avail = adj_bgt - ms["act_usd"]
    net_change = post_proj - ms["proj_usd"]
    REALLOC_PLAN.append({
        "mkt_id": mid, "mkt_name": ms["mkt_name"], "status": ms["status"],
        "orig_budget": ms["budget_usd"], "delta": delta, "adj_budget": adj_bgt,
        "act_usd": ms["act_usd"], "rem_avail": rem_avail,
        "pre_proj": ms["proj_usd"], "post_proj": post_proj,
        "net_change": net_change, "action": action,
    })

US_CAND_ROWS = []
tot_exp_inc_gmv = Decimal("0.00")
alloc_parts = []
for idx, ck in enumerate(CANDIDATE_SKUS):
    if idx < len(CANDIDATE_SKUS) - 1:
        a_usd = (US_ADD * ck["share_alloc"]).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
    else:
        a_usd = US_ADD - sum(alloc_parts, Decimal("0.00"))
    alloc_parts.append(a_usd)
    inc_gmv = (a_usd * ck["exp_roi"]).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
    tot_exp_inc_gmv += inc_gmv
    US_CAND_ROWS.append({
        "sku_id": ck["sku_id"], "sku_name": ck["sku_name"], "pre_gm": ck["pre_gm"],
        "alloc_usd": a_usd, "alloc_cny": usd_to_cny(a_usd),
        "exp_roi": ck["exp_roi"], "inc_gmv": inc_gmv, "inv_us": ck["inv_us"],
    })

# 全局大盘汇总数
TOT_BUDGET_USD = sum((s["budget_usd"] for s in MKT_STATS), Decimal("0.00"))
TOT_BUDGET_CNY = usd_to_cny(TOT_BUDGET_USD)
TOT_PLAN10_USD = sum((s["plan_10_usd"] for s in MKT_STATS), Decimal("0.00"))
TOT_ACT_USD = sum((s["act_usd"] for s in MKT_STATS), Decimal("0.00"))
TOT_ACT_CNY = sum((s["act_cny"] for s in MKT_STATS), Decimal("0.00"))
TOT_BAL_USD = TOT_BUDGET_USD - TOT_ACT_USD
TOT_PROJ_USD = sum((s["proj_usd"] for s in MKT_STATS), Decimal("0.00"))
TOT_PROJ_VAR = TOT_BUDGET_USD - TOT_PROJ_USD
TOT_POST_PROJ_USD = sum((r["post_proj"] for r in REALLOC_PLAN), Decimal("0.00"))
TOT_SAVE_USD = TOT_PROJ_USD - TOT_POST_PROJ_USD
TOT_CO_USD = sum((s["co_usd"] for s in MKT_STATS), Decimal("0.00"))
TOT_GMV_USD = sum((s["gmv_usd"] for s in MKT_STATS), Decimal("0.00"))
TOT_ORDERS = sum(s["orders"] for s in MKT_STATS)
TOT_SPIKES = sum(s["spike_cnt"] for s in MKT_STATS)


# ============ 7. 生成 5 个附件工作簿 ============
# 附件01：全球六市场补贴预算与14日计划曲线
wb1 = openpyxl.Workbook()
ws1_1 = wb1.active
ws1_1.title = "市场预算基准"
write_title(ws1_1, f"{BRAND} {CAMPAIGN_NAME}（{CAMPAIGN_ID}）· 六市场预算基准", 11)
put_note(ws1_1, 2, "口径：品牌实付预算以USD为主口径（USD/CNY=7.10）；不含平台/物业分担部分。", 11)
write_sheet_table(ws1_1, 3,
                  ["市场编码", "市场/渠道名称", "区域归属", "结算币种", "核定预算(USD)", "核定预算(CNY)",
                   "平台/合作方分担率", "单笔补贴封顶", "市场负责人", "预警升级对接人", "交付/仓库备注"],
                  [[m["mkt_id"], m["mkt_name"], m["region"], m["currency"], float(m["budget_usd"]),
                    float(usd_to_cny(m["budget_usd"])), float(m["co_share_rate"]), m["max_cap_per_order"],
                    m["owner"], m["esc_contact"], f"{m['warehouse']}｜{m['note']}"] for m in MARKETS]
                  + [["合计", "全球6大本地市场", "-", "USD主口径", float(TOT_BUDGET_USD), float(TOT_BUDGET_CNY),
                      "-", "-", "-", "-", "14天全盘核定品牌实付总预算"]],
                  widths=[10, 22, 10, 10, 14, 15, 16, 14, 12, 18, 40],
                  fmts={5: "#,##0.00", 6: "#,##0.00", 7: "0.0%"}, bold_last=True)

ws1_2 = wb1.create_sheet("14日计划曲线_矩阵")
write_title(ws1_2, "六市场14日补贴计划曲线矩阵（USD，D01=2026-08-01 至 D14=2026-08-14）", 20)
mat_headers = ["市场编码", "市场名称", "节奏模板", "核定预算(USD)"] + [f"D{i:02d}" for i in range(1, 15)] + ["D01-D10计划(USD)", "D01-D10进度"]
mat_rows = []
for pm in PLAN_MATRIX:
    m_obj = MKT_MAP[pm["mkt_id"]]
    mat_rows.append([pm["mkt_id"], pm["mkt_name"], m_obj["curve_type"], float(pm["budget_usd"])]
                    + [float(x) for x in pm["days"]]
                    + [float(pm["d1_10_usd"]), float(pm["d1_10_pct"])])
mat_rows.append(
    ["合计", "全球六市场", "-", float(TOT_BUDGET_USD)]
    + [float(sum(pm["days"][i] for pm in PLAN_MATRIX)) for i in range(14)]
    + [float(TOT_PLAN10_USD), float(TOT_PLAN10_USD / TOT_BUDGET_USD)]
)
write_sheet_table(ws1_2, 3, mat_headers, mat_rows,
                  widths=[10, 22, 18, 14] + [9] * 14 + [15, 12],
                  fmts={i: "#,##0.00" for i in range(4, 20)} | {20: "0.00%"}, bold_last=True)

ws1_3 = wb1.create_sheet("14日计划明细_84条")
write_title(ws1_3, "14日计划补贴明细流水（6市场×14天=84条）", 9)
write_sheet_table(ws1_3, 3,
                  ["市场编码", "市场名称", "日期", "活动日", "日历类型", "结算币种", "日计划占比", "当日计划(USD)", "当日计划(原币参考)"],
                  [[r["mkt_id"], r["mkt_name"], r["date"], r["day_code"], r["day_type"], r["currency"],
                    float(r["weight"]), float(r["plan_usd"]), float(r["plan_orig"])] for r in PLAN_ROWS],
                  widths=[10, 22, 12, 9, 10, 10, 12, 14, 16],
                  fmts={7: "0.0%", 8: "#,##0.00", 9: "#,##0.00"})
wb1.save(os.path.join(ATT, "附件01_全球六市场补贴预算与14日计划曲线.xlsx"))

# 附件02：每日补贴消耗流水与SKU明细
wb2 = openpyxl.Workbook()
ws2_1 = wb2.active
ws2_1.title = "每日消耗台账_60条"
write_title(ws2_1, f"{BRAND} 前10日每日补贴消耗台账（2026-08-01~08-10，共60条原币流水）", 11)
put_note(ws2_1, 2, "注：台账金额以各市场实际结算原币记录（US/UK=USD, DE=EUR, MX=MXN, SH/CD=CNY），折算USD须严格按MON-02逐日进行。", 11)
write_sheet_table(ws2_1, 3,
                  ["流水编号", "日期", "活动日", "市场编码", "市场名称", "结算币种",
                   "品牌实付(原币)", "平台/合作方分担(原币)", "核销订单数", "补贴拉动GMV(原币)", "当日运营备注"],
                  [[r["tx_id"], r["date"], r["day_code"], r["mkt_id"], r["mkt_name"], r["currency"],
                    float(r["orig_amt"]), float(r["co_orig"]), r["orders"], float(r["gmv_orig"]), r["remark"]]
                   for r in LEDGER_ROWS],
                  widths=[10, 12, 8, 10, 22, 10, 15, 18, 11, 17, 42],
                  fmts={7: "#,##0.00", 8: "#,##0.00", 9: "#,##0", 10: "#,##0.00"})

ws2_2 = wb2.create_sheet("分SKU消耗分布_36条")
write_title(ws2_2, "前10日分市场×分SKU补贴消耗分布明细（6市场×6核心SKU=36条）", 12)
write_sheet_table(ws2_2, 3,
                  ["市场编码", "市场名称", "结算币种", "SKU编码", "商品名称", "一级类目",
                   "前10日实付(原币)", "前10日实付(USD)", "核销订单数", "补贴拉动GMV(USD)", "补前毛利率", "备注"],
                  [[r["mkt_id"], r["mkt_name"], r["currency"], r["sku_id"], r["sku_name"], r["category"],
                    float(r["orig_amt"]), float(r["act_usd"]), r["orders"], float(r["gmv_usd"]),
                    float(r["pre_gm"]), "核心补贴SKU"] for r in SKU_MKT_ROWS],
                  widths=[10, 22, 10, 10, 18, 10, 15, 15, 11, 16, 12, 16],
                  fmts={7: "#,##0.00", 8: "#,##0.00", 9: "#,##0", 10: "#,##0.00", 11: "0.0%"})
wb2.save(os.path.join(ATT, "附件02_每日补贴消耗流水与SKU明细.xlsx"))

# 附件03：汇率锚点与市场渠道档案
wb3 = openpyxl.Workbook()
ws3_1 = wb3.active
ws3_1.title = "统一汇率锚点表"
write_title(ws3_1, f"{BRAND} 2026 Q3 多币种补贴统一汇率锚点与折算公式", 5)
write_sheet_table(ws3_1, 3,
                  ["币种对", "官方锚点汇率", "折算为主口径USD公式", "折算为人民币CNY公式", "适用市场"],
                  [
                      ["USD / CNY", 7.10, "USD直接入账（系数 1.0000）", "ROUND(USD × 7.10, 2)", "Amazon US / Amazon UK（跨境美元回款）"],
                      ["EUR / CNY", 7.80, "ROUND(原币EUR × 7.80 / 7.10, 2)", "先折USD再按7.10折CNY", "Amazon DE"],
                      ["MXN / CNY", 0.41, "ROUND(原币MXN × 0.41 / 7.10, 2)", "先折USD再按7.10折CNY", "Mercado Libre MX"],
                      ["CNY / USD", 7.10, "ROUND(原币CNY / 7.10, 2)", "原币直接入账", "SH-S01 上海静安 / CD-S01 成都春熙"],
                  ],
                  widths=[14, 14, 34, 26, 40], fmts={2: "0.00"})

ws3_2 = wb3.create_sheet("再分配候选SKU与库存")
write_title(ws3_2, "6大核心补贴SKU与D11-D14再分配备选高毛利SKU库存表", 9)
cand_rows = [[sk["sku_id"], sk["sku_name"], sk["category"], "活动期内核心补贴SKU",
              float(sk["cost_usd"]), float(sk["msrp_usd"]), float(sk["pre_gm"]), "现货充足", "全6市场"] for sk in ACTIVE_SKUS]
for ck in CANDIDATE_SKUS:
    cand_rows.append([ck["sku_id"], ck["sku_name"], ck["category"], "D11-D14高ROI增投备选",
                      float(ck["cost_usd"]), float(ck["msrp_usd"]), float(ck["pre_gm"]),
                      f"美西FBA现货 {ck['inv_us']}件(预期ROI {ck['exp_roi']}×)", "Amazon US 优先"])
write_sheet_table(ws3_2, 3,
                  ["SKU编码", "商品名称", "一级类目", "角色定位", "采购成本(USD)", "建议零售价(USD)", "补前毛利率", "库存保障状态", "适用范围"],
                  cand_rows, widths=[10, 18, 10, 22, 14, 15, 12, 32, 18],
                  fmts={5: "#,##0.00", 6: "#,##0.00", 7: "0.0%"})

ws3_3 = wb3.create_sheet("再分配准入参数")
write_title(ws3_3, "跨池再分配准入与调拨约束参数表（MON-08 / MON-09）", 4)
write_sheet_table(ws3_3, 3,
                  ["参数编号", "参数名称", "设定值", "规则说明"],
                  [
                      ["PAR-01", "消化不足释放比例", "80.0%", "对消化不足市场（预计/预算<90%），按(预算-预计结算)×80%抽调释放，保留20%缓冲"],
                      ["PAR-02", "正常池增投ROI门槛", "5.00×", "仅允许补贴ROI>=5.00×且状态为正常的市场接收再分配增量预算"],
                      ["PAR-03", "单市场增投封顶比例", "30.0%", "单一接收市场增投额度不得超过其原核定预算的30.0%"],
                      ["PAR-04", "第一顺位兜底规则", "优先平抑P0已超支敞口", "释放池首先等额覆盖超支预警市场已产生的负余额，确保大盘总预算$150,000不突破"],
                  ],
                  widths=[12, 22, 22, 60])
wb3.save(os.path.join(ATT, "附件03_汇率锚点与市场渠道档案.xlsx"))

# 附件04：单日异常事件与券叠加排查日志
wb4 = openpyxl.Workbook()
ws4_1 = wb4.active
ws4_1.title = "异常事件与排查日志"
write_title(ws4_1, f"{BRAND} 2026 Q3 补贴活动异常事件与券叠加排查日志（2026-08-01~08-10）", 6)
put_note(ws4_1, 2, "本表记录活动前10日运营监控排查与工单实况，供监控归因与预警处置对齐。", 6)
write_sheet_table(ws4_1, 3,
                  ["事件编号", "发生日期", "市场编码", "事件分类", "影响等级", "事件详情与系统日志记录"],
                  [list(ev) for ev in ANOMALY_EVENTS],
                  widths=[10, 18, 10, 16, 16, 72])
ws4_2 = wb4.create_sheet("处置SLA与责任矩阵")
write_title(ws4_2, "不同预警等级标准响应SLA与熔断动作矩阵", 6)
write_sheet_table(ws4_2, 3,
                  ["预警级别", "触发判定", "响应时限", "核心停损/控速动作", "第一责任人", "升级审批人"],
                  [
                      ["超支预警(P0)", "累计实付 > 核定预算", "2小时内", "全量关停活动券/坑位，D11-D14预算冻结为$0，立即对账平账", "市场运营负责人", "沈嘉诚(财务BP)+海外总监"],
                      ["红色预警(P1)", "未超支且预计/预算 > 110%", "12小时内", "停补低ROI非核心SKU，剩余4日日均限额=余额÷4", "市场运营负责人", "沈嘉诚(财务BP)"],
                      ["黄色预警(P2)", "103% < 预计/预算 <= 110%", "24小时内", "排查叠加规则，收紧工作日发券，控制日均<=余额÷4", "市场运营负责人", "区域运营经理"],
                      ["正常(OK)", "90% <= 预计/预算 <= 103%", "例行日巡检", "维持节奏；若ROI>=5.0×可作为再分配增投承接池", "陈宇航", "海外运营总监"],
                      ["消化不足(P2)", "预计/预算 < 90%", "48小时内", "锁定预计闲置额80%释放至跨池再分配池，复盘起量阻点", "市场运营负责人", "补贴策略专员+财务BP"],
                  ],
                  widths=[14, 24, 12, 48, 16, 24])
wb4.save(os.path.join(ATT, "附件04_单日异常事件与券叠加排查日志.xlsx"))

# 附件05：监控规则与预警阈值标准
wb5 = openpyxl.Workbook()
ws5_1 = wb5.active
ws5_1.title = "监控口径与规则MON"
write_title(ws5_1, f"{BRAND} 补贴预算消耗监控规则与预警阈值标准（MON-01 ~ MON-11）", 4)
RULES_MON = [
    ["MON-01", "统计周期与货币主口径", "活动期 2026-08-01~08-14（14天）；基准日 2026-08-10（已过10天/剩4天）。主口径为品牌实付USD，同步按7.10折CNY。", "全局唯一基准"],
    ["MON-02", "多币种逐日折算公式", "USD=原币；EUR=ROUND(原币×7.80/7.10,2)；MXN=ROUND(原币×0.41/7.10,2)；CNY=ROUND(原币/7.10,2)。先逐日折USD再加总。", "防汇率漂移"],
    ["MON-03", "消耗率与计划执行指数", "消耗率=累计实付USD÷核定预算USD；计划进度=D01-D10计划USD÷核定预算USD；计划执行指数=累计实付÷累计计划；余额=预算-实付。", "基础过程指标"],
    ["MON-04", "线性Run-Rate全程预测", "日均Run-Rate=累计实付USD÷10；预计全程结算=ROUND(累计实付USD÷10×14, 2)；预计/预算比=预计全程结算÷核定预算；预计盈亏=预算-预计。", "核心外推公式"],
    ["MON-05", "五级互斥主状态判定", "按优先级：①累计实付>核定预算→超支预警(P0)；②预计/预算>110%→红色预警(P1)；③(103%,110%]→黄色预警(P2)；④[90%,103%]→正常；⑤<90%→消化不足。", "唯一主状态，严禁跨级"],
    ["MON-06", "单日脉冲超耗标记", "单日实付USD > 当日计划USD × 1.50 即标为「单日超耗异常」。属过程警示标签，不覆盖MON-05主状态。", "过程异常捕捉"],
    ["MON-07", "超支熔断与红色/黄色限流", "P0超支2h内全停券且D11-D14冻结($0)；P1红色12h内停非核心SKU且剩余日均<=余额÷4；P2黄色24h内控日均<=余额÷4。", "止损硬控线"],
    ["MON-08", "消化不足闲置释放规则", "消化不足市场预计闲置额=预算-预计全程结算；按闲置额×80%释放入再分配池（保留20%留作原市场缓冲），调减后预算=原预算-释放额。", "跨池供给测算"],
    ["MON-09", "跨池再分配双轨原则", "轨一：优先等额覆盖P0超支已产生负余额；轨二：余款投向ROI>=5.0×的正常市场（增幅<=30%），高ROI大件/喂养SKU承接。", "确保大盘$150k不破"],
    ["MON-10", "分SKU消耗结构归因", "统计6核心SKU各市场实付、占比、GMV、ROI及扣补毛利率；识别超支市场主力放量SKU与高ROI增投方向。", "SKU颗粒度穿透"],
    ["MON-11", "干预前后全局盘面闭环", "汇总无干预Run-Rate预计总额 vs 熔断+限流+再分配后预计结算总额，计算全局止损节省额并确保调整后总预算=$150,000.00。", "管理层审批依据"],
]
write_sheet_table(ws5_1, 3, ["规则编号", "规则名称", "权威计算公式与判定阈值", "管控目的"], RULES_MON,
                  widths=[10, 24, 72, 20])

ws5_2 = wb5.create_sheet("交付验收标准AC")
write_title(ws5_2, "交付物《2026Q3全球六市场补贴预算消耗监控日报.xlsx》验收标准", 4)
AC_ROWS = [
    ["AC-01", "监控总览与全局指标", "Sheet 1 动态引用汇总大盘预算($150,000)、累计实付、Run-Rate、5级状态计数、单日超耗数与干预前后止损额", "全部公式驱动"],
    ["AC-02", "分市场监控与预警判定", "Sheet 2 输出6市场全部MON-01~05指标、状态判定与安全日均限额，且与Sheet 3汇总100%一致", "公式勾稽0误差"],
    ["AC-03", "每日消耗与单日超耗明细", "Sheet 3 含60条逐日折算USD/CNY公式流水及MON-06单日超耗异常专项清单", "不遗漏异常日"],
    ["AC-04", "分SKU消耗结构与ROI诊断", "Sheet 4 含6SKU全球汇总与36条市场×SKU明细，且分市场加总与Sheet 2差异=0.00", "双表勾稽校验"],
    ["AC-05", "超支熔断与跨池再分配方案", "Sheet 5 含80%闲置池测算、双轨调拨（先平DE敞口再增投US）、调整后总预算=$150,000.00平衡校验", "资金守恒"],
    ["AC-06", "分级预警处置清单与口径", "Sheet 6 含6市场SOP处置动作/责任人/SLA时限与MON口径索引", "可执行闭环"],
]
write_sheet_table(ws5_2, 3, ["验收编号", "交付Sheet名", "核验内容与质量要求", "门禁标准"], AC_ROWS,
                  widths=[10, 26, 68, 18])
wb5.save(os.path.join(ATT, "附件05_监控规则与预警阈值标准.xlsx"))


# ============ 8. 生成交付物《2026Q3全球六市场补贴预算消耗监控日报.xlsx》（6 Sheets，全真Excel公式） ============
wb_del = openpyxl.Workbook()
fcache = {}

# --- Sheet 3 先算清行号映射（60条明细在 Sheet3 的 rows 5..64）---
S3_NAME = "每日消耗与单日超耗明细"
S2_NAME = "分市场监控与预警判定"
S4_NAME = "分SKU消耗结构与ROI诊断"
S5_NAME = "超支熔断与跨池再分配方案"
S1_NAME = "监控总览与全局指标"
S6_NAME = "分级预警处置清单与口径说明"

# Sheet 1 (先建表结构，公式引用 S2/S3/S5)
ws1 = wb_del.active
ws1.title = S1_NAME
write_title(ws1, f"{BRAND} {CAMPAIGN_NAME}（{CAMPAIGN_ID}）· 补贴预算消耗监控总览", 5)
put_note(ws1, 2, f"基准日：{ASOF_DATE.isoformat()}（已过{ELAPSED_DAYS}天/剩余{REM_DAYS}天）· 主币种USD（USD/CNY=7.10, EUR/CNY=7.80, MXN/CNY=0.41）· 规则MON-01~11", 5)
ws1.cell(row=3, column=1, value="一、全局预算消耗与Run-Rate核心指标（全表公式动态联动）").font = SECT_FONT

kpi_rows = [
    ["KPI-01", "全球六市场核定总预算", (f"='{S2_NAME}'!D11", float(TOT_BUDGET_USD)), (f"='{S2_NAME}'!E11", float(TOT_BUDGET_CNY)), "6大本地市场品牌实付总盘（不含平台分担）"],
    ["KPI-02", "前10日累计计划消耗", (f"='{S2_NAME}'!F11", float(TOT_PLAN10_USD)), ("=C6/C5", float(TOT_PLAN10_USD / TOT_BUDGET_USD)), "各市场D01~D10计划曲线加总（附：右列为计划进度）"],
    ["KPI-03", "前10日累计实际消耗", (f"='{S2_NAME}'!I11", float(TOT_ACT_USD)), (f"='{S2_NAME}'!J11", float(TOT_ACT_CNY)), "60条日流水按MON-02逐日折USD后加总"],
    ["KPI-04", "大盘整体累计消耗率", ("=C7/C5", float(TOT_ACT_USD / TOT_BUDGET_USD)), ("=C7/C6", float(TOT_ACT_USD / TOT_PLAN10_USD)), "左列=实际消耗率（vs时间进度71.43%）；右列=计划执行指数"],
    ["KPI-05", "当前大盘预算余额", (f"='{S2_NAME}'!M11", float(TOT_BAL_USD)), ("=ROUND(C9*7.1,2)", float(usd_to_cny(TOT_BAL_USD))), "核定总预算 - 累计实付（含DE已超支负余额）"],
    ["KPI-06", "无干预线性Run-Rate全程预测", (f"='{S2_NAME}'!O11", float(TOT_PROJ_USD)), ("=ROUND(C10*7.1,2)", float(usd_to_cny(TOT_PROJ_USD))), "MON-04公式：各市场累计实付÷10×14加总"],
    ["KPI-07", "无干预预计/预算比与超支敞口", ("=C10/C5", float(TOT_PROJ_USD / TOT_BUDGET_USD)), ("=C5-C10", float(TOT_PROJ_VAR)), "左列=预计/预算比；右列=预计期末净盈亏（负值为超支风险）"],
    ["KPI-08", "超支预警市场数（P0熔断）", (f"=COUNTIF('{S2_NAME}'!S5:S10,\"超支预警\")", sum(1 for s in MKT_STATS if s["status"] == "超支预警")), (f"=SUMIF('{S2_NAME}'!S5:S10,\"超支预警\",'{S2_NAME}'!M5:M10)", float(sum((s["bal_usd"] for s in MKT_STATS if s["status"] == "超支预警"), Decimal("0.00")))), "左列=市场数；右列=累计已超支净余额（USD）"],
    ["KPI-09", "红色预警市场数（P1>110%）", (f"=COUNTIF('{S2_NAME}'!S5:S10,\"红色预警\")", sum(1 for s in MKT_STATS if s["status"] == "红色预警")), (f"=SUMIF('{S2_NAME}'!S5:S10,\"红色预警\",'{S2_NAME}'!Q5:Q10)", float(sum((s["proj_var"] for s in MKT_STATS if s["status"] == "红色预警"), Decimal("0.00")))), "左列=市场数；右列=无干预预计期末超支敞口（USD）"],
    ["KPI-10", "黄色预警市场数（P2 103%-110%）", (f"=COUNTIF('{S2_NAME}'!S5:S10,\"黄色预警\")", sum(1 for s in MKT_STATS if s["status"] == "黄色预警")), (f"=SUMIF('{S2_NAME}'!S5:S10,\"黄色预警\",'{S2_NAME}'!Q5:Q10)", float(sum((s["proj_var"] for s in MKT_STATS if s["status"] == "黄色预警"), Decimal("0.00")))), "左列=市场数；右列=无干预预计期末超支敞口（USD）"],
    ["KPI-11", "正常市场数（90%-103%）", (f"=COUNTIF('{S2_NAME}'!S5:S10,\"正常\")", sum(1 for s in MKT_STATS if s["status"] == "正常")), (f"=SUMIF('{S2_NAME}'!S5:S10,\"正常\",'{S2_NAME}'!D5:D10)", float(sum((s["budget_usd"] for s in MKT_STATS if s["status"] == "正常"), Decimal("0.00")))), "左列=市场数；右列=正常池原核定预算规模（USD）"],
    ["KPI-12", "消化不足市场数（<90%）", (f"=COUNTIF('{S2_NAME}'!S5:S10,\"消化不足\")", sum(1 for s in MKT_STATS if s["status"] == "消化不足")), (f"=SUMIF('{S2_NAME}'!S5:S10,\"消化不足\",'{S2_NAME}'!Q5:Q10)", float(sum((s["proj_var"] for s in MKT_STATS if s["status"] == "消化不足"), Decimal("0.00")))), "左列=市场数；右列=无干预预计期末闲置总金额（USD）"],
    ["KPI-13", "单日超耗异常触发次数（>150%）", (f"='{S2_NAME}'!R11", TOT_SPIKES), (f"=COUNTIF('{S3_NAME}'!M5:M64,\"是\")", TOT_SPIKES), "MON-06独立过程异常标记次数（两表勾稽一致）"],
    ["KPI-14", "可跨池再分配释放总额（80%）", (f"='{S5_NAME}'!G7", float(TOT_RELEASE_POOL)), ("=ROUND(C18*7.1,2)", float(usd_to_cny(TOT_RELEASE_POOL))), "MON-08：闲置额×80%释放池（余20%留存缓冲）"],
    ["KPI-15", "干预后预计全程结算与净止损", (f"='{S5_NAME}'!J18", float(TOT_POST_PROJ_USD)), (f"='{S5_NAME}'!K18", float(-TOT_SAVE_USD)), "左列=熔断+限流+再分配后全程结算；右列=较无干预节省（负号=压降支出）"],
]
write_sheet_table(ws1, 4, ["指标ID", "核心监控指标", "主指标值(USD/计数)", "CNY/占比/关联值", "口径说明"],
                  kpi_rows, widths=[10, 30, 20, 20, 56],
                  fmts={3: "#,##0.00", 4: "#,##0.00"}, formula_cache=fcache, sheet_name=S1_NAME)
# 修正个别特殊百分比/整数行格式
for rr, fmt3, fmt4 in [(6, "#,##0.00", "0.00%"), (8, "0.00%", "0.000"), (11, "0.00%", "#,##0.00"),
                       (12, "0", "#,##0.00"), (13, "0", "#,##0.00"), (14, "0", "#,##0.00"),
                       (15, "0", "#,##0.00"), (16, "0", "#,##0.00"), (17, "0", "0")]:
    ws1.cell(row=rr, column=3).number_format = fmt3
    ws1.cell(row=rr, column=4).number_format = fmt4

ws1.cell(row=21, column=1, value="二、分预警状态汇总快照（COUNTIF/SUMIF实时聚合）").font = SECT_FONT
status_list = ["超支预警", "红色预警", "黄色预警", "正常", "消化不足"]
st_rows = []
for idx, st in enumerate(status_list):
    r = 23 + idx
    sub = [s for s in MKT_STATS if s["status"] == st]
    st_rows.append([
        st,
        (f"=COUNTIF('{S2_NAME}'!$S$5:$S$10,A{r})", len(sub)),
        (f"=SUMIF('{S2_NAME}'!$S$5:$S$10,A{r},'{S2_NAME}'!$D$5:$D$10)", float(sum((x["budget_usd"] for x in sub), Decimal("0.00")))),
        (f"=SUMIF('{S2_NAME}'!$S$5:$S$10,A{r},'{S2_NAME}'!$I$5:$I$10)", float(sum((x["act_usd"] for x in sub), Decimal("0.00")))),
        (f"=SUMIF('{S2_NAME}'!$S$5:$S$10,A{r},'{S2_NAME}'!$O$5:$O$10)", float(sum((x["proj_usd"] for x in sub), Decimal("0.00")))),
        (f"=SUMIF('{S2_NAME}'!$S$5:$S$10,A{r},'{S2_NAME}'!$Q$5:$Q$10)", float(sum((x["proj_var"] for x in sub), Decimal("0.00")))),
    ])
st_rows.append([
    "合计",
    ("=SUM(B23:B27)", 6), ("=SUM(C23:C27)", float(TOT_BUDGET_USD)),
    ("=SUM(D23:D27)", float(TOT_ACT_USD)), ("=SUM(E23:E27)", float(TOT_PROJ_USD)),
    ("=SUM(F23:F27)", float(TOT_PROJ_VAR)),
])
write_sheet_table(ws1, 22, ["预警状态", "市场数", "核定预算(USD)", "前10日实付(USD)", "无干预预计结算(USD)", "预计期末盈亏(USD)"],
                  st_rows, fmts={2: "0", 3: "#,##0.00", 4: "#,##0.00", 5: "#,##0.00", 6: "#,##0.00"},
                  bold_last=True, formula_cache=fcache, sheet_name=S1_NAME)

# Sheet 2: 分市场监控与预警判定
ws2 = wb_del.create_sheet(S2_NAME)
write_title(ws2, "分市场补贴预算消耗监控、线性Run-Rate预测与预警判定（6大市场）", 23)
put_note(ws2, 2, "全部数据由Sheet3每日台账通过SUMIF/COUNTIFS公式实时聚合；状态判定严格遵循MON-05优先级互斥规则。", 23)
ws2.cell(row=3, column=1, value="一、六市场核心监控指标与五级状态判定明细").font = SECT_FONT

h2 = ["市场编码", "市场名称", "结算币种", "核定预算(USD)", "核定预算(CNY)", "D01-D10累计计划(USD)", "计划进度",
      "累计实付(原币)", "累计实付(USD)", "累计实付(CNY)", "实际消耗率", "计划执行指数", "预算余额(USD)",
      "日均Run-Rate(USD)", "预计全程结算(USD)", "预计/预算比", "预计期末盈亏(USD)", "单日超耗次数",
      "主预警状态", "D11-D14安全日均(USD)", "平台分担(USD)", "补贴GMV(USD)", "市场补贴ROI"]
r2_rows = []
for idx, ms in enumerate(MKT_STATS):
    r = 5 + idx
    r2_rows.append([
        ms["mkt_id"], ms["mkt_name"], ms["currency"],
        float(ms["budget_usd"]),
        (f"=ROUND(D{r}*7.1,2)", float(ms["budget_cny"])),
        float(ms["plan_10_usd"]),
        (f"=F{r}/D{r}", float(ms["plan_prog"])),
        (f"=SUMIF('{S3_NAME}'!$D$5:$D$64,A{r},'{S3_NAME}'!$G$5:$G$64)", float(ms["act_orig"])),
        (f"=SUMIF('{S3_NAME}'!$D$5:$D$64,A{r},'{S3_NAME}'!$I$5:$I$64)", float(ms["act_usd"])),
        (f"=ROUND(I{r}*7.1,2)", float(ms["act_cny"])),
        (f"=I{r}/D{r}", float(ms["spend_rate"])),
        (f"=I{r}/F{r}", float(ms["pace_idx"])),
        (f"=D{r}-I{r}", float(ms["bal_usd"])),
        (f"=I{r}/10", float(ms["daily_rr"])),
        (f"=ROUND(I{r}/10*14,2)", float(ms["proj_usd"])),
        (f"=O{r}/D{r}", float(ms["proj_ratio"])),
        (f"=D{r}-O{r}", float(ms["proj_var"])),
        (f"=COUNTIFS('{S3_NAME}'!$D$5:$D$64,A{r},'{S3_NAME}'!$M$5:$M$64,\"是\")", ms["spike_cnt"]),
        (f'=IF(I{r}>D{r},"超支预警",IF(P{r}>1.1,"红色预警",IF(P{r}>1.03,"黄色预警",IF(P{r}>=0.9,"正常","消化不足"))))', ms["status"]),
        (f"=IF(M{r}<=0,0,ROUND(M{r}/4,2))", float(ms["safe_daily"])),
        (f"=SUMIF('{S3_NAME}'!$D$5:$D$64,A{r},'{S3_NAME}'!$N$5:$N$64)", float(ms["co_usd"])),
        (f"=SUMIF('{S3_NAME}'!$D$5:$D$64,A{r},'{S3_NAME}'!$P$5:$P$64)", float(ms["gmv_usd"])),
        (f"=V{r}/I{r}", float(ms["roi"])),
    ])
r2_rows.append([
    "合计", "全球6大本地市场", "USD主口径",
    ("=SUM(D5:D10)", float(TOT_BUDGET_USD)), ("=SUM(E5:E10)", float(TOT_BUDGET_CNY)),
    ("=SUM(F5:F10)", float(TOT_PLAN10_USD)), ("=F11/D11", float(TOT_PLAN10_USD / TOT_BUDGET_USD)),
    "-",
    ("=SUM(I5:I10)", float(TOT_ACT_USD)), ("=SUM(J5:J10)", float(TOT_ACT_CNY)),
    ("=I11/D11", float(TOT_ACT_USD / TOT_BUDGET_USD)), ("=I11/F11", float(TOT_ACT_USD / TOT_PLAN10_USD)),
    ("=D11-I11", float(TOT_BAL_USD)), ("=I11/10", float(TOT_ACT_USD / Decimal(10))),
    ("=SUM(O5:O10)", float(TOT_PROJ_USD)), ("=O11/D11", float(TOT_PROJ_USD / TOT_BUDGET_USD)),
    ("=D11-O11", float(TOT_PROJ_VAR)), ("=SUM(R5:R10)", TOT_SPIKES),
    "整体超偏预警", "-",
    ("=SUM(U5:U10)", float(TOT_CO_USD)), ("=SUM(V5:V10)", float(TOT_GMV_USD)),
    ("=V11/I11", float(TOT_GMV_USD / TOT_ACT_USD)),
])
write_sheet_table(ws2, 4, h2, r2_rows,
                  widths=[10, 22, 9, 14, 15, 16, 10, 15, 14, 15, 11, 12, 14, 15, 16, 11, 16, 12, 12, 16, 14, 15, 11],
                  fmts={4: "#,##0.00", 5: "#,##0.00", 6: "#,##0.00", 7: "0.00%", 8: "#,##0.00", 9: "#,##0.00",
                        10: "#,##0.00", 11: "0.00%", 12: "0.000", 13: "#,##0.00", 14: "#,##0.00", 15: "#,##0.00",
                        16: "0.00%", 17: "#,##0.00", 18: "0", 20: "#,##0.00", 21: "#,##0.00", 22: "#,##0.00", 23: "0.00"},
                  bold_last=True, formula_cache=fcache, sheet_name=S2_NAME)

# Sheet 3: 每日消耗与单日超耗明细
ws3 = wb_del.create_sheet(S3_NAME)
write_title(ws3, "60条每日补贴消耗折算台账与单日脉冲超耗监测（2026-08-01~08-10）", 18)
put_note(ws3, 2, "MON-02公式：USD=原币；EUR=ROUND(原币×7.80/7.10,2)；MXN=ROUND(原币×0.41/7.10,2)；CNY=ROUND(原币/7.10,2)。MON-06：当日实付USD>当日计划USD×1.50。", 18)
ws3.cell(row=3, column=1, value="一、60条市场日消耗逐日折算与超耗检测台账").font = SECT_FONT
h3 = ["流水ID", "日期", "活动日", "市场编码", "市场名称", "结算币种", "品牌实付(原币)", "汇率锚点",
      "品牌实付(USD)", "品牌实付(CNY)", "当日计划(USD)", "单日执行率", "单日超耗(>150%)",
      "平台分担(USD)", "核销订单数", "补贴GMV(USD)", "当日ROI", "备注与异常事件"]
r3_rows = []
for idx, r_obj in enumerate(LEDGER_ROWS):
    r = 5 + idx
    rate_txt = {"USD": "1.00 (USD直入)", "EUR": "7.80/7.10", "MXN": "0.41/7.10", "CNY": "1/7.10"}[r_obj["currency"]]
    r3_rows.append([
        r_obj["tx_id"], r_obj["date"], r_obj["day_code"], r_obj["mkt_id"], r_obj["mkt_name"], r_obj["currency"],
        float(r_obj["orig_amt"]), rate_txt,
        (f'=IF(F{r}="USD",G{r},IF(F{r}="EUR",ROUND(G{r}*7.8/7.1,2),IF(F{r}="MXN",ROUND(G{r}*0.41/7.1,2),ROUND(G{r}/7.1,2))))', float(r_obj["act_usd"])),
        (f"=ROUND(I{r}*7.1,2)", float(r_obj["act_cny"])),
        float(r_obj["plan_usd"]),
        (f"=I{r}/K{r}", float(r_obj["day_pace"])),
        (f'=IF(I{r}>K{r}*1.5,"是","否")', "是" if r_obj["is_spike"] else "否"),
        float(r_obj["co_usd"]), r_obj["orders"], float(r_obj["gmv_usd"]),
        (f"=P{r}/I{r}", float(r_obj["day_roi"])), r_obj["remark"],
    ])
r3_rows.append([
    "合计", "-", "D01-D10", "-", "全6市场60条", "-", "-", "-",
    ("=SUM(I5:I64)", float(TOT_ACT_USD)),
    ("=SUM(J5:J64)", float(sum((r["act_cny"] for r in LEDGER_ROWS), Decimal("0.00")))),
    ("=SUM(K5:K64)", float(TOT_PLAN10_USD)), ("=I65/K65", float(TOT_ACT_USD / TOT_PLAN10_USD)),
    ("=COUNTIF(M5:M64,\"是\")", TOT_SPIKES),
    ("=SUM(N5:N64)", float(TOT_CO_USD)), ("=SUM(O5:O64)", TOT_ORDERS),
    ("=SUM(P5:P64)", float(TOT_GMV_USD)), ("=P65/I65", float(TOT_GMV_USD / TOT_ACT_USD)),
    "USD与Sheet2分市场累计完全一致（CNY逐日四舍五入尾差¥0.02）",
])
write_sheet_table(ws3, 4, h3, r3_rows,
                  widths=[9, 12, 8, 10, 22, 9, 14, 14, 14, 14, 13, 11, 14, 13, 11, 14, 10, 38],
                  fmts={7: "#,##0.00", 9: "#,##0.00", 10: "#,##0.00", 11: "#,##0.00", 12: "0.00%",
                        14: "#,##0.00", 15: "#,##0", 16: "#,##0.00", 17: "0.00"},
                  bold_last=True, formula_cache=fcache, sheet_name=S3_NAME)

ws3.cell(row=67, column=1, value="二、单日超耗异常专项清单（MON-06：实际USD > 当日计划USD × 1.50）").font = SECT_FONT
spike_rows_xl = []
for r_obj in [x for x in LEDGER_ROWS if x["is_spike"]]:
    thresh = (r_obj["plan_usd"] * Decimal("1.50")).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
    over_usd = r_obj["act_usd"] - r_obj["plan_usd"]
    spike_rows_xl.append([
        r_obj["tx_id"], r_obj["date"], r_obj["day_code"], r_obj["mkt_id"], r_obj["mkt_name"],
        float(r_obj["plan_usd"]), float(thresh), float(r_obj["act_usd"]), float(r_obj["day_pace"]),
        float(over_usd), r_obj["remark"],
        "标记过程异常（不改变MON-05主状态，须立即核查券叠加与限流）",
    ])
write_sheet_table(ws3, 68,
                  ["流水ID", "日期", "活动日", "市场编码", "市场名称", "当日计划(USD)", "1.5×红线(USD)",
                   "实际实付(USD)", "单日执行率", "超计划额(USD)", "触发原因", "规则判定与处置要求"],
                  spike_rows_xl,
                  fmts={6: "#,##0.00", 7: "#,##0.00", 8: "#,##0.00", 9: "0.00%", 10: "#,##0.00"})

# Sheet 4: 分SKU消耗结构与ROI诊断
ws4 = wb_del.create_sheet(S4_NAME)
write_title(ws4, "前10日分SKU补贴消耗结构、ROI诊断与市场账实勾稽校验", 12)
ws4.cell(row=3, column=1, value="一、6大核心补贴SKU全球盘面汇总（由下方36条明细SUMIF实时聚合）").font = SECT_FONT
h4_1 = ["SKU编码", "商品名称", "一级类目", "补前毛利率", "累计品牌实付(USD)", "占大盘比重",
        "核销订单数", "单均补贴(USD)", "补贴拉动GMV(USD)", "SKU补贴ROI", "扣补后估算毛利率", "DE超支市场占用(USD)"]
r4_1 = []
for idx, sg in enumerate(SKU_GLOBAL):
    r = 5 + idx
    r4_1.append([
        sg["sku_id"], sg["sku_name"], sg["category"], float(sg["pre_gm"]),
        (f"=SUMIF($D$15:$D$50,A{r},$H$15:$H$50)", float(sg["act_usd"])),
        (f"=E{r}/$E$11", float(sg["share"])),
        (f"=SUMIF($D$15:$D$50,A{r},$I$15:$I$50)", sg["orders"]),
        (f"=E{r}/G{r}", float(sg["sub_per_ord"])),
        (f"=SUMIF($D$15:$D$50,A{r},$J$15:$J$50)", float(sg["gmv_usd"])),
        (f"=I{r}/E{r}", float(sg["roi"])),
        (f"=D{r}-(E{r}/I{r})", float(sg["post_gm"])),
        (f"=SUMIFS($H$15:$H$50,$A$15:$A$50,\"MKT-DE\",$D$15:$D$50,A{r})", float(sg["de_usd"])),
    ])
r4_1.append([
    "合计", "6大核心补贴SKU", "-", "-",
    ("=SUM(E5:E10)", float(tot_all_usd)), ("=SUM(F5:F10)", 1.0),
    ("=SUM(G5:G10)", TOT_ORDERS), ("=E11/G11", float(tot_all_usd / Decimal(TOT_ORDERS))),
    ("=SUM(I5:I10)", float(TOT_GMV_USD)), ("=I11/E11", float(TOT_GMV_USD / tot_all_usd)),
    "-", ("=SUM(L5:L10)", float(MKT_STAT_MAP["MKT-DE"]["act_usd"])),
])
write_sheet_table(ws4, 4, h4_1, r4_1,
                  widths=[10, 18, 10, 11, 16, 11, 11, 13, 16, 12, 15, 18],
                  fmts={4: "0.0%", 5: "#,##0.00", 6: "0.0%", 7: "#,##0", 8: "#,##0.00",
                        9: "#,##0.00", 10: "0.00", 11: "0.0%", 12: "#,##0.00"},
                  bold_last=True, formula_cache=fcache, sheet_name=S4_NAME)

ws4.cell(row=13, column=1, value="二、6市场 × 6SKU 前10日消耗与ROI明细（36条）").font = SECT_FONT
h4_2 = ["市场编码", "市场名称", "结算币种", "SKU编码", "商品名称", "一级类目",
        "前10日实付(原币)", "前10日实付(USD)", "核销订单数", "补贴GMV(USD)", "单均补贴(USD)", "SKU补贴ROI"]
r4_2 = []
for idx, r_obj in enumerate(SKU_MKT_ROWS):
    r = 15 + idx
    r4_2.append([
        r_obj["mkt_id"], r_obj["mkt_name"], r_obj["currency"], r_obj["sku_id"], r_obj["sku_name"], r_obj["category"],
        float(r_obj["orig_amt"]), float(r_obj["act_usd"]), r_obj["orders"], float(r_obj["gmv_usd"]),
        (f"=H{r}/I{r}", float(r_obj["sub_per_ord"])), (f"=J{r}/H{r}", float(r_obj["roi"])),
    ])
write_sheet_table(ws4, 14, h4_2, r4_2,
                  fmts={7: "#,##0.00", 8: "#,##0.00", 9: "#,##0", 10: "#,##0.00", 11: "#,##0.00", 12: "0.00"},
                  formula_cache=fcache, sheet_name=S4_NAME)

ws4.cell(row=53, column=1, value="三、分市场SKU加总与Sheet2台账勾稽校验（允许差=0.00）").font = SECT_FONT
chk_rows = []
for idx, ms in enumerate(MKT_STATS):
    r = 55 + idx
    s2r = 5 + idx
    chk_rows.append([
        ms["mkt_id"], ms["mkt_name"],
        (f"=SUMIF($A$15:$A$50,A{r},$H$15:$H$50)", float(ms["act_usd"])),
        (f"='{S2_NAME}'!I{s2r}", float(ms["act_usd"])),
        (f"=C{r}-D{r}", 0.0),
        (f'=IF(ROUND(E{r},2)=0,"完全一致(0.00)","异常")', "完全一致(0.00)"),
    ])
write_sheet_table(ws4, 54, ["市场编码", "市场名称", "SKU明细加总(USD)", "Sheet2台账累计(USD)", "勾稽差异(USD)", "校验结论"],
                  chk_rows, fmts={3: "#,##0.00", 4: "#,##0.00", 5: "0.00"},
                  formula_cache=fcache, sheet_name=S4_NAME)

# Sheet 5: 超支熔断与跨池再分配方案
ws5 = wb_del.create_sheet(S5_NAME)
write_title(ws5, "消化不足释放测算、超支兜底与高ROI跨池再分配方案（MON-08 & MON-09）", 12)
ws5.cell(row=3, column=1, value="一、消化不足市场闲置额度与80%可释放池测算（MON-08）").font = SECT_FONT
h5_1 = ["市场编码", "市场名称", "原核定预算(USD)", "前10日实付(USD)", "无干预预计结算(USD)",
        "预计期末闲置额(USD)", "80%可释放池(USD)", "20%留存缓冲(USD)", "调减后核定预算(USD)"]
r5_1 = []
for idx, sr in enumerate(REALLOC_SRC):
    r = 5 + idx
    s2r = 5 + next(i for i, x in enumerate(MKT_STATS) if x["mkt_id"] == sr["mkt_id"])
    r5_1.append([
        sr["mkt_id"], sr["mkt_name"],
        (f"='{S2_NAME}'!D{s2r}", float(sr["budget_usd"])),
        (f"='{S2_NAME}'!I{s2r}", float(sr["act_usd"])),
        (f"='{S2_NAME}'!O{s2r}", float(sr["proj_usd"])),
        (f"=C{r}-E{r}", float(sr["idle_usd"])),
        (f"=ROUND(F{r}*0.8,2)", float(sr["release_usd"])),
        (f"=F{r}-G{r}", float(sr["buffer_usd"])),
        (f"=C{r}-G{r}", float(sr["adj_budget"])),
    ])
r5_1.append([
    "合计", "消化不足释放源",
    ("=SUM(C5:C6)", float(sum((x["budget_usd"] for x in REALLOC_SRC), Decimal("0.00")))),
    ("=SUM(D5:D6)", float(sum((x["act_usd"] for x in REALLOC_SRC), Decimal("0.00")))),
    ("=SUM(E5:E6)", float(sum((x["proj_usd"] for x in REALLOC_SRC), Decimal("0.00")))),
    ("=SUM(F5:F6)", float(sum((x["idle_usd"] for x in REALLOC_SRC), Decimal("0.00")))),
    ("=SUM(G5:G6)", float(TOT_RELEASE_POOL)),
    ("=SUM(H5:H6)", float(sum((x["buffer_usd"] for x in REALLOC_SRC), Decimal("0.00")))),
    ("=SUM(I5:I6)", float(sum((x["adj_budget"] for x in REALLOC_SRC), Decimal("0.00")))),
])
write_sheet_table(ws5, 4, h5_1, r5_1,
                  widths=[10, 22, 15, 15, 17, 17, 16, 16, 17],
                  fmts={i: "#,##0.00" for i in range(3, 10)},
                  bold_last=True, formula_cache=fcache, sheet_name=S5_NAME)

ws5.cell(row=10, column=1, value="二、跨池再分配去向与D11-D14干预后全局预算平衡表（MON-09 & MON-11）").font = SECT_FONT
h5_2 = ["市场编码", "市场名称", "当前状态", "原核定预算(USD)", "跨池调拨(±USD)", "调整后预算(USD)",
        "前10日实付(USD)", "D11-D14剩余可用(USD)", "无干预预计结算(USD)", "干预后预计结算(USD)",
        "干预净变动(USD)", "D11-D14干预与再分配行动"]
r5_2 = []
for idx, rp in enumerate(REALLOC_PLAN):
    r = 12 + idx
    s2r = 5 + idx
    if rp["mkt_id"] == "MKT-DE":
        f_delta = f"=-'{S2_NAME}'!M{s2r}"
        f_post = f"=G{r}"
    elif rp["mkt_id"] in ("MKT-UK", "MKT-SH"):
        f_delta = 0.0
        f_post = f"=F{r}"
    elif rp["mkt_id"] == "MKT-US":
        f_delta = f"=G7-E12"
        f_post = f"=I{r}+E{r}"
    elif rp["mkt_id"] == "MKT-MX":
        f_delta = "=-G5"
        f_post = f"=I{r}"
    else:
        f_delta = "=-G6"
        f_post = f"=I{r}"

    delta_cell = (f_delta, float(rp["delta"])) if isinstance(f_delta, str) else 0.0
    r5_2.append([
        rp["mkt_id"], rp["mkt_name"], rp["status"],
        (f"='{S2_NAME}'!D{s2r}", float(rp["orig_budget"])),
        delta_cell,
        (f"=D{r}+E{r}", float(rp["adj_budget"])),
        (f"='{S2_NAME}'!I{s2r}", float(rp["act_usd"])),
        (f"=F{r}-G{r}", float(rp["rem_avail"])),
        (f"='{S2_NAME}'!O{s2r}", float(rp["pre_proj"])),
        (f_post, float(rp["post_proj"])),
        (f"=J{r}-I{r}", float(rp["net_change"])),
        rp["action"],
    ])
r5_2.append([
    "合计", "全球6大本地市场", "守恒平衡",
    ("=SUM(D12:D17)", float(TOT_BUDGET_USD)),
    ("=SUM(E12:E17)", 0.0),
    ("=SUM(F12:F17)", float(TOT_BUDGET_USD)),
    ("=SUM(G12:G17)", float(TOT_ACT_USD)),
    ("=SUM(H12:H17)", float(TOT_BUDGET_USD - TOT_ACT_USD)),
    ("=SUM(I12:I17)", float(TOT_PROJ_USD)),
    ("=SUM(J12:J17)", float(TOT_POST_PROJ_USD)),
    ("=SUM(K12:K17)", float(-TOT_SAVE_USD)),
    f"调拨净额=0.00，全球预算严格守恒$150,000.00；干预净降支${TOT_SAVE_USD:,.2f}",
])
write_sheet_table(ws5, 11, h5_2, r5_2,
                  widths=[10, 22, 11, 14, 15, 14, 14, 16, 16, 16, 15, 48],
                  fmts={4: "#,##0.00", 5: "#,##0.00", 6: "#,##0.00", 7: "#,##0.00", 8: "#,##0.00",
                        9: "#,##0.00", 10: "#,##0.00", 11: "#,##0.00"},
                  bold_last=True, formula_cache=fcache, sheet_name=S5_NAME)

ws5.cell(row=21, column=1, value="三、Amazon US 获配增投池（D11-D14）高毛利SKU定向投放方案").font = SECT_FONT
h5_3 = ["SKU编码", "商品名称", "补前毛利率", "定向分配权重", "调拨增投预算(USD)", "调拨增投预算(CNY)", "预期补贴ROI", "预期增量GMV(USD)", "美西FBA库存保障"]
r5_3 = []
for idx, uc in enumerate(US_CAND_ROWS):
    r = 23 + idx
    w_val = float(CANDIDATE_SKUS[idx]["share_alloc"])
    r5_3.append([
        uc["sku_id"], uc["sku_name"], float(uc["pre_gm"]), w_val,
        (f"=ROUND($E$15*D{r},2)", float(uc["alloc_usd"])) if idx < 2 else (f"=$E$15-SUM(E23:E24)", float(uc["alloc_usd"])),
        (f"=ROUND(E{r}*7.1,2)", float(uc["alloc_cny"])),
        float(uc["exp_roi"]),
        (f"=ROUND(E{r}*G{r},2)", float(uc["inc_gmv"])),
        f"美西FBA现货 {uc['inv_us']} 件",
    ])
r5_3.append([
    "合计", "US定向增投组合", "-",
    ("=SUM(D23:D25)", 1.0),
    ("=SUM(E23:E25)", float(US_ADD)),
    ("=SUM(F23:F25)", float(sum((u["alloc_cny"] for u in US_CAND_ROWS), Decimal("0.00")))),
    ("=H26/E26", float(tot_exp_inc_gmv / US_ADD)),
    ("=SUM(H23:H25)", float(tot_exp_inc_gmv)),
    "全量现货可即刻上线D11-D14补贴",
])
write_sheet_table(ws5, 22, h5_3, r5_3,
                  fmts={3: "0.0%", 4: "0.0%", 5: "#,##0.00", 6: "#,##0.00", 7: "0.00", 8: "#,##0.00"},
                  bold_last=True, formula_cache=fcache, sheet_name=S5_NAME)

# Sheet 6: 分级预警处置清单与口径说明
ws6 = wb_del.create_sheet(S6_NAME)
write_title(ws6, "分级预警处置SOP清单与MON计算口径复核索引", 8)
ws6.cell(row=3, column=1, value="一、六市场分级预警处置与责任时限表（按优先级排序）").font = SECT_FONT
de_over = abs(MKT_STAT_MAP["MKT-DE"]["bal_usd"])
SOP_ROWS = [
    ["P0-最高熔断", "MKT-DE", "Amazon DE",
     f"超支预警（累计{MKT_STAT_MAP['MKT-DE']['spend_rate']*100:.2f}%>100%，Run-Rate {MKT_STAT_MAP['MKT-DE']['proj_ratio']*100:.2f}%，含D09/D10单日超耗）",
     "2小时内", "林思琪 / 沈嘉诚",
     f"立即全量关停返校季Coupon并配置S&S互斥；D11-D14冻结为$0；由释放池调拨${de_over:,.2f}兜底覆盖已超支敞口，确保大盘总预算$150,000不破。",
     "主因NB-DB01/02纸尿裤叠加套利（占DE消耗60%）"],
    ["P1-红色限流", "MKT-UK", "Amazon UK",
     f"红色预警（累计{MKT_STAT_MAP['MKT-UK']['spend_rate']*100:.2f}%，Run-Rate {MKT_STAT_MAP['MKT-UK']['proj_ratio']*100:.2f}%>110%，含D10单日超耗）",
     "12小时内", "周子涵 / 沈嘉诚",
     f"停补低ROI的BS-300/BF-150，保留NB-DB01/02引流款并下调券面额；D11-D14日均严格控在${MKT_STAT_MAP['MKT-UK']['safe_daily']:,.2f}内保住$24,000红线。",
     "防达人带货尾波击穿总盘"],
    ["P2-黄色控速", "MKT-SH", "SH-S01 上海静安旗舰店",
     f"黄色预警（累计{MKT_STAT_MAP['MKT-SH']['spend_rate']*100:.2f}%，Run-Rate {MKT_STAT_MAP['MKT-SH']['proj_ratio']*100:.2f}%∈(103%,110%]）",
     "24小时内", "许若琳 / 王海波",
     f"核查门店会员券与商场券叠加规则；虽然前10日含双周末使计划执行指数为{MKT_STAT_MAP['MKT-SH']['pace_idx']:.3f}，仍须控D11-D14日均<=${MKT_STAT_MAP['MKT-SH']['safe_daily']:,.2f}防止冲破103%。",
     "双周末节奏校准+工作日控券"],
    ["P2-消化不足", "MKT-MX", "Mercado Libre MX",
     f"消化不足（累计{MKT_STAT_MAP['MKT-MX']['spend_rate']*100:.2f}%，Run-Rate {MKT_STAT_MAP['MKT-MX']['proj_ratio']*100:.2f}%<90%）",
     "48小时内", "赵明远 / 沈嘉诚",
     f"锁定预计闲置额80%（${REALLOC_SRC[0]['release_usd']:,.2f}）调出再分配，保留20%缓冲（${REALLOC_SRC[0]['buffer_usd']:,.2f}）；复盘Full仓资源位曝光补足。",
     "D01-D03横幅延迟导致前期欠耗"],
    ["P2-消化不足", "MKT-CD", "CD-S01 成都春熙旗舰店",
     f"消化不足（累计{MKT_STAT_MAP['MKT-CD']['spend_rate']*100:.2f}%，Run-Rate {MKT_STAT_MAP['MKT-CD']['proj_ratio']*100:.2f}%<90%）",
     "48小时内", "唐诗语 / 王海波",
     f"锁定预计闲置额80%（${REALLOC_SRC[1]['release_usd']:,.2f}）调出再分配，保留20%缓冲（${REALLOC_SRC[1]['buffer_usd']:,.2f}）；余下4日转小程序核销引流。",
     "高温客流下滑致线下核销低"],
    ["OK-增投承接", "MKT-US", "Amazon US",
     f"正常（累计{MKT_STAT_MAP['MKT-US']['spend_rate']*100:.2f}%，Run-Rate {MKT_STAT_MAP['MKT-US']['proj_ratio']*100:.2f}%∈[90%,103%]，ROI {MKT_STAT_MAP['MKT-US']['roi']:.2f}×）",
     "24小时内上线", "陈宇航 / 海外运营总监",
     f"保持原稳健补贴；获配再分配增投${US_ADD:,.2f}专项投向FM-02/BB-1000/NB-DB02，预计D11-D14新增拉动GMV ${tot_exp_inc_gmv:,.2f}。",
     "全盘ROI最高且库存充裕"],
]
write_sheet_table(ws6, 4,
                  ["优先级", "市场编码", "市场名称", "触发依据与状态", "响应SLA", "责任人/审批人", "可执行处置与再分配指令", "归因摘要"],
                  SOP_ROWS, widths=[13, 10, 22, 34, 12, 18, 52, 26])

ws6.cell(row=12, column=1, value="二、MON-01 至 MON-11 核心计算口径复核索引").font = SECT_FONT
write_sheet_table(ws6, 13, ["规则编号", "规则名称", "权威公式与阈值", "管控目的"], RULES_MON,
                  widths=[10, 24, 72, 20])

del_path = os.path.join(DEL, "2026Q3全球六市场补贴预算消耗监控日报.xlsx")
save_workbook_with_cache(wb_del, del_path, fcache)


# ============ 9. 独立磁盘回读校验（同时校验 data_only=True 缓存值与 data_only=False 公式存在性） ============
def verify_from_disk():
    w1 = openpyxl.load_workbook(os.path.join(ATT, "附件01_全球六市场补贴预算与14日计划曲线.xlsx"), data_only=True)
    w2 = openpyxl.load_workbook(os.path.join(ATT, "附件02_每日补贴消耗流水与SKU明细.xlsx"), data_only=True)
    wd_val = openpyxl.load_workbook(del_path, data_only=True)
    wd_frm = openpyxl.load_workbook(del_path, data_only=False)

    # 1. 验证附件01与附件02原始记录行数与总和
    m_rows = list(w1["市场预算基准"].iter_rows(min_row=4, max_row=9, values_only=True))
    assert len(m_rows) == 6
    assert d2(sum(x[4] for x in m_rows)) == TOT_BUDGET_USD

    p_rows = list(w1["14日计划明细_84条"].iter_rows(min_row=4, max_row=87, values_only=True))
    assert len(p_rows) == 84

    tx_rows = list(w2["每日消耗台账_60条"].iter_rows(min_row=4, max_row=63, values_only=True))
    assert len(tx_rows) == 60

    sk_rows = list(w2["分SKU消耗分布_36条"].iter_rows(min_row=4, max_row=39, values_only=True))
    assert len(sk_rows) == 36
    assert d2(sum(x[7] for x in sk_rows)) == TOT_ACT_USD

    # 2. 从附件02逐条重算每市场USD并核对交付物Sheet2与Sheet3
    recomp_usd = defaultdict(Decimal)
    for tx in tx_rows:
        recomp_usd[tx[3]] += to_usd(tx[6], tx[5])
    assert d2(sum(recomp_usd.values())) == TOT_ACT_USD

    s2_val = list(wd_val[S2_NAME].iter_rows(min_row=5, max_row=10, values_only=True))
    s2_frm = list(wd_frm[S2_NAME].iter_rows(min_row=5, max_row=10, values_only=True))
    for rv, rf in zip(s2_val, s2_frm):
        mid = rv[0]
        assert d2(rv[8]) == recomp_usd[mid], f"{mid} act_usd mismatch: {rv[8]} vs {recomp_usd[mid]}"
        assert str(rf[8]).startswith("=SUMIF("), f"{mid} act_usd not formula: {rf[8]}"
        assert str(rf[14]).startswith("=ROUND("), f"{mid} proj_usd not formula: {rf[14]}"
        assert str(rf[18]).startswith("=IF("), f"{mid} status not formula: {rf[18]}"

    # 3. 核对Sheet5再分配平衡守恒
    s5_tot = list(wd_val[S5_NAME].iter_rows(min_row=18, max_row=18, values_only=True))[0]
    assert d2(s5_tot[4]) == Decimal("0.00")
    assert d2(s5_tot[5]) == TOT_BUDGET_USD
    assert d2(s5_tot[9]) == TOT_POST_PROJ_USD


verify_from_disk()


# ============ 10. 输出 stats.json ============
stats = {
    "scenario": {
        "brand": BRAND,
        "campaign_id": CAMPAIGN_ID,
        "campaign_name": CAMPAIGN_NAME,
        "window": f"{START_DATE.isoformat()}~{END_DATE.isoformat()}",
        "asof": ASOF_DATE.isoformat(),
        "total_days": TOTAL_DAYS,
        "elapsed_days": ELAPSED_DAYS,
        "remaining_days": REM_DAYS,
        "fx_usd_cny": float(FX_USD_CNY),
        "fx_eur_cny": float(FX_EUR_CNY),
        "fx_mxn_cny": float(FX_MXN_CNY),
        "markets_count": len(MARKETS),
        "ledger_rows": len(LEDGER_ROWS),
        "plan_rows": len(PLAN_ROWS),
        "sku_mkt_rows": len(SKU_MKT_ROWS),
    },
    "global": {
        "budget_usd": f2(TOT_BUDGET_USD),
        "budget_cny": f2(TOT_BUDGET_CNY),
        "plan10_usd": f2(TOT_PLAN10_USD),
        "plan10_pct": round(float(TOT_PLAN10_USD / TOT_BUDGET_USD * 100), 2),
        "act10_usd": f2(TOT_ACT_USD),
        "act10_cny": f2(TOT_ACT_CNY),
        "spend_rate_pct": round(float(TOT_ACT_USD / TOT_BUDGET_USD * 100), 2),
        "pace_index": round(float(TOT_ACT_USD / TOT_PLAN10_USD), 4),
        "balance_usd": f2(TOT_BAL_USD),
        "balance_cny": f2(usd_to_cny(TOT_BAL_USD)),
        "pre_proj_usd": f2(TOT_PROJ_USD),
        "pre_proj_cny": f2(usd_to_cny(TOT_PROJ_USD)),
        "pre_proj_ratio_pct": round(float(TOT_PROJ_USD / TOT_BUDGET_USD * 100), 2),
        "pre_proj_var_usd": f2(TOT_PROJ_VAR),
        "spike_count": TOT_SPIKES,
        "co_share_usd": f2(TOT_CO_USD),
        "gmv_usd": f2(TOT_GMV_USD),
        "global_roi": round(float(TOT_GMV_USD / TOT_ACT_USD), 2),
        "orders": TOT_ORDERS,
        "release_pool_usd": f2(TOT_RELEASE_POOL),
        "release_pool_cny": f2(usd_to_cny(TOT_RELEASE_POOL)),
        "de_cover_usd": f2(DE_COVER),
        "us_add_usd": f2(US_ADD),
        "us_add_cny": f2(usd_to_cny(US_ADD)),
        "post_proj_usd": f2(TOT_POST_PROJ_USD),
        "post_proj_cny": f2(usd_to_cny(TOT_POST_PROJ_USD)),
        "post_save_usd": f2(TOT_SAVE_USD),
        "post_save_cny": f2(usd_to_cny(TOT_SAVE_USD)),
        "us_exp_inc_gmv_usd": f2(tot_exp_inc_gmv),
    },
    "status_counts": {st: sum(1 for s in MKT_STATS if s["status"] == st) for st in status_list},
    "markets": [
        {
            "mkt_id": s["mkt_id"],
            "mkt_name": s["mkt_name"],
            "currency": s["currency"],
            "owner": s["owner"],
            "budget_usd": f2(s["budget_usd"]),
            "budget_cny": f2(s["budget_cny"]),
            "plan10_usd": f2(s["plan_10_usd"]),
            "plan_prog_pct": round(float(s["plan_prog"] * 100), 2),
            "act_orig": f2(s["act_orig"]),
            "act_usd": f2(s["act_usd"]),
            "act_cny": f2(s["act_cny"]),
            "spend_rate_pct": round(float(s["spend_rate"] * 100), 2),
            "pace_index": round(float(s["pace_idx"]), 4),
            "balance_usd": f2(s["bal_usd"]),
            "daily_rr_usd": f2(s["daily_rr"]),
            "proj_usd": f2(s["proj_usd"]),
            "proj_cny": f2(usd_to_cny(s["proj_usd"])),
            "proj_ratio_pct": round(float(s["proj_ratio"] * 100), 2),
            "proj_var_usd": f2(s["proj_var"]),
            "spike_cnt": s["spike_cnt"],
            "spike_days": s["spike_days"],
            "status": s["status"],
            "safe_daily_usd": f2(s["safe_daily"]),
            "co_usd": f2(s["co_usd"]),
            "gmv_usd": f2(s["gmv_usd"]),
            "orders": s["orders"],
            "roi": round(float(s["roi"]), 2),
        }
        for s in MKT_STATS
    ],
    "spikes": [
        {
            "tx_id": r["tx_id"],
            "date": r["date"],
            "day_code": r["day_code"],
            "mkt_id": r["mkt_id"],
            "mkt_name": r["mkt_name"],
            "plan_usd": f2(r["plan_usd"]),
            "thresh_150_usd": f2(r["plan_usd"] * Decimal("1.50")),
            "act_usd": f2(r["act_usd"]),
            "day_pace_pct": round(float(r["day_pace"] * 100), 2),
            "over_plan_usd": f2(r["act_usd"] - r["plan_usd"]),
        }
        for r in LEDGER_ROWS if r["is_spike"]
    ],
    "skus": [
        {
            "sku_id": g["sku_id"],
            "sku_name": g["sku_name"],
            "category": g["category"],
            "pre_gm_pct": round(float(g["pre_gm"] * 100), 1),
            "act_usd": f2(g["act_usd"]),
            "share_pct": round(float(g["share"] * 100), 2),
            "orders": g["orders"],
            "sub_per_ord_usd": f2(g["sub_per_ord"]),
            "gmv_usd": f2(g["gmv_usd"]),
            "roi": round(float(g["roi"]), 2),
            "post_gm_pct": round(float(g["post_gm"] * 100), 2),
            "de_usd": f2(g["de_usd"]),
        }
        for g in SKU_GLOBAL
    ],
    "reallocation_sources": [
        {
            "mkt_id": r["mkt_id"],
            "mkt_name": r["mkt_name"],
            "budget_usd": f2(r["budget_usd"]),
            "proj_usd": f2(r["proj_usd"]),
            "idle_usd": f2(r["idle_usd"]),
            "release_usd": f2(r["release_usd"]),
            "buffer_usd": f2(r["buffer_usd"]),
            "adj_budget": f2(r["adj_budget"]),
        }
        for r in REALLOC_SRC
    ],
    "reallocation_plan": [
        {
            "mkt_id": r["mkt_id"],
            "mkt_name": r["mkt_name"],
            "orig_budget": f2(r["orig_budget"]),
            "delta_usd": f2(r["delta"]),
            "adj_budget": f2(r["adj_budget"]),
            "rem_avail_usd": f2(r["rem_avail"]),
            "pre_proj_usd": f2(r["pre_proj"]),
            "post_proj_usd": f2(r["post_proj"]),
            "net_change_usd": f2(r["net_change"]),
        }
        for r in REALLOC_PLAN
    ],
    "us_expansion_skus": [
        {
            "sku_id": u["sku_id"],
            "sku_name": u["sku_name"],
            "alloc_usd": f2(u["alloc_usd"]),
            "alloc_cny": f2(u["alloc_cny"]),
            "exp_roi": float(u["exp_roi"]),
            "inc_gmv_usd": f2(u["inc_gmv"]),
            "inv_us": u["inv_us"],
        }
        for u in US_CAND_ROWS
    ],
}

with open(os.path.join(TMP, "stats.json"), "w", encoding="utf-8") as f:
    json.dump(stats, f, ensure_ascii=False, indent=1)

print("Generated attachments:", sorted(os.listdir(ATT)))
print("Generated deliverables:", sorted(os.listdir(DEL)))
print("Global summary:", json.dumps(stats["global"], ensure_ascii=False))
for m in stats["markets"]:
    print(f"  {m['mkt_id']} ({m['currency']}): bud=${m['budget_usd']:,.2f}, act=${m['act_usd']:,.2f} ({m['spend_rate_pct']}%), proj=${m['proj_usd']:,.2f} ({m['proj_ratio_pct']}%), status={m['status']}, spikes={m['spike_cnt']}")
