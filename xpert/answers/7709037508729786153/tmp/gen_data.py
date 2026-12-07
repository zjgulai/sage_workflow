#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037508729786153 零售数据治理工作流 > 追踪数据血缘关系（P1，meta_hit=true）
场景：FY2025 年终财报编制季。棉朵BloomBaby对合并报表关键指标 GMV/营业收入/毛利/退货率
      做字段级血缘核查，定位口径断点，并裁决财务域×业务域双口径冲突判例。
产出：attachments/ 5份xlsx + deliverables/ 1份含真实Excel公式与OOXML缓存值的xlsx + tmp/stats.json。
"""
import json
import os
import sys
import zipfile
import xml.etree.ElementTree as ET
from collections import Counter
from decimal import Decimal, ROUND_HALF_UP

ROOT = os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", ".."))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from xlsx_common import HDR_FILL, HDR_FONT, TITLE_FONT, autowidth, write_title

TID = "7709037508729786153"
BASE = os.path.join(ROOT, "answers", TID)
ATT = os.path.join(BASE, "attachments")
DEL = os.path.join(BASE, "deliverables")
TMP = os.path.join(BASE, "tmp")
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ASOF = "2026-01-20"
PERIOD = "FY2025（2025-01-01~2025-12-31）"
CLOSE_DEADLINE = "2026-01-31"

NOTE_FONT = Font(italic=True, size=9, color="595959")
TOTAL_FILL = PatternFill("solid", fgColor="F2F2F2")
OK_FILL = PatternFill("solid", fgColor="E2EFDA")
ALERT_FILL = PatternFill("solid", fgColor="FCE4D6")
WARN_FILL = PatternFill("solid", fgColor="FFF2CC")
THIN_BORDER = Border(
    left=Side(style="thin", color="D9D9D9"),
    right=Side(style="thin", color="D9D9D9"),
    top=Side(style="thin", color="D9D9D9"),
    bottom=Side(style="thin", color="D9D9D9"),
)
WRAP_CENTER = Alignment(wrap_text=True, vertical="center")
WRAP_LEFT = Alignment(wrap_text=True, vertical="top")


def dec(val):
    return Decimal(str(val))


def r2(val):
    return float(dec(val).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))


def r4(val):
    return float(dec(val).quantize(Decimal("0.0001"), rounding=ROUND_HALF_UP))


def r6(val):
    return float(dec(val).quantize(Decimal("0.000001"), rounding=ROUND_HALF_UP))


def money(val):
    return r2(val)


def write_table(ws, title, headers, rows, widths=None, notes=None, fmts=None,
                formula_cache=None, sheet_name=None, freeze=True):
    """统一写标题、说明、表头与数据。公式单元格用 (formula, cached_value) 传入。"""
    ncol = len(headers)
    write_title(ws, title, ncol)
    row = 2
    if notes:
        for note in notes:
            c = ws.cell(row=row, column=1, value=note)
            c.font = NOTE_FONT
            c.alignment = WRAP_LEFT
            ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=ncol)
            row += 1
    row += 1
    header_row = row
    for c_idx, h in enumerate(headers, 1):
        cell = ws.cell(row=header_row, column=c_idx, value=h)
        cell.font = HDR_FONT
        cell.fill = HDR_FILL
        cell.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
        cell.border = THIN_BORDER
    ws.row_dimensions[header_row].height = 30
    for r_off, row_vals in enumerate(rows, 1):
        xr = header_row + r_off
        for c_idx, val in enumerate(row_vals, 1):
            if isinstance(val, tuple) and len(val) == 2 and isinstance(val[0], str) and val[0].startswith("="):
                formula, cached = val
                cell = ws.cell(row=xr, column=c_idx, value=formula)
                if formula_cache is not None and sheet_name is not None:
                    formula_cache[(sheet_name, f"{get_column_letter(c_idx)}{xr}")] = cached
            else:
                cell = ws.cell(row=xr, column=c_idx, value=val)
            cell.border = THIN_BORDER
            cell.alignment = WRAP_CENTER
            if fmts and c_idx in fmts:
                cell.number_format = fmts[c_idx]
                cell.alignment = Alignment(wrap_text=True, vertical="center", horizontal="right")
    if widths:
        autowidth(ws, widths)
    if freeze:
        ws.freeze_panes = ws.cell(header_row + 1, 1).coordinate
    for rr in ws.iter_rows(min_row=header_row):
        for c in rr:
            if c.value is not None:
                c.alignment = Alignment(wrap_text=True, vertical="center",
                                        horizontal="right" if fmts and c.column in fmts else "left")
    return header_row


def save_workbook_with_cache(wb, path, formula_cache):
    """保存openpyxl工作簿并将formula_cache写入OOXML <v>节点，确保data_only=True/False双通。"""
    wb.save(path)
    if not formula_cache:
        return
    ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    r_ns = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    ET.register_namespace("", ns)
    with zipfile.ZipFile(path, "r") as zin:
        files = {name: zin.read(name) for name in zin.namelist()}
    wb_root = ET.fromstring(files["xl/workbook.xml"])
    rels_root = ET.fromstring(files["xl/_rels/workbook.xml.rels"])
    rid_to_target = {}
    for rel in rels_root:
        tgt = rel.attrib["Target"].lstrip("/")
        rid_to_target[rel.attrib["Id"]] = tgt if tgt.startswith("xl/") else "xl/" + tgt
    sheet_to_xml = {}
    for s_el in wb_root.iter(f"{{{ns}}}sheet"):
        sheet_to_xml[s_el.attrib["name"]] = rid_to_target[s_el.attrib[f"{{{r_ns}}}id"]]
    by_xml = {}
    for (sname, coord), cval in formula_cache.items():
        by_xml.setdefault(sheet_to_xml[sname], {})[coord] = cval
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


# ============ 1. 维度与FY2025月度经营/财务底稿 ============
CHANNELS = [
    {"cid": "C01", "name": "天猫旗舰", "entity": "棉朵（上海）母婴科技有限公司", "ccy": "CNY", "base": 980000, "aov": 158,
     "commission": 0.045, "tax": 0.115, "cancel": 0.012, "ret_cnt": 0.045, "ret_amt": 0.041, "rebate": 0.015,
     "cogs": 0.430, "freight": 0.035, "provision": 0.008, "fulfillment": 0.085, "icprofit": 0.000},
    {"cid": "C02", "name": "京东自营", "entity": "棉朵（上海）母婴科技有限公司", "ccy": "CNY", "base": 680000, "aov": 172,
     "commission": 0.055, "tax": 0.115, "cancel": 0.009, "ret_cnt": 0.038, "ret_amt": 0.034, "rebate": 0.012,
     "cogs": 0.450, "freight": 0.032, "provision": 0.007, "fulfillment": 0.075, "icprofit": 0.000},
    {"cid": "C03", "name": "抖音电商", "entity": "棉朵（上海）母婴科技有限公司", "ccy": "CNY", "base": 560000, "aov": 126,
     "commission": 0.065, "tax": 0.115, "cancel": 0.015, "ret_cnt": 0.058, "ret_amt": 0.052, "rebate": 0.018,
     "cogs": 0.420, "freight": 0.033, "provision": 0.009, "fulfillment": 0.092, "icprofit": 0.000},
    {"cid": "C04", "name": "Amazon US", "entity": "BloomBaby US Inc.", "ccy": "USD", "base": 145000, "aov": 31,
     "commission": 0.150, "tax": 0.000, "cancel": 0.011, "ret_cnt": 0.052, "ret_amt": 0.048, "rebate": 0.010,
     "cogs": 0.460, "freight": 0.045, "provision": 0.010, "fulfillment": 0.130, "icprofit": 0.006},
    {"cid": "C05", "name": "Shopify独立站", "entity": "BloomBaby US Inc.", "ccy": "USD", "base": 76000, "aov": 34,
     "commission": 0.032, "tax": 0.025, "cancel": 0.008, "ret_cnt": 0.035, "ret_amt": 0.031, "rebate": 0.012,
     "cogs": 0.440, "freight": 0.040, "provision": 0.008, "fulfillment": 0.105, "icprofit": 0.000},
    {"cid": "C06", "name": "TikTok Shop UK", "entity": "BloomBaby UK Ltd.", "ccy": "GBP", "base": 62000, "aov": 28,
     "commission": 0.080, "tax": 0.1667, "cancel": 0.014, "ret_cnt": 0.061, "ret_amt": 0.055, "rebate": 0.016,
     "cogs": 0.410, "freight": 0.038, "provision": 0.009, "fulfillment": 0.110, "icprofit": 0.004},
]
CH = {c["cid"]: c for c in CHANNELS}
SEASON = [0.88, 0.82, 0.92, 0.95, 1.00, 1.04, 0.96, 0.98, 1.03, 1.10, 1.28, 1.18]
FX_FIN = {
    "CNY": [1.0] * 12,
    "USD": [7.08, 7.06, 7.07, 7.09, 7.11, 7.13, 7.15, 7.14, 7.12, 7.10, 7.09, 7.11],
    "GBP": [8.98, 8.96, 9.01, 9.04, 9.06, 9.10, 9.12, 9.08, 9.05, 9.02, 9.00, 9.07],
}


def fx_biz_rate(ccy, month, cidx):
    if ccy == "CNY":
        return 1.0
    delta = ((month + cidx) % 3 - 1) * 0.004
    return r4(FX_FIN[ccy][month - 1] + delta)


MONTHLY = []
for ci, ch in enumerate(CHANNELS):
    for month in range(1, 13):
        season = SEASON[month - 1]
        trend = 1 + 0.005 * (month - 1)
        noise = 1 + ((((ci + 1) * 7 + month * 3) % 9) - 4) * 0.003
        gmv = r2(ch["base"] * season * trend * noise)
        aov = ch["aov"] * (1 + ((month + ci) % 5 - 2) * 0.006)
        orders = max(1, int(round(gmv / aov)))
        # TikTok UK在圣诞/年末大促后出现退货高峰；该峰值为缺口量化提供业务依据。
        ret_cnt_rate = ch["ret_cnt"] * (1.45 if ch["cid"] == "C06" and month == 12 else 1.0)
        ret_amt_rate = ch["ret_amt"] * (1.35 if ch["cid"] == "C06" and month == 12 else 1.0)
        ret_orders = max(1, int(round(orders * ret_cnt_rate)))
        fx_b = fx_biz_rate(ch["ccy"], month, ci)
        fx_f = FX_FIN[ch["ccy"]][month - 1]
        row = {
            "period": f"2025-{month:02d}", "month": month, "channel_id": ch["cid"], "channel": ch["name"],
            "entity": ch["entity"], "currency": ch["ccy"], "fx_biz": fx_b, "fx_fin": fx_f,
            "paid_orders": orders, "return_orders": ret_orders,
            "gmv": gmv,
            "cancelled": r2(gmv * ch["cancel"]),
            "tax": r2(gmv * ch["tax"]),
            "refund": r2(gmv * ret_amt_rate),
            "return_accrual": r2(gmv * ret_amt_rate * 1.12),
            "rebate": r2(gmv * ch["rebate"]),
            "commission": r2(gmv * ch["commission"]),
            "std_cost": r2(gmv * ch["cogs"]),
            "freight": r2(gmv * ch["freight"]),
            "provision": r2(gmv * ch["provision"]),
            "fulfillment": r2(gmv * ch["fulfillment"]),
            "icprofit": r2(gmv * ch["icprofit"]),
            "source_note": "平台/ERP月度快照，金额为本币",
        }
        row["gmv_biz_cny"] = r2(row["gmv"] * fx_b)
        row["fin_revenue_cny"] = r2((row["gmv"] - row["cancelled"] - row["tax"] - row["return_accrual"] - row["rebate"]) * fx_f)
        row["biz_revenue_cny"] = r2((row["gmv"] - row["refund"] - row["commission"] - row["rebate"]) * fx_b)
        row["fin_cogs_cny"] = r2((row["std_cost"] + row["freight"] + row["provision"] - row["icprofit"]) * fx_f)
        row["fin_gp_cny"] = r2(row["fin_revenue_cny"] - row["fin_cogs_cny"])
        row["biz_contrib_cny"] = r2(row["biz_revenue_cny"] - (row["std_cost"] + row["fulfillment"]) * fx_b)
        row["return_rate_cnt"] = r6(row["return_orders"] / row["paid_orders"])
        row["return_rate_amt"] = r6(row["refund"] / row["gmv"])
        row["fx_delta_cny"] = r2(row["gmv"] * (fx_b - fx_f))
        MONTHLY.append(row)
assert len(MONTHLY) == 72


def sum_rows(rows, key):
    return r2(sum(r[key] for r in rows))


def conv_sum(rows, key, rate_key="fx_fin"):
    return r2(sum(r2(r[key] * r[rate_key]) for r in rows))


# 渠道年度聚合。所有金额均为CNY，均由月度本币×汇率重算。
AGG = {}
for ch in CHANNELS:
    rows = [r for r in MONTHLY if r["channel_id"] == ch["cid"]]
    rev = sum_rows(rows, "fin_revenue_cny")
    gp = sum_rows(rows, "fin_gp_cny")
    paid = sum(r["paid_orders"] for r in rows)
    retn = sum(r["return_orders"] for r in rows)
    AGG[ch["cid"]] = {
        "gmv": sum_rows(rows, "gmv_biz_cny"),
        "revenue": rev,
        "biz_revenue": sum_rows(rows, "biz_revenue_cny"),
        "cogs": sum_rows(rows, "fin_cogs_cny"),
        "gp": gp,
        "margin": r6(gp / rev),
        "paid_orders": paid,
        "return_orders": retn,
        "ret_rate": r6(retn / paid),
        "ret_amt_rate": r6(sum(r["refund"] for r in rows) / sum(r["gmv"] for r in rows)),
        "fx_delta": sum_rows(rows, "fx_delta_cny"),
    }

TOTAL = {
    "gmv": r2(sum(v["gmv"] for v in AGG.values())),
    "revenue": r2(sum(v["revenue"] for v in AGG.values())),
    "biz_revenue": r2(sum(v["biz_revenue"] for v in AGG.values())),
    "cogs": r2(sum(v["cogs"] for v in AGG.values())),
    "gp": r2(sum(v["gp"] for v in AGG.values())),
    "paid_orders": sum(v["paid_orders"] for v in AGG.values()),
    "return_orders": sum(v["return_orders"] for v in AGG.values()),
}
TOTAL["margin"] = r6(TOTAL["gp"] / TOTAL["revenue"])
TOTAL["ret_rate"] = r6(TOTAL["return_orders"] / TOTAL["paid_orders"])

# 当前合并报表输出快照：数值错误与血缘状态分离。未登记链数值可能正确但不可追溯。
CURRENT = {}
OUTPUT_NOTE = {}
for ch in CHANNELS:
    cid = ch["cid"]
    a = AGG[cid]
    for metric in ("GMV", "REV", "GP", "RET"):
        key = (metric, cid)
        CURRENT[key] = {"GMV": a["gmv"], "REV": a["revenue"], "GP": a["gp"], "RET": a["ret_rate"]}[metric]
        OUTPUT_NOTE[key] = "与权威复算一致"

rows_c02 = [r for r in MONTHLY if r["channel_id"] == "C02"]
rows_c04 = [r for r in MONTHLY if r["channel_id"] == "C04"]
rows_c06 = [r for r in MONTHLY if r["channel_id"] == "C06"]
rows_c01 = [r for r in MONTHLY if r["channel_id"] == "C01"]
rows_c03 = [r for r in MONTHLY if r["channel_id"] == "C03"]

cancel_tax_c02 = r2(sum(r2((r["cancelled"] + r["tax"]) * r["fx_fin"]) for r in rows_c02))
dec_gmv_c04 = r2(sum(r["gmv_biz_cny"] for r in rows_c04 if r["month"] == 12))
commission_c01 = conv_sum(rows_c01, "commission")
dec_rev_c06 = sum_rows([r for r in rows_c06 if r["month"] == 12], "fin_revenue_cny")
missing_cutoff_c06 = r2(dec_rev_c06 * 0.22)
freight_c02 = conv_sum(rows_c02, "freight")
cost_bridge_c04 = r2(sum(r2((r["freight"] + r["provision"] - r["icprofit"]) * r["fx_fin"]) for r in rows_c04))
rows_c06_jan_nov = [r for r in rows_c06 if r["month"] <= 11]
ret_c06_jan_nov = r6(sum(r["return_orders"] for r in rows_c06_jan_nov) / sum(r["paid_orders"] for r in rows_c06_jan_nov))

CURRENT[("GMV", "C02")] = r2(AGG["C02"]["gmv"] - cancel_tax_c02)
OUTPUT_NOTE[("GMV", "C02")] = "误用财务总销售口径，扣除了取消订单与价内税"
CURRENT[("GMV", "C04")] = r2(AGG["C04"]["gmv"] - dec_gmv_c04)
OUTPUT_NOTE[("GMV", "C04")] = "2025-12 Amazon GMV汇总分区缺失，当前输出仅覆盖1~11月"
CURRENT[("REV", "C01")] = r2(AGG["C01"]["revenue"] - commission_c01)
OUTPUT_NOTE[("REV", "C01")] = "误用渠道净结算口径，平台佣金被净额扣减"
CURRENT[("REV", "C06")] = r2(AGG["C06"]["revenue"] - missing_cutoff_c06)
OUTPUT_NOTE[("REV", "C06")] = "UK GL 12月期末截止性调整批次缺失，应计收入调整未入账"
CURRENT[("GP", "C02")] = r2(AGG["C02"]["gp"] + freight_c02)
OUTPUT_NOTE[("GP", "C02")] = "入库运费分摊字段失效导致成本少计、毛利高估"
CURRENT[("GP", "C04")] = r2(AGG["C04"]["gp"] + cost_bridge_c04)
OUTPUT_NOTE[("GP", "C04")] = "误用业务标准成本，未含入库运费/存货跌价/内部利润抵销"
CURRENT[("RET", "C03")] = r6(AGG["C03"]["ret_rate"] * 0.72)
OUTPUT_NOTE[("RET", "C03")] = "平台v3字段更名后旧映射仅捕获部分售后单"
CURRENT[("RET", "C06")] = ret_c06_jan_nov
OUTPUT_NOTE[("RET", "C06")] = "TikTok UK退货API停用于12月末，当前输出停留在1~11月"

# 双口径冲突量化影响。
cal01_impact = commission_c01
cal02_impact = cancel_tax_c02
cal03_impact = cost_bridge_c04
cal04_cnt_rate = TOTAL["ret_rate"]
cal04_amt_rate = r6(sum(r["refund"] for r in MONTHLY) / sum(r["gmv"] for r in MONTHLY))
cal04_spread_pp = r6(abs(cal04_amt_rate - cal04_cnt_rate) * 100)
cal05_impact = abs(AGG["C06"]["fx_delta"])
cal06_impact = r2(sum(r2(r["icprofit"] * r["fx_fin"]) for r in MONTHLY if r["channel_id"] in ("C04", "C06")))

# ============ 2. 数据资产、作业与字段级映射 ============
ORDER_SRC = {"C01": "SRC-OMS-DOM", "C02": "SRC-OMS-DOM", "C03": "SRC-OMS-DOM", "C04": "SRC-OMS-AMZ", "C05": "SRC-OMS-SHP", "C06": "SRC-OMS-TTS"}
RMA_SRC = {"C01": "SRC-RMA-DOM", "C02": "SRC-RMA-DOM", "C03": "SRC-RMA-DOM", "C04": "SRC-RMA-AMZ", "C05": "SRC-RMA-SHP", "C06": "SRC-RMA-TTS"}
GL_SRC = {"C01": "SRC-ERPGL-CN", "C02": "SRC-ERPGL-CN", "C03": "SRC-ERPGL-CN", "C04": "SRC-ERPGL-US", "C05": "SRC-ERPGL-US", "C06": "SRC-ERPGL-UK"}
COST_SRC = {"C01": "SRC-COST-CN", "C02": "SRC-COST-CN", "C03": "SRC-COST-CN", "C04": "SRC-COST-US", "C05": "SRC-COST-US", "C06": "SRC-COST-UK"}
GMV_FIELD = {"C01": "pay_amt", "C02": "order_total", "C03": "pay_price", "C04": "item_price_total", "C05": "total_price", "C06": "order_gross_amount"}
RET_FIELD = {"C01": "refund_order_cnt", "C02": "return_order_num", "C03": "aftersale_order_cnt", "C04": "return_order_count", "C05": "refund_line_count", "C06": "returned_orders"}
METRIC_LABEL = {"GMV": "GMV", "REV": "营业收入", "GP": "毛利", "RET": "退货率"}
METRIC_TARGET = {"GMV": "consolidated_gmv", "REV": "consolidated_revenue", "GP": "consolidated_gross_profit", "RET": "consolidated_return_rate"}
METRIC_REPORT = {"GMV": "RPT-MGMT-DASH", "REV": "RPT-CONSOL-FIN", "GP": "RPT-CONSOL-FIN", "RET": "RPT-MGMT-DASH"}


def chain_id(metric, cid):
    return f"LIN-{metric}-{cid}"


ASSETS = []


def add_asset(aid, name, domain, layer, system, status, owner, fields, note):
    ASSETS.append({"id": aid, "name": name, "domain": domain, "layer": layer, "system": system,
                   "status": status, "owner": owner, "fields": fields, "note": note})


for aid, name, sysname, fields in [
    ("SRC-OMS-DOM", "国内平台订单中心", "订单/支付/取消明细", "order_id,paid_at,channel,pay_amt,order_status"),
    ("SRC-OMS-AMZ", "Amazon订单接口", "Amazon SP-API订单", "order_id,purchase_date,item_price_total,order_status"),
    ("SRC-OMS-SHP", "Shopify订单接口", "独立站订单", "order_id,processed_at,total_price,financial_status"),
    ("SRC-OMS-TTS", "TikTok Shop UK订单接口", "UK订单", "order_id,paid_time,order_gross_amount,status"),
]:
    add_asset(aid, name, "业务域", "源", sysname, "在用", "渠道运营数据组", fields, "订单事实源")
for aid, name, sysname, fields in [
    ("SRC-RMA-DOM", "国内售后退货中心", "退货中心", "return_id,order_id,refund_order_cnt,refund_amt"),
    ("SRC-RMA-AMZ", "Amazon退货接口", "Amazon SP-API Returns", "return_id,order_id,return_order_count,refund_amount"),
    ("SRC-RMA-SHP", "Shopify退款接口", "Shopify Admin API", "refund_id,order_id,refund_line_count,amount"),
    ("SRC-RMA-TTS", "TikTok UK退货接口", "TikTok Returns API v1", "return_id,order_id,returned_orders,refund_amount"),
]:
    add_asset(aid, name, "业务域", "源", sysname, "在用", "售后数据组", fields, "退货事实源")
for aid, name, ent in [("SRC-ERPGL-CN", "中国ERP总账", "棉朵上海"), ("SRC-ERPGL-US", "美国ERP总账", "BloomBaby US"), ("SRC-ERPGL-UK", "英国ERP总账", "BloomBaby UK")]:
    add_asset(aid, name, "财务域", "源", ent, "在用", "财务共享中心", "voucher_no,posting_date,account,net_sales_amt,entity", "财务收入总账")
for aid, name, ent in [("SRC-COST-CN", "中国ERP存货成本", "棉朵上海"), ("SRC-COST-US", "美国ERP存货成本", "BloomBaby US"), ("SRC-COST-UK", "英国ERP存货成本", "BloomBaby UK")]:
    add_asset(aid, name, "财务域", "源", ent, "在用", "成本会计组", "sku,std_cost,inbound_freight_alloc,inventory_provision,posting_date", "财务成本源")
for aid, name in [("SRC-SETTLE-DOM", "国内渠道结算单"), ("SRC-SETTLE-AMZ", "Amazon结算单"), ("SRC-SETTLE-SHP", "Shopify支付结算"), ("SRC-SETTLE-TTS", "TikTok UK结算单")]:
    add_asset(aid, name, "业务域", "源", "渠道结算系统", "在用", "渠道财务组", "settle_id,period,gross_settle,commission,net_settle", "业务净结算证据")
add_asset("SRC-FX", "汇率参数表", "共享域", "源", "财务主数据", "在用", "财务共享中心", "month,currency,avg_rate,closing_rate", "财务月均汇率与业务加权汇率")
add_asset("SRC-ELIM", "内部交易抵销登记", "财务域", "源", "合并报表系统", "在用", "合并报表组", "entity_pair,period,internal_sales,unrealized_profit", "合并抵销依据")
add_asset("SRC-MANUAL-ADJ", "期末人工调整底稿", "财务域", "源", "共享盘Excel", "未登记", "合并报表组", "adjust_id,period,amount,reason,preparer", "未纳入血缘登记的临时底稿")
for aid, name in [("ODS-ORDER", "ODS订单明细"), ("ODS-RETURN", "ODS退货明细"), ("ODS-GL", "ODS总账凭证"), ("ODS-COST", "ODS成本明细"), ("ODS-SETTLE", "ODS渠道结算"), ("ODS-FX", "ODS汇率"), ("ODS-ELIM", "ODS内部交易")]:
    add_asset(aid, name, "共享域", "ODS", "数据中台", "在用", "数据平台组", "source_ref,channel,entity,period,raw_payload", "贴源层")
for aid, name, fields in [
    ("DWD-ORDER-FACT", "订单事实表", "dt,channel,entity,paid_orders,order_gmv,cancelled_amt,tax_amt"),
    ("DWD-RETURN-FACT", "退货事实表", "dt,channel,entity,paid_orders,return_orders,refund_amt"),
    ("DWD-REVENUE-FACT", "收入事实表", "period,entity,channel,fin_revenue,return_accrual,rebate"),
    ("DWD-COST-FACT", "成本事实表", "period,entity,channel,std_cost,inbound_freight,inventory_provision,unrealized_profit_elim"),
    ("DWD-FX-BRIDGE", "汇率桥接表", "period,currency,fx_biz,fx_fin,fx_delta"),
]:
    add_asset(aid, name, "共享域", "DWD", "数据中台", "在用", "数据平台组", fields, "治理明细层")
for aid, name, fields in [
    ("DWS-BIZ-METRIC", "业务指标月度汇总", "period,channel,gmv,paid_orders,return_orders,return_rate"),
    ("DWS-FIN-METRIC", "财务指标月度汇总", "period,entity,channel,revenue,cogs,gross_profit,margin"),
    ("DWS-CONSOL-WP", "合并报表工作底稿", "period,entity,channel,metric,value,elimination,adjustment"),
]:
    add_asset(aid, name, "共享域", "DWS", "数据中台", "在用", "数据平台组", fields, "指标汇总层")
add_asset("RPT-CONSOL-FIN", "FY2025合并财务报表", "财务域", "RPT", "合并报表系统", "在用", "合并报表组", "consolidated_revenue,consolidated_gross_profit,gross_margin", "法定合并输出")
add_asset("RPT-MGMT-DASH", "年终经营合并驾驶舱", "业务域", "RPT", "BI平台", "在用", "经营分析组", "consolidated_gmv,consolidated_return_rate", "管理层披露输出")

# 24条作业：21正常、1部分失败、1失败、1停用。
JOBS = []


def add_job(jid, name, src, tgt, sched, status, owner, note):
    JOBS.append({"id": jid, "name": name, "src": src, "tgt": tgt, "sched": sched, "status": status,
                 "owner": owner, "last_change": "2025-12-31", "note": note})


for suffix, src, note in [("DOM", "SRC-OMS-DOM", "国内三平台统一接入"), ("AMZ", "SRC-OMS-AMZ", "Amazon订单接入"), ("SHP", "SRC-OMS-SHP", "Shopify订单接入"), ("TTS", "SRC-OMS-TTS", "TikTok UK订单接入")]:
    add_job(f"JOB-ING-ORDER-{suffix}", f"订单接入-{suffix}", src, "ODS-ORDER", "每日02:00", "正常", "数据平台组", note)
for suffix, src, st, note in [("DOM", "SRC-RMA-DOM", "正常", "国内售后接入"), ("AMZ", "SRC-RMA-AMZ", "正常", "Amazon退货接入"), ("SHP", "SRC-RMA-SHP", "正常", "Shopify退款接入"), ("TTS", "SRC-RMA-TTS", "停用", "API v1于2025-12-28停止服务")]:
    add_job(f"JOB-ING-RMA-{suffix}", f"退货接入-{suffix}", src, "ODS-RETURN", "每日02:20", st, "数据平台组", note)
for suffix, src, st in [("CN", "SRC-ERPGL-CN", "正常"), ("US", "SRC-ERPGL-US", "正常"), ("UK", "SRC-ERPGL-UK", "失败")]:
    add_job(f"JOB-ING-GL-{suffix}", f"总账接入-{suffix}", src, "ODS-GL", "每日02:40", st, "财务共享中心", "12月UK期末截止性调整批次因关账锁定为空" if st == "失败" else "总账凭证接入")
for suffix, src in [("CN", "SRC-COST-CN"), ("US", "SRC-COST-US"), ("UK", "SRC-COST-UK")]:
    add_job(f"JOB-ING-COST-{suffix}", f"成本接入-{suffix}", src, "ODS-COST", "每日02:50", "正常", "成本会计组", "存货成本核算接入")
for jid, name, src, tgt in [
    ("JOB-DWD-ORDER", "订单事实加工", "ODS-ORDER", "DWD-ORDER-FACT"),
    ("JOB-DWD-RMA", "退货事实加工", "ODS-RETURN", "DWD-RETURN-FACT"),
    ("JOB-DWD-REV", "收入事实加工", "ODS-GL+ODS-FX", "DWD-REVENUE-FACT"),
    ("JOB-DWD-COST", "成本事实加工", "ODS-COST+ODS-ELIM", "DWD-COST-FACT"),
]:
    add_job(jid, name, src, tgt, "每日04:00", "正常", "数据平台组", "ODS到DWD标准化")
add_job("JOB-DWS-BIZ-GMV", "业务GMV汇总", "DWD-ORDER-FACT+DWD-FX-BRIDGE", "DWS-BIZ-METRIC", "每日05:00", "部分失败", "数据平台组", "Amazon 2025-12分区缺失")
add_job("JOB-DWS-BIZ-RET", "退货率汇总", "DWD-RETURN-FACT", "DWS-BIZ-METRIC", "每日05:05", "正常", "数据平台组", "订单数口径退货率")
add_job("JOB-DWS-FIN-REV", "财务收入汇总", "DWD-REVENUE-FACT", "DWS-FIN-METRIC", "每日05:10", "正常", "数据平台组", "财务权威收入口径")
add_job("JOB-DWS-FIN-GP", "财务毛利汇总", "DWD-REVENUE-FACT+DWD-COST-FACT", "DWS-FIN-METRIC", "每日05:15", "正常", "数据平台组", "财务权威毛利口径")
add_job("JOB-CONSOL-MGMT", "经营驾驶舱绑定", "DWS-BIZ-METRIC", "RPT-MGMT-DASH", "每日06:00", "正常", "经营分析组", "GMV与退货率披露")
add_job("JOB-CONSOL-FIN", "合并财务报表绑定", "DWS-FIN-METRIC+DWS-CONSOL-WP", "RPT-CONSOL-FIN", "每月关账", "正常", "合并报表组", "收入与毛利法定输出")

# 字段映射。每一行都是一个源字段到目标字段的登记项。
MAPPINGS = []


def add_mapping(metric, cid, stage, src_asset, src_field, tgt_asset, tgt_field, transform, domain):
    key = f"{metric}-{cid}-{stage}-{tgt_field}"
    MAPPINGS.append({
        "key": key, "chain": chain_id(metric, cid), "metric": metric, "cid": cid, "stage": stage,
        "src_asset": src_asset, "src_field": src_field, "tgt_asset": tgt_asset, "tgt_field": tgt_field,
        "transform": transform, "domain": domain, "reg_status": "已登记", "map_status": "有效",
        "period": "FY2025", "owner": "数据平台组", "last_change": "2025-12-15", "note": "年度血缘登记",
    })


for ch in CHANNELS:
    cid = ch["cid"]
    # GMV：4个字段映射/链。
    add_mapping("GMV", cid, "S1", ORDER_SRC[cid], GMV_FIELD[cid], "ODS-ORDER", "order_gmv_ods", "支付订单GMV原值接入", "业务域")
    add_mapping("GMV", cid, "S2", "ODS-ORDER", "order_gmv_ods", "DWD-ORDER-FACT", "order_gmv_fact", "按订单日期与渠道标准化", "共享域")
    add_mapping("GMV", cid, "S3", "DWD-ORDER-FACT", "order_gmv_fact", "DWS-BIZ-METRIC", "gmv_monthly", "本币×业务交易日加权汇率", "业务域")
    add_mapping("GMV", cid, "S4", "DWS-BIZ-METRIC", "gmv_monthly", "RPT-MGMT-DASH", "consolidated_gmv", "年度SUM并按合并渠道展示", "业务域")
    # 收入：4个字段映射/链。
    add_mapping("REV", cid, "S1", GL_SRC[cid], "net_sales_amt", "ODS-GL", "gl_net_sales_ods", "6001主营业务收入凭证接入", "财务域")
    add_mapping("REV", cid, "S2", "ODS-GL", "gl_net_sales_ods", "DWD-REVENUE-FACT", "revenue_fact", "剔取消/价内税/退货准备/返利", "财务域")
    add_mapping("REV", cid, "S3", "DWD-REVENUE-FACT", "revenue_fact", "DWS-FIN-METRIC", "fin_revenue_monthly", "本币×财务月均汇率", "财务域")
    add_mapping("REV", cid, "S4", "DWS-FIN-METRIC", "fin_revenue_monthly", "RPT-CONSOL-FIN", "consolidated_revenue", "年度SUM并做内部交易抵销", "财务域")
    # 毛利：9个字段映射/链。
    for sf, tf in [("std_cost_amt", "std_cost_ods"), ("inbound_freight_alloc", "inbound_freight_ods"), ("inventory_provision", "inventory_provision_ods")]:
        add_mapping("GP", cid, "S1", COST_SRC[cid], sf, "ODS-COST", tf, "成本模块字段接入", "财务域")
    for sf, tf in [("std_cost_ods", "std_cost_fact"), ("inbound_freight_ods", "inbound_freight_fact"), ("inventory_provision_ods", "inventory_provision_fact")]:
        add_mapping("GP", cid, "S2", "ODS-COST", sf, "DWD-COST-FACT", tf, "按渠道/实体分摊标准化", "财务域")
    add_mapping("GP", cid, "S3", "DWD-COST-FACT", "std_cost_fact+inbound_freight_fact+inventory_provision_fact", "DWS-FIN-METRIC", "fin_cogs_monthly", "财务销售成本合计并扣减未实现内部利润", "财务域")
    add_mapping("GP", cid, "S3", "DWD-REVENUE-FACT+DWD-COST-FACT", "revenue_fact+fin_cogs_monthly", "DWS-FIN-METRIC", "gross_profit_monthly", "毛利=营业收入-销售成本", "财务域")
    add_mapping("GP", cid, "S4", "DWS-FIN-METRIC", "gross_profit_monthly", "RPT-CONSOL-FIN", "consolidated_gross_profit", "年度SUM并披露毛利率", "财务域")
    # 退货率：7个字段映射/链。
    add_mapping("RET", cid, "S1", RMA_SRC[cid], RET_FIELD[cid], "ODS-RETURN", "return_orders_ods", "退货订单数接入", "业务域")
    add_mapping("RET", cid, "S1", ORDER_SRC[cid], "paid_order_cnt", "ODS-RETURN", "paid_orders_ods", "分母支付订单数关联接入", "业务域")
    add_mapping("RET", cid, "S2", "ODS-RETURN", "return_orders_ods", "DWD-RETURN-FACT", "return_orders_fact", "按订单归属期标准化", "共享域")
    add_mapping("RET", cid, "S2", "ODS-RETURN", "paid_orders_ods", "DWD-RETURN-FACT", "paid_orders_fact", "分母同口径标准化", "共享域")
    add_mapping("RET", cid, "S3", "DWD-RETURN-FACT", "return_orders_fact", "DWS-BIZ-METRIC", "return_orders_monthly", "月度分子汇总", "业务域")
    add_mapping("RET", cid, "S3", "DWD-RETURN-FACT", "paid_orders_fact", "DWS-BIZ-METRIC", "paid_orders_monthly", "月度分母汇总", "业务域")
    add_mapping("RET", cid, "S4", "DWS-BIZ-METRIC", "return_orders_monthly/paid_orders_monthly", "RPT-MGMT-DASH", "consolidated_return_rate", "退货率=退货订单数/支付订单数", "业务域")

# 共享映射8条，覆盖汇率、抵销与人工调整登记。
for i, (src, sf, tgt, tf, trans) in enumerate([
    ("SRC-FX", "avg_rate", "ODS-FX", "fx_avg_ods", "财务月均汇率接入"),
    ("SRC-FX", "weighted_rate", "ODS-FX", "fx_weighted_ods", "业务交易日加权汇率接入"),
    ("ODS-FX", "fx_avg_ods", "DWD-FX-BRIDGE", "fx_fin", "财务汇率桥"),
    ("ODS-FX", "fx_weighted_ods", "DWD-FX-BRIDGE", "fx_biz", "业务汇率桥"),
    ("SRC-ELIM", "unrealized_profit", "ODS-ELIM", "unrealized_profit_ods", "未实现内部利润接入"),
    ("ODS-ELIM", "unrealized_profit_ods", "DWD-COST-FACT", "unrealized_profit_elim", "合并成本抵销"),
    ("DWD-COST-FACT", "unrealized_profit_elim", "DWS-FIN-METRIC", "eliminated_profit_monthly", "月度抵销汇总"),
    ("SRC-MANUAL-ADJ", "cutoff_adjustment_amt", "DWS-CONSOL-WP", "manual_cutoff_adjustment", "期末截止性人工调整登记"),
], 1):
    MAPPINGS.append({
        "key": f"CENTRAL-S{i}-{tf}", "chain": "SHARED", "metric": "共享", "cid": "ALL", "stage": f"Z{i}",
        "src_asset": src, "src_field": sf, "tgt_asset": tgt, "tgt_field": tf,
        "transform": trans, "domain": "共享域", "reg_status": "已登记", "map_status": "有效",
        "period": "FY2025", "owner": "数据平台组", "last_change": "2025-12-15", "note": "跨链共享映射",
    })
MAPPINGS[-1]["reg_status"] = "缺失"
MAPPINGS[-1]["note"] = "共享盘人工底稿未纳入血缘登记"

# 映射缺陷：断链/未登记/口径冲突的字段级证据。
MAP_OVERRIDES = {
    "GMV-C02-S4-consolidated_gmv": {"map_status": "口径不一致", "note": "报告绑定误用财务总销售口径，未桥接取消订单与价内税"},
    "REV-C01-S4-consolidated_revenue": {"map_status": "口径不一致", "note": "报告绑定误用渠道净结算口径，平台佣金被净额扣减"},
    "GP-C04-S4-consolidated_gross_profit": {"map_status": "口径不一致", "note": "报告绑定误用业务标准成本，未纳入财务全成本桥"},
    "GMV-C05-S4-consolidated_gmv": {"reg_status": "缺失", "note": "Shopify手工CSV直连合并底稿，报告绑定未登记"},
    "REV-C05-S4-consolidated_revenue": {"reg_status": "缺失", "note": "Shopify收入用人工CSV覆盖，报告绑定未登记"},
    "GP-C05-S1-inbound_freight_ods": {"reg_status": "缺失", "note": "期末成本调整人工凭证未登记入库运费映射"},
    "GP-C02-S1-inbound_freight_ods": {"map_status": "失效", "note": "京东成本中心扩展后inbound_freight_alloc更名为freight_alloc_v2"},
    "RET-C03-S1-return_orders_ods": {"map_status": "失效", "note": "抖音售后schema v3字段更名为aftersale_order_cnt_v3"},
}
for m in MAPPINGS:
    if m["key"] in MAP_OVERRIDES:
        m.update(MAP_OVERRIDES[m["key"]])
for idx, m in enumerate(MAPPINGS, 1):
    m["map_id"] = f"FM-{idx:04d}"

# 关键作业执行日志：24条链各1条，异常只落在设计断点上。
CRITICAL_JOB = {}
for ch in CHANNELS:
    cid = ch["cid"]
    CRITICAL_JOB[chain_id("GMV", cid)] = "JOB-DWS-BIZ-GMV"
    CRITICAL_JOB[chain_id("REV", cid)] = "JOB-ING-GL-UK" if cid == "C06" else "JOB-DWS-FIN-REV"
    CRITICAL_JOB[chain_id("GP", cid)] = "JOB-DWS-FIN-GP"
    CRITICAL_JOB[chain_id("RET", cid)] = "JOB-ING-RMA-UK" if cid == "C06" else "JOB-DWS-BIZ-RET"
JOB_EXCEPTIONS = {
    chain_id("GMV", "C04"): ("失败", "Amazon GMV 2025-12汇总分区gmv_usd_202512缺失", "分区修复前无审计轨迹"),
    chain_id("REV", "C06"): ("失败", "UK GL 2025-12期末截止性调整批次因关账锁定为空（覆盖应计收入22%）", "期末截止性证据断点"),
    chain_id("RET", "C06"): ("停用", "TikTok Returns API v1于2025-12-28停止服务", "12月退货增量未接入"),
}
EXEC_LOGS = []
for metric in ("GMV", "REV", "GP", "RET"):
    for ch in CHANNELS:
        cid = ch["cid"]
        lin = chain_id(metric, cid)
        status, err, evidence = JOB_EXCEPTIONS.get(lin, ("正常", "", "期末运行成功，输入输出行数一致"))
        dec_row = next(r for r in MONTHLY if r["channel_id"] == cid and r["month"] == 12)
        if metric == "GMV":
            expected_rows = dec_row["paid_orders"]
        elif metric == "RET":
            expected_rows = dec_row["return_orders"]
        else:
            expected_rows = 1
        if lin == chain_id("GMV", "C04"):
            rows_in, rows_out = expected_rows, 0
        elif lin in (chain_id("REV", "C06"), chain_id("RET", "C06")):
            rows_in, rows_out = 0, 0
        else:
            rows_in, rows_out = expected_rows, expected_rows
        EXEC_LOGS.append({
            "log_id": f"LOG-{len(EXEC_LOGS)+1:03d}", "job_id": CRITICAL_JOB[lin], "chain": lin,
            "period": "2025-12", "status": status, "start": "2026-01-01 05:00", "end": "2026-01-01 05:20",
            "rows_in": rows_in, "rows_out": rows_out, "error": err, "evidence": evidence,
        })

MANUAL_CHAINS = {chain_id("GMV", "C05"), chain_id("REV", "C05"), chain_id("GP", "C05")}
OPEN_CONFLICT_CHAINS = {chain_id("GMV", "C02"), chain_id("REV", "C01"), chain_id("GP", "C04")}
CHAIN_STATUS = {}
for metric in ("GMV", "REV", "GP", "RET"):
    for ch in CHANNELS:
        lin = chain_id(metric, ch["cid"])
        ms = [m for m in MAPPINGS if m["chain"] == lin]
        log = next(x for x in EXEC_LOGS if x["chain"] == lin)
        if lin in MANUAL_CHAINS or any(m["reg_status"] == "缺失" for m in ms):
            st = "未登记"
        elif log["status"] in ("失败", "停用") or any(m["map_status"] == "失效" for m in ms):
            st = "断链"
        elif lin in OPEN_CONFLICT_CHAINS or any(m["map_status"] == "口径不一致" for m in ms):
            st = "口径冲突"
        else:
            st = "完整"
        CHAIN_STATUS[lin] = st
STATUS_COUNT = Counter(CHAIN_STATUS.values())
assert sum(STATUS_COUNT.values()) == 24

# 链级断点说明。
CHAIN_DETAIL = {
    chain_id("GMV", "C04"): ("DWS汇总层", "JOB-DWS-BIZ-GMV / Amazon 2025-12", "Amazon GMV汇总分区缺失，12月GMV无法追溯至DWD订单事实", "修复gmv_usd_202512分区并重跑1~12月汇总", "数据平台组", "2026-01-21"),
    chain_id("REV", "C06"): ("源接入层", "JOB-ING-GL-UK / 2025-12期末截止性调整批次", "UK总账12月期末截止性调整批次为空，约22%应计收入无法证明", "解锁关账批次，补提截止性收入凭证并登记调整", "财务共享中心", "2026-01-21"),
    chain_id("RET", "C06"): ("源接入层", "JOB-ING-RMA-UK / Returns API v1", "退货API停用导致12月退货增量未接入", "切换Returns API v2并回补12月退货明细", "数据平台组", "2026-01-22"),
    chain_id("GP", "C02"): ("字段映射层", "FM：SRC-COST-CN.inbound_freight_alloc→ODS-COST", "入库运费分摊字段更名，旧映射失效导致京东成本少计", "改映freight_alloc_v2并重算京东FY2025毛利", "成本会计组", "2026-01-22"),
    chain_id("RET", "C03"): ("字段映射层", "FM：SRC-RMA-DOM.aftersale_order_cnt→ODS-RETURN", "抖音售后schema v3字段更名，旧映射只捕获部分售后单", "改映aftersale_order_cnt_v3并回补12月退货订单数", "数据平台组", "2026-01-22"),
    chain_id("GMV", "C05"): ("报告绑定层", "Shopify手工CSV→合并底稿", "手工CSV直连合并底稿，无ETL作业与字段映射登记", "补登临时链路并切换至Shopify订单接口标准化接入", "经营分析组", "2026-01-24"),
    chain_id("REV", "C05"): ("报告绑定层", "Shopify人工CSV→合并收入底稿", "收入覆盖值由人工CSV提供，血缘不可复算", "补登人工调整或改走DWS-FIN-METRIC", "合并报表组", "2026-01-24"),
    chain_id("GP", "C05"): ("成本调整层", "SRC-MANUAL-ADJ→DWS-CONSOL-WP", "期末成本调整人工凭证未登记入库运费映射", "登记调整凭证、审批人与字段映射", "成本会计组", "2026-01-24"),
    chain_id("GMV", "C02"): ("口径桥接层", "RPT-MGMT-DASH.consolidated_gmv", "管理GMV误绑财务总销售口径，缺少取消订单与价内税桥", "恢复业务支付GMV权威口径，财务总销售额单独命名", "数据治理委员会", "2026-01-23"),
    chain_id("REV", "C01"): ("口径桥接层", "RPT-CONSOL-FIN.consolidated_revenue", "财务收入误绑渠道净结算口径，平台佣金被净额扣减", "按财务总额法重列收入，平台佣金列销售费用", "合并报表组", "2026-01-23"),
    chain_id("GP", "C04"): ("口径桥接层", "RPT-CONSOL-FIN.consolidated_gross_profit", "Amazon毛利误用业务标准成本，未纳入财务全成本桥", "统一财务毛利权威口径并保留业务贡献毛利附注", "合并报表组", "2026-01-23"),
}


def chain_evidence(lin, st):
    if st == "完整":
        return ("无断点", "全链字段映射", "字段映射有效，2025-12关键作业运行成功", "保持月度血缘抽检", "数据平台组", "2026-02-15")
    return CHAIN_DETAIL[lin]


# ============ 3. 冲突判例与缺口 ============
CONFLICTS = [
    {"id": "CAL-01", "metric": "营业收入", "channel": "C01 天猫旗舰", "biz": "渠道净结算收入=GMV-实际退款-平台佣金-返利", "fin": "财务收入=GMV-取消-价内税-退货准备-返利；平台佣金列销售费用", "status": "未关闭", "chain": chain_id("REV", "C01"), "impact": cal01_impact, "unit": "CNY", "decision": "法定合并报表采用财务总额法；净结算收入改名为渠道回款净额"},
    {"id": "CAL-02", "metric": "GMV", "channel": "C02 京东自营", "biz": "支付订单GMV含税含运费，不扣取消/退款", "fin": "财务总销售额扣取消与价内税", "status": "未关闭", "chain": chain_id("GMV", "C02"), "impact": cal02_impact, "unit": "CNY", "decision": "GMV权威口径采用业务支付订单口径；财务总销售额单独披露"},
    {"id": "CAL-03", "metric": "毛利", "channel": "C04 Amazon US", "biz": "业务毛利=业务净收入-标准成本-履约费", "fin": "财务毛利=财务收入-(标准成本+入库运费+存货跌价-内部利润抵销)", "status": "未关闭", "chain": chain_id("GP", "C04"), "impact": cal03_impact, "unit": "CNY", "decision": "法定合并报表采用财务毛利；业务口径改名为贡献毛利"},
    {"id": "CAL-04", "metric": "退货率", "channel": "全渠道", "biz": "订单数口径=退货订单数/支付订单数", "fin": "金额口径=实际退款金额/支付订单GMV", "status": "已桥接关闭", "chain": "跨链", "impact": cal04_spread_pp, "unit": "百分点", "decision": "两口径分字段命名并并列披露，禁止混用"},
    {"id": "CAL-05", "metric": "汇率", "channel": "C06 TikTok Shop UK", "biz": "业务交易日加权汇率", "fin": "财务月均入账汇率", "status": "已桥接关闭", "chain": "跨链", "impact": cal05_impact, "unit": "CNY", "decision": "DWD-FX-BRIDGE登记双汇率及汇差桥"},
    {"id": "CAL-06", "metric": "内部交易抵销", "channel": "C04/C06跨境主体", "biz": "业务发货口径含内部供应毛利", "fin": "合并报表抵销未实现内部利润", "status": "已桥接关闭", "chain": "跨链", "impact": cal06_impact, "unit": "CNY", "decision": "SRC-ELIM→DWD-COST-FACT→DWS-FIN-METRIC抵销链已登记"},
]

GAPS = [
    ["GAP-01", "断链-作业失败", chain_id("GMV", "C04"), "JOB-DWS-BIZ-GMV", "Amazon GMV 2025-12汇总分区缺失", dec_gmv_c04, "CNY", "修复分区并重跑年度汇总", "P0", "2026-01-21"],
    ["GAP-02", "断链-期末截止", chain_id("REV", "C06"), "JOB-ING-GL-UK", "UK GL 12月期末截止性调整批次为空，应计收入证据缺失", missing_cutoff_c06, "CNY", "补提截止性收入凭证并登记调整", "P0", "2026-01-21"],
    ["GAP-03", "断链-接口停用", chain_id("RET", "C06"), "JOB-ING-RMA-UK", "TikTok Returns API v1停用，12月退货增量缺失", r6((AGG["C06"]["ret_rate"] - CURRENT[("RET", "C06")]) * 100), "百分点", "切换API v2并回补退货明细", "P0", "2026-01-22"],
    ["GAP-04", "断链-字段失效", chain_id("GP", "C02"), "FM: inbound_freight_alloc", "入库运费字段更名导致成本少计", freight_c02, "CNY", "改映freight_alloc_v2并重算毛利", "P1", "2026-01-22"],
    ["GAP-05", "断链-字段失效", chain_id("RET", "C03"), "FM: aftersale_order_cnt", "抖音售后schema v3字段更名", r6((AGG["C03"]["ret_rate"] - CURRENT[("RET", "C03")]) * 100), "百分点", "改映aftersale_order_cnt_v3并回补售后单", "P1", "2026-01-22"],
    ["GAP-06", "未登记-手工直连", chain_id("GMV", "C05") + "；" + chain_id("REV", "C05"), "Shopify手工CSV", "手工CSV直连合并底稿，缺作业与字段映射登记", 0.0, "CNY", "补登临时链路并切换标准接口", "P1", "2026-01-24"],
    ["GAP-07", "未登记-人工成本调整", chain_id("GP", "C05"), "SRC-MANUAL-ADJ", "期末成本调整人工凭证未登记入库运费映射", 0.0, "CNY", "登记调整凭证、审批人与映射", "P1", "2026-01-24"],
    ["GAP-08", "口径断点-CAL-01", chain_id("REV", "C01"), "RPT-CONSOL-FIN.consolidated_revenue", "财务收入误绑渠道净结算口径", cal01_impact, "CNY", "财务总额法重列收入，佣金列销售费用", "P1", "2026-01-23"],
    ["GAP-09", "口径断点-CAL-02", chain_id("GMV", "C02"), "RPT-MGMT-DASH.consolidated_gmv", "GMV误绑财务总销售口径", cal02_impact, "CNY", "恢复业务支付GMV权威口径", "P1", "2026-01-23"],
    ["GAP-10", "口径断点-CAL-03", chain_id("GP", "C04"), "RPT-CONSOL-FIN.consolidated_gross_profit", "Amazon毛利误用业务标准成本", cal03_impact, "CNY", "按财务全成本桥重算毛利", "P1", "2026-01-23"],
]

# ============ 4. 附件01：规则与口径手册 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "血缘核查规则"
rules = [
    ["YE-LG-01", "核查粒度", "合并报表关键指标须登记到字段级；要素=源资产/源字段/目标资产/目标字段/转换规则/作业/负责人/生效期间", "缺任一字段级要素即不是完整血缘"],
    ["YE-LG-02", "权威口径唯一", "GMV与退货率以业务权威口径为准；营业收入与毛利以财务权威口径为准；同名异义字段必须改名或桥接", "附件01指标口径表是唯一裁决基准"],
    ["YE-LG-03", "断链认定", "关键作业失败/停用、源批次缺失、字段映射失效、引用不可用资产，均认定为断链", "断链须在24小时或3个工作日内登记整改"],
    ["YE-LG-04", "未登记认定", "手工CSV、人工调整、直连共享盘、临时SQL等无登记作业与字段映射支撑的链路认定为未登记", "数值正确不改变未登记结论"],
    ["YE-LG-05", "口径断点认定", "报告绑定字段未按权威口径取数，且缺少可复算调节桥，认定为口径断点", "口径断点列入双口径冲突判例"],
    ["YE-LG-06", "期末截止性", "FY2025交易须在关账前进入对应总账/事实层；跨期批次须提供截止性调整证据", "缺失批次视同血缘断链"],
    ["YE-LG-07", "合并抵销", "内部交易与未实现内部利润必须通过SRC-ELIM→DWD-COST-FACT→DWS-FIN-METRIC登记链抵销", "不得用手工覆盖替抵销血缘"],
    ["YE-LG-08", "输出分类", "链状态=完整/断链/未登记/口径冲突，按未登记>断链>口径冲突>完整的判定优先级输出", "四类互斥，冲突判例另按案例清单统计"],
]
write_table(ws, "棉朵BloomBaby · 附件01 年终血缘核查规则 YE-LG-01~08", ["规则编号", "规则名称", "规则口径", "执行说明"], rules,
            [12, 18, 78, 46], notes=[f"基准日{ASOF}；核查范围{PERIOD}；合并报出截止{CLOSE_DEADLINE}。"])
ws = wb.create_sheet("指标权威口径")
metric_rows = [
    ["GMV", "业务域", "支付订单GMV；含税含运费；不扣取消、退货与平台佣金", "SUM(paid_order_gmv × 业务交易日加权汇率)", "OMS订单支付口径", "RPT-MGMT-DASH.consolidated_gmv", "财务总销售额只作调节桥，不得改名GMV"],
    ["营业收入", "财务域", "财务确认收入；扣取消、价内税、退货准备与销售返利；平台佣金不抵减收入", "SUM((GMV-取消-价内税-退货准备-返利) × 财务月均汇率) - 内部交易抵销", "ERP总账+DWD收入事实", "RPT-CONSOL-FIN.consolidated_revenue", "渠道净结算收入须改名为渠道回款净额"],
    ["毛利", "财务域", "财务毛利=营业收入-财务销售成本；销售成本含标准成本、入库运费、存货跌价并扣未实现内部利润", "fin_revenue - (std_cost+inbound_freight+inventory_provision-unrealized_profit_elim)", "ERP成本+合并抵销", "RPT-CONSOL-FIN.consolidated_gross_profit", "业务贡献毛利可作附注但不得替代法定毛利"],
    ["退货率", "业务域", "订单数口径；退货订单数/支付订单数", "SUM(return_orders)/SUM(paid_orders)", "售后退货中心+订单事实", "RPT-MGMT-DASH.consolidated_return_rate", "金额口径只能命名为退款金额率"],
]
write_table(ws, "棉朵BloomBaby · 附件01 合并关键指标权威口径", ["指标", "权威域", "权威定义", "计算公式", "权威来源", "目标字段", "禁止事项"], metric_rows,
            [12, 10, 52, 58, 32, 34, 52], notes=["财务域×业务域差异须通过调节桥解释；无桥接即口径断点。"])
ws = wb.create_sheet("状态与整改时限")
status_rows = [
    ["完整", "字段映射有效、关键作业成功、口径桥完整", "月度抽检", "2026-02-15前完成下轮抽检"],
    ["断链", "作业失败/停用、批次缺失或字段映射失效", "P0/P1整改", "P0=24小时；P1=3个工作日"],
    ["未登记", "手工/直连/人工调整无登记血缘", "补登或切换标准链", "5个工作日内"],
    ["口径冲突", "同名指标双口径且无调节桥", "口径裁决+桥接", "关账前3个工作日内"],
]
write_table(ws, "状态分类与整改时限", ["链状态", "判定口径", "整改动作", "时限"], status_rows, [14, 58, 42, 36], notes=["状态互斥；缺口清单可按成因合并登记。"])
wb.save(os.path.join(ATT, "附件01_年终血缘核查规则与合并口径手册.xlsx"))

# ============ 5. 附件02：资产目录 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "数据资产目录"
asset_rows = [[a["id"], a["name"], a["domain"], a["layer"], a["system"], a["status"], a["owner"], a["fields"], a["note"]] for a in ASSETS]
write_table(ws, "棉朵BloomBaby · 附件02 财务×业务数据资产目录", ["资产编号", "资产名称", "数据域", "层级", "系统/主体", "状态", "负责人", "关键字段", "备注"], asset_rows,
            [18, 28, 10, 8, 24, 10, 18, 64, 32], notes=["层级=源/ODS/DWD/DWS/RPT；状态=在用/未登记。关键字段是字段级血缘核查基准。"])
ws = wb.create_sheet("关键字段字典")
field_dict = [
    ["paid_order_gmv", "支付订单GMV", "业务域", "GMV分子/权威值", "含税含运费，不扣取消退款"],
    ["cancelled_amt", "取消订单金额", "财务域", "GMV到财务收入桥", "支付后取消且未履约"],
    ["tax_amt", "价内税额", "财务域", "收入净额桥", "国内含税价与UK VAT"],
    ["return_accrual", "退货准备", "财务域", "收入可变对价", "年末估计退货义务"],
    ["rebate_accrual", "销售返利准备", "财务域", "收入抵减", "平台/客户返利"],
    ["commission", "平台佣金", "业务域", "渠道净结算扣项", "财务列销售费用不抵收入"],
    ["std_cost_amt", "标准成本", "共享域", "销售成本基础", "业务/财务共用"],
    ["inbound_freight_alloc", "入库运费分摊", "财务域", "财务销售成本", "京东字段更名为freight_alloc_v2"],
    ["inventory_provision", "存货跌价准备", "财务域", "财务销售成本", "年末减值测试"],
    ["unrealized_profit_elim", "未实现内部利润抵销", "财务域", "合并成本抵销", "跨境主体内部供应"],
    ["return_orders", "退货订单数", "业务域", "退货率分子", "订单数口径"],
    ["paid_orders", "支付订单数", "业务域", "退货率分母", "与分子同期间同渠道"],
    ["fx_biz", "业务交易日加权汇率", "共享域", "业务口径折CNY", "DWD-FX-BRIDGE登记"],
    ["fx_fin", "财务月均汇率", "共享域", "财务口径折CNY", "ERP入账口径"],
]
write_table(ws, "关键字段字典", ["字段", "中文名", "数据域", "血缘用途", "口径说明"], field_dict, [24, 22, 12, 34, 56], notes=["字段级映射以本字典字段语义为准。"])
wb.save(os.path.join(ATT, "附件02_财务业务数据资产目录.xlsx"))

# ============ 6. 附件03：月度底稿与当前输出 ============
input_headers = ["期间", "渠道编号", "渠道", "法人主体", "币种", "业务汇率", "财务汇率", "支付订单数", "退货订单数", "GMV本币", "取消金额", "价内税额", "实际退款", "退货准备", "返利准备", "平台佣金", "标准成本", "入库运费", "存货跌价", "履约费", "内部利润抵销", "来源说明"]
input_rows = []
for r in MONTHLY:
    input_rows.append([r["period"], r["channel_id"], r["channel"], r["entity"], r["currency"], r["fx_biz"], r["fx_fin"], r["paid_orders"], r["return_orders"], r["gmv"], r["cancelled"], r["tax"], r["refund"], r["return_accrual"], r["rebate"], r["commission"], r["std_cost"], r["freight"], r["provision"], r["fulfillment"], r["icprofit"], r["source_note"]])
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "月度渠道明细"
write_table(ws, "棉朵BloomBaby · 附件03 FY2025合并指标月度渠道底稿", input_headers, input_rows,
            [10, 10, 18, 30, 8, 10, 10, 12, 12, 14, 12, 12, 12, 12, 12, 12, 12, 12, 12, 12, 14, 32],
            notes=["金额均为本币；业务汇率=交易日加权，财务汇率=月均入账汇率。所有年度指标均可由本表复算。"])
ws = wb.create_sheet("合并报表当前输出")
out_rows = []
for metric in ("GMV", "REV", "GP", "RET"):
    for ch in CHANNELS:
        cid = ch["cid"]
        key = (metric, cid)
        unit = "比率" if metric == "RET" else "CNY"
        out_rows.append([chain_id(metric, cid), METRIC_LABEL[metric], cid, ch["name"], METRIC_TARGET[metric], CURRENT[key], unit, OUTPUT_NOTE[key]])
write_table(ws, "合并报表当前输出快照", ["血缘链ID", "指标", "渠道编号", "渠道", "报表字段", "当前输出值", "单位", "输出说明"], out_rows,
            [18, 12, 10, 18, 32, 16, 10, 64], notes=["当前输出是审计对象；数值正确不代表血缘完整。"])
wb.save(os.path.join(ATT, "附件03_FY2025合并指标月度底稿.xlsx"))

# ============ 7. 附件04：作业、字段映射、执行日志 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "ETL作业清单"
job_rows = [[j["id"], j["name"], j["src"], j["tgt"], j["sched"], j["status"], j["owner"], j["last_change"], j["note"]] for j in JOBS]
write_table(ws, "棉朵BloomBaby · 附件04 ETL作业清单", ["作业编号", "作业名称", "源资产", "目标资产", "调度", "当前状态", "负责人", "最近变更", "备注"], job_rows,
            [22, 24, 34, 28, 14, 10, 18, 14, 56], notes=["当前状态为期末快照；链级判定以2025-12执行日志为准。"])
ws = wb.create_sheet("字段映射登记")
map_rows = []
for m in MAPPINGS:
    map_rows.append([m["map_id"], m["key"], m["chain"], METRIC_LABEL.get(m["metric"], m["metric"]), m["cid"], m["stage"], m["src_asset"], m["src_field"], m["tgt_asset"], m["tgt_field"], m["transform"], m["reg_status"], m["map_status"], m["period"], m["owner"], m["last_change"], m["note"]])
write_table(ws, "字段映射登记", ["映射编号", "映射键", "血缘链ID", "指标", "渠道", "层级", "源资产", "源字段", "目标资产", "目标字段", "转换规则", "登记状态", "映射状态", "生效期间", "负责人", "最近变更", "证据备注"], map_rows,
            [12, 42, 18, 10, 8, 8, 26, 30, 26, 30, 48, 10, 12, 12, 16, 14, 58],
            notes=["每行=一个字段级映射；登记状态=缺失或映射状态=失效/口径不一致均构成血缘缺陷。"])
ws = wb.create_sheet("期末作业执行日志")
log_rows = [[x["log_id"], x["job_id"], x["chain"], x["period"], x["status"], x["start"], x["end"], x["rows_in"], x["rows_out"], x["error"], x["evidence"]] for x in EXEC_LOGS]
write_table(ws, "2025-12关键作业执行日志", ["日志编号", "作业编号", "血缘链ID", "期间", "执行状态", "开始时间", "结束时间", "输入行数", "输出行数", "异常信息", "证据说明"], log_rows,
            [12, 22, 18, 10, 10, 18, 18, 12, 12, 58, 48], notes=["失败/停用即触发YE-LG-03断链认定。"])
wb.save(os.path.join(ATT, "附件04_ETL作业与字段映射清单.xlsx"))

# ============ 8. 附件05：期末变更与冲突证据 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "双口径冲突证据"
conf_rows = []
for c in CONFLICTS:
    conf_rows.append([c["id"], c["metric"], c["channel"], c["biz"], c["fin"], c["status"], c["chain"], c["impact"], c["unit"], c["decision"]])
write_table(ws, "财务域×业务域双口径冲突证据", ["判例编号", "指标/主题", "渠道/范围", "业务域口径", "财务域口径", "处置状态", "关联链", "量化影响", "单位", "裁决建议"], conf_rows,
            [12, 14, 18, 52, 58, 14, 18, 16, 10, 62], notes=["未关闭判例构成口径断点；已桥接关闭判例保留为治理证据。"])
ws = wb.create_sheet("期末变更单")
change_rows = [
    ["CHG-01", "2025-12-28", "TikTok Returns API", "API v1停止服务", "影响C06退货率链", "未切换v2", "数据平台组"],
    ["CHG-02", "2025-12-30", "Amazon GMV汇总", "2025-12分区缺失", "影响C04 GMV链", "待修复", "数据平台组"],
    ["CHG-03", "2025-12-31", "UK ERP关账", "12月期末截止性调整批次锁定为空", "影响C06收入截止性", "待补提", "财务共享中心"],
    ["CHG-04", "2025-12-18", "京东成本中心", "inbound_freight_alloc更名freight_alloc_v2", "影响C02毛利链", "映射未更新", "成本会计组"],
    ["CHG-05", "2025-12-20", "抖音售后schema v3", "aftersale_order_cnt更名aftersale_order_cnt_v3", "影响C03退货率链", "映射未更新", "数据平台组"],
    ["CHG-06", "2026-01-08", "Shopify合并底稿", "人工CSV覆盖GMV与收入", "影响C05两条链登记", "未登记", "经营分析组"],
    ["CHG-07", "2026-01-10", "期末成本调整", "人工凭证调整入库运费", "影响C05毛利链登记", "未登记", "成本会计组"],
    ["CHG-08", "2025-12-15", "合并抵销桥", "SRC-ELIM抵销链上线", "CAL-06已关闭", "已生效", "合并报表组"],
]
write_table(ws, "期末变更单", ["变更编号", "日期", "对象", "变更内容", "血缘影响", "处理状态", "责任方"], change_rows,
            [12, 14, 26, 54, 38, 14, 18], notes=["期末变更须48小时内更新血缘登记。"])
ws = wb.create_sheet("手工调整与直连证据")
manual_rows = [
    ["MAN-01", chain_id("GMV", "C05"), "Shopify_GMV_FY2025.csv", "共享盘/close/2025", "经营分析组", "覆盖合并GMV", "未登记"],
    ["MAN-02", chain_id("REV", "C05"), "Shopify_revenue_trueup.csv", "共享盘/close/2025", "合并报表组", "覆盖合并收入", "未登记"],
    ["MAN-03", chain_id("GP", "C05"), "cost_trueup_202512.xlsx", "共享盘/close/2025", "成本会计组", "期末入库运费调整", "未登记"],
]
write_table(ws, "手工调整与直连证据", ["证据编号", "血缘链ID", "文件/链路", "位置", "责任人", "用途", "登记状态"], manual_rows,
            [12, 18, 34, 28, 18, 42, 12], notes=["依据YE-LG-04，手工链路数值正确也认定为未登记。"])
ws = wb.create_sheet("汇率参数")
fx_rows = []
for ccy in ("CNY", "USD", "GBP"):
    for m in range(1, 13):
        fx_rows.append([f"2025-{m:02d}", ccy, FX_FIN[ccy][m - 1], "财务月均入账汇率", "SRC-FX"])
write_table(ws, "汇率参数", ["期间", "币种", "财务汇率", "口径", "来源"], fx_rows, [10, 8, 12, 26, 16], notes=["业务交易日加权汇率逐行列在附件03。"])
wb.save(os.path.join(ATT, "附件05_期末变更与双口径冲突证据.xlsx"))

# ============ 9. 交付物：含真实公式与OOXML缓存值 ============
fcache = {}
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "底稿数据"
calc_headers = input_headers + ["GMV业务口径CNY", "收入财务口径CNY", "收入业务净额CNY", "财务成本CNY", "财务毛利CNY", "业务贡献毛利CNY", "退货率_订单数", "退货率_金额", "汇率差影响CNY"]
calc_rows = []
for idx, r in enumerate(MONTHLY, 5):
    calc_rows.append([
        r["period"], r["channel_id"], r["channel"], r["entity"], r["currency"], r["fx_biz"], r["fx_fin"], r["paid_orders"], r["return_orders"], r["gmv"], r["cancelled"], r["tax"], r["refund"], r["return_accrual"], r["rebate"], r["commission"], r["std_cost"], r["freight"], r["provision"], r["fulfillment"], r["icprofit"], r["source_note"],
        (f"=ROUND(J{idx}*F{idx},2)", r["gmv_biz_cny"]),
        (f"=ROUND((J{idx}-K{idx}-L{idx}-N{idx}-O{idx})*G{idx},2)", r["fin_revenue_cny"]),
        (f"=ROUND((J{idx}-M{idx}-P{idx}-O{idx})*F{idx},2)", r["biz_revenue_cny"]),
        (f"=ROUND((Q{idx}+R{idx}+S{idx}-U{idx})*G{idx},2)", r["fin_cogs_cny"]),
        (f"=ROUND(X{idx}-Z{idx},2)", r["fin_gp_cny"]),
        (f"=ROUND(Y{idx}-(Q{idx}+T{idx})*F{idx},2)", r["biz_contrib_cny"]),
        (f"=ROUND(I{idx}/H{idx},6)", r["return_rate_cnt"]),
        (f"=ROUND(M{idx}/J{idx},6)", r["return_rate_amt"]),
        (f"=ROUND(J{idx}*(F{idx}-G{idx}),2)", r["fx_delta_cny"]),
    ])
write_table(ws, "FY2025月度渠道底稿与权威口径复算", calc_headers, calc_rows,
            [10, 10, 18, 30, 8, 10, 10, 12, 12, 14, 12, 12, 12, 12, 12, 12, 12, 12, 12, 12, 14, 30, 16, 16, 16, 16, 16, 16, 14, 14, 14],
            notes=["W:AE列为真实Excel公式；公式缓存值已写入OOXML，可用openpyxl data_only=True回读复算。"],
            fmts={6: "0.0000", 7: "0.0000", 8: "#,##0", 9: "#,##0", 10: "#,##0.00", 11: "#,##0.00", 12: "#,##0.00", 13: "#,##0.00", 14: "#,##0.00", 15: "#,##0.00", 16: "#,##0.00", 17: "#,##0.00", 18: "#,##0.00", 19: "#,##0.00", 20: "#,##0.00", 21: "#,##0.00", 23: "#,##0.00", 24: "#,##0.00", 25: "#,##0.00", 26: "#,##0.00", 27: "#,##0.00", 28: "#,##0.00", 29: "0.0000%", 30: "0.0000%", 31: "#,##0.00"},
            formula_cache=fcache, sheet_name="底稿数据")

# 合并指标复算。数据行5~10，总计行11。
ws = wb.create_sheet("合并指标复算")
sum_headers = ["渠道编号", "渠道", "GMV权威CNY", "GMV当前输出CNY", "GMV差异CNY", "收入权威CNY", "收入当前输出CNY", "收入差异CNY", "财务成本CNY", "毛利权威CNY", "毛利当前输出CNY", "毛利差异CNY", "权威毛利率", "支付订单数", "退货订单数", "权威退货率", "当前退货率", "退货率差异pp", "核查摘要"]
sum_rows = []
for i, ch in enumerate(CHANNELS):
    cid = ch["cid"]
    xr = 5 + i
    a = AGG[cid]
    cur_g = CURRENT[("GMV", cid)]
    cur_r = CURRENT[("REV", cid)]
    cur_gp = CURRENT[("GP", cid)]
    cur_ret = CURRENT[("RET", cid)]
    status_bits = [f"{METRIC_LABEL[m]}:{CHAIN_STATUS[chain_id(m, cid)]}" for m in ("GMV", "REV", "GP", "RET")]
    sum_rows.append([
        cid, ch["name"],
        (f"=ROUND(SUMIFS('底稿数据'!$W$5:$W$76,'底稿数据'!$B$5:$B$76,$A{xr}),2)", a["gmv"]), cur_g,
        (f"=ROUND(D{xr}-C{xr},2)", r2(cur_g - a["gmv"])),
        (f"=ROUND(SUMIFS('底稿数据'!$X$5:$X$76,'底稿数据'!$B$5:$B$76,$A{xr}),2)", a["revenue"]), cur_r,
        (f"=ROUND(G{xr}-F{xr},2)", r2(cur_r - a["revenue"])),
        (f"=ROUND(SUMIFS('底稿数据'!$Z$5:$Z$76,'底稿数据'!$B$5:$B$76,$A{xr}),2)", a["cogs"]),
        (f"=ROUND(SUMIFS('底稿数据'!$AA$5:$AA$76,'底稿数据'!$B$5:$B$76,$A{xr}),2)", a["gp"]), cur_gp,
        (f"=ROUND(K{xr}-J{xr},2)", r2(cur_gp - a["gp"])),
        (f"=IF(F{xr}=0,0,ROUND(J{xr}/F{xr},6))", a["margin"]),
        (f"=SUMIFS('底稿数据'!$H$5:$H$76,'底稿数据'!$B$5:$B$76,$A{xr})", a["paid_orders"]),
        (f"=SUMIFS('底稿数据'!$I$5:$I$76,'底稿数据'!$B$5:$B$76,$A{xr})", a["return_orders"]),
        (f"=IF(N{xr}=0,0,ROUND(O{xr}/N{xr},6))", a["ret_rate"]), cur_ret,
        (f"=ROUND((Q{xr}-P{xr})*100,6)", r6((cur_ret - a["ret_rate"]) * 100)),
        "；".join(status_bits),
    ])
# 总计行。
tr = 11
reported_gmv_total = r2(sum(CURRENT[("GMV", c["cid"])] for c in CHANNELS))
reported_rev_total = r2(sum(CURRENT[("REV", c["cid"])] for c in CHANNELS))
reported_gp_total = r2(sum(CURRENT[("GP", c["cid"])] for c in CHANNELS))
weighted_reported_ret = r6(sum(CURRENT[("RET", c["cid"])] * AGG[c["cid"]]["paid_orders"] for c in CHANNELS) / TOTAL["paid_orders"])
sum_rows.append([
    "TOTAL", "合并总计",
    ("=ROUND(SUM(C5:C10),2)", TOTAL["gmv"]),
    ("=ROUND(SUM(D5:D10),2)", reported_gmv_total),
    ("=ROUND(D11-C11,2)", r2(reported_gmv_total - TOTAL["gmv"])),
    ("=ROUND(SUM(F5:F10),2)", TOTAL["revenue"]),
    ("=ROUND(SUM(G5:G10),2)", reported_rev_total),
    ("=ROUND(G11-F11,2)", r2(reported_rev_total - TOTAL["revenue"])),
    ("=ROUND(SUM(I5:I10),2)", TOTAL["cogs"]),
    ("=ROUND(SUM(J5:J10),2)", TOTAL["gp"]),
    ("=ROUND(SUM(K5:K10),2)", reported_gp_total),
    ("=ROUND(K11-J11,2)", r2(reported_gp_total - TOTAL["gp"])),
    ("=IF(F11=0,0,ROUND(J11/F11,6))", TOTAL["margin"]),
    ("=SUM(N5:N10)", TOTAL["paid_orders"]),
    ("=SUM(O5:O10)", TOTAL["return_orders"]),
    ("=IF(N11=0,0,ROUND(O11/N11,6))", TOTAL["ret_rate"]),
    ("=ROUND(SUMPRODUCT(Q5:Q10,N5:N10)/N11,6)", weighted_reported_ret),
    ("=ROUND((Q11-P11)*100,6)", r6((weighted_reported_ret - TOTAL["ret_rate"]) * 100)),
    "总计行全部由公式复算",
])
write_table(ws, "合并关键指标权威复算 vs 当前输出", sum_headers, sum_rows,
            [10, 18, 16, 16, 14, 16, 16, 14, 16, 16, 16, 14, 12, 12, 12, 12, 12, 14, 68],
            notes=["权威值由底稿数据公式列SUMIFS复算；当前输出来自附件03快照；差异=当前输出-权威复算。"],
            fmts={3: "#,##0.00", 4: "#,##0.00", 5: "#,##0.00", 6: "#,##0.00", 7: "#,##0.00", 8: "#,##0.00", 9: "#,##0.00", 10: "#,##0.00", 11: "#,##0.00", 12: "#,##0.00", 13: "0.00%", 14: "#,##0", 15: "#,##0", 16: "0.0000%", 17: "0.0000%", 18: "0.0000"},
            formula_cache=fcache, sheet_name="合并指标复算")

ws = wb.create_sheet("字段级血缘核查")
chain_rows = []
for metric in ("GMV", "REV", "GP", "RET"):
    for ch in CHANNELS:
        cid = ch["cid"]
        lin = chain_id(metric, cid)
        st = CHAIN_STATUS[lin]
        layer, point, cause, action, owner, deadline = chain_evidence(lin, st)
        key = (metric, cid)
        auth_val = {"GMV": AGG[cid]["gmv"], "REV": AGG[cid]["revenue"], "GP": AGG[cid]["gp"], "RET": AGG[cid]["ret_rate"]}[metric]
        cur_val = CURRENT[key]
        if metric == "RET":
            impact = r6((cur_val - auth_val) * 100)
            unit = "百分点"
        else:
            impact = r2(cur_val - auth_val)
            unit = "CNY"
        ms = [m for m in MAPPINGS if m["chain"] == lin]
        bad = len([m for m in ms if m["reg_status"] != "已登记" or m["map_status"] != "有效"])
        chain_rows.append([lin, METRIC_LABEL[metric], cid, ch["name"], METRIC_TARGET[metric], len(ms), bad, st, layer, point, cause, auth_val, cur_val, impact, unit, action, owner, deadline])
write_table(ws, "字段级血缘核查总表（4指标×6渠道=24链）", ["血缘链ID", "指标", "渠道编号", "渠道", "目标字段", "字段映射数", "缺陷映射数", "链状态", "断点层级", "断点位置", "判定依据", "权威复算值", "当前输出值", "数值影响", "单位", "整改动作", "责任方", "时限"], chain_rows,
            [18, 10, 10, 18, 32, 12, 12, 12, 16, 42, 64, 16, 16, 14, 10, 58, 18, 14],
            notes=["链状态判定优先级：未登记>断链>口径冲突>完整；数值影响=当前输出-权威复算。"])

ws = wb.create_sheet("血缘链路总表")
link_rows = [[j["id"], j["name"], j["src"], j["tgt"], j["sched"], j["status"], j["owner"], j["note"]] for j in JOBS]
write_table(ws, "血缘链路总表（作业边）", ["作业编号", "作业名称", "上游资产", "下游资产", "调度", "状态", "负责人", "血缘说明"], link_rows,
            [22, 24, 38, 30, 14, 10, 18, 60], notes=["每行=一条资产级血缘作业边；字段级明细见附件04。"])

ws = wb.create_sheet("断链与缺口登记")
write_table(ws, "断链与缺口登记（10项）", ["缺口编号", "类型", "关联链", "断点位置", "问题描述", "量化影响", "单位", "整改建议", "优先级", "时限"], GAPS,
            [12, 18, 30, 34, 62, 16, 10, 58, 10, 14], notes=["GAP-01~05为断链；GAP-06~07为未登记；GAP-08~10为未关闭口径断点。"])

ws = wb.create_sheet("口径冲突判例")
write_table(ws, "财务域×业务域双口径冲突判例（6项）", ["判例编号", "指标/主题", "渠道/范围", "业务域口径", "财务域口径", "处置状态", "关联链", "量化影响", "单位", "裁决建议"], conf_rows,
            [12, 14, 18, 52, 58, 14, 18, 16, 10, 62], notes=["未关闭3项已映射为链状态=口径冲突；已桥接关闭3项不再构成口径断点。"])

ws = wb.create_sheet("治理建议")
suggest_rows = [
    ["P0", "修复Amazon GMV 2025-12分区并重跑年度汇总", "数据平台组", "2026-01-21", "解除GAP-01；重跑后核对GMV差异归零"],
    ["P0", "补提UK GL 12月期末截止性收入凭证并登记调整", "财务共享中心", "2026-01-21", "解除GAP-02；调整凭证须进入血缘登记"],
    ["P0", "切换TikTok Returns API v2并回补12月退货明细", "数据平台组", "2026-01-22", "解除GAP-03"],
    ["P1", "更新京东freight_alloc_v2与抖音aftersale_order_cnt_v3字段映射", "成本会计组+数据平台组", "2026-01-22", "解除GAP-04/05并回刷FY2025指标"],
    ["P1", "登记Shopify手工CSV与期末成本调整人工凭证", "经营分析组+成本会计组", "2026-01-24", "解除GAP-06/07；长期改标准接口"],
    ["P1", "裁决并落实CAL-01/02/03权威口径，重列当前输出", "数据治理委员会", "2026-01-23", "解除GAP-08~10；业务别名保留但不得混用"],
    ["P2", "把CAL-04/05/06桥接规则纳入年度指标字典", "数据治理委员会", "2026-02-15", "防止已关闭冲突复发"],
    ["P2", "建立期末血缘冻结清单与关账前48小时变更门禁", "数据治理委员会", "2026-02-15", "覆盖作业、字段、口径、人工调整四类变更"],
]
write_table(ws, "治理建议与整改时限", ["优先级", "事项", "责任方", "时限", "验收口径"], suggest_rows,
            [10, 62, 28, 14, 58], notes=["P0优先恢复法定合并报数证据链；P1在关账前完成口径重列。"])

ws = wb.create_sheet("汇总统计")
stat_rows = [
    ["核查期间", PERIOD, "基准日" + ASOF],
    ["血缘链总数", 24, "4个关键指标×6个渠道"],
    ["完整链", STATUS_COUNT.get("完整", 0), "字段映射有效且关键作业成功"],
    ["断链链", STATUS_COUNT.get("断链", 0), "GAP-01~05"],
    ["未登记链", STATUS_COUNT.get("未登记", 0), "Shopify手工直连与人工成本调整"],
    ["口径冲突链", STATUS_COUNT.get("口径冲突", 0), "CAL-01/02/03未关闭"],
    ["字段映射总数", len(MAPPINGS), "含8条共享映射"],
    ["缺陷映射数", sum(1 for m in MAPPINGS if m["reg_status"] != "已登记" or m["map_status"] != "有效"), "缺失/失效/口径不一致"],
    ["ETL作业总数", len(JOBS), "21正常/1部分失败/1失败/1停用"],
    ["数据资产总数", len(ASSETS), "38项资产"],
    ["口径冲突判例数", len(CONFLICTS), "未关闭3/已桥接关闭3"],
    ["合并GMV权威值CNY", ("='合并指标复算'!C11", TOTAL["gmv"]), "业务支付订单口径"],
    ["合并营业收入权威值CNY", ("='合并指标复算'!F11", TOTAL["revenue"]), "财务确认收入口径"],
    ["合并毛利权威值CNY", ("='合并指标复算'!J11", TOTAL["gp"]), "财务全成本口径"],
    ["合并毛利率", ("='合并指标复算'!M11", TOTAL["margin"]), "财务毛利/财务收入"],
    ["合并退货率", ("='合并指标复算'!P11", TOTAL["ret_rate"]), "退货订单数/支付订单数"],
    ["当前输出GMV差异CNY", ("='合并指标复算'!E11", r2(reported_gmv_total - TOTAL["gmv"])), "当前输出-权威复算"],
    ["当前输出收入差异CNY", ("='合并指标复算'!H11", r2(reported_rev_total - TOTAL["revenue"])), "当前输出-权威复算"],
    ["当前输出毛利差异CNY", ("='合并指标复算'!L11", r2(reported_gp_total - TOTAL["gp"])), "当前输出-权威复算"],
    ["当前输出退货率差异pp", ("='合并指标复算'!R11", r6((weighted_reported_ret - TOTAL["ret_rate"]) * 100)), "当前输出-权威复算"],
]
write_table(ws, "血缘核查与合并指标汇总统计", ["维度", "数量/数值", "说明"], stat_rows,
            [28, 24, 74], notes=["金额单位为CNY；比率单元格为小数，展示时可按百分比格式读取。"],
            fmts={2: "#,##0.00######"}, formula_cache=fcache, sheet_name="汇总统计")

ws = wb.create_sheet("口径说明")
notes = [
    f"1. 核查范围：{PERIOD}；渠道=C01天猫旗舰/C02京东自营/C03抖音电商/C04 Amazon US/C05 Shopify独立站/C06 TikTok Shop UK；指标=GMV/营业收入/毛利/退货率；基准日{ASOF}。",
    "2. 权威口径：GMV与退货率采用业务域权威口径；营业收入与毛利采用财务域权威口径。财务域与业务域差异必须通过附件05调节桥解释。",
    "3. 判定规则：未登记>断链>口径冲突>完整。未登记链的数值可能与权威复算一致，但因缺少作业和字段级映射，不能作为合并报数证据。",
    f"4. 关键结果：24条链中完整{STATUS_COUNT.get('完整', 0)}、断链{STATUS_COUNT.get('断链', 0)}、未登记{STATUS_COUNT.get('未登记', 0)}、口径冲突{STATUS_COUNT.get('口径冲突', 0)}；字段映射{len(MAPPINGS)}条；冲突判例{len(CONFLICTS)}项。",
    "5. 底稿数据W:AE列和合并指标复算表关键单元格均为真实Excel公式，并已写入OOXML缓存值；回读复算零误差以tmp/stats.json为证。",
    "6. 本报告只覆盖年终合并报表关键指标血缘，不覆盖全部财务报表附注与全部业务看板。",
]
for i, note in enumerate(notes, 1):
    c = ws.cell(i, 1, note)
    c.alignment = WRAP_LEFT
    if i == 1:
        c.font = TITLE_FONT
ws.column_dimensions["A"].width = 150

del_path = os.path.join(DEL, "棉朵BloomBaby年终合并报表关键指标血缘核查与口径断点报告.xlsx")
save_workbook_with_cache(wb, del_path, fcache)

# ============ 10. 回读验证与stats.json ============
def verify_deliverable(path):
    wf = openpyxl.load_workbook(path, data_only=False)
    wv = openpyxl.load_workbook(path, data_only=True)
    formula_count = 0
    missing = []
    for ws_f in wf.worksheets:
        ws_v = wv[ws_f.title]
        for row in ws_f.iter_rows():
            for cell in row:
                if isinstance(cell.value, str) and cell.value.startswith("="):
                    formula_count += 1
                    if ws_v[cell.coordinate].value is None:
                        missing.append(f"{ws_f.title}!{cell.coordinate}")
    assert not missing, "missing cached values: " + ",".join(missing[:10])
    assert formula_count >= 650, f"formula_count too low: {formula_count}"
    assert abs(wv["合并指标复算"]["C11"].value - TOTAL["gmv"]) < 0.01
    assert abs(wv["合并指标复算"]["F11"].value - TOTAL["revenue"]) < 0.01
    assert abs(wv["合并指标复算"]["J11"].value - TOTAL["gp"]) < 0.01
    return formula_count


def scan_forbidden(paths):
    bad = []
    for path in paths:
        with zipfile.ZipFile(path, "r") as zf:
            for name in zf.namelist():
                if not name.endswith(".xml"):
                    continue
                txt = zf.read(name).decode("utf-8", errors="ignore")
                for token in ("朵" + "芽", "Doo" + "ya", "乐购" + "优品"):
                    if token in txt:
                        bad.append((path, name, token))
    assert not bad, bad


formula_count = verify_deliverable(del_path)
all_xlsx = [os.path.join(ATT, x) for x in sorted(os.listdir(ATT)) if x.endswith(".xlsx")] + [del_path]
scan_forbidden(all_xlsx)

mapping_defects = sum(1 for m in MAPPINGS if m["reg_status"] != "已登记" or m["map_status"] != "有效")
map_status_count = Counter(m["map_status"] for m in MAPPINGS)
reg_status_count = Counter(m["reg_status"] for m in MAPPINGS)
job_status_count = Counter(j["status"] for j in JOBS)
asset_status_count = Counter(a["status"] for a in ASSETS)
chain_matrix = {}
for metric in ("GMV", "REV", "GP", "RET"):
    chain_matrix[metric] = dict(Counter(CHAIN_STATUS[chain_id(metric, c["cid"])] for c in CHANNELS))
chain_values = {}
for metric in ("GMV", "REV", "GP", "RET"):
    for c in CHANNELS:
        cid = c["cid"]
        lin = chain_id(metric, cid)
        auth_val = {"GMV": AGG[cid]["gmv"], "REV": AGG[cid]["revenue"], "GP": AGG[cid]["gp"], "RET": AGG[cid]["ret_rate"]}[metric]
        cur_val = CURRENT[(metric, cid)]
        unit = "百分点" if metric == "RET" else "CNY"
        diff = r6((cur_val - auth_val) * 100) if metric == "RET" else r2(cur_val - auth_val)
        chain_values[lin] = {"metric": METRIC_LABEL[metric], "channel_id": cid, "channel": c["name"], "status": CHAIN_STATUS[lin],
                              "authoritative": auth_val, "current_output": cur_val, "difference": diff, "unit": unit}
gap_details = {g[0]: {"type": g[1], "chain": g[2], "location": g[3], "impact": g[5], "unit": g[6], "priority": g[8], "deadline": g[9]} for g in GAPS}

stats = {
    "tid": TID,
    "scenario": "FY2025年终财报编制季：合并报表关键指标字段级血缘核查与财务域×业务域双口径冲突裁决",
    "asof": ASOF,
    "period": PERIOD,
    "scope": {"metrics": 4, "channels": len(CHANNELS), "lineage_chains": 24, "monthly_rows": len(MONTHLY)},
    "assets": {"total": len(ASSETS), "status": dict(asset_status_count)},
    "jobs": {"total": len(JOBS), "status": dict(job_status_count), "execution_logs": len(EXEC_LOGS)},
    "field_mappings": {
        "total": len(MAPPINGS),
        "defective": mapping_defects,
        "valid": len(MAPPINGS) - mapping_defects,
        "registration_status": dict(reg_status_count),
        "mapping_status": dict(map_status_count),
    },
    "lineage_status": dict(STATUS_COUNT),
    "lineage_matrix": chain_matrix,
    "broken_chains": [lin for lin, st in CHAIN_STATUS.items() if st == "断链"],
    "unregistered_chains": [lin for lin, st in CHAIN_STATUS.items() if st == "未登记"],
    "conflict_chains": [lin for lin, st in CHAIN_STATUS.items() if st == "口径冲突"],
    "chain_values": chain_values,
    "gaps": {"total": len(GAPS), "broken_related": 5, "unregistered_related": 2, "caliber_break_related": 3, "details": gap_details},
    "conflicts": {"total": len(CONFLICTS), "open": sum(1 for c in CONFLICTS if c["status"] == "未关闭"), "closed": sum(1 for c in CONFLICTS if c["status"] != "未关闭"),
                   "impact": {c["id"]: {"value": c["impact"], "unit": c["unit"]} for c in CONFLICTS}},
    "financials": {
        "authoritative": {"gmv_cny": TOTAL["gmv"], "revenue_cny": TOTAL["revenue"], "cogs_cny": TOTAL["cogs"], "gross_profit_cny": TOTAL["gp"],
                            "gross_margin": TOTAL["margin"], "return_rate": TOTAL["ret_rate"], "paid_orders": TOTAL["paid_orders"], "return_orders": TOTAL["return_orders"]},
        "current_output": {"gmv_cny": reported_gmv_total, "revenue_cny": reported_rev_total, "gross_profit_cny": reported_gp_total, "return_rate_weighted": weighted_reported_ret},
        "difference": {"gmv_cny": r2(reported_gmv_total - TOTAL["gmv"]), "revenue_cny": r2(reported_rev_total - TOTAL["revenue"]),
                         "gross_profit_cny": r2(reported_gp_total - TOTAL["gp"]), "return_rate_pp": r6((weighted_reported_ret - TOTAL["ret_rate"]) * 100)},
        "channel": AGG,
    },
    "deliverable": {"file": os.path.basename(del_path), "formula_count": formula_count, "sheets": wb.sheetnames},
    "attachments": sorted(os.listdir(ATT)),
}
# 自洽断言。
assert stats["scope"]["lineage_chains"] == sum(STATUS_COUNT.values()) == 24
assert stats["field_mappings"]["valid"] + stats["field_mappings"]["defective"] == stats["field_mappings"]["total"]
assert stats["conflicts"]["open"] + stats["conflicts"]["closed"] == stats["conflicts"]["total"]
assert len(stats["broken_chains"]) == STATUS_COUNT["断链"]
assert len(stats["unregistered_chains"]) == STATUS_COUNT["未登记"]
assert len(stats["conflict_chains"]) == STATUS_COUNT["口径冲突"]
assert len(stats["attachments"]) == 5

with open(os.path.join(TMP, "stats.json"), "w", encoding="utf-8") as f:
    json.dump(stats, f, ensure_ascii=False, indent=1)
print(json.dumps({
    "tid": TID,
    "lineage_status": dict(STATUS_COUNT),
    "field_mappings": len(MAPPINGS),
    "broken_chains": len(stats["broken_chains"]),
    "conflict_cases": len(CONFLICTS),
    "formula_count": formula_count,
    "gmv": TOTAL["gmv"],
    "revenue": TOTAL["revenue"],
    "gross_profit": TOTAL["gp"],
    "return_rate": TOTAL["ret_rate"],
}, ensure_ascii=False, indent=1))
