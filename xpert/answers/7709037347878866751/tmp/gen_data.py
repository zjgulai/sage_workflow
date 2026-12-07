#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037347878866751 品类战略规划工作流 > 定义品类角色定位（P1，meta_hit=true）
场景：棉朵BloomBaby 2026 北美与欧洲跨境线（Amazon US/EU、Shopify 独立站、TikTok Shop US/UK、
      北美合作门店 LA-P01/NY-P01/SEA-P01）8 大母婴细分品类组合角色定位与三池资源测算。
口径：USD 主核算口径 + USD/CNY=7.10 人民币对照 + EUR/CNY=7.80 交叉折算（EUR折USD = ROUND(EUR*7.80/7.10, 2)）。
产出：attachments/ 5份xlsx + deliverables/ 1份7-Sheet含真实Excel公式与缓存值的xlsx + tmp/stats.json
"""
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
from xlsx_common import HDR_FILL, HDR_FONT, TITLE_FONT, WRAP, autowidth, pct, style_header, write_title

TID = "7709037347878866751"
BASE = os.path.join(ROOT, "answers", TID)
ATT = os.path.join(BASE, "attachments")
DEL = os.path.join(BASE, "deliverables")
TMP = os.path.join(BASE, "tmp")
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ASOF = "2025-11-01"
WINDOW = "2024-11-01 ~ 2025-10-31"
FX_USD_CNY = Decimal("7.10")
FX_EUR_CNY = Decimal("7.80")

# 样式扩展
SECT_FONT = Font(bold=True, size=11, color="1F4E79")
NOTE_FONT = Font(italic=True, size=9, color="595959")
TOTAL_FILL = PatternFill("solid", fgColor="F2F2F2")
ALERT_FILL = PatternFill("solid", fgColor="FCE4D6")
OK_FILL = PatternFill("solid", fgColor="E2EFDA")
THIN_BORDER = Border(
    left=Side(style="thin", color="D9D9D9"),
    right=Side(style="thin", color="D9D9D9"),
    top=Side(style="thin", color="D9D9D9"),
    bottom=Side(style="thin", color="D9D9D9"),
)

# 三池资源总量（USD）
POOL_AD_USD = Decimal("2400000.00")
POOL_STOCK_USD = Decimal("4800000.00")
POOL_RND_USD = Decimal("450000.00")
POOL_TOTAL_USD = POOL_AD_USD + POOL_STOCK_USD + POOL_RND_USD  # 7,650,000.00


def d2(val):
    return Decimal(str(val)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def d1(val):
    return Decimal(str(val)).quantize(Decimal("0.1"), rounding=ROUND_HALF_UP)


def d4(val):
    return Decimal(str(val)).quantize(Decimal("0.0001"), rounding=ROUND_HALF_UP)


def f2(val):
    return float(d2(val))


def f1(val):
    return float(d1(val))


def eur_to_usd(eur_val):
    """CR-01: 先按EUR×7.80折CNY再除以7.10，四舍五入至分"""
    raw = Decimal(str(eur_val)) * FX_EUR_CNY / FX_USD_CNY
    res = raw.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
    # 防止浮点ROUND与Decimal在.xx5边界产生1分分歧
    frac = abs((raw * Decimal("100")) % Decimal("1") - Decimal("0.5"))
    assert frac > Decimal("0.002"), f"Near half-cent boundary for EUR={eur_val}: raw={raw}"
    return res


def usd_to_cny(usd_val):
    raw = Decimal(str(usd_val)) * FX_USD_CNY
    return raw.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def put_note(ws, row, text, ncol=8):
    ws.cell(row=row, column=1, value=text).font = NOTE_FONT
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=ncol)


def write_sheet_table(ws, start_row, headers, rows, widths=None, fmts=None, bold_last=False,
                      formula_cache=None, sheet_name=None):
    """写表头与数据行，并记录公式缓存值"""
    ncol = len(headers)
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
    """保存openpyxl工作簿并将formula_cache写入OOXML <v>节点，确保data_only=True/False双通"""
    wb.save(path)
    if not formula_cache:
        return
    NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    ET.register_namespace("", NS)

    with zipfile.ZipFile(path, "r") as zin:
        files = {name: zin.read(name) for name in zin.namelist()}

    # 映射 sheet_name -> xl/worksheets/sheetN.xml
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


# ============ 1. 基础维度定义（8大母婴细分品类 & 5大跨境渠道 & 北美3合作门店） ============
CATEGORIES = [
    ("CAT-01", "高端智能出行大件", "婴儿推车、安全座椅与新生儿提篮", "高客单耐用耐用品"),
    ("CAT-02", "轻便喂养与水具", "防胀气奶瓶、吸管杯与便携恒温水壶", "高频刚需轻小件"),
    ("CAT-03", "日常耗材纸尿裤与湿巾", "日夜用纸尿裤、拉拉裤与婴儿湿巾", "高频高复购消耗品"),
    ("CAT-04", "婴童睡眠与家居纺品", "床品套、护脊床垫、隔尿垫与睡袋", "高溢价家居织品"),
    ("CAT-05", "智能喂养电器与监测", "智能辅食机、调奶器与额温枪", "科技合规驱动品类"),
    ("CAT-06", "敏感肌婴童洗护与护理", "二类婴儿洗发沐浴、护臀膏与润肤乳", "效期敏感型护理品"),
    ("CAT-07", "蒙氏早教益智玩具", "早教积木、感统球与季节主题益智品", "场景礼品与早教品"),
    ("CAT-08", "季节性出行配件与服配", "推车雨罩、保暖脚套与加厚连体衣", "季节性强/长尾服配"),
]
CAT_NAME = {c[0]: c[1] for c in CATEGORIES}

CHANNELS = [
    ("Amazon US", "USD", "北美站点FBA自营与VC供货，无我方VAT扣减（平台代收代缴州税），15%类目佣金"),
    ("Amazon EU（DE/UK）", "EUR", "德英泛欧站点EUR结算，含约16%综合VAT价内税折减（19%-20%税率结构），15%佣金+泛欧FBA费"),
    ("Shopify 独立站", "USD", "北美及泛欧DTC独立站，3.2%支付网关费，含欧区直邮预提VAT，无平台佣金"),
    ("TikTok Shop US/UK", "USD", "美英短视频与达人直播矩阵，含平台服务费及达人分销佣金，FBT/海外仓履约"),
    ("北美合作门店", "USD", "LA-P01（洛杉矶）/NY-P01（纽约）/SEA-P01（西雅图）三家母婴连锁合作体验店"),
]

STORES = [
    ("LA-P01", "洛杉矶（加州）", "美西核心亲子商圈体验店，主打大件推车试推、睡眠家居与高毛利礼盒"),
    ("NY-P01", "纽约（曼哈顿）", "美东高端母婴买手店，主打安全座椅、智能喂养电器与洗护礼盒"),
    ("SEA-P01", "西雅图（华盛顿州）", "西北雨季与亲子户外特色店，主打防胀气喂养、早教玩具与季节防雨/保暖配饰"),
]

# ============ 2. 原始流水构造（精确可复算：40条 渠道×品类 + 24条 合作门店×品类） ============
# 先定义北美合作门店 8品类×3店 明细，再求和得到「北美合作门店」渠道行，保证附件01 Sheet1 与 Sheet2 100%勾稽！
# (cat_id, store_id, gmv_usd, ly_gmv_usd, cogs_usd, freight_usd, rebate_comm_usd, local_fulfill_usd, units, returns, note)
STORE_DETAIL_RAW = [
    # CAT-01 高端智能出行大件（合作店主力体验导流，共$912,000）
    ("CAT-01", "LA-P01", 392000.00, 345000.00, 168500.00, 31200.00, 47040.00, 19600.00, 1980, 38, "LA门店推车试推主力"),
    ("CAT-01", "NY-P01", 336000.00, 298000.00, 144500.00, 26800.00, 40320.00, 16800.00, 1680, 32, "NY曼哈顿安全座椅陈列"),
    ("CAT-01", "SEA-P01", 184000.00, 168000.00, 79200.00, 14800.00, 22080.00, 9200.00, 930, 18, "SEA轻量推车体验专区"),
    # CAT-02 轻便喂养与水具（共$316,000）
    ("CAT-02", "LA-P01", 128000.00, 96000.00, 37100.00, 6400.00, 12800.00, 5120.00, 8900, 110, "奶瓶套装线下拉新"),
    ("CAT-02", "NY-P01", 112000.00, 86000.00, 32500.00, 5600.00, 11200.00, 4480.00, 7800, 95, "吸管杯与便携壶复购"),
    ("CAT-02", "SEA-P01", 76000.00, 60000.00, 22100.00, 3800.00, 7600.00, 3040.00, 5200, 65, "防胀气奶瓶试饮体验"),
    # CAT-03 日常耗材纸尿裤与湿巾（合作店仅做应急带货，共$218,000）
    ("CAT-03", "LA-P01", 92000.00, 84000.00, 41400.00, 13800.00, 9200.00, 6440.00, 8600, 42, "体验装及应急自提"),
    ("CAT-03", "NY-P01", 78000.00, 71000.00, 35100.00, 11700.00, 7800.00, 5460.00, 7300, 36, "都市家庭便携装"),
    ("CAT-03", "SEA-P01", 48000.00, 44000.00, 21600.00, 7200.00, 4800.00, 3360.00, 4500, 22, "湿巾连带补货"),
    # CAT-04 婴童睡眠与家居纺品（共$468,000）
    ("CAT-04", "LA-P01", 198000.00, 182000.00, 69300.00, 15840.00, 23760.00, 7920.00, 3650, 72, "新生儿睡眠礼盒高毛利区"),
    ("CAT-04", "NY-P01", 174000.00, 159000.00, 60900.00, 13920.00, 20880.00, 6960.00, 3200, 64, "护脊床垫样板间体验"),
    ("CAT-04", "SEA-P01", 96000.00, 89000.00, 33600.00, 7680.00, 11520.00, 3840.00, 1780, 35, "有机棉床品陈列"),
    # CAT-05 智能喂养电器与监测（共$162,000）
    ("CAT-05", "LA-P01", 68000.00, 56000.00, 25840.00, 4760.00, 8160.00, 2720.00, 920, 48, "辅食机现场演示台"),
    ("CAT-05", "NY-P01", 64000.00, 52000.00, 24320.00, 4480.00, 7680.00, 2560.00, 860, 44, "智能监测高端专柜"),
    ("CAT-05", "SEA-P01", 30000.00, 25000.00, 11400.00, 2100.00, 3600.00, 1200.00, 410, 21, "调奶器线下试用"),
    # CAT-06 敏感肌婴童洗护与护理（共$245,000）
    ("CAT-06", "LA-P01", 104000.00, 98000.00, 34320.00, 8320.00, 12480.00, 4160.00, 11200, 168, "敏肌洗护试用装导购"),
    ("CAT-06", "NY-P01", 89000.00, 84000.00, 29370.00, 7120.00, 10680.00, 3560.00, 9600, 144, "护臀膏与润肤乳连带"),
    ("CAT-06", "SEA-P01", 52000.00, 49000.00, 17160.00, 4160.00, 6240.00, 2080.00, 5600, 84, "有机洗护专架"),
    # CAT-07 蒙氏早教益智玩具（共$178,000）
    ("CAT-07", "LA-P01", 74000.00, 77000.00, 27380.00, 6660.00, 8880.00, 3700.00, 3100, 62, "早教互动试玩角"),
    ("CAT-07", "NY-P01", 62000.00, 65000.00, 22940.00, 5580.00, 7440.00, 3100.00, 2600, 52, "节日礼盒积木陈列"),
    ("CAT-07", "SEA-P01", 42000.00, 44000.00, 15540.00, 3780.00, 5040.00, 2100.00, 1760, 35, "感统球亲子活动"),
    # CAT-08 季节性出行配件与服配（共$84,000，尾货折价寄售）
    ("CAT-08", "LA-P01", 31000.00, 35000.00, 13950.00, 3100.00, 4650.00, 1860.00, 1720, 128, "尾货折扣陈列清仓"),
    ("CAT-08", "NY-P01", 28000.00, 32000.00, 12600.00, 2800.00, 4200.00, 1680.00, 1550, 118, "冬季连体衣特卖清库"),
    ("CAT-08", "SEA-P01", 25000.00, 28000.00, 11250.00, 2500.00, 3750.00, 1500.00, 1380, 102, "雨季防雨罩折扣清库"),
]

# 聚合合作门店按品类得到渠道5数据
STORE_AGG_CAT = {}
for row in STORE_DETAIL_RAW:
    cid = row[0]
    if cid not in STORE_AGG_CAT:
        STORE_AGG_CAT[cid] = [0.0, 0.0, 0.0, 0.0, 0.0, 0.0, 0, 0]
    STORE_AGG_CAT[cid][0] += row[2]  # gmv
    STORE_AGG_CAT[cid][1] += row[3]  # ly_gmv
    STORE_AGG_CAT[cid][2] += row[4]  # cogs
    STORE_AGG_CAT[cid][3] += row[5]  # freight
    STORE_AGG_CAT[cid][4] += row[6]  # comm/rebate
    STORE_AGG_CAT[cid][5] += row[7]  # fulfill
    STORE_AGG_CAT[cid][6] += row[8]  # units
    STORE_AGG_CAT[cid][7] += row[9]  # returns

# 定义其余4个渠道（Amazon US / Amazon EU / Shopify 独立站 / TikTok Shop US/UK）原始数据
# 注意：Amazon EU（DE/UK）的 gmv_orig, ly_orig, vat_orig, comm_orig, fba_orig 均为 EUR 原币！
# (cat_id, channel, curr, gmv_orig, ly_orig, vat_orig, cogs_usd, freight_usd, comm_orig, fba_orig, units, returns, note)
CHANNEL_4_RAW = [
    # --- CAT-01 高端智能出行大件 (~$5.86M, YoY~+11.5%, NetContrib~27.6%) ---
    ("CAT-01", "Amazon US", "USD", 2680000.00, 2410000.00, 0.00, 1139000.00, 241200.00, 402000.00, 187600.00, 13450, 740, "北美FBA大件主力站点"),
    ("CAT-01", "Amazon EU（DE/UK）", "EUR", 1185000.00, 1052000.00, 189600.00, 456000.00, 114000.00, 149310.00, 106650.00, 6240, 390, "EUR原币结算含DE/UK VAT"),
    ("CAT-01", "Shopify 独立站", "USD", 645000.00, 578000.00, 19350.00, 264450.00, 54825.00, 20640.00, 48375.00, 3120, 150, "独立站整车套装高客单"),
    ("CAT-01", "TikTok Shop US/UK", "USD", 315000.00, 275000.00, 9450.00, 132300.00, 28350.00, 47250.00, 25200.00, 1680, 102, "直播间轻便车演示带货"),

    # --- CAT-02 轻便喂养与水具 (~$3.39M, YoY~+28.5%, NetContrib~31.4%) ---
    ("CAT-02", "Amazon US", "USD", 1320000.00, 1065000.00, 0.00, 376200.00, 79200.00, 198000.00, 237600.00, 98500, 3250, "防胀气奶瓶US类目Top榜"),
    ("CAT-02", "Amazon EU（DE/UK）", "EUR", 615000.00, 472000.00, 98400.00, 162000.00, 39800.00, 77490.00, 104550.00, 47200, 1650, "欧洲站高速放量(EUR)"),
    ("CAT-02", "Shopify 独立站", "USD", 485000.00, 368000.00, 14550.00, 130950.00, 26675.00, 15520.00, 67900.00, 33800, 980, "独立站组合装复购"),
    ("CAT-02", "TikTok Shop US/UK", "USD", 595000.00, 425000.00, 17850.00, 166600.00, 35700.00, 107100.00, 95200.00, 44200, 1580, "TikTok达人短视频爆单核心"),

    # --- CAT-03 日常耗材纸尿裤与湿巾 (~$4.66M, YoY~+9.4%, NetContrib~18.5%, GMV占比~20.7%) ---
    ("CAT-03", "Amazon US", "USD", 2420000.00, 2235000.00, 0.00, 1040600.00, 314600.00, 363000.00, 314600.00, 238000, 4280, "S&S订阅复购核心入口"),
    ("CAT-03", "Amazon EU（DE/UK）", "EUR", 945000.00, 862000.00, 151200.00, 376000.00, 128000.00, 119070.00, 122850.00, 94500, 1890, "重货抛货头程+VAT压缩净利"),
    ("CAT-03", "Shopify 独立站", "USD", 385000.00, 348000.00, 11550.00, 157850.00, 46200.00, 12320.00, 50050.00, 35200, 610, "箱装订阅会员"),
    ("CAT-03", "TikTok Shop US/UK", "USD", 595000.00, 520000.00, 17850.00, 249900.00, 77350.00, 107100.00, 77350.00, 61500, 1230, "直播福利款引流拉新"),

    # --- CAT-04 婴童睡眠与家居纺品 (~$3.03M, YoY~+8.2%, NetContrib~28.8%) ---
    ("CAT-04", "Amazon US", "USD", 1180000.00, 1095000.00, 0.00, 389400.00, 94400.00, 177000.00, 177000.00, 26800, 1120, "护脊床垫与4件套主销"),
    ("CAT-04", "Amazon EU（DE/UK）", "EUR", 540000.00, 502000.00, 86400.00, 165000.00, 46500.00, 68040.00, 81000.00, 12600, 630, "欧洲仓SW-01睡袋动销放缓"),
    ("CAT-04", "Shopify 独立站", "USD", 545000.00, 495000.00, 16350.00, 174400.00, 40875.00, 17440.00, 65400.00, 11400, 410, "有机棉床品DTC高溢价"),
    ("CAT-04", "TikTok Shop US/UK", "USD", 242000.00, 224000.00, 7260.00, 82280.00, 19360.00, 41140.00, 31460.00, 6100, 290, "育儿场景睡袋短剧转化"),

    # --- CAT-05 智能喂养电器与监测 (~$1.45M, YoY~+16.2%, Market YoY=24.8%, Share~2.4%) ---
    ("CAT-05", "Amazon US", "USD", 640000.00, 552000.00, 0.00, 243200.00, 44800.00, 96000.00, 83200.00, 10400, 940, "FCC/UL认证主力，说明书退货偏高"),
    ("CAT-05", "Amazon EU（DE/UK）", "EUR", 268000.00, 228000.00, 42880.00, 93500.00, 19800.00, 33768.00, 34840.00, 4480, 430, "CE/UKCA多语言插头适配阶段"),
    ("CAT-05", "Shopify 独立站", "USD", 235000.00, 198000.00, 7050.00, 86950.00, 15275.00, 7520.00, 28200.00, 3650, 290, "独立站视频教程控退较好"),
    ("CAT-05", "TikTok Shop US/UK", "USD", 118000.00, 98000.00, 3540.00, 44840.00, 8260.00, 20060.00, 15340.00, 1920, 185, "辅食机评测短视频起量"),

    # --- CAT-06 敏感肌婴童洗护与护理 (~$2.05M, YoY~+6.4%, NetContrib~23.6% -> 防御品, Aging>=15%) ---
    ("CAT-06", "Amazon US", "USD", 880000.00, 828000.00, 0.00, 316800.00, 96800.00, 132000.00, 176000.00, 96000, 3360, "液体头程与FDA合规稳定"),
    ("CAT-06", "Amazon EU（DE/UK）", "EUR", 392000.00, 368000.00, 62720.00, 128000.00, 44500.00, 49392.00, 72520.00, 43800, 1680, "CPNP备案批次效期承压"),
    ("CAT-06", "Shopify 独立站", "USD", 268000.00, 251000.00, 8040.00, 91120.00, 26800.00, 8576.00, 42880.00, 27500, 880, "敏感肌套装复购稳定"),
    ("CAT-06", "TikTok Shop US/UK", "USD", 226000.00, 212000.00, 6780.00, 79100.00, 24860.00, 38420.00, 38420.00, 25400, 990, "妈妈博主日常护理搭配"),

    # --- CAT-07 蒙氏早教益智玩具 (~$1.42M, YoY~-3.2% 边界不触-6%, NetContrib~22.6%, Aging>=15%) ---
    ("CAT-07", "Amazon US", "USD", 595000.00, 618000.00, 0.00, 214200.00, 53550.00, 89250.00, 101150.00, 25800, 1210, "日常积木稳态但Q4圣诞款竞争加剧"),
    ("CAT-07", "Amazon EU（DE/UK）", "EUR", 275000.00, 285000.00, 44000.00, 91000.00, 26500.00, 34650.00, 46750.00, 12200, 640, "欧洲EN71标签整改拖累动销"),
    ("CAT-07", "Shopify 独立站", "USD", 185000.00, 189000.00, 5550.00, 64750.00, 14800.00, 5920.00, 25900.00, 7800, 320, "蒙氏组合礼盒"),
    ("CAT-07", "TikTok Shop US/UK", "USD", 160000.00, 165000.00, 4800.00, 57600.00, 14400.00, 27200.00, 24000.00, 7200, 380, "感统球直播引流"),

    # --- CAT-08 季节性出行配件与服配 (~$0.68M, YoY~-11.5% < -6%, Aging~24.5% >=15% -> 清仓品) ---
    ("CAT-08", "Amazon US", "USD", 285000.00, 324000.00, 0.00, 125400.00, 28500.00, 42750.00, 57000.00, 16200, 2180, "白牌低价冲击严重，退货高"),
    ("CAT-08", "Amazon EU（DE/UK）", "EUR", 148000.00, 168000.00, 23680.00, 59500.00, 16200.00, 18648.00, 29600.00, 8600, 1260, "欧洲冬季滞销触发长期仓储费"),
    ("CAT-08", "Shopify 独立站", "USD", 78000.00, 88000.00, 2340.00, 33540.00, 7020.00, 2496.00, 12480.00, 4300, 480, "独立站清库专区"),
    ("CAT-08", "TikTok Shop US/UK", "USD", 70000.00, 79000.00, 2100.00, 30800.00, 7000.00, 11900.00, 12600.00, 4100, 560, "清仓折扣直播测试"),
]

# 组装全部40条流水（按品类顺序、渠道顺序）
TX_ROWS = []
tx_seq = 1
c4_idx = {(r[0], r[1]): r for r in CHANNEL_4_RAW}
for cid, cname, _, _ in CATEGORIES:
    for ch_name, curr, _ in CHANNELS:
        if ch_name == "北美合作门店":
            agg = STORE_AGG_CAT[cid]
            TX_ROWS.append({
                "tx_id": f"TX-{tx_seq:02d}",
                "cat_id": cid, "cat_name": cname, "channel": ch_name, "currency": "USD",
                "gmv_orig": f2(agg[0]), "ly_orig": f2(agg[1]), "vat_orig": 0.00,
                "comm_orig": f2(agg[4]), "fba_orig": f2(agg[5]),
                "cogs_usd": f2(agg[2]), "freight_usd": f2(agg[3]),
                "units": agg[6], "returns": agg[7],
                "note": "LA-P01/NY-P01/SEA-P01三店明细加总（见Sheet2）",
            })
        else:
            r = c4_idx[(cid, ch_name)]
            TX_ROWS.append({
                "tx_id": f"TX-{tx_seq:02d}",
                "cat_id": cid, "cat_name": cname, "channel": ch_name, "currency": r[2],
                "gmv_orig": f2(r[3]), "ly_orig": f2(r[4]), "vat_orig": f2(r[5]),
                "comm_orig": f2(r[8]), "fba_orig": f2(r[9]),
                "cogs_usd": f2(r[6]), "freight_usd": f2(r[7]),
                "units": r[10], "returns": r[11], "note": r[12],
            })
        tx_seq += 1

# ============ 3. 附件02 细分市场规模与竞争（8品类） ============
MARKET_DATA = {
    "CAT-01": {"sam_usd": 115000000.00, "mkt_yoy": 0.088, "cr3": 0.46, "comp": "欧美高端耐用品品牌（$249-$699价格带）",
               "comp_level": "高认证门槛", "rnd_mult": 1.2, "cert_desc": "ASTM F833 / FMVSS 213 / EN 1888 / ECE R129"},
    "CAT-02": {"sam_usd": 54000000.00, "mkt_yoy": 0.175, "cr3": 0.39, "comp": "国际母婴喂养头部品牌（$9.9-$45价格带）",
               "comp_level": "常规认证", "rnd_mult": 1.0, "cert_desc": "FDA食品接触 / LFGB / BPA-Free"},
    "CAT-03": {"sam_usd": 210000000.00, "mkt_yoy": 0.062, "cr3": 0.64, "comp": "全球快消巨头与环保纸尿裤品牌（$10-$42箱装）",
               "comp_level": "常规认证", "rnd_mult": 1.0, "cert_desc": "OEKO-TEX / CPSIA基础检测"},
    "CAT-04": {"sam_usd": 68000000.00, "mkt_yoy": 0.095, "cr3": 0.31, "comp": "北美有机棉睡眠品牌（$28-$149价格带）",
               "comp_level": "常规认证", "rnd_mult": 1.0, "cert_desc": "CPSC婴童床垫安全 / OEKO-TEX"},
    "CAT-05": {"sam_usd": 60400000.00, "mkt_yoy": 0.248, "cr3": 0.35, "comp": "欧美智能育儿科技品牌（$35-$199价格带）",
               "comp_level": "高认证门槛", "rnd_mult": 1.2, "cert_desc": "FCC / UL / CE-RED / RoHS / 额温FDA 510(k)"},
    "CAT-06": {"sam_usd": 82000000.00, "mkt_yoy": 0.085, "cr3": 0.51, "comp": "欧系药妆与天然洗护品牌（$8.9-$28价格带）",
               "comp_level": "高认证门槛", "rnd_mult": 1.2, "cert_desc": "FDA MoCRA / EU CPNP / CPSR毒理评估"},
    "CAT-07": {"sam_usd": 48000000.00, "mkt_yoy": 0.090, "cr3": 0.34, "comp": "北美订阅制早教木玩品牌（$19.9-$65价格带）",
               "comp_level": "常规认证", "rnd_mult": 1.0, "cert_desc": "ASTM F963 / EN71-1/2/3"},
    "CAT-08": {"sam_usd": 29000000.00, "mkt_yoy": -0.025, "cr3": 0.22, "comp": "亚马逊跨境白牌低价同质卖家（$12-$29价格带）",
               "comp_level": "常规认证", "rnd_mult": 1.0, "cert_desc": "基础纺织CPSC / REACH"},
}

# ============ 4. 附件03 跨境29个主力SKU库存、库龄与周转（严格聚合到8品类） ============
# (sku, name, cat_id, lifecycle, cost_usd, msrp_usd, unit_logistics_usd, hz_transit_qty, us_fba_qty, eu_fba_qty, age180_qty, weekly_sales, note)
SKU_RAW = [
    # CAT-01 出行大件（目标品类DOS > 95天，库龄 < 15%）
    ("BB-1000", "轻便婴儿车", "CAT-01", "成长期", 86.0, 199.0, 32.0, 1120, 1560, 840, 310, 265, "美欧主力热销款，海运补货周期长"),
    ("BB-1100", "双人折叠婴儿车", "CAT-01", "成长期", 132.0, 289.0, 44.0, 620, 740, 420, 185, 112, "大体积FBA超尺费敏感"),
    ("CS-200", "提篮式安全座椅", "CAT-01", "成长期", 58.0, 139.0, 21.0, 980, 1120, 680, 190, 186, "北美合作店试推重点款"),
    ("MB-300", "新生儿提篮", "CAT-01", "成熟期", 45.0, 119.0, 16.0, 640, 680, 560, 340, 118, "欧洲站旧批次略有滞销(18.1%)"),

    # CAT-02 轻便喂养与水具（高动销、低DOS <= 75天、低库龄）
    ("BF-150", "防胀气奶瓶150ml", "CAT-02", "成长期", 2.4, 8.9, 1.4, 4800, 7200, 3600, 680, 1850, "TikTok爆款入门装"),
    ("BF-250", "防胀气奶瓶250ml", "CAT-02", "成长期", 2.8, 9.9, 1.5, 4400, 6600, 3200, 580, 1620, "复购大流量SKU"),
    ("SC-250", "吸管杯250ml", "CAT-02", "成长期", 3.2, 12.9, 1.8, 2800, 4100, 2100, 420, 1080, "Shopify凑单主力"),
    ("PT-03", "便携恒温水壶1.5L", "CAT-02", "成长期", 8.4, 32.9, 4.2, 1150, 1680, 840, 240, 460, "外出喂养高客单升级款"),

    # CAT-03 日常耗材纸尿裤与湿巾（高周转 DOS <= 60天）
    ("NB-DB01", "纸尿裤日用NB", "CAT-03", "成熟期", 3.2, 9.9, 1.9, 6800, 10200, 4400, 960, 2850, "Amazon订阅S&S底盘"),
    ("NB-DB02", "纸尿裤夜用NB+", "CAT-03", "成熟期", 3.8, 11.9, 2.1, 5200, 7400, 3200, 720, 2240, "夜用防漏口碑款"),
    ("NB-Pull", "拉拉裤NB", "CAT-03", "成熟期", 4.1, 12.9, 2.2, 4100, 6200, 2700, 660, 1920, "学步期大童转化款"),
    ("FW-80", "婴儿湿巾80抽", "CAT-03", "成熟期", 1.1, 4.9, 0.9, 8800, 11600, 4900, 1250, 3900, "箱装引流耗材"),

    # CAT-04 婴童睡眠与家居纺品（品类库龄 < 15%，但 SW-01 穿透 > 20% & DOS > 120天！）
    ("BS-4P", "婴儿床品4件套", "CAT-04", "成熟期", 11.0, 39.9, 5.2, 1420, 1980, 960, 380, 360, "独立站常青礼盒"),
    ("CM-90", "护脊婴儿床垫90×190", "CAT-04", "成长期", 38.0, 99.0, 19.5, 480, 720, 340, 140, 125, "合作店样板主推款"),
    ("MP-60", "隔尿床笠60×80", "CAT-04", "成熟期", 2.8, 10.9, 1.4, 2400, 3400, 1500, 420, 620, "高频复购防水床笠"),
    ("NP-01", "婴儿床围护栏", "CAT-04", "成熟期", 12.0, 44.9, 6.2, 780, 1040, 480, 190, 195, "安全防护配件"),
    ("SW-01", "防惊跳睡袋", "CAT-04", "季节性", 7.8, 27.9, 3.1, 1250, 1480, 1920, 1380, 210, "欧洲站秋冬款积压，库龄>180天高风险穿透SKU"),

    # CAT-05 智能喂养电器与监测（DOS <= 90天，高认证退货需优化）
    ("FM-02", "智能辅食料理机", "CAT-05", "成长期", 24.0, 69.0, 8.5, 760, 1120, 480, 210, 188, "CE/UL多语言指南迭代中"),
    ("TP-02", "婴儿额温枪", "CAT-05", "成长期", 7.2, 29.9, 2.4, 1680, 2240, 960, 340, 415, "FDA 510(k)合规标品"),
    ("BW-02", "智能恒温调奶器", "CAT-05", "导入期", 21.0, 64.0, 7.6, 540, 780, 340, 120, 145, "2026重点孵化智能单品"),

    # CAT-06 敏感肌婴童洗护与护理（品类库龄 >= 15%，效期风险）
    ("BS-300", "二类婴儿洗发沐浴", "CAT-06", "成熟期", 2.2, 8.9, 1.2, 4800, 6800, 3800, 2480, 1320, "欧洲站批次效期12个月内预警"),
    ("CM-50", "护臀膏50ml", "CAT-06", "成熟期", 1.6, 7.9, 0.9, 5400, 7200, 3400, 2100, 1480, "湿巾/纸尿裤连带标品"),
    ("LOT-200", "有机金盏花润肤乳", "CAT-06", "成长期", 3.1, 13.9, 1.5, 3200, 4100, 2900, 2120, 780, "欧区CPNP备案款滞压20.8%"),

    # CAT-07 蒙氏早教益智玩具（品类库龄 >= 15% 且 DOS > 85天，TK-Xmas穿透高风险）
    ("TK-100", "早教积木100pcs", "CAT-07", "成熟期", 6.5, 24.9, 3.2, 1850, 2450, 1150, 680, 420, "常规蒙氏常青款"),
    ("SW-60", "婴儿感统球60cm", "CAT-07", "成熟期", 4.8, 19.9, 2.4, 1620, 2100, 980, 520, 380, "室内感统基础款"),
    ("TK-Xmas", "圣诞主题积木", "CAT-07", "季节性", 8.9, 34.9, 3.8, 720, 1040, 1180, 1080, 115, "去年圣诞备货过量，库龄与周转双高风险"),

    # CAT-08 季节性出行配件与服配（全面清仓冻结补货）
    ("BB-Rain", "婴儿车防风防雨罩", "CAT-08", "衰退清库", 3.5, 14.9, 1.7, 940, 1380, 1240, 920, 195, "全网折扣清仓，停止返单"),
    ("CM-Winter", "加厚连体睡衣NB", "CAT-08", "衰退清库", 5.2, 22.9, 2.3, 860, 1220, 1140, 820, 165, "尺码退货率高，合作店尾货特卖"),
    ("BB-Foot", "推车保暖脚套", "CAT-08", "衰退清库", 6.8, 26.9, 2.9, 640, 920, 880, 560, 118, "季节性尾货清仓冻结补货"),
]

# ============ 5. 附件04 角色权重与约束规则定义 ============
ROLE_WEIGHTS = {
    "明星品": {"ad_w": Decimal("1.35"), "stock_w": Decimal("1.30"), "rnd_w": Decimal("3.0"), "dos_max": 75.0,
               "action_tpl": "核心加码：扩大TikTok达人直播与Shopify复购，优先保障美欧海外仓备货与合规升级"},
    "培育品": {"ad_w": Decimal("1.50"), "stock_w": Decimal("1.20"), "rnd_w": Decimal("4.0"), "dos_max": 90.0,
               "action_tpl": "孵化攻坚：倾斜合规认证/新品研发池解决FCC/CE痛点与说明书退货，定向放量"},
    "流量品": {"ad_w": Decimal("1.10"), "stock_w": Decimal("1.05"), "rnd_w": Decimal("0.5"), "dos_max": 60.0,
               "action_tpl": "高频引流：严控头程海运拼柜与FBA成本，维持高周转S&S订阅拉新而不盲目堆高价广告"},
    "利润品": {"ad_w": Decimal("0.90"), "stock_w": Decimal("0.95"), "rnd_w": Decimal("1.5"), "dos_max": 95.0,
               "action_tpl": "稳利增效：依托LA/NY/SEA合作店体验导流降低退货；若周转超95天上限触发0.85备货压降"},
    "防御品": {"ad_w": Decimal("0.70"), "stock_w": Decimal("0.80"), "rnd_w": Decimal("1.0"), "dos_max": 85.0,
               "action_tpl": "控仓守成：严控效期与季节备货，搭配核心品类捆绑连带，优先消化超180天滞销库存"},
    "清仓品": {"ad_w": Decimal("0.15"), "stock_w": Decimal("0.00"), "rnd_w": Decimal("0.0"), "dos_max": None,
               "action_tpl": "冻结清库：新增备货归零($0)，广告仅留清仓尾货兜底，经独立站/合作店特卖回笼现金"},
}


# ============ 6. 写 5 份原始输入附件 (.xlsx) ============
def build_attachments():
    # --- 附件01：跨境渠道销售与费用明细 ---
    wb1 = openpyxl.Workbook()
    ws1 = wb1.active
    ws1.title = "分渠道品类经营流水"
    write_title(ws1, f"棉朵BloomBaby 跨境渠道销售与费用流水明细（窗口：{WINDOW}，基准：{ASOF}）", 15)
    put_note(ws1, 2, "注：Amazon EU（DE/UK）以EUR原币列示GMV/去年GMV/VAT/佣金/FBA费；采购成本与头程均以USD列示；合作门店为LA/NY/SEA汇总。", 15)
    h1 = ["流水ID", "品类ID", "品类名称", "渠道", "结算币种", "含税GMV(原币)", "去年同期GMV(原币)",
          "VAT税费(原币)", "商品采购成本(USD)", "跨境头程费(USD)", "平台佣金与支付费(原币)",
          "FBA或海外仓履约费(原币)", "销量(件)", "退货件数", "渠道运营备注"]
    r1 = [[t["tx_id"], t["cat_id"], t["cat_name"], t["channel"], t["currency"], t["gmv_orig"],
           t["ly_orig"], t["vat_orig"], t["cogs_usd"], t["freight_usd"], t["comm_orig"],
           t["fba_orig"], t["units"], t["returns"], t["note"]] for t in TX_ROWS]
    write_sheet_table(ws1, 3, h1, r1,
                      widths=[9, 9, 22, 20, 9, 15, 16, 14, 15, 14, 18, 19, 10, 10, 34],
                      fmts={6: "#,##0.00", 7: "#,##0.00", 8: "#,##0.00", 9: "#,##0.00", 10: "#,##0.00",
                            11: "#,##0.00", 12: "#,##0.00", 13: "#,##0", 14: "#,##0"})

    ws1_s2 = wb1.create_sheet("北美合作门店明细")
    write_title(ws1_s2, "北美合作门店（LA-P01 / NY-P01 / SEA-P01）分品类经营明细（币种：USD）", 12)
    put_note(ws1_s2, 2, "本表24行按品类加总须100%等于Sheet1「北美合作门店」对应8行数据。", 12)
    h1_2 = ["门店ID", "所在城市", "品类ID", "品类名称", "含税GMV(USD)", "去年同期GMV(USD)",
            "商品采购成本(USD)", "跨境头程费(USD)", "陈列返利与佣金(USD)", "本地配送履约费(USD)", "销量(件)", "退货件数"]
    store_city = {s[0]: s[1] for s in STORES}
    r1_2 = [[r[1], store_city[r[1]], r[0], CAT_NAME[r[0]], r[2], r[3], r[4], r[5], r[6], r[7], r[8], r[9]]
            for r in STORE_DETAIL_RAW]
    write_sheet_table(ws1_s2, 3, h1_2, r1_2,
                      widths=[10, 16, 9, 22, 15, 16, 15, 14, 17, 17, 10, 10],
                      fmts={5: "#,##0.00", 6: "#,##0.00", 7: "#,##0.00", 8: "#,##0.00", 9: "#,##0.00",
                            10: "#,##0.00", 11: "#,##0", 12: "#,##0"})

    ws1_s3 = wb1.create_sheet("渠道费率与汇率参数")
    write_title(ws1_s3, "2026跨境渠道费率结构与集团汇率锚点", 4)
    write_sheet_table(ws1_s3, 3, ["参数项", "参数值", "适用范围", "口径说明"], [
        ["USD/CNY 汇率锚点", 7.10, "全跨境USD折CNY对照", "逐品类汇总后按 ROUND(USD*7.10, 2) 折算人民币"],
        ["EUR/CNY 汇率锚点", 7.80, "Amazon EU（DE/UK）EUR折算", "EUR折USD公式：ROUND(原币EUR * 7.80 / 7.10, 2)"],
        ["Amazon US 佣金与税费", "15%佣金 + FBA按件 + 0%我方VAT", "北美Amazon自营/VC", "美国州销售税平台代收代缴，不从含税GMV扣减"],
        ["Amazon EU（DE/UK）", "15%佣金 + 泛欧FBA + 16%综合VAT折减", "德国19%/英国20%加权净税负", "原币EUR结算，先扣除VAT得到不含税净营收"],
        ["Shopify 独立站", "3.2%支付网关 + 3%欧区预提VAT", "美欧DTC独立站", "无平台佣金，欧美海外仓直发+本地快递"],
        ["TikTok Shop US/UK", "15%-18%平台及达人佣金 + 3%UK VAT", "美英内容电商矩阵", "含短视频/直播达人分佣与FBT履约费"],
        ["北美合作门店", "10%-15%陈列返利 + 本地仓直拨履约", "LA-P01 / NY-P01 / SEA-P01", "线下试推体验转化，降低大件/睡袋退货率"],
    ], widths=[24, 34, 28, 46])
    wb1.save(os.path.join(ATT, "附件01_跨境渠道销售与费用明细.xlsx"))

    # --- 附件02：跨境市场格局与竞争分析 ---
    wb2 = openpyxl.Workbook()
    ws2 = wb2.active
    ws2.title = "细分市场规模与竞争"
    write_title(ws2, f"棉朵BloomBaby 北美与欧洲8大母婴细分市场容量、增速与竞争格局（基准：{ASOF}）", 8)
    put_note(ws2, 2, "我方区域市场份额 = 我方品类含税GMV(USD) / 北美与欧洲可服务市场容量SAM(USD)，须由附件01与本表关联复算。", 8)
    r2 = []
    for cid, cname, _, _ in CATEGORIES:
        m = MARKET_DATA[cid]
        r2.append([cid, cname, m["sam_usd"], m["mkt_yoy"], m["cr3"], m["comp"], m["comp_level"], m["rnd_mult"]])
    write_sheet_table(ws2, 3,
                      ["品类ID", "品类名称", "北美与欧洲SAM容量(USD)", "区域市场同比增速", "区域CR3集中度",
                       "主力竞品与价格带", "合规认证复杂度", "认证复杂度系数"],
                      r2,
                      widths=[9, 22, 22, 16, 15, 34, 15, 14],
                      fmts={3: "#,##0.00", 4: "0.0%", 5: "0.0%", 8: "0.0"})

    ws2_s2 = wb2.create_sheet("区域合规与渠道趋势")
    write_title(ws2_s2, "北美（CPSC/FCC/FDA）与欧洲（CE/CPNP/EPR）合规认证周期与市场趋势", 5)
    write_sheet_table(ws2_s2, 3,
                      ["品类ID", "品类名称", "核心认证要求", "认证周期与壁垒", "2026区域增长驱动力"],
                      [[cid, cname, MARKET_DATA[cid]["cert_desc"],
                        "4-8个月，需第三方实验室与临床/射频测试" if MARKET_DATA[cid]["rnd_mult"] > 1 else "1-2个月常规检测",
                        "智能安全与高颜值轻便需求" if cid in ("CAT-01", "CAT-02", "CAT-05") else "刚需复购与消费分级"]
                       for cid, cname, _, _ in CATEGORIES],
                      widths=[9, 22, 36, 32, 34])
    wb2.save(os.path.join(ATT, "附件02_跨境市场格局与竞争分析.xlsx"))

    # --- 附件03：跨境SKU与库龄头程明细 ---
    wb3 = openpyxl.Workbook()
    ws3 = wb3.active
    ws3.title = "跨境SKU库存与库龄明细"
    write_title(ws3, f"棉朵BloomBaby 跨境29个主力SKU库存、库龄与动销明细（基准：{ASOF}）", 14)
    put_note(ws3, 2, "库存货值按采购成本(USD)核算；品类库龄>180天占比 = 同品类SKU库龄>180天货值之和 / 同品类总库存货值。", 14)
    h3 = ["SKU编码", "商品名称", "品类ID", "品类名称", "生命周期", "采购成本(USD)", "建议零售价(USD)",
          "单件头程与FBA费(USD)", "杭州仓与在途(件)", "北美FBA仓(件)", "欧洲FBA仓(件)",
          "库龄>180天件数(件)", "近90天周均销量(件)", "主滞销/风险说明"]
    r3 = [[s[0], s[1], s[2], CAT_NAME[s[2]], s[3], s[4], s[5], s[6], s[7], s[8], s[9], s[10], s[11], s[12]]
          for s in SKU_RAW]
    write_sheet_table(ws3, 3, h3, r3,
                      widths=[11, 20, 9, 22, 10, 14, 14, 18, 15, 13, 13, 16, 17, 34],
                      fmts={6: "#,##0.00", 7: "#,##0.00", 8: "#,##0.00", 9: "#,##0", 10: "#,##0",
                            11: "#,##0", 12: "#,##0", 13: "#,##0"})

    ws3_s2 = wb3.create_sheet("SKU头程与仓配说明")
    write_title(ws3_s2, "跨境SKU物流头程、FBA超尺费与180天库龄惩罚规则说明", 3)
    write_sheet_table(ws3_s2, 3, ["项目", "标准/阈值", "业务影响"], [
        ["总库存统计口径", "杭州仓及在途 + 北美FBA仓 + 欧洲FBA仓", "覆盖全链路占用资金货值"],
        ["SKU级高风险触发阈值", "库龄>180天占比 >= 20.0% 或 周转天数DOS > 120.0天", "即使品类级未触发15%红线，仍须穿透清库"],
        ["FBA长期仓储费(LTSF)", "库龄>180天将触发美欧月度附加仓储费", "高单价大件与季节性睡袋/圣诞积木最敏感"],
        ["DOS周转天数公式", "库存货值 / (近90天周均销量 × 采购成本 / 7)", "按货值加权反映资金实际占用天数"],
    ], widths=[24, 42, 42])
    wb3.save(os.path.join(ATT, "附件03_跨境SKU与库龄头程明细.xlsx"))

    # --- 附件04：2026跨境资源池与投入约束 ---
    wb4 = openpyxl.Workbook()
    ws4 = wb4.active
    ws4.title = "三池资源预算与权重"
    write_title(ws4, "棉朵BloomBaby 2026年度北美与欧洲跨境线三池可配置资源预算与角色权重", 6)
    write_sheet_table(ws4, 3, ["资源池名称", "年度可用预算(USD)", "人民币对照(CNY=7.10)", "分配基数", "角色权重与调节机制", "用途说明"], [
        ["池一：跨境广告投放池", float(POOL_AD_USD), float(usd_to_cny(POOL_AD_USD)), "含税GMV(USD)",
         "GMV × 广告角色权重", "Amazon PPC / TikTok GMV Max / Google & Meta"],
        ["池二：海外仓备货额度池", float(POOL_STOCK_USD), float(usd_to_cny(POOL_STOCK_USD)), "供应链补货基数(采购+头程USD)",
         "基数 × 备货基准系数 × 周转压降(0.85或清仓0)", "支持2026美欧海外仓滚动备货与海运头程"],
        ["池三：合规认证与新品研发池", float(POOL_RND_USD), float(usd_to_cny(POOL_RND_USD)), "角色基权 × 认证复杂度系数",
         "角色基权 × 认证复杂度系数(1.2高/1.0常规)", "CE/UKCA/FCC/FDA认证及2026新品开模"],
        ["三池总计", float(POOL_TOTAL_USD), float(usd_to_cny(POOL_TOTAL_USD)), "-", "全额分池独立配置", "严格按CR-10尾差调平至分位"],
    ], widths=[26, 18, 20, 26, 34, 36], fmts={2: "#,##0.00", 3: "#,##0.00"}, bold_last=True)

    ws4.cell(row=9, column=1, value="六大战略角色资源配置参数表（CR-09 / CR-10 权威输入）").font = SECT_FONT
    write_sheet_table(ws4, 10,
                      ["战略角色", "广告角色权重", "备货基准系数", "研发认证基权", "周转上限DOS(天)", "周转超限调节/备注"],
                      [[role, float(v["ad_w"]), float(v["stock_w"]), float(v["rnd_w"]),
                        v["dos_max"] if v["dos_max"] is not None else "冻结补货",
                        "清仓品备货系数强制=0.00" if role == "清仓品" else "超DOS上限时备货系数再乘0.85"]
                       for role, v in ROLE_WEIGHTS.items()],
                      widths=[14, 14, 14, 14, 18, 34], fmts={2: "0.00", 3: "0.00", 4: "0.0"})

    ws4_s2 = wb4.create_sheet("战略约束与红线指标")
    write_title(ws4_s2, "2026跨境品类组合战略约束与护栏红线（CONS-01 ~ CONS-06）", 4)
    write_sheet_table(ws4_s2, 3, ["约束编号", "约束名称", "红线阈值", "校验公式与业务解释"], [
        ["CONS-01", "培育品类目名额限制", "1 <= 培育品数量 <= 2", "防止分散研发认证资源，聚焦高增速低份额蓝海"],
        ["CONS-02", "清仓品新增备货冻结", "清仓品备货额度 = $0.00", "已触发双清仓红线的品类严禁再占用海外仓现金流"],
        ["CONS-03", "清仓品广告比例上限", "清仓品广告 / 总广告池 <= 1.50%", "仅允许极少折扣引流清尾货，不得常规投流"],
        ["CONS-04", "未来引擎研发认证倾斜", "(明星品+培育品)合规研发 / 池三 >= 55.0%", "确保认证与开模预算集中于增长引擎"],
        ["CONS-05", "单品类资源集中度上限", "单一品类三池总资源 / $7,650,000 <= 32.0%", "避免单一品类过度吸金造成组合失衡"],
        ["CONS-06", "全品牌加权净贡献率底线", "全品牌总跨境净贡献额 / 不含税净营收 >= 24.0%", "扣除头程/FBA/佣金/VAT后的跨境底盘健康度"],
    ], widths=[12, 24, 34, 48])
    wb4.save(os.path.join(ATT, "附件04_2026跨境资源池与投入约束.xlsx"))

    # --- 附件05：品类角色判定规则与口径标准 ---
    wb5 = openpyxl.Workbook()
    ws5 = wb5.active
    ws5.title = "判定规则树_CR01至CR12"
    write_title(ws5, "棉朵BloomBaby 跨境品类角色判定规则树与资源测算标准（CR-01 ~ CR-12）", 5)
    write_sheet_table(ws5, 3, ["规则编号", "规则名称", "执行顺序", "判定条件/精确公式", "输出结论与口径说明"], [
        ["CR-01", "币种折算与经营指标聚合", "前置计算",
         "EUR折USD = ROUND(原币EUR*7.80/7.10, 2)；不含税净营收 = 含税GMV - VAT；跨境净贡献 = 净营收 - 采购成本 - 头程 - 佣金 - FBA履约；净贡献率 = 净贡献 / 净营收；GMV占比分母 = 8品类含税GMV合计(USD)",
         "严格区分产品毛利率与扣除头程/FBA/佣金/VAT后的跨境净贡献率；CNY对照 = ROUND(USD*7.10, 2)"],
        ["CR-02", "角色判定首个命中原则", "优先序总控",
         "按 CR-03 → CR-04 → CR-05 → CR-06 → CR-07 → CR-08 顺序逐条判定",
         "任一品类首个命中即锁定战略角色，后续规则不再重复判定"],
        ["CR-03", "清仓品判定规则", "第1优先",
         "GMV同比增速 < -6.0% 且 品类库龄>180天占比 >= 15.0%",
         "判定「清仓品」；同比未跌破-6.0%者（如-3.2%）不命中本规则"],
        ["CR-04", "培育品判定规则", "第2优先",
         "区域市场同比增速 >= 20.0%（附件02）且 我方区域市场份额 <= 4.0%",
         "判定「培育品」；市场份额 = 我方GMV(USD) / 区域SAM(USD)"],
        ["CR-05", "流量品判定规则", "第3优先",
         "跨境净贡献率 <= 22.0% 且 GMV占比 >= 15.0%",
         "判定「流量品」；必须双条件同时满足"],
        ["CR-06", "明星品判定规则", "第4优先",
         "GMV同比增速 >= 18.0% 且 跨境净贡献率 >= 26.0%",
         "判定「明星品」；高增长+高净贡献双强引擎"],
        ["CR-07", "利润品判定规则", "第5优先",
         "跨境净贡献率 >= 26.0%（且未命中CR-03~CR-06）",
         "判定「利润品」；核心现金牛利润支柱"],
        ["CR-08", "防御品判定规则", "第6兜底",
         "未命中 CR-03 ~ CR-07 的全部其余品类",
         "判定「防御品」；稳态连带或待消化库存品类"],
        ["CR-09", "四维风险与SKU穿透识别", "独立核验",
         "①品类库龄>=15.0%红灯；②DOS>角色上限(明星75/流量60/利润95/培育90/防御85)黄灯；③退货率>=8.0%预警；④单SKU库龄>=20.0%或DOS>120天穿透高风险",
         "独立于角色树输出预警；即使品类整体库龄<15%仍须穿透标出高风险SKU"],
        ["CR-10", "三池资源配置与尾差调平", "资源测算",
         "池一=240万×(GMV×广告权重)/Σ；池二=480万×(补货基数×备货系数×超限0.85)/Σ；池三=45万×(研发基权×认证系数)/Σ；每池分位尾差统一调平至该池加权得分最高品类",
         "保证三池加总严格等于 $2,400,000 / $4,800,000 / $450,000"],
        ["CR-11", "分渠道与合作店资源协同", "渠道落地",
         "结合5渠道与LA-P01/NY-P01/SEA-P01特征制定差异化运营动作",
         "如大件借合作店降退货、喂养发力TikTok+Shopify、智能品优先CE/FCC"],
        ["CR-12", "战略约束校验与敏感性", "终审闭环",
         "核验CONS-01~06全部6项红线，并对比角色加权方案vs历史GMV惯性方案及汇率/头程压力测试",
         "输出可审计的组合健康度报告"],
    ], widths=[10, 22, 12, 46, 40])

    ws5_s2 = wb5.create_sheet("数据口径与汇率说明")
    write_title(ws5_s2, "权威字段口径、边界案例说明与尾差处理", 3)
    write_sheet_table(ws5_s2, 3, ["口径主题", "权威定义", "边界与注意事项"], [
        ["EUR 折算 USD 精度", "ROUND(原币EUR × 7.80 / 7.10, 2)", "禁止1:1视同USD，禁止先加总后乱改系数；逐行折算后求和"],
        ["USD 折算 CNY 精度", "ROUND(USD × 7.10, 2)", "各品类CNY对照按行ROUND后加总，与总池直乘可能存在分位差异须注明"],
        ["净贡献率分母", "不含税净营收(USD) = 含税GMV(USD) - VAT税费(USD)", "注意GMV占比分母用含税GMV合计，净贡献率分母用不含税净营收"],
        ["供应链补货基数", "商品采购成本(USD) + 跨境头程费(USD)", "作为池二海外仓备货额度池的基础消耗基数"],
        ["库龄与周转聚合", "由附件03同品类SKU按采购成本货值加总聚合", "CAT-04整体库龄<15%但不掩盖单SKU SW-01穿透风险"],
        ["清仓同比边界", "严格小于 -6.0% 方触发CR-03", "CAT-07同比-3.2%虽高库龄但不判清仓，判防御+库龄周转双预警"],
    ], widths=[22, 44, 46])

    ws5_s3 = wb5.create_sheet("交付物验收标准_AC01至AC08")
    write_title(ws5_s3, "《2026跨境品类角色定位与资源配置报告.xlsx》验收标准", 3)
    write_sheet_table(ws5_s3, 3, ["标准编号", "验收要求", "复核方式"], [
        ["AC-01", "7个Sheet齐全且含真实Excel公式（SUM/SUMIFS/IF/ROUND/INDEX-MATCH）", "核对Sheet名称与公式存在性"],
        ["AC-02", "EUR折USD与5渠道/3合作店明细100%勾稽无误", "合作店三店加总=渠道5；40行折算与品类表一致"],
        ["AC-03", "8品类角色按CR-02~CR-08规则树全部判定准确并标注命中规则", "核对明星1/培育1/流量1/利润2/防御2/清仓1"],
        ["AC-04", "29SKU全部完成库龄与DOS计算并穿透SW-01等高风险SKU", "核对SKU聚合与品类库龄/DOS一致"],
        ["AC-05", "三池预算严格等于$2,400,000 / $4,800,000 / $450,000（合计$7,650,000）", "核对尾差调平后零误差及7.10 CNY对照"],
        ["AC-06", "CR-09四维风险识别完整，CAT-01周转超限触发0.85倍备货压降", "核对预警清单与系数联动"],
        ["AC-07", "CONS-01~06全部6项战略红线量化核验全部达标", "核对约束校验表"],
        ["AC-08", "敏感性与惯性对比（角色加权vs历史GMV）及汇率/头程压力测试完整", "核对Sheet7对比差额与敏感性区间"],
    ], widths=[12, 48, 42])
    wb5.save(os.path.join(ATT, "附件05_品类角色判定规则与口径标准.xlsx"))


build_attachments()


# ============ 7. 严格从落盘附件回读并执行 CR-01 ~ CR-12 计算引擎 ============
def run_engine_from_attachments():
    w1 = openpyxl.load_workbook(os.path.join(ATT, "附件01_跨境渠道销售与费用明细.xlsx"), data_only=True)
    w2 = openpyxl.load_workbook(os.path.join(ATT, "附件02_跨境市场格局与竞争分析.xlsx"), data_only=True)
    w3 = openpyxl.load_workbook(os.path.join(ATT, "附件03_跨境SKU与库龄头程明细.xlsx"), data_only=True)
    w4 = openpyxl.load_workbook(os.path.join(ATT, "附件04_2026跨境资源池与投入约束.xlsx"), data_only=True)

    # 读取附件01 Sheet1 (40行) & Sheet2 (24行)
    tx_disk = []
    for row in w1["分渠道品类经营流水"].iter_rows(min_row=4, max_row=43, values_only=True):
        tx_id, cid, cname, ch, curr, gmv_o, ly_o, vat_o, cogs_u, fr_u, comm_o, fba_o, units, rets, note = row
        if curr == "EUR":
            gmv_usd = eur_to_usd(gmv_o)
            ly_usd = eur_to_usd(ly_o)
            vat_usd = eur_to_usd(vat_o)
            comm_usd = eur_to_usd(comm_o)
            fba_usd = eur_to_usd(fba_o)
        else:
            gmv_usd = d2(gmv_o)
            ly_usd = d2(ly_o)
            vat_usd = d2(vat_o)
            comm_usd = d2(comm_o)
            fba_usd = d2(fba_o)
        cogs_usd = d2(cogs_u)
        fr_usd = d2(fr_u)
        net_rev = gmv_usd - vat_usd
        direct_cost = fr_usd + comm_usd + fba_usd
        net_contrib = net_rev - cogs_usd - direct_cost
        tx_disk.append({
            "tx_id": tx_id, "cat_id": cid, "cat_name": cname, "channel": ch, "currency": curr,
            "gmv_orig": d2(gmv_o), "ly_orig": d2(ly_o), "vat_orig": d2(vat_o),
            "comm_orig": d2(comm_o), "fba_orig": d2(fba_o),
            "gmv_usd": gmv_usd, "ly_usd": ly_usd, "vat_usd": vat_usd,
            "net_rev_usd": net_rev, "cogs_usd": cogs_usd, "freight_usd": fr_usd,
            "comm_usd": comm_usd, "fba_usd": fba_usd, "direct_cost_usd": direct_cost,
            "net_contrib_usd": net_contrib, "units": int(units), "returns": int(rets), "note": note
        })

    # 校验合作门店加总与渠道5一致
    store_disk = []
    store_sum_by_cat = defaultdict(lambda: [Decimal("0.00")] * 6 + [0, 0])
    store_agg = defaultdict(lambda: {
        "cats": 0, "gmv": Decimal("0.00"), "ly": Decimal("0.00"),
        "cogs": Decimal("0.00"), "freight": Decimal("0.00"),
        "comm": Decimal("0.00"), "fulfill": Decimal("0.00"), "units": 0, "returns": 0
    })
    for row in w1["北美合作门店明细"].iter_rows(min_row=4, max_row=27, values_only=True):
        sid, city, cid, cname, gmv, ly, cogs, fr, comm, ful, u, ret = row
        store_disk.append(row)
        s_arr = store_sum_by_cat[cid]
        for idx, v in enumerate((gmv, ly, cogs, fr, comm, ful)):
            s_arr[idx] += d2(v)
        s_arr[6] += int(u)
        s_arr[7] += int(ret)

        sa = store_agg[sid]
        sa["city"] = city
        sa["cats"] += 1
        sa["gmv"] += d2(gmv)
        sa["ly"] += d2(ly)
        sa["cogs"] += d2(cogs)
        sa["freight"] += d2(fr)
        sa["comm"] += d2(comm)
        sa["fulfill"] += d2(ful)
        sa["units"] += int(u)
        sa["returns"] += int(ret)

    for tx in tx_disk:
        if tx["channel"] == "北美合作门店":
            s_arr = store_sum_by_cat[tx["cat_id"]]
            assert tx["gmv_usd"] == s_arr[0]
            assert tx["ly_usd"] == s_arr[1]
            assert tx["cogs_usd"] == s_arr[2]
            assert tx["freight_usd"] == s_arr[3]
            assert tx["comm_usd"] == s_arr[4]
            assert tx["fba_usd"] == s_arr[5]
            assert tx["units"] == s_arr[6]
            assert tx["returns"] == s_arr[7]

    # 读取附件02 市场信息
    mkt_disk = {}
    for row in w2["细分市场规模与竞争"].iter_rows(min_row=4, max_row=11, values_only=True):
        cid, cname, sam, myoy, cr3, comp, clevel, rmult = row
        mkt_disk[cid] = {
            "sam_usd": d2(sam), "mkt_yoy": float(myoy), "cr3": float(cr3),
            "comp_level": clevel, "rnd_mult": Decimal(str(rmult))
        }

    # 读取附件03 SKU信息并聚合
    skus_disk = []
    sku_cat_agg = defaultdict(lambda: {
        "sku_count": 0, "total_qty": 0, "inv_val": Decimal("0.00"),
        "age180_val": Decimal("0.00"), "daily_cogs": Decimal("0"), "high_risk_skus": []
    })
    for row in w3["跨境SKU库存与库龄明细"].iter_rows(min_row=4, max_row=32, values_only=True):
        sku, sname, cid, cname, lc, cost, msrp, logi, hz, us, eu, a180, wsales, note = row
        tot_qty = int(hz) + int(us) + int(eu)
        cost_d = d2(cost)
        inv_val = (Decimal(tot_qty) * cost_d).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
        a180_val = (Decimal(int(a180)) * cost_d).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
        a180_pct = float(a180_val / inv_val)
        daily_c = Decimal(int(wsales)) * cost_d / Decimal("7")
        dos = float((inv_val / daily_c).quantize(Decimal("0.1"), rounding=ROUND_HALF_UP))
        is_hr = (a180_pct >= 0.20) or (dos > 120.0)
        skus_disk.append({
            "sku": sku, "name": sname, "cat_id": cid, "cat_name": cname, "lifecycle": lc,
            "cost": cost_d, "msrp": d2(msrp), "logi": d2(logi),
            "hz": int(hz), "us": int(us), "eu": int(eu), "tot_qty": tot_qty,
            "inv_val": inv_val, "age180_qty": int(a180), "age180_val": a180_val,
            "age180_pct": a180_pct, "weekly_sales": int(wsales), "daily_cogs": daily_c,
            "dos": dos, "high_risk": is_hr, "note": note
        })
        sca = sku_cat_agg[cid]
        sca["sku_count"] += 1
        sca["total_qty"] += tot_qty
        sca["inv_val"] += inv_val
        sca["age180_val"] += a180_val
        sca["daily_cogs"] += daily_c
        if is_hr:
            sca["high_risk_skus"].append(f"{sku}({a180_pct*100:.1f}%/{dos:.1f}天)")

    # 聚合8个品类P&L与KPI
    cat_agg = {}
    total_gmv_usd = sum((t["gmv_usd"] for t in tx_disk), Decimal("0.00"))
    for cid, cname, desc, pos in CATEGORIES:
        rows = [t for t in tx_disk if t["cat_id"] == cid]
        gmv = sum((r["gmv_usd"] for r in rows), Decimal("0.00"))
        ly = sum((r["ly_usd"] for r in rows), Decimal("0.00"))
        vat = sum((r["vat_usd"] for r in rows), Decimal("0.00"))
        net_rev = gmv - vat
        cogs = sum((r["cogs_usd"] for r in rows), Decimal("0.00"))
        freight = sum((r["freight_usd"] for r in rows), Decimal("0.00"))
        comm = sum((r["comm_usd"] for r in rows), Decimal("0.00"))
        fba = sum((r["fba_usd"] for r in rows), Decimal("0.00"))
        net_contrib = net_rev - cogs - freight - comm - fba
        units = sum(r["units"] for r in rows)
        returns = sum(r["returns"] for r in rows)

        gmv_share = float(gmv / total_gmv_usd)
        yoy = float((gmv - ly) / ly)
        gross_margin = float((net_rev - cogs) / net_rev)
        net_margin = float(net_contrib / net_rev)
        ret_rate = returns / units

        mkt = mkt_disk[cid]
        our_share = float(gmv / mkt["sam_usd"])
        sca = sku_cat_agg[cid]
        age180_pct = float(sca["age180_val"] / sca["inv_val"])
        dos = float((sca["inv_val"] / sca["daily_cogs"]).quantize(Decimal("0.1"), rounding=ROUND_HALF_UP))

        # CR-02 ~ CR-08 首个命中判定
        if yoy < -0.06 and age180_pct >= 0.15:
            role, rule_id = "清仓品", "CR-03"
        elif mkt["mkt_yoy"] >= 0.20 and our_share <= 0.04:
            role, rule_id = "培育品", "CR-04"
        elif net_margin <= 0.22 and gmv_share >= 0.15:
            role, rule_id = "流量品", "CR-05"
        elif yoy >= 0.18 and net_margin >= 0.26:
            role, rule_id = "明星品", "CR-06"
        elif net_margin >= 0.26:
            role, rule_id = "利润品", "CR-07"
        else:
            role, rule_id = "防御品", "CR-08"

        # CR-09 风险判定
        rw = ROLE_WEIGHTS[role]
        dos_max = rw["dos_max"]
        aging_alert = age180_pct >= 0.15
        if role == "清仓品":
            dos_status = "冻结补货(强制去化)"
            dos_breach = False
        else:
            dos_breach = dos > dos_max
            dos_status = "周转超限预警" if dos_breach else "达标"
        ret_alert = ret_rate >= 0.08

        cat_agg[cid] = {
            "cat_id": cid, "cat_name": cname,
            "gmv_usd": gmv, "gmv_cny": usd_to_cny(gmv), "gmv_share": gmv_share,
            "ly_usd": ly, "yoy": yoy, "vat_usd": vat, "net_rev_usd": net_rev,
            "cogs_usd": cogs, "freight_usd": freight, "comm_usd": comm, "fba_usd": fba,
            "net_contrib_usd": net_contrib, "gross_margin": gross_margin, "net_margin": net_margin,
            "units": units, "returns": returns, "ret_rate": ret_rate,
            "sam_usd": mkt["sam_usd"], "our_share": our_share, "mkt_yoy": mkt["mkt_yoy"],
            "comp_level": mkt["comp_level"], "rnd_mult": mkt["rnd_mult"],
            "supply_base_usd": cogs + freight,
            "sku_count": sca["sku_count"], "inv_val_usd": sca["inv_val"],
            "age180_val_usd": sca["age180_val"], "age180_pct": age180_pct, "dos": dos,
            "high_risk_sku_cnt": len(sca["high_risk_skus"]), "high_risk_skus": sca["high_risk_skus"],
            "role": role, "rule_id": rule_id,
            "dos_max": dos_max, "dos_breach": dos_breach, "dos_status": dos_status,
            "aging_alert": aging_alert, "ret_alert": ret_alert,
        }

    # CR-10 三池资源预算测算（完全模拟Excel公式及尾差调平）
    ad_scores, stock_scores, rnd_scores = {}, {}, {}
    for cid, c in cat_agg.items():
        rw = ROLE_WEIGHTS[c["role"]]
        ad_w = rw["ad_w"]
        ad_scores[cid] = c["gmv_usd"] * ad_w
        eff_stock_w = Decimal("0.00") if c["role"] == "清仓品" else (
            rw["stock_w"] * (Decimal("0.85") if c["dos_breach"] else Decimal("1.00"))
        )
        stock_scores[cid] = c["supply_base_usd"] * eff_stock_w
        rnd_scores[cid] = rw["rnd_w"] * c["rnd_mult"]
        c["ad_w"] = ad_w
        c["ad_score"] = ad_scores[cid]
        c["stock_eff_w"] = eff_stock_w
        c["stock_score"] = stock_scores[cid]
        c["rnd_base_w"] = rw["rnd_w"]
        c["rnd_score"] = rnd_scores[cid]

    def allocate_pool(pool_total, score_map, prefix):
        sum_s = sum(score_map.values(), Decimal("0"))
        max_s = max(score_map.values())
        max_cids = [k for k, v in score_map.items() if v == max_s]
        assert len(max_cids) == 1, f"{prefix} max score tie: {max_cids}"
        max_cid = max_cids[0]
        raw_map = {}
        for k, s in score_map.items():
            raw_map[k] = (pool_total * s / sum_s).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
        diff = pool_total - sum(raw_map.values(), Decimal("0.00"))
        for k in score_map:
            adj = diff if k == max_cid else Decimal("0.00")
            final_v = raw_map[k] + adj
            cat_agg[k][f"{prefix}_raw"] = raw_map[k]
            cat_agg[k][f"{prefix}_adj"] = adj
            cat_agg[k][f"{prefix}_usd"] = final_v
        assert sum((cat_agg[k][f"{prefix}_usd"] for k in score_map), Decimal("0.00")) == pool_total
        return sum_s, max_cid, diff

    ad_sum_s, ad_adj_cid, ad_diff = allocate_pool(POOL_AD_USD, ad_scores, "ad")
    st_sum_s, st_adj_cid, st_diff = allocate_pool(POOL_STOCK_USD, stock_scores, "stock")
    rn_sum_s, rn_adj_cid, rn_diff = allocate_pool(POOL_RND_USD, rnd_scores, "rnd")

    for cid, c in cat_agg.items():
        c["tot_res_usd"] = c["ad_usd"] + c["stock_usd"] + c["rnd_usd"]
        c["tot_res_cny"] = usd_to_cny(c["tot_res_usd"])
        c["tot_res_share"] = float(c["tot_res_usd"] / POOL_TOTAL_USD)
        # 历史GMV惯性配置方案对比（同口径尾差调平至GMV最大品类）
        raw_base = (POOL_TOTAL_USD * c["gmv_usd"] / total_gmv_usd).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
        c["baseline_raw_usd"] = raw_base

    max_gmv_cid = max(cat_agg.keys(), key=lambda k: cat_agg[k]["gmv_usd"])
    base_diff = POOL_TOTAL_USD - sum((cat_agg[k]["baseline_raw_usd"] for k in cat_agg), Decimal("0.00"))
    for k in cat_agg:
        adj = base_diff if k == max_gmv_cid else Decimal("0.00")
        cat_agg[k]["baseline_adj_usd"] = adj
        cat_agg[k]["baseline_usd"] = cat_agg[k]["baseline_raw_usd"] + adj
        cat_agg[k]["delta_vs_base_usd"] = cat_agg[k]["tot_res_usd"] - cat_agg[k]["baseline_usd"]
        cat_agg[k]["delta_vs_base_pct"] = float(cat_agg[k]["delta_vs_base_usd"] / cat_agg[k]["baseline_usd"])

    # 校验全部6项战略约束 CONS-01 ~ CONS-06
    cult_cnt = sum(1 for c in cat_agg.values() if c["role"] == "培育品")
    clear_stock = sum((c["stock_usd"] for c in cat_agg.values() if c["role"] == "清仓品"), Decimal("0.00"))
    clear_ad_share = float(sum((c["ad_usd"] for c in cat_agg.values() if c["role"] == "清仓品"), Decimal("0.00")) / POOL_AD_USD)
    star_cult_rnd_share = float(sum((c["rnd_usd"] for c in cat_agg.values() if c["role"] in ("明星品", "培育品")), Decimal("0.00")) / POOL_RND_USD)
    max_cat_res_share = max(c["tot_res_share"] for c in cat_agg.values())
    tot_net_rev = sum((c["net_rev_usd"] for c in cat_agg.values()), Decimal("0.00"))
    tot_net_contrib = sum((c["net_contrib_usd"] for c in cat_agg.values()), Decimal("0.00"))
    tot_net_margin = float(tot_net_contrib / tot_net_rev)

    constraints = [
        ("CONS-01", "培育品类目数量 1~2 个", f"{cult_cnt} 个", 1 <= cult_cnt <= 2),
        ("CONS-02", "清仓品新增备货额度 = $0.00", f"${clear_stock:,.2f}", clear_stock == Decimal("0.00")),
        ("CONS-03", "清仓品广告占总广告池 <= 1.50%", f"{clear_ad_share*100:.2f}%", clear_ad_share <= 0.015),
        ("CONS-04", "(明星+培育)合获研发认证池 >= 55.0%", f"{star_cult_rnd_share*100:.2f}%", star_cult_rnd_share >= 0.55),
        ("CONS-05", "单一品类三池总资源占比 <= 32.0%", f"{max_cat_res_share*100:.2f}%", max_cat_res_share <= 0.32),
        ("CONS-06", "全品牌加权净贡献率 >= 24.0%", f"{tot_net_margin*100:.2f}%", tot_net_margin >= 0.24),
    ]
    for cid_c, _, val_s, ok in constraints:
        assert ok, f"Constraint failed: {cid_c} = {val_s}"

    return {
        "tx_disk": tx_disk,
        "store_disk": store_disk,
        "store_agg": dict(store_agg),
        "skus_disk": skus_disk,
        "cat_agg": cat_agg,
        "constraints": constraints,
        "pool_meta": {
            "ad_sum_s": ad_sum_s, "ad_adj_cid": ad_adj_cid, "ad_diff": ad_diff,
            "st_sum_s": st_sum_s, "st_adj_cid": st_adj_cid, "st_diff": st_diff,
            "rn_sum_s": rn_sum_s, "rn_adj_cid": rn_adj_cid, "rn_diff": rn_diff,
            "max_gmv_cid": max_gmv_cid, "base_diff": base_diff,
        }
    }


E = run_engine_from_attachments()
tx_disk = E["tx_disk"]
store_agg = E["store_agg"]
skus_disk = E["skus_disk"]
cat_agg = E["cat_agg"]
constraints = E["constraints"]
pool_meta = E["pool_meta"]


# ============ 8. 构建7-Sheet交付工作簿（全部关键指标使用真实Excel公式 + OOXML缓存值） ============
def build_deliverable():
    wb = openpyxl.Workbook()
    fcache = {}

    # ------------------------------------------------------------
    # Sheet 2: 分渠道经营与汇率折算 (rows 5..44 = 40 tx, row 45 = total)
    # ------------------------------------------------------------
    ws2 = wb.create_sheet("分渠道经营与汇率折算")
    write_title(ws2, f"棉朵BloomBaby 2026 北美与欧洲跨境线 · 分渠道经营与汇率折算（{WINDOW}）", 23)
    put_note(ws2, 2, "汇率折算公式(CR-01)：EUR折USD = ROUND(原币EUR × 7.80 / 7.10, 2)；不含税净营收 = 含税GMV(USD) - VAT(USD)；净贡献 = 净营收 - 采购 - 头程 - 佣金 - FBA履约。", 23)
    ws2.cell(row=3, column=1, value="一、40条分渠道分品类经营流水与折算明细").font = SECT_FONT

    h2 = ["流水ID", "品类ID", "品类名称", "渠道", "结算币种", "含税GMV(原币)", "去年同期GMV(原币)",
          "VAT税费(原币)", "平台佣金(原币)", "FBA/履约(原币)", "商品采购成本(USD)", "跨境头程费(USD)",
          "销量(件)", "退货件数", "含税GMV(USD)", "去年同期GMV(USD)", "VAT税费(USD)",
          "不含税净营收(USD)", "平台佣金(USD)", "FBA履约费(USD)", "跨境直接费用(USD)",
          "跨境净贡献额(USD)", "跨境净贡献率"]
    r2_rows = []
    for idx, t in enumerate(tx_disk):
        r = 5 + idx
        r2_rows.append([
            t["tx_id"], t["cat_id"], t["cat_name"], t["channel"], t["currency"],
            float(t["gmv_orig"]), float(t["ly_orig"]), float(t["vat_orig"]),
            float(t["comm_orig"]), float(t["fba_orig"]), float(t["cogs_usd"]), float(t["freight_usd"]),
            t["units"], t["returns"],
            (f'=IF(E{r}="EUR",ROUND(F{r}*7.8/7.1,2),F{r})', float(t["gmv_usd"])),
            (f'=IF(E{r}="EUR",ROUND(G{r}*7.8/7.1,2),G{r})', float(t["ly_usd"])),
            (f'=IF(E{r}="EUR",ROUND(H{r}*7.8/7.1,2),H{r})', float(t["vat_usd"])),
            (f'=O{r}-Q{r}', float(t["net_rev_usd"])),
            (f'=IF(E{r}="EUR",ROUND(I{r}*7.8/7.1,2),I{r})', float(t["comm_usd"])),
            (f'=IF(E{r}="EUR",ROUND(J{r}*7.8/7.1,2),J{r})', float(t["fba_usd"])),
            (f'=L{r}+S{r}+T{r}', float(t["direct_cost_usd"])),
            (f'=R{r}-K{r}-U{r}', float(t["net_contrib_usd"])),
            (f'=V{r}/R{r}', float(t["net_contrib_usd"] / t["net_rev_usd"])),
        ])
    tot_gmv = sum((t["gmv_usd"] for t in tx_disk), Decimal("0.00"))
    tot_ly = sum((t["ly_usd"] for t in tx_disk), Decimal("0.00"))
    tot_vat = sum((t["vat_usd"] for t in tx_disk), Decimal("0.00"))
    tot_nr = sum((t["net_rev_usd"] for t in tx_disk), Decimal("0.00"))
    tot_cogs = sum((t["cogs_usd"] for t in tx_disk), Decimal("0.00"))
    tot_fr = sum((t["freight_usd"] for t in tx_disk), Decimal("0.00"))
    tot_comm = sum((t["comm_usd"] for t in tx_disk), Decimal("0.00"))
    tot_fba = sum((t["fba_usd"] for t in tx_disk), Decimal("0.00"))
    tot_dir = tot_fr + tot_comm + tot_fba
    tot_nc = tot_nr - tot_cogs - tot_dir
    tot_units = sum(t["units"] for t in tx_disk)
    tot_rets = sum(t["returns"] for t in tx_disk)

    r2_rows.append([
        "合计", "-", "全品牌8品类×5渠道", "-", "USD主口径", "-", "-", "-", "-", "-",
        ("=SUM(K5:K44)", float(tot_cogs)), ("=SUM(L5:L44)", float(tot_fr)),
        ("=SUM(M5:M44)", tot_units), ("=SUM(N5:N44)", tot_rets),
        ("=SUM(O5:O44)", float(tot_gmv)), ("=SUM(P5:P44)", float(tot_ly)),
        ("=SUM(Q5:Q44)", float(tot_vat)), ("=SUM(R5:R44)", float(tot_nr)),
        ("=SUM(S5:S44)", float(tot_comm)), ("=SUM(T5:T44)", float(tot_fba)),
        ("=SUM(U5:U44)", float(tot_dir)), ("=SUM(V5:V44)", float(tot_nc)),
        ("=V45/R45", float(tot_nc / tot_nr)),
    ])
    write_sheet_table(ws2, 4, h2, r2_rows,
                      widths=[8, 8, 22, 18, 9, 13, 14, 13, 13, 13, 14, 13, 10, 9, 14, 15, 13, 15, 13, 13, 15, 15, 12],
                      fmts={6: "#,##0.00", 7: "#,##0.00", 8: "#,##0.00", 9: "#,##0.00", 10: "#,##0.00",
                            11: "#,##0.00", 12: "#,##0.00", 13: "#,##0", 14: "#,##0",
                            15: "#,##0.00", 16: "#,##0.00", 17: "#,##0.00", 18: "#,##0.00",
                            19: "#,##0.00", 20: "#,##0.00", 21: "#,##0.00", 22: "#,##0.00", 23: "0.0%"},
                      bold_last=True, formula_cache=fcache, sheet_name="分渠道经营与汇率折算")

    # Sheet 2 Section 2: 5大跨境渠道汇总 (rows 49..53, row 54 total)
    ws2.cell(row=47, column=1, value="二、5大跨境渠道汇总（均由Sheet2明细SUMIF实时汇总）").font = SECT_FONT
    ch_rows = []
    for idx, (ch_name, curr, _) in enumerate(CHANNELS):
        r = 49 + idx
        c_tx = [t for t in tx_disk if t["channel"] == ch_name]
        cg = sum((t["gmv_usd"] for t in c_tx), Decimal("0.00"))
        cly = sum((t["ly_usd"] for t in c_tx), Decimal("0.00"))
        cnr = sum((t["net_rev_usd"] for t in c_tx), Decimal("0.00"))
        cnc = sum((t["net_contrib_usd"] for t in c_tx), Decimal("0.00"))
        cu = sum(t["units"] for t in c_tx)
        cr = sum(t["returns"] for t in c_tx)
        ch_rows.append([
            ch_name, curr,
            (f"=SUMIF($D$5:$D$44,A{r},$O$5:$O$44)", float(cg)),
            (f"=C{r}/$C$54", float(cg / tot_gmv)),
            (f"=SUMIF($D$5:$D$44,A{r},$P$5:$P$44)", float(cly)),
            (f"=(C{r}-E{r})/E{r}", float((cg - cly) / cly)),
            (f"=SUMIF($D$5:$D$44,A{r},$R$5:$R$44)", float(cnr)),
            (f"=SUMIF($D$5:$D$44,A{r},$V$5:$V$44)", float(cnc)),
            (f"=H{r}/G{r}", float(cnc / cnr)),
            (f"=SUMIF($D$5:$D$44,A{r},$N$5:$N$44)/SUMIF($D$5:$D$44,A{r},$M$5:$M$44)", cr / cu),
            (f"=ROUND(C{r}*7.1,2)", float(usd_to_cny(cg))),
        ])
    ch_sum_cny = sum((usd_to_cny(sum((t["gmv_usd"] for t in tx_disk if t["channel"] == ch[0]), Decimal("0.00"))) for ch in CHANNELS), Decimal("0.00"))
    ch_rows.append([
        "全渠道合计", "USD主口径",
        ("=SUM(C49:C53)", float(tot_gmv)), ("=SUM(D49:D53)", 1.0),
        ("=SUM(E49:E53)", float(tot_ly)), ("=(C54-E54)/E54", float((tot_gmv - tot_ly) / tot_ly)),
        ("=SUM(G49:G53)", float(tot_nr)), ("=SUM(H49:H53)", float(tot_nc)),
        ("=H54/G54", float(tot_nc / tot_nr)), ("=N45/M45", tot_rets / tot_units),
        ("=SUM(K49:K53)", float(ch_sum_cny)),
    ])
    write_sheet_table(ws2, 48,
                      ["渠道名称", "原结算币种", "含税GMV(USD)", "渠道GMV占比", "去年同期GMV(USD)",
                       "渠道同比增速", "不含税净营收(USD)", "跨境净贡献额(USD)", "跨境净贡献率",
                       "渠道退货率", "含税GMV(CNY对照)"],
                      ch_rows,
                      fmts={3: "#,##0.00", 4: "0.0%", 5: "#,##0.00", 6: "0.0%", 7: "#,##0.00",
                            8: "#,##0.00", 9: "0.0%", 10: "0.0%", 11: "#,##0.00"},
                      bold_last=True, formula_cache=fcache, sheet_name="分渠道经营与汇率折算")

    # Sheet 2 Section 3: 北美合作门店三店汇总 & 24行门店明细 (detail rows 66..89, summary rows 58..61)
    ws2.cell(row=56, column=1, value="三、北美合作门店（LA-P01 / NY-P01 / SEA-P01）门店级汇总与渠道对账").font = SECT_FONT
    st_rows = []
    for idx, (sid, city, _) in enumerate(STORES):
        r = 58 + idx
        sa = store_agg[sid]
        nc = sa["gmv"] - sa["cogs"] - sa["freight"] - sa["comm"] - sa["fulfill"]
        st_rows.append([
            sid, city,
            (f"=COUNTIF($A$66:$A$89,A{r})", sa["cats"]),
            (f"=SUMIF($A$66:$A$89,A{r},$E$66:$E$89)", float(sa["gmv"])),
            (f"=SUMIF($A$66:$A$89,A{r},$F$66:$F$89)", float(sa["ly"])),
            (f"=(D{r}-E{r})/E{r}", float((sa["gmv"] - sa["ly"]) / sa["ly"])),
            (f"=SUMIF($A$66:$A$89,A{r},$G$66:$G$89)+SUMIF($A$66:$A$89,A{r},$H$66:$H$89)", float(sa["cogs"] + sa["freight"])),
            (f"=SUMIF($A$66:$A$89,A{r},$I$66:$I$89)+SUMIF($A$66:$A$89,A{r},$J$66:$J$89)", float(sa["comm"] + sa["fulfill"])),
            (f"=D{r}-G{r}-H{r}", float(nc)),
            (f"=I{r}/D{r}", float(nc / sa["gmv"])),
            (f"=SUMIF($A$66:$A$89,A{r},$K$66:$K$89)", sa["units"]),
            (f"=SUMIF($A$66:$A$89,A{r},$L$66:$L$89)/K{r}", sa["returns"] / sa["units"]),
        ])
    all_st_gmv = sum((sa["gmv"] for sa in store_agg.values()), Decimal("0.00"))
    all_st_ly = sum((sa["ly"] for sa in store_agg.values()), Decimal("0.00"))
    all_st_cf = sum((sa["cogs"] + sa["freight"] for sa in store_agg.values()), Decimal("0.00"))
    all_st_rf = sum((sa["comm"] + sa["fulfill"] for sa in store_agg.values()), Decimal("0.00"))
    all_st_nc = all_st_gmv - all_st_cf - all_st_rf
    all_st_u = sum(sa["units"] for sa in store_agg.values())
    all_st_ret = sum(sa["returns"] for sa in store_agg.values())
    st_rows.append([
        "合作门店小计", "三店合计",
        ("=SUM(C58:C60)", 24), ("=SUM(D58:D60)", float(all_st_gmv)),
        ("=SUM(E58:E60)", float(all_st_ly)), ("=(D61-E61)/E61", float((all_st_gmv - all_st_ly) / all_st_ly)),
        ("=SUM(G58:G60)", float(all_st_cf)), ("=SUM(H58:H60)", float(all_st_rf)),
        ("=SUM(I58:I60)", float(all_st_nc)), ("=I61/D61", float(all_st_nc / all_st_gmv)),
        ("=SUM(K58:K60)", all_st_u), ("=SUM(L66:L89)/K61", all_st_ret / all_st_u),
    ])
    write_sheet_table(ws2, 57,
                      ["门店ID", "所在城市", "覆盖品类行", "含税GMV(USD)", "去年同期GMV(USD)", "门店同比",
                       "采购+头程(USD)", "返利+本地履约(USD)", "净贡献额(USD)", "净贡献率", "销量(件)", "退货率"],
                      st_rows,
                      fmts={3: "#,##0", 4: "#,##0.00", 5: "#,##0.00", 6: "0.0%", 7: "#,##0.00",
                            8: "#,##0.00", 9: "#,##0.00", 10: "0.0%", 11: "#,##0", 12: "0.0%"},
                      bold_last=True, formula_cache=fcache, sheet_name="分渠道经营与汇率折算")

    ws2.cell(row=62, column=1, value="对账校验：合作门店三店小计GMV - 渠道5汇总GMV").font = HDR_FONT
    c_chk = ws2.cell(row=62, column=4, value="=D61-C53")
    c_chk.number_format = "#,##0.00"
    fcache[("分渠道经营与汇率折算", "D62")] = 0.0
    ws2.cell(row=62, column=5, value="=IF(ROUND(D62,2)=0,\"完全一致(0.00)\",\"差异\")")
    fcache[("分渠道经营与汇率折算", "E62")] = "完全一致(0.00)"

    ws2.cell(row=64, column=1, value="四、合作门店分品类原始明细（24行，来自附件01 Sheet2）").font = SECT_FONT
    store_city_m = {s[0]: s[1] for s in STORES}
    write_sheet_table(ws2, 65,
                      ["门店ID", "城市", "品类ID", "品类名称", "含税GMV(USD)", "去年同期GMV(USD)",
                       "商品采购成本(USD)", "跨境头程费(USD)", "陈列返利与佣金(USD)", "本地履约费(USD)", "销量(件)", "退货件数"],
                      [[r[1], store_city_m[r[1]], r[0], CAT_NAME[r[0]], r[2], r[3], r[4], r[5], r[6], r[7], r[8], r[9]]
                       for r in STORE_DETAIL_RAW],
                      fmts={5: "#,##0.00", 6: "#,##0.00", 7: "#,##0.00", 8: "#,##0.00", 9: "#,##0.00",
                            10: "#,##0.00", 11: "#,##0", 12: "#,##0"})

    # ------------------------------------------------------------
    # Sheet 4: SKU结构与库存周转聚合 (29 SKU rows 5..33, total row 34, 8-cat rows 38..45)
    # ------------------------------------------------------------
    ws4 = wb.create_sheet("SKU结构与库存周转聚合")
    write_title(ws4, f"棉朵BloomBaby 29个跨境主力SKU库存、库龄与周转聚合明细（基准：{ASOF}）", 20)
    put_note(ws4, 2, "SKU高风险判定(CR-09)：库龄>180天占比 >= 20.0% 或 周转天数DOS > 120.0天；品类库龄与DOS由本表下方8行SUMIF自下而上聚合。", 20)
    ws4.cell(row=3, column=1, value="一、29个跨境主力SKU明细（含实时公式计算）").font = SECT_FONT

    h4 = ["SKU编码", "商品名称", "品类ID", "品类名称", "生命周期", "采购成本(USD)", "建议零售价(USD)",
          "单件头程+FBA(USD)", "杭州仓与在途(件)", "北美FBA仓(件)", "欧洲FBA仓(件)", "总库存(件)",
          "库存货值(USD)", "库龄>180天(件)", "库龄>180天货值(USD)", "库龄>180天占比",
          "周均销量(件)", "日均销货成本(USD)", "周转天数(DOS)", "SKU高风险标记"]
    r4_rows = []
    for idx, s in enumerate(skus_disk):
        r = 5 + idx
        r4_rows.append([
            s["sku"], s["name"], s["cat_id"], s["cat_name"], s["lifecycle"],
            float(s["cost"]), float(s["msrp"]), float(s["logi"]),
            s["hz"], s["us"], s["eu"],
            (f"=I{r}+J{r}+K{r}", s["tot_qty"]),
            (f"=ROUND(L{r}*F{r},2)", float(s["inv_val"])),
            s["age180_qty"],
            (f"=ROUND(N{r}*F{r},2)", float(s["age180_val"])),
            (f"=O{r}/M{r}", s["age180_pct"]),
            s["weekly_sales"],
            (f"=Q{r}*F{r}/7", float(s["daily_cogs"])),
            (f"=ROUND(M{r}/R{r},1)", s["dos"]),
            (f'=IF(OR(P{r}>=0.2,S{r}>120),"高风险","正常")', "高风险" if s["high_risk"] else "正常"),
        ])
    tot_inv_qty = sum(s["tot_qty"] for s in skus_disk)
    tot_inv_val = sum((s["inv_val"] for s in skus_disk), Decimal("0.00"))
    tot_a180_qty = sum(s["age180_qty"] for s in skus_disk)
    tot_a180_val = sum((s["age180_val"] for s in skus_disk), Decimal("0.00"))
    tot_wsales = sum(s["weekly_sales"] for s in skus_disk)
    tot_dcogs = sum((s["daily_cogs"] for s in skus_disk), Decimal("0"))
    tot_dos = float((tot_inv_val / tot_dcogs).quantize(Decimal("0.1"), rounding=ROUND_HALF_UP))
    tot_hr_cnt = sum(1 for s in skus_disk if s["high_risk"])
    r4_rows.append([
        "全盘合计", "29个SKU", "-", "-", "-", "-", "-", "-",
        ("=SUM(I5:I33)", sum(s["hz"] for s in skus_disk)),
        ("=SUM(J5:J33)", sum(s["us"] for s in skus_disk)),
        ("=SUM(K5:K33)", sum(s["eu"] for s in skus_disk)),
        ("=SUM(L5:L33)", tot_inv_qty),
        ("=SUM(M5:M33)", float(tot_inv_val)),
        ("=SUM(N5:N33)", tot_a180_qty),
        ("=SUM(O5:O33)", float(tot_a180_val)),
        ("=O34/M34", float(tot_a180_val / tot_inv_val)),
        ("=SUM(Q5:Q33)", tot_wsales),
        ("=SUM(R5:R33)", float(tot_dcogs)),
        ("=ROUND(M34/R34,1)", tot_dos),
        (f'=COUNTIF(T5:T33,"高风险")&"个高风险"', f"{tot_hr_cnt}个高风险"),
    ])
    write_sheet_table(ws4, 4, h4, r4_rows,
                      widths=[10, 19, 8, 22, 10, 12, 12, 15, 13, 12, 12, 11, 14, 13, 16, 13, 12, 15, 12, 13],
                      fmts={6: "#,##0.00", 7: "#,##0.00", 8: "#,##0.00", 9: "#,##0", 10: "#,##0", 11: "#,##0",
                            12: "#,##0", 13: "#,##0.00", 14: "#,##0", 15: "#,##0.00", 16: "0.0%",
                            17: "#,##0", 18: "#,##0.00", 19: "0.0"},
                      bold_last=True, formula_cache=fcache, sheet_name="SKU结构与库存周转聚合")

    # Sheet 4 Section 2: 8品类SKU聚合汇总 (rows 38..45, row 46 total)
    ws4.cell(row=36, column=1, value="二、8大细分品类SKU结构、库龄与周转聚合表（供Sheet3关联）").font = SECT_FONT
    cat_sku_rows = []
    for idx, (cid, cname, _, _) in enumerate(CATEGORIES):
        r = 38 + idx
        c = cat_agg[cid]
        c_skus = [s for s in skus_disk if s["cat_id"] == cid]
        c_qty = sum(s["tot_qty"] for s in c_skus)
        c_dcogs = sum((s["daily_cogs"] for s in c_skus), Decimal("0"))
        cat_sku_rows.append([
            cid, cname,
            (f"=COUNTIF($C$5:$C$33,A{r})", c["sku_count"]),
            (f"=SUMIF($C$5:$C$33,A{r},$L$5:$L$33)", c_qty),
            (f"=SUMIF($C$5:$C$33,A{r},$M$5:$M$33)", float(c["inv_val_usd"])),
            (f"=SUMIF($C$5:$C$33,A{r},$O$5:$O$33)", float(c["age180_val_usd"])),
            (f"=F{r}/E{r}", c["age180_pct"]),
            (f"=SUMIF($C$5:$C$33,A{r},$R$5:$R$33)", float(c_dcogs)),
            (f"=ROUND(E{r}/H{r},1)", c["dos"]),
            (f'=COUNTIFS($C$5:$C$33,A{r},$T$5:$T$33,"高风险")', c["high_risk_sku_cnt"]),
            "、".join(c["high_risk_skus"]) if c["high_risk_skus"] else "无",
        ])
    cat_sku_rows.append([
        "合计", "全品牌8品类",
        ("=SUM(C38:C45)", len(skus_disk)), ("=SUM(D38:D45)", tot_inv_qty),
        ("=SUM(E38:E45)", float(tot_inv_val)), ("=SUM(F38:F45)", float(tot_a180_val)),
        ("=F46/E46", float(tot_a180_val / tot_inv_val)), ("=SUM(H38:H45)", float(tot_dcogs)),
        ("=ROUND(E46/H46,1)", tot_dos), ("=SUM(J38:J45)", tot_hr_cnt), "高风险SKU已全部穿透列示",
    ])
    write_sheet_table(ws4, 37,
                      ["品类ID", "品类名称", "SKU数", "总库存(件)", "库存货值(USD)", "库龄>180天货值(USD)",
                       "品类库龄>180天占比", "日均销货成本(USD)", "品类周转DOS(天)", "高风险SKU数", "高风险SKU明细"],
                      cat_sku_rows,
                      fmts={3: "#,##0", 4: "#,##0", 5: "#,##0.00", 6: "#,##0.00", 7: "0.0%",
                            8: "#,##0.00", 9: "0.0", 10: "#,##0"},
                      bold_last=True, formula_cache=fcache, sheet_name="SKU结构与库存周转聚合")

    # ------------------------------------------------------------
    # Sheet 3: 品类经营聚合与角色判定 (rows 4..11 = 8 cats, row 12 = total)
    # ------------------------------------------------------------
    ws3 = wb.create_sheet("品类经营聚合与角色判定")
    write_title(ws3, f"棉朵BloomBaby 2026 跨境8大细分品类经营指标聚合与角色判定（CR-01 ~ CR-08）", 26)
    put_note(ws3, 2, "判定优先序(CR-02)：CR-03清仓品(YoY<-6%且库龄>=15%) → CR-04培育品(市场增速>=20%且份额<=4%) → CR-05流量品(净贡献率<=22%且GMV占比>=15%) → CR-06明星品(YoY>=18%且净贡献率>=26%) → CR-07利润品(净贡献率>=26%) → CR-08防御品。", 26)

    h3 = ["品类ID", "品类名称", "含税GMV(USD)", "含税GMV(CNY)", "GMV占比", "去年同期GMV(USD)", "GMV同比增速",
          "VAT税费(USD)", "不含税净营收(USD)", "采购成本(USD)", "跨境头程(USD)", "平台佣金(USD)", "FBA履约(USD)",
          "跨境净贡献额(USD)", "产品毛利率", "跨境净贡献率", "退货率", "区域市场SAM(USD)", "我方市场份额",
          "市场同比增速", "供应链补货基数(USD)", "库龄>180天占比", "周转天数DOS", "判定战略角色", "命中规则", "核心判定依据"]
    r3_rows = []
    for idx, (cid, cname, _, _) in enumerate(CATEGORIES):
        r = 4 + idx
        c = cat_agg[cid]
        r3_rows.append([
            cid, cname,
            (f"=SUMIFS('分渠道经营与汇率折算'!$O$5:$O$44,'分渠道经营与汇率折算'!$B$5:$B$44,A{r})", float(c["gmv_usd"])),
            (f"=ROUND(C{r}*7.1,2)", float(c["gmv_cny"])),
            (f"=C{r}/$C$12", c["gmv_share"]),
            (f"=SUMIFS('分渠道经营与汇率折算'!$P$5:$P$44,'分渠道经营与汇率折算'!$B$5:$B$44,A{r})", float(c["ly_usd"])),
            (f"=(C{r}-F{r})/F{r}", c["yoy"]),
            (f"=SUMIFS('分渠道经营与汇率折算'!$Q$5:$Q$44,'分渠道经营与汇率折算'!$B$5:$B$44,A{r})", float(c["vat_usd"])),
            (f"=C{r}-H{r}", float(c["net_rev_usd"])),
            (f"=SUMIFS('分渠道经营与汇率折算'!$K$5:$K$44,'分渠道经营与汇率折算'!$B$5:$B$44,A{r})", float(c["cogs_usd"])),
            (f"=SUMIFS('分渠道经营与汇率折算'!$L$5:$L$44,'分渠道经营与汇率折算'!$B$5:$B$44,A{r})", float(c["freight_usd"])),
            (f"=SUMIFS('分渠道经营与汇率折算'!$S$5:$S$44,'分渠道经营与汇率折算'!$B$5:$B$44,A{r})", float(c["comm_usd"])),
            (f"=SUMIFS('分渠道经营与汇率折算'!$T$5:$T$44,'分渠道经营与汇率折算'!$B$5:$B$44,A{r})", float(c["fba_usd"])),
            (f"=I{r}-J{r}-K{r}-L{r}-M{r}", float(c["net_contrib_usd"])),
            (f"=(I{r}-J{r})/I{r}", c["gross_margin"]),
            (f"=N{r}/I{r}", c["net_margin"]),
            (f"=SUMIFS('分渠道经营与汇率折算'!$N$5:$N$44,'分渠道经营与汇率折算'!$B$5:$B$44,A{r})/SUMIFS('分渠道经营与汇率折算'!$M$5:$M$44,'分渠道经营与汇率折算'!$B$5:$B$44,A{r})", c["ret_rate"]),
            float(c["sam_usd"]),
            (f"=C{r}/R{r}", c["our_share"]),
            c["mkt_yoy"],
            (f"=J{r}+K{r}", float(c["supply_base_usd"])),
            (f"=INDEX('SKU结构与库存周转聚合'!$G$38:$G$45,MATCH(A{r},'SKU结构与库存周转聚合'!$A$38:$A$45,0))", c["age180_pct"]),
            (f"=INDEX('SKU结构与库存周转聚合'!$I$38:$I$45,MATCH(A{r},'SKU结构与库存周转聚合'!$A$38:$A$45,0))", c["dos"]),
            (f'=IF(AND(G{r}<-0.06,V{r}>=0.15),"清仓品",IF(AND(T{r}>=0.2,S{r}<=0.04),"培育品",IF(AND(P{r}<=0.22,E{r}>=0.15),"流量品",IF(AND(G{r}>=0.18,P{r}>=0.26),"明星品",IF(P{r}>=0.26,"利润品","防御品")))))', c["role"]),
            (f'=IF(AND(G{r}<-0.06,V{r}>=0.15),"CR-03",IF(AND(T{r}>=0.2,S{r}<=0.04),"CR-04",IF(AND(P{r}<=0.22,E{r}>=0.15),"CR-05",IF(AND(G{r}>=0.18,P{r}>=0.26),"CR-06",IF(P{r}>=0.26,"CR-07","CR-08")))))', c["rule_id"]),
            f"{c['rule_id']}→{c['role']}: YoY {c['yoy']*100:+.1f}%, 净贡献率 {c['net_margin']*100:.1f}%, 占比 {c['gmv_share']*100:.1f}%, 库龄 {c['age180_pct']*100:.1f}%",
        ])

    tot_gmv_cny_sum = sum((c["gmv_cny"] for c in cat_agg.values()), Decimal("0.00"))
    tot_sam = sum((c["sam_usd"] for c in cat_agg.values()), Decimal("0.00"))
    tot_sb = sum((c["supply_base_usd"] for c in cat_agg.values()), Decimal("0.00"))
    r3_rows.append([
        "合计", "全品牌8品类",
        ("=SUM(C4:C11)", float(tot_gmv)), ("=SUM(D4:D11)", float(tot_gmv_cny_sum)),
        ("=SUM(E4:E11)", 1.0), ("=SUM(F4:F11)", float(tot_ly)),
        ("=(C12-F12)/F12", float((tot_gmv - tot_ly) / tot_ly)),
        ("=SUM(H4:H11)", float(tot_vat)), ("=SUM(I4:I11)", float(tot_nr)),
        ("=SUM(J4:J11)", float(tot_cogs)), ("=SUM(K4:K11)", float(tot_fr)),
        ("=SUM(L4:L11)", float(tot_comm)), ("=SUM(M4:M11)", float(tot_fba)),
        ("=SUM(N4:N11)", float(tot_nc)), ("=(I12-J12)/I12", float((tot_nr - tot_cogs) / tot_nr)),
        ("=N12/I12", float(tot_nc / tot_nr)),
        ("='分渠道经营与汇率折算'!N45/'分渠道经营与汇率折算'!M45", tot_rets / tot_units),
        ("=SUM(R4:R11)", float(tot_sam)), ("=C12/R12", float(tot_gmv / tot_sam)),
        "-", ("=SUM(U4:U11)", float(tot_sb)),
        ("='SKU结构与库存周转聚合'!G46", float(tot_a180_val / tot_inv_val)),
        ("='SKU结构与库存周转聚合'!I46", tot_dos),
        "6大角色全覆盖", "CR-02~08", "全品牌加权净贡献率与组合均衡达标",
    ])
    write_sheet_table(ws3, 3, h3, r3_rows,
                      widths=[8, 22, 15, 16, 10, 15, 11, 13, 15, 14, 13, 13, 13, 15, 11, 12, 9, 16, 11, 11, 16, 13, 11, 11, 10, 38],
                      fmts={3: "#,##0.00", 4: "#,##0.00", 5: "0.0%", 6: "#,##0.00", 7: "0.0%",
                            8: "#,##0.00", 9: "#,##0.00", 10: "#,##0.00", 11: "#,##0.00", 12: "#,##0.00",
                            13: "#,##0.00", 14: "#,##0.00", 15: "0.0%", 16: "0.0%", 17: "0.0%",
                            18: "#,##0.00", 19: "0.0%", 20: "0.0%", 21: "#,##0.00", 22: "0.0%", 23: "0.0"},
                      bold_last=True, formula_cache=fcache, sheet_name="品类经营聚合与角色判定")

    # ------------------------------------------------------------
    # Sheet 5: 三池资源配置测算
    # ------------------------------------------------------------
    ws5 = wb.create_sheet("三池资源配置测算")
    write_title(ws5, f"棉朵BloomBaby 2026 跨境三池资源预算配置测算（总资源池 ${float(POOL_TOTAL_USD):,.2f} / ¥{float(usd_to_cny(POOL_TOTAL_USD)):,.2f}）", 25)
    put_note(ws5, 2, "CR-10规则：三池均采用加权公式四舍五入至分，分位尾差统一并入每池加权得分最高的品类，确保加总零误差。", 25)

    # 池总额参数区 (Row 3 header, Row 4 USD, Row 5 CNY)
    ws5.cell(row=3, column=1, value="预算池参数").font = HDR_FONT
    for ci, (lbl, val_u) in enumerate([
        ("池一：广告投放池(USD)", POOL_AD_USD),
        ("池二：海外仓备货池(USD)", POOL_STOCK_USD),
        ("池三：合规研发池(USD)", POOL_RND_USD),
        ("三池总资源(USD)", POOL_TOTAL_USD),
    ], 2):
        c1 = ws5.cell(row=3, column=ci, value=lbl)
        c1.font = HDR_FONT
        c1.fill = HDR_FILL
        c1.border = THIN_BORDER
        c2 = ws5.cell(row=4, column=ci, value=float(val_u))
        c2.number_format = "#,##0.00"
        c2.border = THIN_BORDER
        c3 = ws5.cell(row=5, column=ci, value=f"=ROUND({get_column_letter(ci)}4*7.1,2)")
        c3.number_format = "#,##0.00"
        c3.border = THIN_BORDER
        fcache[("三池资源配置测算", f"{get_column_letter(ci)}5")] = float(usd_to_cny(val_u))
    ws5.cell(row=4, column=1, value="年度可用预算(USD)").font = HDR_FONT
    ws5.cell(row=5, column=1, value="人民币对照(CNY=7.10)").font = HDR_FONT

    # 角色参数表 (Row 7 header, Rows 8..13 = 6 roles)
    ws5.cell(row=6, column=1, value="角色权重与周转上限参数表（引用附件04）").font = SECT_FONT
    write_sheet_table(ws5, 7,
                      ["战略角色", "广告权重", "备货基准系数", "研发基权", "周转上限DOS(天)", "周转超限压降系数", "清仓备货系数"],
                      [[role, float(v["ad_w"]), float(v["stock_w"]), float(v["rnd_w"]),
                        v["dos_max"] if v["dos_max"] is not None else 9999,
                        0.85, 0.0] for role, v in ROLE_WEIGHTS.items()],
                      fmts={2: "0.00", 3: "0.00", 4: "0.0", 5: "0.0", 6: "0.00", 7: "0.00"})

    # 主测算表 (Row 15 section, Row 16 header, Rows 17..24 = 8 cats, Row 25 = Total)
    ws5.cell(row=15, column=1, value="一、8大细分品类三池资源分配测算明细").font = SECT_FONT
    h5 = ["品类ID", "品类名称", "战略角色", "含税GMV(USD)", "供应链基数(USD)", "周转超限",
          "广告权重", "广告加权分", "广告初算(USD)", "广告调平", "广告最终预算(USD)",
          "备货有效系数", "备货加权分", "备货初算(USD)", "备货调平", "备货最终额度(USD)",
          "研发基权", "认证系数", "研发加权分", "研发初算(USD)", "研发调平", "研发最终预算(USD)",
          "品类总资源(USD)", "品类总资源(CNY)", "占总资源比"]
    r5_rows = []
    for idx, (cid, cname, _, _) in enumerate(CATEGORIES):
        r = 17 + idx
        cr = 4 + idx  # Sheet3 row
        c = cat_agg[cid]
        r5_rows.append([
            cid, cname,
            (f"='品类经营聚合与角色判定'!X{cr}", c["role"]),
            (f"='品类经营聚合与角色判定'!C{cr}", float(c["gmv_usd"])),
            (f"='品类经营聚合与角色判定'!U{cr}", float(c["supply_base_usd"])),
            (f'=IF(C{r}="清仓品","冻结",IF(\'品类经营聚合与角色判定\'!W{cr}>INDEX($E$8:$E$13,MATCH(C{r},$A$8:$A$13,0)),"是","否"))',
             "冻结" if c["role"] == "清仓品" else ("是" if c["dos_breach"] else "否")),
            (f"=INDEX($B$8:$B$13,MATCH(C{r},$A$8:$A$13,0))", float(c["ad_w"])),
            (f"=D{r}*G{r}", float(c["ad_score"])),
            (f"=ROUND($B$4*H{r}/$H$25,2)", float(c["ad_raw"])),
            (f"=IF(H{r}=MAX($H$17:$H$24),$B$4-SUM($I$17:$I$24),0)", float(c["ad_adj"])),
            (f"=I{r}+J{r}", float(c["ad_usd"])),
            (f'=IF(C{r}="清仓品",0,INDEX($C$8:$C$13,MATCH(C{r},$A$8:$A$13,0))*IF(F{r}="是",0.85,1))', float(c["stock_eff_w"])),
            (f"=E{r}*L{r}", float(c["stock_score"])),
            (f"=ROUND($C$4*M{r}/$M$25,2)", float(c["stock_raw"])),
            (f"=IF(M{r}=MAX($M$17:$M$24),$C$4-SUM($N$17:$N$24),0)", float(c["stock_adj"])),
            (f"=N{r}+O{r}", float(c["stock_usd"])),
            (f"=INDEX($D$8:$D$13,MATCH(C{r},$A$8:$A$13,0))", float(c["rnd_base_w"])),
            float(c["rnd_mult"]),
            (f"=Q{r}*R{r}", float(c["rnd_score"])),
            (f"=ROUND($D$4*S{r}/$S$25,2)", float(c["rnd_raw"])),
            (f"=IF(S{r}=MAX($S$17:$S$24),$D$4-SUM($T$17:$T$24),0)", float(c["rnd_adj"])),
            (f"=T{r}+U{r}", float(c["rnd_usd"])),
            (f"=K{r}+P{r}+V{r}", float(c["tot_res_usd"])),
            (f"=ROUND(W{r}*7.1,2)", float(c["tot_res_cny"])),
            (f"=W{r}/$W$25", c["tot_res_share"]),
        ])
    tot_res_cny_sum = sum((c["tot_res_cny"] for c in cat_agg.values()), Decimal("0.00"))
    r5_rows.append([
        "合计", "全品牌8品类", "-",
        ("=SUM(D17:D24)", float(tot_gmv)), ("=SUM(E17:E24)", float(tot_sb)), "-", "-",
        ("=SUM(H17:H24)", float(pool_meta["ad_sum_s"])),
        ("=SUM(I17:I24)", float(sum((c["ad_raw"] for c in cat_agg.values()), Decimal("0.00")))),
        ("=SUM(J17:J24)", float(pool_meta["ad_diff"])),
        ("=SUM(K17:K24)", float(POOL_AD_USD)), "-",
        ("=SUM(M17:M24)", float(pool_meta["st_sum_s"])),
        ("=SUM(N17:N24)", float(sum((c["stock_raw"] for c in cat_agg.values()), Decimal("0.00")))),
        ("=SUM(O17:O24)", float(pool_meta["st_diff"])),
        ("=SUM(P17:P24)", float(POOL_STOCK_USD)), "-", "-",
        ("=SUM(S17:S24)", float(pool_meta["rn_sum_s"])),
        ("=SUM(T17:T24)", float(sum((c["rnd_raw"] for c in cat_agg.values()), Decimal("0.00")))),
        ("=SUM(U17:U24)", float(pool_meta["rn_diff"])),
        ("=SUM(V17:V24)", float(POOL_RND_USD)),
        ("=SUM(W17:W24)", float(POOL_TOTAL_USD)),
        ("=SUM(X17:X24)", float(tot_res_cny_sum)),
        ("=SUM(Y17:Y24)", 1.0),
    ])
    write_sheet_table(ws5, 16, h5, r5_rows,
                      widths=[8, 22, 10, 14, 14, 10, 9, 14, 13, 9, 14, 11, 14, 13, 9, 14, 9, 9, 10, 13, 9, 14, 15, 15, 11],
                      fmts={4: "#,##0.00", 5: "#,##0.00", 7: "0.00", 8: "#,##0.00", 9: "#,##0.00", 10: "0.00", 11: "#,##0.00",
                            12: "0.00", 13: "#,##0.00", 14: "#,##0.00", 15: "0.00", 16: "#,##0.00",
                            17: "0.0", 18: "0.0", 19: "0.0", 20: "#,##0.00", 21: "0.00", 22: "#,##0.00",
                            23: "#,##0.00", 24: "#,##0.00", 25: "0.0%"},
                      bold_last=True, formula_cache=fcache, sheet_name="三池资源配置测算")

    # Sheet 5 Section 2: 战略约束护栏自动校验表 (rows 28..33)
    ws5.cell(row=26, column=1, value="二、战略约束与护栏自动校验（CONS-01 ~ CONS-06）").font = SECT_FONT
    cons_formulas = [
        ('=COUNTIF(C17:C24,"培育品")', sum(1 for c in cat_agg.values() if c["role"] == "培育品"),
         '=IF(AND(C28>=1,C28<=2),"达标","超标")', "0"),
        ('=SUMIF(C17:C24,"清仓品",P17:P24)', float(sum((c["stock_usd"] for c in cat_agg.values() if c["role"] == "清仓品"), Decimal("0.00"))),
         '=IF(ROUND(C29,2)=0,"达标","超标")', "#,##0.00"),
        ('=SUMIF(C17:C24,"清仓品",K17:K24)/K25', float(sum((c["ad_usd"] for c in cat_agg.values() if c["role"] == "清仓品"), Decimal("0.00")) / POOL_AD_USD),
         '=IF(C30<=0.015,"达标","超标")', "0.00%"),
        ('=(SUMIF(C17:C24,"明星品",V17:V24)+SUMIF(C17:C24,"培育品",V17:V24))/V25',
         float(sum((c["rnd_usd"] for c in cat_agg.values() if c["role"] in ("明星品", "培育品")), Decimal("0.00")) / POOL_RND_USD),
         '=IF(C31>=0.55,"达标","超标")', "0.0%"),
        ('=MAX(Y17:Y24)', max(c["tot_res_share"] for c in cat_agg.values()),
         '=IF(C32<=0.32,"达标","超标")', "0.0%"),
        ("='品类经营聚合与角色判定'!P12", float(tot_nc / tot_nr),
         '=IF(C33>=0.24,"达标","超标")', "0.0%"),
    ]
    c_rows_xl = []
    for i, (cid_c, cname_c, _, _) in enumerate(constraints):
        f_val, c_val, f_ok, fmt_s = cons_formulas[i]
        c_rows_xl.append([cid_c, cname_c, (f_val, c_val), (f_ok, "达标"), "全部通过自动护栏检测"])
    ws5_c_start = 27
    write_sheet_table(ws5, ws5_c_start, ["约束编号", "约束规则描述", "实时测算结果", "护栏状态", "说明"],
                      c_rows_xl, formula_cache=fcache, sheet_name="三池资源配置测算")
    for i, (_, _, _, fmt_s) in enumerate(cons_formulas):
        ws5.cell(row=28 + i, column=3).number_format = fmt_s

    # ------------------------------------------------------------
    # Sheet 6: 风险识别与处置建议
    # ------------------------------------------------------------
    ws6 = wb.create_sheet("风险识别与处置建议")
    write_title(ws6, f"棉朵BloomBaby 2026 跨境品类四维风险识别与分渠道/合作店处置建议（CR-09 / CR-11）", 12)
    put_note(ws6, 2, "四维风险：库龄>180天(>=15%) / 周转DOS(>角色上限) / 退货率(>=8%) / SKU级高风险穿透(>=20%或>120天)。", 12)
    ws6.cell(row=3, column=1, value="一、8大细分品类风险扫描与可执行处置方案").font = SECT_FONT

    cat_channel_advice = {
        "CAT-01": ("P1-周转压降", "商品中心+北美海外仓", "2026-Q1", "控海运补货频次降DOS至90天内；强化LA-P01/NY-P01/SEA-P01试推降线上退货；MB-300欧区促销消化"),
        "CAT-02": ("P0-核心扩量", "TikTok运营+DTC团队", "2026-Q1~Q2", "加码TikTok US/UK达人直播与Shopify套装复购，锁定美欧海外仓安全库存"),
        "CAT-03": ("P1-降本保周转", "供应链+Amazon运营", "持续滚动", "海运整柜拼箱降头程；聚焦Amazon US S&S订阅，严控FBA低效投流守住18.5%净贡献底线"),
        "CAT-04": ("P1-SKU穿透清库", "欧洲运营+北美合作店", "2026-Q1", "品类整体健康但须单列清库SW-01欧洲积压睡袋；LA-P01/NY-P01重点主推高毛利睡眠礼盒"),
        "CAT-05": ("P0-认证与降退", "研发合规+独立站团队", "2026-Q1~Q2", "优先动用研发认证池完成CE/UKCA/FCC与多语视频指南，将退货率由8.8%压降至6%以下"),
        "CAT-06": ("P1-效期去化", "欧洲运营+商品中心", "2026-Q1", "BS-300/LOT-200欧区近效期批次跨店捆绑湿巾/纸尿裤消化，暂停超90天批次无规划补货"),
        "CAT-07": ("P1-季末去库存", "商品中心+欧美站运营", "2026-Q1", "虽未触-6%清仓线但库龄周转双预警：TK-Xmas专项7折清尾，常规积木维持守成"),
        "CAT-08": ("P0-冻结清仓", "全渠道清库专班", "2026-03底前", "新增备货严格归零($0)，BB-Rain/CM-Winter/BB-Foot转独立站特卖及SEA-P01/NY-P01尾货清出"),
    }
    r6_rows = []
    for idx, (cid, cname, _, _) in enumerate(CATEGORIES):
        r = 5 + idx
        cr = 4 + idx
        sr = 17 + idx
        c = cat_agg[cid]
        prio, owner, ddl, act = cat_channel_advice[cid]
        dos_max_disp = int(c["dos_max"]) if c["dos_max"] is not None else "冻结"
        r6_rows.append([
            cid, cname,
            (f"='品类经营聚合与角色判定'!X{cr}", c["role"]),
            (f"='品类经营聚合与角色判定'!V{cr}", c["age180_pct"]),
            (f'=IF(D{r}>=0.15,"红灯预警","正常")', "红灯预警" if c["aging_alert"] else "正常"),
            dos_max_disp,
            (f"='品类经营聚合与角色判定'!W{cr}", c["dos"]),
            (f"='三池资源配置测算'!F{sr}", "冻结" if c["role"] == "清仓品" else ("是" if c["dos_breach"] else "否")),
            (f"='品类经营聚合与角色判定'!Q{cr}", c["ret_rate"]),
            (f'=IF(I{r}>=0.08,"退货预警","正常")', "退货预警" if c["ret_alert"] else "正常"),
            (f"='SKU结构与库存周转聚合'!J{38+idx}", c["high_risk_sku_cnt"]),
            f"[{prio}｜{owner}｜{ddl}] {act}",
        ])
    write_sheet_table(ws6, 4,
                      ["品类ID", "品类名称", "战略角色", "库龄>180天占比", "库龄状态", "DOS上限", "实际DOS",
                       "周转超限", "退货率", "退货状态", "高风险SKU数", "处置动作与渠道协同建议"],
                      r6_rows,
                      widths=[8, 22, 10, 14, 10, 9, 9, 10, 9, 10, 11, 56],
                      fmts={4: "0.0%", 7: "0.0", 9: "0.0%", 11: "#,##0"},
                      formula_cache=fcache, sheet_name="风险识别与处置建议")

    ws6.cell(row=14, column=1, value="二、SKU级高风险穿透明细清单（库龄>=20.0% 或 DOS>120.0天）").font = SECT_FONT
    hr_skus = [s for s in skus_disk if s["high_risk"]]
    hr_rows = [[s["sku"], s["name"], s["cat_id"], s["cat_name"], s["tot_qty"], float(s["inv_val"]),
                s["age180_pct"], s["dos"], s["note"]] for s in hr_skus]
    write_sheet_table(ws6, 15,
                      ["SKU编码", "商品名称", "品类ID", "所属品类", "总库存(件)", "库存货值(USD)", "库龄>180天占比", "周转天数(DOS)", "穿透处置说明"],
                      hr_rows, fmts={5: "#,##0", 6: "#,##0.00", 7: "0.0%", 8: "0.0"})

    # ------------------------------------------------------------
    # Sheet 7: 敏感性与情景对比
    # ------------------------------------------------------------
    ws7 = wb.create_sheet("敏感性与情景对比")
    write_title(ws7, "2026 跨境资源配置方案对比（角色加权 vs 历史GMV惯性）与汇率/头程敏感性测算", 10)
    put_note(ws7, 2, "一表对比角色加权($7.65M)与历史GMV惯性($7.65M)的资源转移效应，并量化EUR汇率波动及海运头程+15%/+25%对净贡献率冲击。", 10)
    ws7.cell(row=3, column=1, value="一、战略角色加权配置 vs 历史GMV惯性分配对比（总资源池 $7,650,000.00）").font = SECT_FONT

    r7_rows = []
    for idx, (cid, cname, _, _) in enumerate(CATEGORIES):
        r = 5 + idx
        sr = 17 + idx
        cr = 4 + idx
        c = cat_agg[cid]
        r7_rows.append([
            cid, cname,
            (f"='三池资源配置测算'!C{sr}", c["role"]),
            (f"='品类经营聚合与角色判定'!E{cr}", c["gmv_share"]),
            (f"=ROUND(7650000*D{r},2)", float(c["baseline_raw_usd"])),
            (f"=IF(D{r}=MAX($D$5:$D$12),7650000-SUM($E$5:$E$12),0)", float(c["baseline_adj_usd"])),
            (f"=E{r}+F{r}", float(c["baseline_usd"])),
            (f"='三池资源配置测算'!W{sr}", float(c["tot_res_usd"])),
            (f"=H{r}-G{r}", float(c["delta_vs_base_usd"])),
            (f"=I{r}/G{r}", c["delta_vs_base_pct"]),
        ])
    r7_rows.append([
        "合计", "全品牌8品类", "-",
        ("=SUM(D5:D12)", 1.0),
        ("=SUM(E5:E12)", float(sum((c["baseline_raw_usd"] for c in cat_agg.values()), Decimal("0.00")))),
        ("=SUM(F5:F12)", float(pool_meta["base_diff"])),
        ("=SUM(G5:G12)", float(POOL_TOTAL_USD)),
        ("=SUM(H5:H12)", float(POOL_TOTAL_USD)),
        ("=SUM(I5:I12)", 0.0),
        ("=I13/G13", 0.0),
    ])
    write_sheet_table(ws7, 4,
                      ["品类ID", "品类名称", "战略角色", "GMV占比", "惯性初算(USD)", "惯性调平",
                       "历史惯性总配置(USD)", "角色加权总配置(USD)", "资源净增减(USD)", "增减幅度"],
                      r7_rows,
                      widths=[8, 22, 10, 10, 15, 10, 18, 18, 16, 11],
                      fmts={4: "0.0%", 5: "#,##0.00", 6: "0.00", 7: "#,##0.00", 8: "#,##0.00", 9: "+#,##0.00;-#,##0.00;0.00", 10: "+0.0%;-0.0%;0.0%"},
                      bold_last=True, formula_cache=fcache, sheet_name="敏感性与情景对比")

    # Sheet 7 Section 2: 头程上涨(+15% / +25%)与EUR波动对利润/明星品净贡献率敏感性 (rows 17..24)
    ws7.cell(row=15, column=1, value="二、跨境海运头程上涨(+15% / +25%)对各品类净贡献率与利润底线(26%)冲击压力测试").font = SECT_FONT
    s7_rows = []
    for idx, (cid, cname, _, _) in enumerate(CATEGORIES):
        r = 17 + idx
        cr = 4 + idx
        c = cat_agg[cid]
        m15 = float((c["net_contrib_usd"] - c["freight_usd"] * Decimal("0.15")) / c["net_rev_usd"])
        m25 = float((c["net_contrib_usd"] - c["freight_usd"] * Decimal("0.25")) / c["net_rev_usd"])
        s7_rows.append([
            cid, cname,
            (f"='品类经营聚合与角色判定'!X{cr}", c["role"]),
            (f"='品类经营聚合与角色判定'!K{cr}", float(c["freight_usd"])),
            (f"='品类经营聚合与角色判定'!P{cr}", c["net_margin"]),
            (f"=('品类经营聚合与角色判定'!N{cr}-D{r}*0.15)/'品类经营聚合与角色判定'!I{cr}", m15),
            (f"=('品类经营聚合与角色判定'!N{cr}-D{r}*0.25)/'品类经营聚合与角色判定'!I{cr}", m25),
            (f"=G{r}-E{r}", m25 - c["net_margin"]),
            (f'=IF(OR(C{r}="明星品",C{r}="利润品"),IF(G{r}>=0.26,"仍守住26%利润线","跌破26%线需提价/拼柜"),"非26%线考核类目")',
             ("仍守住26%利润线" if m25 >= 0.26 else "跌破26%线需提价/拼柜") if c["role"] in ("明星品", "利润品") else "非26%线考核类目"),
        ])
    write_sheet_table(ws7, 16,
                      ["品类ID", "品类名称", "战略角色", "当前跨境头程(USD)", "基准净贡献率",
                       "头程+15%净贡献率", "头程+25%净贡献率", "+25%毛利侵蚀(pp)", "利润线安全边际评估"],
                      s7_rows, fmts={4: "#,##0.00", 5: "0.0%", 6: "0.0%", 7: "0.0%", 8: "+0.0%;-0.0%;0.0%"},
                      formula_cache=fcache, sheet_name="敏感性与情景对比")

    # ------------------------------------------------------------
    # Sheet 1: 执行摘要与汇总指标 (placed first!)
    # ------------------------------------------------------------
    ws1 = wb.active
    ws1.title = "执行摘要与汇总指标"
    write_title(ws1, f"棉朵BloomBaby 2026 北美与欧洲跨境线 · 品类角色定位与资源配置执行摘要（基准：{ASOF}）", 9)
    put_note(ws1, 2, "本表所有核心指标及角色汇总均通过SUM/COUNTIF/SUMIF公式联动Sheet2~Sheet7，确保全表可审计复算。", 9)

    ws1.cell(row=3, column=1, value="一、跨境全盘核心经营与资源汇总指标").font = SECT_FONT
    sum_metrics = [
        ["8品类LTM含税GMV合计(USD / CNY)", ("='品类经营聚合与角色判定'!C12", float(tot_gmv)),
         ("='品类经营聚合与角色判定'!D12", float(tot_gmv_cny_sum)), "USD主口径 + 逐品类7.10 CNY对照（分母=8品类合计）"],
        ["全品牌LTM同比增长", ("='品类经营聚合与角色判定'!G12", float((tot_gmv - tot_ly) / tot_ly)),
         "-", "LTM窗口 2024-11~2025-10 对比上年同期"],
        ["不含税净营收 / 跨境净贡献额(USD)", ("='品类经营聚合与角色判定'!I12", float(tot_nr)),
         ("='品类经营聚合与角色判定'!N12", float(tot_nc)), "已扣除欧盟VAT、COGS、跨境头程、佣金及FBA履约费"],
        ["全品牌加权跨境净贡献率", ("='品类经营聚合与角色判定'!P12", float(tot_nc / tot_nr)),
         "-", "达到CONS-06 >=24.0%底线要求"],
        ["北美合作门店三店总GMV(USD)", ("='分渠道经营与汇率折算'!D61", float(all_st_gmv)),
         ("=ROUND(B8*7.1,2)", float(usd_to_cny(all_st_gmv))), "LA-P01 / NY-P01 / SEA-P01 合计（与渠道5完全对账）"],
        ["29SKU总库存货值 / 整体DOS", ("='SKU结构与库存周转聚合'!E46", float(tot_inv_val)),
         ("='SKU结构与库存周转聚合'!I46", tot_dos), "库存货值按采购成本计；全盘高风险SKU共6个"],
        ["2026三池可配置资源总计(USD / CNY)", ("='三池资源配置测算'!W25", float(POOL_TOTAL_USD)),
         ("='三池资源配置测算'!X25", float(tot_res_cny_sum)), "广告$240万 + 备货$480万 + 合规研发$45万 = $765万"],
        ["6项战略护栏达标情况", ('=COUNTIF(\'三池资源配置测算\'!D28:D33,"达标")&"/6 全部达标"', "6/6 全部达标"),
         "-", "CONS-01~06 全部通过自动公式校验"],
    ]
    write_sheet_table(ws1, 4, ["核心指标", "主口径数值(USD/比例)", "对照值(CNY/次指标)", "口径与审计说明"],
                      sum_metrics, widths=[32, 22, 22, 54],
                      formula_cache=fcache, sheet_name="执行摘要与汇总指标")
    # 格式化关键行数字
    for r_i, fmt1, fmt2 in [
        (5, "#,##0.00", "#,##0.00"), (6, "0.0%", None),
        (7, "#,##0.00", "#,##0.00"), (8, "0.0%", None),
        (9, "#,##0.00", "#,##0.00"), (10, "#,##0.00", "0.0"),
        (11, "#,##0.00", "#,##0.00"),
    ]:
        ws1.cell(row=r_i, column=2).number_format = fmt1
        if fmt2:
            ws1.cell(row=r_i, column=3).number_format = fmt2

    ws1.cell(row=14, column=1, value="二、六大战略角色组合分布与三池资源配置汇总（COUNTIF / SUMIF 实时聚合）").font = SECT_FONT
    role_order = ["利润品", "流量品", "明星品", "防御品", "培育品", "清仓品"]
    role_rows = []
    for idx, rname in enumerate(role_order):
        r = 16 + idx
        rcats = [c for c in cat_agg.values() if c["role"] == rname]
        rgmv = sum((c["gmv_usd"] for c in rcats), Decimal("0.00"))
        rnc = sum((c["net_contrib_usd"] for c in rcats), Decimal("0.00"))
        rad = sum((c["ad_usd"] for c in rcats), Decimal("0.00"))
        rst = sum((c["stock_usd"] for c in rcats), Decimal("0.00"))
        rrn = sum((c["rnd_usd"] for c in rcats), Decimal("0.00"))
        rtot = sum((c["tot_res_usd"] for c in rcats), Decimal("0.00"))
        role_rows.append([
            rname,
            (f"=COUNTIF('品类经营聚合与角色判定'!$X$4:$X$11,A{r})", len(rcats)),
            (f"=SUMIF('品类经营聚合与角色判定'!$X$4:$X$11,A{r},'品类经营聚合与角色判定'!$C$4:$C$11)", float(rgmv)),
            (f"=C{r}/$C$22", float(rgmv / tot_gmv)),
            (f"=SUMIF('品类经营聚合与角色判定'!$X$4:$X$11,A{r},'品类经营聚合与角色判定'!$N$4:$N$11)", float(rnc)),
            (f"=SUMIF('三池资源配置测算'!$C$17:$C$24,A{r},'三池资源配置测算'!$K$17:$K$24)", float(rad)),
            (f"=SUMIF('三池资源配置测算'!$C$17:$C$24,A{r},'三池资源配置测算'!$P$17:$P$24)", float(rst)),
            (f"=SUMIF('三池资源配置测算'!$C$17:$C$24,A{r},'三池资源配置测算'!$V$17:$V$24)", float(rrn)),
            (f"=SUMIF('三池资源配置测算'!$C$17:$C$24,A{r},'三池资源配置测算'!$W$17:$W$24)", float(rtot)),
            (f"=I{r}/$I$22", float(rtot / POOL_TOTAL_USD)),
        ])
    role_rows.append([
        "全品牌合计",
        ("=SUM(B16:B21)", 8),
        ("=SUM(C16:C21)", float(tot_gmv)), ("=SUM(D16:D21)", 1.0),
        ("=SUM(E16:E21)", float(tot_nc)), ("=SUM(F16:F21)", float(POOL_AD_USD)),
        ("=SUM(G16:G21)", float(POOL_STOCK_USD)), ("=SUM(H16:H21)", float(POOL_RND_USD)),
        ("=SUM(I16:I21)", float(POOL_TOTAL_USD)), ("=SUM(J16:J21)", 1.0),
    ])
    write_sheet_table(ws1, 15,
                      ["战略角色", "品类数", "含税GMV(USD)", "GMV占比", "跨境净贡献额(USD)",
                       "广告预算(USD)", "备货额度(USD)", "合规研发(USD)", "三池合计(USD)", "总资源占比"],
                      role_rows,
                      widths=[14, 10, 16, 11, 18, 15, 16, 15, 16, 12],
                      fmts={2: "#,##0", 3: "#,##0.00", 4: "0.0%", 5: "#,##0.00",
                            6: "#,##0.00", 7: "#,##0.00", 8: "#,##0.00", 9: "#,##0.00", 10: "0.0%"},
                      bold_last=True, formula_cache=fcache, sheet_name="执行摘要与汇总指标")

    del_path = os.path.join(DEL, "2026跨境品类角色定位与资源配置报告.xlsx")
    save_workbook_with_cache(wb, del_path, fcache)
    return del_path, fcache


del_path, fcache = build_deliverable()


# ============ 9. 回读验证（公式存在性 + 缓存值一致性 + 体积检查） ============
def verify_from_disk():
    for fn in sorted(os.listdir(ATT)):
        p = os.path.join(ATT, fn)
        assert os.path.getsize(p) >= 3000, f"Attachment too small: {fn}"
    assert os.path.getsize(del_path) >= 3000, "Deliverable too small"

    wb_f = openpyxl.load_workbook(del_path, data_only=False)
    wb_v = openpyxl.load_workbook(del_path, data_only=True)
    assert len(wb_f.sheetnames) == 7
    f_cnt = 0
    for sname in wb_f.sheetnames:
        ws_f = wb_f[sname]
        ws_v = wb_v[sname]
        for r_idx, (rf, rv) in enumerate(zip(ws_f.iter_rows(values_only=True), ws_v.iter_rows(values_only=True)), 1):
            for c_idx, (vf, vv) in enumerate(zip(rf, rv), 1):
                if isinstance(vf, str) and vf.startswith("="):
                    f_cnt += 1
                    assert vv is not None, f"Missing cached value at {sname}!{get_column_letter(c_idx)}{r_idx}: {vf}"
    assert f_cnt >= 250, f"Too few Excel formulas: {f_cnt}"

    # 关键交付表数字回读与stats源比对
    ws_cat = wb_v["品类经营聚合与角色判定"]
    for idx, (cid, _, _, _) in enumerate(CATEGORIES):
        row_v = list(ws_cat.iter_rows(min_row=4 + idx, max_row=4 + idx, values_only=True))[0]
        assert row_v[0] == cid
        assert abs(row_v[2] - float(cat_agg[cid]["gmv_usd"])) < 0.01
        assert row_v[23] == cat_agg[cid]["role"]
        assert row_v[24] == cat_agg[cid]["rule_id"]

    ws_pool = wb_v["三池资源配置测算"]
    tot_row = list(ws_pool.iter_rows(min_row=25, max_row=25, values_only=True))[0]
    assert abs(tot_row[10] - float(POOL_AD_USD)) < 0.001
    assert abs(tot_row[15] - float(POOL_STOCK_USD)) < 0.001
    assert abs(tot_row[21] - float(POOL_RND_USD)) < 0.001
    assert abs(tot_row[22] - float(POOL_TOTAL_USD)) < 0.001

    return f_cnt


formula_count = verify_from_disk()


# ============ 10. 导出 stats.json 权威快照 ============
tot_gmv_usd = sum((c["gmv_usd"] for c in cat_agg.values()), Decimal("0.00"))
tot_gmv_cny_sum = sum((c["gmv_cny"] for c in cat_agg.values()), Decimal("0.00"))
tot_ly_usd = sum((c["ly_usd"] for c in cat_agg.values()), Decimal("0.00"))
tot_vat_usd = sum((c["vat_usd"] for c in cat_agg.values()), Decimal("0.00"))
tot_nr_usd = sum((c["net_rev_usd"] for c in cat_agg.values()), Decimal("0.00"))
tot_nc_usd = sum((c["net_contrib_usd"] for c in cat_agg.values()), Decimal("0.00"))
tot_res_cny_sum = sum((c["tot_res_cny"] for c in cat_agg.values()), Decimal("0.00"))
tot_inv_val = sum((c["inv_val_usd"] for c in cat_agg.values()), Decimal("0.00"))
tot_a180_val = sum((c["age180_val_usd"] for c in cat_agg.values()), Decimal("0.00"))
tot_dcogs = sum((s["daily_cogs"] for s in skus_disk), Decimal("0"))

ch_stats = {}
for ch_name, curr, _ in CHANNELS:
    c_tx = [t for t in tx_disk if t["channel"] == ch_name]
    g = sum((t["gmv_usd"] for t in c_tx), Decimal("0.00"))
    ly = sum((t["ly_usd"] for t in c_tx), Decimal("0.00"))
    nr = sum((t["net_rev_usd"] for t in c_tx), Decimal("0.00"))
    nc = sum((t["net_contrib_usd"] for t in c_tx), Decimal("0.00"))
    u = sum(t["units"] for t in c_tx)
    r = sum(t["returns"] for t in c_tx)
    ch_stats[ch_name] = {
        "currency": curr,
        "gmv_usd": float(g), "gmv_cny": float(usd_to_cny(g)),
        "gmv_share_pct": round(float(g / tot_gmv_usd) * 100, 1),
        "yoy_pct": round(float((g - ly) / ly) * 100, 1),
        "net_rev_usd": float(nr), "net_contrib_usd": float(nc),
        "net_margin_pct": round(float(nc / nr) * 100, 1),
        "return_rate_pct": round(r / u * 100, 1),
    }

role_stats = {}
for rname in ["利润品", "流量品", "明星品", "防御品", "培育品", "清仓品"]:
    rcats = [c for c in cat_agg.values() if c["role"] == rname]
    rgmv = sum((c["gmv_usd"] for c in rcats), Decimal("0.00"))
    rnc = sum((c["net_contrib_usd"] for c in rcats), Decimal("0.00"))
    rad = sum((c["ad_usd"] for c in rcats), Decimal("0.00"))
    rst = sum((c["stock_usd"] for c in rcats), Decimal("0.00"))
    rrn = sum((c["rnd_usd"] for c in rcats), Decimal("0.00"))
    rtot = sum((c["tot_res_usd"] for c in rcats), Decimal("0.00"))
    role_stats[rname] = {
        "cat_ids": [c["cat_id"] for c in rcats],
        "cat_count": len(rcats),
        "gmv_usd": float(rgmv), "gmv_share_pct": round(float(rgmv / tot_gmv_usd) * 100, 1),
        "net_contrib_usd": float(rnc),
        "ad_usd": float(rad), "stock_usd": float(rst), "rnd_usd": float(rrn),
        "total_res_usd": float(rtot), "total_res_cny": float(usd_to_cny(rtot)),
        "res_share_pct": round(float(rtot / POOL_TOTAL_USD) * 100, 1),
    }

store_stats = {}
for sid, city, _ in STORES:
    sa = store_agg[sid]
    nc = sa["gmv"] - sa["cogs"] - sa["freight"] - sa["comm"] - sa["fulfill"]
    store_stats[sid] = {
        "city": city, "gmv_usd": float(sa["gmv"]), "ly_usd": float(sa["ly"]),
        "yoy_pct": round(float((sa["gmv"] - sa["ly"]) / sa["ly"]) * 100, 1),
        "net_contrib_usd": float(nc), "net_margin_pct": round(float(nc / sa["gmv"]) * 100, 1),
        "units": sa["units"], "returns": sa["returns"],
    }

stats = {
    "meta": {
        "brand": "棉朵BloomBaby",
        "asof": ASOF, "window": WINDOW,
        "fx_usd_cny": float(FX_USD_CNY), "fx_eur_cny": float(FX_EUR_CNY),
        "formula_count": formula_count,
    },
    "totals": {
        "gmv_usd": float(tot_gmv_usd), "gmv_cny_sum": float(tot_gmv_cny_sum),
        "ly_gmv_usd": float(tot_ly_usd),
        "yoy_pct": round(float((tot_gmv_usd - tot_ly_usd) / tot_ly_usd) * 100, 1),
        "vat_usd": float(tot_vat_usd), "net_rev_usd": float(tot_nr_usd),
        "net_contrib_usd": float(tot_nc_usd),
        "net_margin_pct": round(float(tot_nc_usd / tot_nr_usd) * 100, 1),
        "pool_ad_usd": float(POOL_AD_USD), "pool_ad_cny": float(usd_to_cny(POOL_AD_USD)),
        "pool_stock_usd": float(POOL_STOCK_USD), "pool_stock_cny": float(usd_to_cny(POOL_STOCK_USD)),
        "pool_rnd_usd": float(POOL_RND_USD), "pool_rnd_cny": float(usd_to_cny(POOL_RND_USD)),
        "pool_total_usd": float(POOL_TOTAL_USD), "pool_total_cny_sum": float(tot_res_cny_sum),
        "pool_total_cny_direct": float(usd_to_cny(POOL_TOTAL_USD)),
        "inv_val_usd": float(tot_inv_val),
        "age180_pct": round(float(tot_a180_val / tot_inv_val) * 100, 1),
        "overall_dos": float((tot_inv_val / tot_dcogs).quantize(Decimal("0.1"), rounding=ROUND_HALF_UP)),
        "high_risk_skus": [s["sku"] for s in skus_disk if s["high_risk"]],
    },
    "categories": {
        cid: {
            "name": c["cat_name"], "role": c["role"], "rule_id": c["rule_id"],
            "gmv_usd": float(c["gmv_usd"]), "gmv_cny": float(c["gmv_cny"]),
            "gmv_share_pct": round(c["gmv_share"] * 100, 1),
            "yoy_pct": round(c["yoy"] * 100, 1),
            "vat_usd": float(c["vat_usd"]), "net_rev_usd": float(c["net_rev_usd"]),
            "net_contrib_usd": float(c["net_contrib_usd"]),
            "gross_margin_pct": round(c["gross_margin"] * 100, 1),
            "net_margin_pct": round(c["net_margin"] * 100, 1),
            "return_rate_pct": round(c["ret_rate"] * 100, 1),
            "sam_usd": float(c["sam_usd"]), "our_share_pct": round(c["our_share"] * 100, 2),
            "mkt_yoy_pct": round(c["mkt_yoy"] * 100, 1),
            "supply_base_usd": float(c["supply_base_usd"]),
            "age180_pct": round(c["age180_pct"] * 100, 1), "dos": c["dos"],
            "aging_alert": c["aging_alert"], "dos_breach": c["dos_breach"],
            "ret_alert": c["ret_alert"], "high_risk_skus": c["high_risk_skus"],
            "ad_usd": float(c["ad_usd"]), "stock_usd": float(c["stock_usd"]),
            "rnd_usd": float(c["rnd_usd"]), "tot_res_usd": float(c["tot_res_usd"]),
            "tot_res_cny": float(c["tot_res_cny"]), "res_share_pct": round(c["tot_res_share"] * 100, 1),
            "baseline_usd": float(c["baseline_usd"]),
            "delta_vs_base_usd": float(c["delta_vs_base_usd"]),
            "delta_vs_base_pct": round(c["delta_vs_base_pct"] * 100, 1),
            "freight_plus25_margin_pct": round(float((c["net_contrib_usd"] - c["freight_usd"] * Decimal("0.25")) / c["net_rev_usd"]) * 100, 1),
        } for cid, c in cat_agg.items()
    },
    "roles": role_stats,
    "channels": ch_stats,
    "stores": store_stats,
    "constraints": [{"id": c[0], "name": c[1], "val": c[2], "pass": c[3]} for c in constraints],
    "pool_adj": {
        "ad_adj_cid": pool_meta["ad_adj_cid"], "ad_diff": float(pool_meta["ad_diff"]),
        "st_adj_cid": pool_meta["st_adj_cid"], "st_diff": float(pool_meta["st_diff"]),
        "rn_adj_cid": pool_meta["rn_adj_cid"], "rn_diff": float(pool_meta["rn_diff"]),
        "base_adj_cid": pool_meta["max_gmv_cid"], "base_diff": float(pool_meta["base_diff"]),
    }
}

with open(os.path.join(TMP, "stats.json"), "w", encoding="utf-8") as f:
    json.dump(stats, f, ensure_ascii=False, indent=1)

print("Generated attachments:", sorted(os.listdir(ATT)))
print("Generated deliverables:", sorted(os.listdir(DEL)))
print("Formula count verified:", formula_count)
print("Total GMV USD:", stats["totals"]["gmv_usd"], "CNY sum:", stats["totals"]["gmv_cny_sum"])
print("Net Margin %:", stats["totals"]["net_margin_pct"])
for cid, c in stats["categories"].items():
    print(f"  {cid} {c['name']}: {c['role']}({c['rule_id']}) GMV=${c['gmv_usd']:,.2f}({c['gmv_share_pct']}%) YoY={c['yoy_pct']}% NetM={c['net_margin_pct']}% Age={c['age180_pct']}% DOS={c['dos']} Res=${c['tot_res_usd']:,.2f}")
print("Constraints:", stats["constraints"])
