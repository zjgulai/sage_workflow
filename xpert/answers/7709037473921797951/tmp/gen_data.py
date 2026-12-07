#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037473921797951 商品可售率管理工作流 > 更新商品可售状态（P2，meta_hit=false）
场景：棉朵BloomBaby 多渠道商品可售状态日更——天猫/京东/抖音/小程序/美团闪购 5 渠道
      × 36 个母婴 SKU，按可售库存/锁定库存/安全库存/在途补货/预售开关/渠道共享池/
      门店自提库存计算可售状态；区分现货可售/低库存警戒/预售可售/区域限售/缺货下架/
      人工冻结六态，输出 SKU×渠道状态变更清单+变更原因+生效时间+回滚校验结果。
产出：attachments/ 5 份 xlsx + deliverables/ 1 份含真实 Excel 公式与 OOXML 缓存值的 xlsx
      + tmp/stats.json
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

TID = "7709037473921797951"
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
TMP = HERE
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ENTITY = "棉朵BloomBaby"
LEGAL_ENTITY = "棉朵（上海）母婴科技有限公司"
SNAPSHOT_DATE = date(2026, 10, 14)          # 昨日快照基准日
UPDATE_DATE = date(2026, 10, 15)            # 今日日更基准日
SNAPSHOT_TIME = datetime(2026, 10, 14, 23, 59)
BATCH_TIME = datetime(2026, 10, 15, 6, 0)   # 日更批次统一生效时点

ST_IN_STOCK = "现货可售"
ST_LOW = "低库存警戒"
ST_PRESALE = "预售可售"
ST_REGION = "区域限售"
ST_OOS = "缺货下架"
ST_FROZEN = "人工冻结"
STATES = [ST_IN_STOCK, ST_LOW, ST_PRESALE, ST_REGION, ST_OOS, ST_FROZEN]
# 卖力排序：数值越大越接近正常现货销售
SELL_RANK = {ST_FROZEN: 0, ST_REGION: 1, ST_OOS: 2, ST_PRESALE: 3, ST_LOW: 4, ST_IN_STOCK: 5}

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

INT_FMT = "#,##0"
DATE_FMT = "yyyy-mm-dd"
DT_FMT = "yyyy-mm-dd hh:mm"


def fnum(x):
    return float(x) if isinstance(x, Decimal) else x


def excel_serial_dt(dt):
    """datetime -> Excel serial（1899-12-30 基准）。"""
    base = datetime(1899, 12, 30)
    return (dt - base).total_seconds() / 86400.0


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
            if abs(float(cval) - float(exp)) > 1e-6:
                errors.append(f"{sheet}!{coord} 缓存 {cval!r} != {exp!r}")
        elif isinstance(exp, (int, float)) and isinstance(cval, (datetime, date)):
            if isinstance(cval, datetime):
                cserial = excel_serial_dt(cval)
            else:
                cserial = float((cval - date(1899, 12, 30)).days)
            if abs(cserial - float(exp)) > 1e-6:
                errors.append(f"{sheet}!{coord} 缓存 {cval!r} != Excel serial {exp!r}")
        elif cval != exp:
            errors.append(f"{sheet}!{coord} 缓存 {cval!r} != {exp!r}")
    return errors

# ============================================================
# 二、渠道、SKU 与可售状态判定规则
# ============================================================
CHANNELS = [
    # code, 名称, 渠道类型, 是否支持预售
    ("TMALL", "天猫旗舰店", "电商共享池", "是"),
    ("JD", "京东自营旗舰店", "电商共享池", "是"),
    ("DOUYIN", "抖音官方旗舰店", "电商共享池", "是"),
    ("MINI", "微信小程序商城", "电商共享池", "是"),
    ("MT", "美团闪购·门店自提", "门店自提", "否"),
]
ECOM_CODES = [c[0] for c in CHANNELS[:4]]
MT_CODE = "MT"
CH_BY_CODE = {c[0]: c for c in CHANNELS}

CATS = [
    ("NF", "奶粉"), ("DB", "纸尿裤"), ("WK", "湿巾"), ("CW", "洗护"),
    ("FS", "辅食营养"), ("FE", "喂养器具"), ("AP", "穿戴寝居"), ("TY", "益智玩具"),
]
CAT_NAME = {c[0]: c[1] for c in CATS}

# SKU 规格：code, 名称, 品类, 安全库存, 预售开关, 预售可售量, 在途补货量,
#           人工冻结(今日), 冻结生效时间, ecom目标[TMALL,JD,DOUYIN,MINI]∈{S,W,O,P},
#           mt目标∈{S,W,O}, 区域限售{chan:(区域,生效时间,昨日是否已限售)}
# ecom目标语义（未叠加冻结/限售覆盖前的库存口径目标）：
#   S=现货可售 W=低库存警戒 O=缺货下架 P=预售可售（仅电商渠道可达）
SKU_SPECS = [
    # ---- 奶粉 NF（6）----
    ("MD-NF-01", "棉朵BloomBaby 适度水解婴幼儿配方奶粉 3段 900g罐装", "NF", 140, "关", 0, 400, False, None,
     ["S", "S", "S", "S"], "S", {}),
    ("MD-NF-02", "棉朵BloomBaby 经典版婴幼儿配方奶粉 3段 800g罐装", "NF", 160, "关", 0, 350, False, None,
     ["O", "O", "O", "O"], "W", {}),
    ("MD-NF-03", "棉朵BloomBaby 有机版婴幼儿配方奶粉 2段 700g罐装", "NF", 120, "开", 300, 500, False, None,
     ["S", "W", "O", "P"], "S", {}),
    ("MD-NF-04", "棉朵BloomBaby 舒缓呵护婴幼儿配方奶粉 1段 600g罐装", "NF", 110, "关", 0, 280, False, None,
     ["W", "W", "S", "S"], "W", {}),
    ("MD-NF-05", "棉朵BloomBaby 特医食品·无乳糖配方奶粉 400g罐装", "NF", 90, "开", 200, 260, False, None,
     ["P", "P", "S", "P"], "W",
     {"DOUYIN": ("港澳台地区", "2026-10-15 06:20", False),
      "MT": ("西南区域（川渝）", "2026-10-15 06:35", False)}),
    ("MD-NF-06", "棉朵BloomBaby 液态配方奶 3段 200ml×12瓶", "NF", 130, "关", 0, 300, False, None,
     ["S", "S", "S", "S"], "S",
     {"MINI": ("东北区域", "2026-10-15 06:45", False)}),
    # ---- 纸尿裤 DB（6）----
    ("MD-DB-01", "棉朵BloomBaby 超薄纸尿裤 XL码 84片/包", "DB", 220, "关", 0, 450, False, None,
     ["S", "S", "S", "S"], "S", {}),
    ("MD-DB-02", "棉朵BloomBaby 大码纸尿裤 XXL码 76片/包", "DB", 180, "关", 0, 500, False, None,
     ["O", "O", "O", "O"], "S", {}),
    ("MD-DB-03", "棉朵BloomBaby 夜用型纸尿裤 L码 60片/包", "DB", 200, "关", 0, 420, False, None,
     ["S", "S", "S", "S"], "S", {}),   # MT 昨日区域限售今日解除
    ("MD-DB-04", "棉朵BloomBaby 拉拉裤 M码 76片/包", "DB", 170, "关", 0, 380, False, None,
     ["S", "W", "W", "S"], "W", {}),
    ("MD-DB-05", "棉朵BloomBaby 学步裤 XL码 48片/包", "DB", 150, "开", 400, 600, False, None,
     ["P", "P", "P", "P"], "O", {}),
    ("MD-DB-06", "棉朵BloomBaby 新生儿纸尿裤 NB码 90片/包", "DB", 240, "关", 0, 480, False, None,
     ["S", "S", "S", "S"], "S", {}),
    # ---- 湿巾 WK（4）----
    ("MD-WK-01", "棉朵BloomBaby 厚水洗婴儿湿巾 80抽×6包", "WK", 90, "关", 0, 200, False, None,
     ["S", "S", "S", "S"], "S", {}),
    ("MD-WK-02", "棉朵BloomBaby 纯水婴儿湿巾便携装 30抽×10包", "WK", 110, "关", 0, 240, False, None,
     ["W", "S", "W", "S"], "S", {}),
    ("MD-WK-03", "棉朵BloomBaby 手口专用湿巾大包装 120抽×4包", "WK", 80, "关", 0, 0, False, None,
     ["O", "O", "O", "O"], "O", {}),
    ("MD-WK-04", "棉朵BloomBaby 湿厕纸旅行装 40抽×8包", "WK", 70, "开", 250, 0, False, None,
     ["O", "O", "O", "O"], "O",
     {"TMALL": ("华南区域（粤琼桂）", "2026-10-10 09:00", True),
      "MINI": ("西南区域（川渝）", "2026-10-10 09:00", True)}),
    # ---- 洗护 CW（5）----
    ("MD-CW-01", "棉朵BloomBaby 二合一洗发沐浴露 300ml", "CW", 60, "关", 0, 150, False, None,
     ["S", "S", "S", "S"], "S", {}),
    ("MD-CW-02", "棉朵BloomBaby 婴儿滋润霜 200ml", "CW", 80, "关", 0, 160, False, None,
     ["W", "W", "W", "S"], "W", {}),
    ("MD-CW-03", "棉朵BloomBaby 婴儿防晒霜 SPF30 50ml", "CW", 50, "开", 150, 200, False, None,
     ["P", "P", "P", "P"], "W",
     {"DOUYIN": ("东北区域", "2026-10-12 14:00", True),
      "MINI": ("西北区域（陕宁新）", "2026-10-12 14:00", True)}),
    ("MD-CW-04", "棉朵BloomBaby 牙胶清洁液 250ml", "CW", 55, "关", 0, 130, True, "2026-10-15 05:40",
     ["S", "S", "S", "S"], "S", {}),
    ("MD-CW-05", "棉朵BloomBaby 婴儿抚触油 100ml", "CW", 45, "开", 120, 180, False, None,
     ["P", "P", "P", "P"], "O", {}),
    # ---- 辅食营养 FS（5）----
    ("MD-FS-01", "棉朵BloomBaby 婴儿米粉 1段 450g罐", "FS", 70, "关", 0, 180, False, None,
     ["S", "S", "S", "S"], "S", {}),
    ("MD-FS-02", "棉朵BloomBaby 水果果泥吸吸袋 100g×12袋", "FS", 60, "开", 200, 300, False, None,
     ["S", "S", "S", "S"], "S",
     {"JD": ("西北区域（陕宁新）", "2026-10-09 11:00", True)}),
    ("MD-FS-03", "棉朵BloomBaby 鳕鱼肠辅食泥 20g×10袋", "FS", 50, "关", 0, 140, False, None,
     ["S", "W", "S", "W"], "W", {}),
    ("MD-FS-04", "棉朵BloomBaby 益生菌滴剂 5ml×20支", "FS", 40, "开", 180, 0, False, None,
     ["O", "O", "O", "O"], "O", {}),
    ("MD-FS-05", "棉朵BloomBaby 婴幼儿DHA藻油软胶囊 30粒", "FS", 35, "开", 160, 220, False, None,
     ["P", "P", "P", "P"], "O", {}),   # 今日解冻（昨日冻结）
    # ---- 喂养器具 FE（4）----
    ("MD-FE-01", "棉朵BloomBaby 宽口径玻璃奶瓶 240ml", "FE", 40, "关", 0, 120, False, None,
     ["S", "S", "S", "S"], "S", {}),
    ("MD-FE-02", "棉朵BloomBaby 硅胶奶嘴 Y孔 2只装", "FE", 60, "关", 0, 160, False, None,
     ["W", "S", "S", "W"], "S", {}),
    ("MD-FE-03", "棉朵BloomBaby 恒温调奶器 一键冲泡", "FE", 30, "开", 100, 150, False, None,
     ["S", "P", "P", "S"], "O", {}),
    ("MD-FE-04", "棉朵BloomBaby 电动吸奶器 静音款", "FE", 25, "关", 0, 100, False, None,
     ["S", "S", "S", "S"], "S", {}),
    # ---- 穿戴寝居 AP（3）----
    ("MD-AP-01", "棉朵BloomBaby 纯棉婴儿连体衣 66码", "AP", 35, "关", 0, 90, False, None,
     ["S", "S", "S", "S"], "S", {}),
    ("MD-AP-02", "棉朵BloomBaby 婴儿防踢被 春秋款", "AP", 30, "开", 140, 190, False, None,
     ["P", "P", "P", "P"], "W",
     {"MT": ("东北区域", "2026-10-11 15:30", True)}),
    ("MD-AP-03", "棉朵BloomBaby 纱布浴巾 大号", "AP", 25, "关", 0, 80, False, None,
     ["S", "S", "W", "S"], "S", {}),
    # ---- 益智玩具 TY（3）----
    ("MD-TY-01", "棉朵BloomBaby 新生儿摇铃安抚玩具", "TY", 20, "关", 0, 60, True, "2026-10-12 14:20",
     ["S", "S", "S", "S"], "S", {}),
    ("MD-TY-02", "棉朵BloomBaby 大颗粒积木套装 100粒", "TY", 15, "开", 120, 0, False, None,
     ["O", "O", "O", "O"], "O", {}),
    ("MD-TY-03", "棉朵BloomBaby 布书早教套装", "TY", 18, "关", 0, 70, False, None,
     ["S", "S", "S", "S"], "S",
     {"JD": ("港澳台地区", "2026-10-07 16:00", True)}),
]

# 昨日冻结集合（今日已解冻的 FS-05 在昨日仍为冻结；TY-01 两日均冻结；CW-04 仅今日冻结）
FROZEN_YESTERDAY = {"MD-TY-01", "MD-FS-05"}
# 昨日区域限售集合：(sku, chan) -> (区域, 生效时间)；含今日仍限售与今日已解除两类
REGION_YESTERDAY_EXTRA = {
    ("MD-DB-03", "MT"): ("东北区域", "2026-10-08 10:00"),   # 今日解除
}

# ============================================================
# 三、可售状态判定（Python 镜像，须与交付物公式逐语义一致）
# ============================================================
def eff_presale_qty(presale_on, presale_qty, in_transit):
    """有效预售量 = MIN(预售可售量, 在途补货量)；预售关闭或无在途则为0。"""
    if presale_on != "开":
        return 0
    return min(presale_qty, in_transit)


def stock_status(gross, safety, is_ecom, presale_ok):
    """库存口径状态（不含冻结/限售覆盖）。"""
    if gross <= 0:
        if is_ecom and presale_ok:
            return ST_PRESALE
        return ST_OOS
    if gross <= safety:
        return ST_LOW
    return ST_IN_STOCK


def cell_status(gross, safety, is_ecom, presale_ok, frozen, region):
    """完整判定：人工冻结 > 区域限售 > 库存口径。"""
    if frozen:
        return ST_FROZEN
    if region:
        return ST_REGION
    return stock_status(gross, safety, is_ecom, presale_ok)


# ============================================================
# 四、库存参数实现：由目标状态反推池净可售/渠道配额/渠道锁定
# ============================================================
MARGIN_LO, MARGIN_HI = 60, 160     # 池净可售富余量区间（件）

def realize_sku(spec, rng):
    """由 SKU 规格生成池净可售目标 P_e/Q_m 与逐渠道配额/锁定。"""
    (code, name, cat, safety, presale_on, pqty, transit, frozen, ft,
     ecom_t, mt_t, region) = spec
    # 电商共享池净可售：全部电商渠道目标均为缺货/预售时取0，否则取安全库存+富余
    if all(t in ("O", "P") for t in ecom_t):
        p_e = 0
    else:
        p_e = safety + rng.randint(MARGIN_LO, MARGIN_HI)
    # 自提池净可售：美团目标为缺货时取0，否则取安全库存+富余
    q_m = 0 if mt_t == "O" else safety + rng.randint(MARGIN_LO, MARGIN_HI)
    ecom_locked = rng.randint(20, 90)
    ecom_pool = p_e + ecom_locked
    pickup_locked = rng.randint(0, 40)
    pickup = q_m + pickup_locked
    # 逐渠道参数
    chan_params = {}   # chan -> dict(quota, lock)
    for i, ch in enumerate(ECOM_CODES):
        t = ecom_t[i]
        if t == "S":
            quota, lock = p_e, 0
        elif t == "W":
            # 低库存警戒：可售库存<=安全库存；约六成取恰=安全库存压线判例
            if rng.random() < 0.6:
                gross_w = safety
            else:
                gross_w = rng.randint(max(1, safety // 4), safety)
            quota, lock = gross_w, 0
        else:  # O / P：现货可售库存=0
            if p_e == 0:
                quota, lock = rng.randint(20, 80), 0
            else:
                q = rng.randint(8, 45)
                quota, lock = q, q
        chan_params[ch] = dict(quota=quota, lock=lock, target=t)
    if mt_t == "S":
        m_quota, m_lock = q_m, 0
    elif mt_t == "W":
        if rng.random() < 0.6:
            gross_w = safety
        else:
            gross_w = rng.randint(max(1, safety // 4), safety)
        m_quota, m_lock = gross_w, 0
    else:
        m_quota, m_lock = rng.randint(10, 50), 0
    chan_params[MT_CODE] = dict(quota=m_quota, lock=m_lock, target=mt_t)
    return dict(
        code=code, name=name, cat=cat, cat_name=CAT_NAME[cat], safety=safety,
        presale_on=presale_on, presale_qty=pqty, in_transit=transit,
        eff_presale=eff_presale_qty(presale_on, pqty, transit),
        frozen=frozen, freeze_time=ft,
        ecom_pool=ecom_pool, ecom_locked=ecom_locked,
        ecom_avail=p_e, pickup=pickup, pickup_locked=pickup_locked,
        pickup_avail=q_m, chan=chan_params, region=region,
    )


# ============================================================
# 五、昨日快照：参数扰动 + 标记开关切换 -> 昨日状态
# ============================================================
def perturb_avail(av, rng):
    """池净可售昨日值扰动；avail=0 时昨日多数仍为0，少数残留少量库存。"""
    if av == 0:
        return 0 if rng.random() < 0.72 else rng.randint(1, 45)
    d = max(8, av // 5)
    return max(0, av + rng.randint(-d, d))


def perturb_cell(quota, lock, rng):
    return max(0, quota + rng.randint(-6, 6)), max(0, lock + rng.randint(-4, 4))


def gross_of(pool_avail, quota, lock):
    return max(0, min(pool_avail, quota) - lock)


SKUS = []
CELLS = []          # 每个 SKU×渠道单元格：dict 全量字段
for si, spec in enumerate(SKU_SPECS):
    rng = random.Random(7709037 + si * 7919)
    sku = realize_sku(spec, rng)
    sku["seq"] = si
    SKUS.append(sku)
    # 昨日池净可售
    sku["ecom_avail_y"] = perturb_avail(sku["ecom_avail"], rng)
    sku["pickup_avail_y"] = perturb_avail(sku["pickup_avail"], rng)
    for ch in [c[0] for c in CHANNELS]:
        cp = sku["chan"][ch]
        is_ecom = ch != MT_CODE
        pool_today = sku["ecom_avail"] if is_ecom else sku["pickup_avail"]
        pool_y = sku["ecom_avail_y"] if is_ecom else sku["pickup_avail_y"]
        quota_y, lock_y = perturb_cell(cp["quota"], cp["lock"], rng)
        gross_today = gross_of(pool_today, cp["quota"], cp["lock"])
        gross_y = gross_of(pool_y, quota_y, lock_y)
        # 昨日标记：冻结/限售
        frozen_y = sku["code"] in FROZEN_YESTERDAY
        region_y = False
        reg_name_y = reg_time_y = ""
        if (sku["code"], ch) in REGION_YESTERDAY_EXTRA:
            region_y = True
            reg_name_y, reg_time_y = REGION_YESTERDAY_EXTRA[(sku["code"], ch)]
        for rc, (rn, rt, ry) in sku["region"].items():
            if rc == ch and ry:
                region_y = True
                reg_name_y, reg_time_y = rn, rt
        presale_ok = sku["eff_presale"] > 0
        status_today = cell_status(
            gross_today, sku["safety"], is_ecom, presale_ok,
            sku["frozen"], ch in sku["region"])
        status_y = cell_status(
            gross_y, sku["safety"], is_ecom, presale_ok,
            frozen_y, region_y)
        key = f"{ch}|{sku['code']}"
        cell = dict(
            key=key, sku=sku["code"], sku_name=sku["name"], cat=sku["cat"],
            cat_name=sku["cat_name"], chan=ch, chan_name=CH_BY_CODE[ch][1],
            chan_type=CH_BY_CODE[ch][2], chan_presale=CH_BY_CODE[ch][3],
            safety=sku["safety"], presale_on=sku["presale_on"],
            presale_qty=sku["presale_qty"], in_transit=sku["in_transit"],
            eff_presale=sku["eff_presale"], frozen=sku["frozen"],
            freeze_time=sku["freeze_time"], ecom_pool=sku["ecom_pool"],
            ecom_locked=sku["ecom_locked"], pickup=sku["pickup"],
            pickup_locked=sku["pickup_locked"], quota=cp["quota"], lock=cp["lock"],
            pool_avail=pool_today, gross_today=gross_today,
            region=ch in sku["region"],
            region_name=sku["region"].get(ch, ("", "", False))[0],
            region_time=sku["region"].get(ch, ("", "", False))[1],
            status_today=status_today, status_y=status_y,
            gross_y=gross_y, frozen_y=frozen_y,
            region_y=region_y, region_name_y=reg_name_y, region_time_y=reg_time_y,
            quota_y=quota_y, lock_y=lock_y, pool_y=pool_y,
            seq=si * 5 + ECOM_CODES.index(ch) if is_ecom else si * 5 + 4,
        )
        CELLS.append(cell)

N_SKU = len(SKUS)
N_CH = len(CHANNELS)
N_CELLS = len(CELLS)
assert N_SKU == 36 and N_CH == 5 and N_CELLS == 180, (N_SKU, N_CH, N_CELLS)

# ============================================================
# 六、分布与边界判例断言
# ============================================================
today_counts = Counter(c["status_today"] for c in CELLS)
y_counts = Counter(c["status_y"] for c in CELLS)
changed = [c for c in CELLS if c["status_today"] != c["status_y"]]
print("today:", dict(today_counts))
print("yesterday:", dict(y_counts))
print("changes:", len(changed))

# 恰压线判例：现货可售库存 == 安全库存 -> 低库存警戒
boundary_low = [c for c in CELLS if c["gross_today"] == c["safety"] and c["status_today"] == ST_LOW
                and not c["frozen"] and not c["region"]]
# 预售阻断判例：预售开但在途=0 -> 有效预售量0 -> 缺货下架（电商渠道）
presale_blocked = [c for c in CELLS if c["presale_on"] == "开" and c["in_transit"] == 0
                   and c["chan"] != MT_CODE and c["gross_today"] <= 0
                   and c["status_today"] == ST_OOS and not c["region"]]
# 预售生效判例：预售开+在途>0+现货=0 -> 预售可售
presale_live = [c for c in CELLS if c["status_today"] == ST_PRESALE]
# 池分离判例：电商池缺货但自提池有货的 SKU
pool_sep_skus = []
for s in SKUS:
    ecom_st = {c["chan"]: c["status_today"] for c in CELLS if c["sku"] == s["code"] and c["chan"] != MT_CODE}
    mt_st = [c["status_today"] for c in CELLS if c["sku"] == s["code"] and c["chan"] == MT_CODE][0]
    if all(v in (ST_OOS, ST_PRESALE) for v in ecom_st.values()) and mt_st in (ST_IN_STOCK, ST_LOW):
        pool_sep_skus.append(s["code"])
# 冻结压库存判例：冻结 SKU 现货可售库存>0
frozen_with_stock = [c for c in CELLS if c["frozen"] and c["gross_today"] > c["safety"]]
# 限售压库存判例：限售单元格现货可售库存>安全库存
region_with_stock = [c for c in CELLS if c["region"] and c["gross_today"] > c["safety"]
                     and c["chan"] != MT_CODE or (c["region"] and c["chan"] == MT_CODE
                                                   and c["gross_today"] > c["safety"])]
region_with_stock = [c for c in CELLS if c["region"] and c["gross_today"] > c["safety"]]
# 昨日->今日 关键迁移存在性
trans_today = Counter((c["status_y"], c["status_today"]) for c in changed)
print("boundary_low:", len(boundary_low), "| presale_blocked:", len(presale_blocked),
      "| presale_live:", len(presale_live), "| pool_sep:", pool_sep_skus,
      "| frozen_with_stock:", len(frozen_with_stock), "| region_with_stock:", len(region_with_stock))
print("top transitions:", trans_today.most_common(12))

assert set(today_counts) <= set(STATES)
assert all(today_counts.get(s, 0) > 0 for s in STATES), today_counts
assert 20 <= len(changed) <= 45, len(changed)
assert len(boundary_low) >= 3
assert len(presale_blocked) >= 4
assert len(presale_live) >= 15
assert len(pool_sep_skus) >= 1
assert len(frozen_with_stock) >= 3
assert len(region_with_stock) >= 3


# ============================================================
# 七、附件01 可售状态日更任务总账
# ============================================================
def dt(s):
    return datetime.strptime(s, "%Y-%m-%d %H:%M") if s else None


wb = openpyxl.Workbook()
ws = wb.active
ws.title = "渠道清单"
ch_rows = [[c[0], c[1], c[2], "电商共享池可售库存" if c[2] == "电商共享池" else "门店自提库存",
            c[3], "天猫/京东/抖音/小程序共享中心仓可售池，按渠道配额与渠道锁定折算"
            if c[2] == "电商共享池" else "仅消耗门店自提库存，不参与电商共享池，不支持预售"]
           for c in CHANNELS]
write_table(ws, 1, ["渠道编码", "渠道名称", "渠道类型", "库存池口径", "是否支持预售", "口径说明"],
            ch_rows, widths=[10, 20, 12, 18, 10, 60],
            title=f"{ENTITY} · 附件01 可售状态日更渠道清单（{N_CH}个渠道）",
            notes=["口径：电商共享池渠道共享同一SKU中心仓可售池，渠道可售库存=MIN(池净可售,渠道配额)-渠道锁定库存；"
                   "门店自提渠道仅使用门店自提库存池，不支持预售可售。"])
ws2 = wb.create_sheet("SKU品类汇总")
cat_cnt = Counter(s["cat"] for s in SKUS)
cat_rows = [[code, CAT_NAME[code], cat_cnt[code],
             "、".join(s["code"] for s in SKUS if s["cat"] == code)] for code, _ in CATS]
cat_rows.append(["合计", "—", N_SKU, "36个SKU全部纳入本日可售状态日更"])
write_table(ws2, 1, ["品类编码", "品类", "SKU数量", "SKU清单"], cat_rows,
            widths=[10, 12, 10, 90], bold_last=True,
            title=f"{ENTITY} · 附件01 SKU品类汇总（{N_SKU}个SKU）")
ws3 = wb.create_sheet("日更任务")
task_rows = [
    ["数据基准日", UPDATE_DATE.isoformat(), "昨日快照基准日", SNAPSHOT_DATE.isoformat()],
    ["昨日快照时间", SNAPSHOT_TIME.strftime("%Y-%m-%d %H:%M"), "日更批次生效时间", BATCH_TIME.strftime("%Y-%m-%d %H:%M")],
    ["判定单元格数", f"{N_SKU}个SKU × {N_CH}个渠道 = {N_CELLS}格", "可售状态枚举", "现货可售/低库存警戒/预售可售/区域限售/缺货下架/人工冻结"],
    ["判定优先级", "人工冻结 > 区域限售 > 库存口径（缺货/预售/警戒/现货）", "库存口径文档", "附件02《可售状态判定与库存口径规范》"],
    ["输入台账", "SKU参数见附件03；渠道配额/锁定/限售见附件04；昨日状态快照见附件05", "输出要求", "SKU×渠道状态变更清单+变更原因+生效时间+回滚校验"],
    ["责任部门", "商品中心可售率管理组牵头，渠道运营与仓储库存组复核", "回滚要求", "任一变更须可回滚至昨日快照状态，回滚校验全部通过方可推送渠道"],
]
write_table(ws3, 1, ["项目", "内容", "项目", "内容"], task_rows,
            widths=[16, 60, 16, 60],
            title=f"{ENTITY} · 附件01 多渠道商品可售状态日更任务总账",
            notes=["口径：本附件只提供日更范围与任务安排；状态定义、判定公式与库存口径见附件02，"
                   "SKU参数见附件03，渠道库存与限售台账见附件04，昨日状态快照见附件05。"])
wb.save(os.path.join(ATT, "附件01_可售状态日更任务总账.xlsx"))
print("att01 done")

# ============================================================
# 八、附件02 可售状态判定与库存口径规范
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "可售状态定义"
st_rows = [
    [ST_IN_STOCK, "现货可售", "可售库存>安全库存，渠道可正常售卖现货", "优先级5（库存口径最高档）"],
    [ST_LOW, "低库存警戒", "0<可售库存≤安全库存，建议补货/限流，仍可售卖", "优先级4"],
    [ST_PRESALE, "预售可售", "现货可售库存≤0，预售开关开启且有效预售量>0，可售卖预售", "优先级3（仅电商共享池渠道）"],
    [ST_REGION, "区域限售", "SKU×渠道被登记区域限售，即使有库存也暂停该渠道销售", "优先级2"],
    [ST_OOS, "缺货下架", "现货可售库存≤0且预售不可用（预售关闭或有效预售量=0）", "优先级1（库存口径最低档）"],
    [ST_FROZEN, "人工冻结", "SKU人工作冻结标记生效，全渠道暂停销售", "优先级0（最高）"],
]
write_table(ws, 1, ["可售状态", "状态定义", "业务含义", "判定优先级"], st_rows,
            widths=[12, 52, 46, 22],
            title=f"{ENTITY} · 附件02 六种可售状态定义与优先级",
            notes=["口径：先判人工冻结与区域限售两个覆盖标记，再按库存口径判定四种库存状态；"
                   "恰压线口径：可售库存=安全库存判低库存警戒（≤判警戒），可售库存=0判缺货/预售。"])
ws2 = wb.create_sheet("判定规则")
rule_rows = [
    ["R1", "人工冻结", "SKU冻结标记=是", "→ 人工冻结（全渠道，不看库存）", "最高优先"],
    ["R2", "区域限售", "该渠道×SKU限售标记=是", "→ 区域限售（不看库存）", "次优先"],
    ["R3", "现货可售库存", "≤0 且 渠道支持预售 且 预售开关=开 且 有效预售量>0", "→ 预售可售", "仅电商共享池渠道"],
    ["R4", "现货可售库存", "≤0 且 不满足R3", "→ 缺货下架", "电商与自提渠道同规则（自提无预售）"],
    ["R5", "现货可售库存", ">0 且 ≤安全库存", "→ 低库存警戒", "恰=安全库存判警戒"],
    ["R6", "现货可售库存", ">安全库存", "→ 现货可售", "正常可售"],
]
write_table(ws2, 1, ["规则序", "判定因子", "条件", "判定结果", "备注"], rule_rows,
            widths=[8, 14, 56, 30, 34],
            title=f"{ENTITY} · 附件02 可售状态判定优先级规则（R1→R6）",
            notes=["口径：判定自上而下取首个命中规则；区域限售与人工冻结为覆盖标记，优先级高于一切库存状态。"])
ws3 = wb.create_sheet("库存口径")
calc_rows = [
    ["电商池净可售", "电商共享池库存-电商池锁定库存，下限0（件）"],
    ["自提池净可售", "门店自提库存-自提锁定库存，下限0（件）"],
    ["现货可售库存", "MAX(0, MIN(对应池净可售, 渠道配额) - 渠道锁定库存)（件）"],
    ["有效预售量", "MIN(预售可售量, 在途补货量)（件）；预售开关=关时按0计"],
    ["预售可售条件", "现货可售库存≤0 且 预售开关=开 且 有效预售量>0 且 渠道支持预售"],
    ["预售阻断", "预售开关=开但在途补货量=0时有效预售量=0，现货=0仍判缺货下架"],
    ["恰压线口径", "现货可售库存=安全库存判低库存警戒（≤判警戒）；=0判缺货/预售"],
    ["自提渠道预售", "门店自提渠道（美团闪购）不支持预售，现货=0一律缺货下架"],
]
write_table(ws3, 1, ["指标/口径", "计算规则"], calc_rows, widths=[16, 110],
            title=f"{ENTITY} · 附件02 库存口径与可售库存计算规范")
ws4 = wb.create_sheet("变更与回滚")
chg_rows = [
    ["变更清单字段", "渠道×SKU、昨日状态、今日状态、变更方向（卖力上升/下降）、变更原因、生效时间、回滚校验结果"],
    ["变更判定", "今日可售状态≠昨日快照状态即为变更；状态不变不进入变更清单"],
    ["变更原因", "须说明触发因子：库存变动/冻结标记/限售标记/预售切换，引用具体库存数值"],
    ["生效时间", "库存口径自动判定变更=日更批次生效时间；人工冻结/区域限售=标记生效时间"],
    ["回滚校验1·快照", "昨日状态快照中存在该渠道×SKU记录且状态属于六态枚举"],
    ["回滚校验2·字段", "变更记录渠道/SKU/新旧状态/原因/生效时间字段完整"],
    ["回滚校验3·时效", "生效时间落在日更基准日（2026-10-15）内"],
    ["回滚校验结果", "三项校验全通过=通过；新状态为人工冻结/区域限售=需人工复核；否则=不通过"],
]
write_table(ws4, 1, ["主题", "口径说明"], chg_rows, widths=[18, 110],
            title=f"{ENTITY} · 附件02 状态变更清单与回滚校验口径")
wb.save(os.path.join(ATT, "附件02_可售状态判定与库存口径规范.xlsx"))
print("att02 done")

# ============================================================
# 九、附件03 SKU库存参数台账（36行输入事实）
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "SKU库存参数"
rows = []
for s in SKUS:
    rows.append([s["code"], s["name"], s["cat_name"], s["safety"], s["presale_on"],
                 s["presale_qty"], s["in_transit"], "是" if s["frozen"] else "否",
                 dt(s["freeze_time"]) if s["freeze_time"] else "",
                 s["ecom_pool"], s["ecom_locked"], s["pickup"], s["pickup_locked"]])
write_table(ws, 1,
            ["SKU编码", "SKU名称", "品类", "安全库存(件)", "预售开关", "预售可售量(件)",
             "在途补货量(件)", "人工冻结标记", "冻结生效时间", "电商共享池库存(件)",
             "电商池锁定库存(件)", "门店自提库存(件)", "自提锁定库存(件)"],
            rows,
            fmts={4: INT_FMT, 6: INT_FMT, 7: INT_FMT, 9: DT_FMT, 10: INT_FMT, 11: INT_FMT,
                  12: INT_FMT, 13: INT_FMT},
            widths=[11, 52, 10, 12, 9, 12, 12, 12, 18, 15, 15, 14, 14],
            title=f"{ENTITY} · 附件03 SKU库存参数台账（{N_SKU}个SKU，基准日{UPDATE_DATE.isoformat()}）",
            notes=["口径：电商共享池库存为天猫/京东/抖音/小程序四渠道共享的中心仓库存；"
                   "电商池锁定库存为共享池内被订单锁定部分；门店自提库存为美团闪购门店自提池；"
                   "预售可售量与在途补货量仅在电商共享池渠道参与预售判定；"
                   "人工冻结标记=是时该SKU全渠道判人工冻结。"])
ws2 = wb.create_sheet("字段口径")
fd_rows = [
    ["SKU编码", "商品中心标准SKU编码，MD-品类缩写-序号，全局唯一"],
    ["安全库存", "该SKU渠道侧安全库存阈值（件），现货可售库存≤该值判低库存警戒"],
    ["预售开关", "开/关；开时按预售可售量与在途补货量核定有效预售量"],
    ["预售可售量", "预售模式下可承诺的最大售卖量（件），与在途补货量取小得有效预售量"],
    ["在途补货量", "已下采购单未到货数量（件）；=0时有效预售量=0，预售被阻断"],
    ["人工冻结标记", "是=商品中心人工冻结，该SKU全部渠道判人工冻结"],
    ["冻结生效时间", "冻结标记生效时点；未冻结SKU为空"],
    ["电商共享池库存", "四个电商渠道共享的中心仓库存总量（件）"],
    ["电商池锁定库存", "共享池内被订单锁定不可售部分（件）；池净可售=库存-锁定"],
    ["门店自提库存", "门店自提池总库存（件），仅美团闪购渠道使用"],
    ["自提锁定库存", "自提池内被锁定部分（件）；自提池净可售=库存-锁定"],
]
write_table(ws2, 1, ["字段", "口径说明"], fd_rows, widths=[16, 110],
            title=f"{ENTITY} · 附件03 SKU库存参数台账字段口径")
wb.save(os.path.join(ATT, "附件03_SKU库存参数台账.xlsx"))
print("att03 done")

# ============================================================
# 十、附件04 渠道库存与限售台账（180行输入事实）
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "渠道库存台账"
rows = []
for c in CELLS:
    s = next(x for x in SKUS if x["code"] == c["sku"])
    reg = c["region"]
    rows.append([c["chan"], c["chan_name"], c["chan_type"], c["sku"], c["sku_name"],
                 c["cat_name"], c["quota"], c["lock"],
                 "是" if reg else "否", c["region_name"] or "—",
                 dt(c["region_time"]) if reg else ""])
write_table(ws, 1,
            ["渠道编码", "渠道名称", "渠道类型", "SKU编码", "SKU名称", "品类",
             "渠道配额(件)", "渠道锁定库存(件)", "区域限售标记", "限售区域", "限售生效时间"],
            rows,
            fmts={7: INT_FMT, 8: INT_FMT, 11: DT_FMT},
            widths=[10, 20, 12, 11, 46, 10, 12, 14, 12, 18, 18],
            title=f"{ENTITY} · 附件04 渠道库存与限售台账（{N_CELLS}行=36SKU×5渠道）",
            notes=["口径：渠道配额为该渠道今日可从对应库存池分配的最大可售量；"
                   "渠道锁定库存为该渠道内被订单锁定部分；现货可售库存=MAX(0,MIN(池净可售,配额)-锁定)；"
                   "区域限售标记=是时该SKU在该渠道阵地暂停销售（区域限售登记见附件05口径）。"])
ws2 = wb.create_sheet("字段口径")
fd_rows = [
    ["渠道配额", "该渠道今日可从对应库存池分配的最大可售量（件）；配额为0表示渠道无可售配额"],
    ["渠道锁定库存", "该渠道内被订单锁定、不可再次售卖的库存（件）"],
    ["区域限售标记", "是=该SKU在该渠道阵地因区域合规/渠道资质要求暂停销售"],
    ["限售区域", "限售适用区域描述；未限售为「—」"],
    ["限售生效时间", "限售标记生效时点；未限售为空"],
    ["库存池口径", "电商共享池渠道取SKU电商池净可售；门店自提渠道取SKU自提池净可售"],
]
write_table(ws2, 1, ["字段", "口径说明"], fd_rows, widths=[16, 110],
            title=f"{ENTITY} · 附件04 渠道库存与限售台账字段口径")
wb.save(os.path.join(ATT, "附件04_渠道库存与限售台账.xlsx"))
print("att04 done")

# ============================================================
# 十一、附件05 上一日可售状态快照（180行输入事实）
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "昨日状态快照"
rows = []
for c in CELLS:
    rows.append([c["key"], c["chan"], c["chan_name"], c["sku"], c["sku_name"],
                 c["cat_name"], c["gross_y"], c["status_y"], SNAPSHOT_TIME])
write_table(ws, 1,
            ["渠道SKU键", "渠道编码", "渠道名称", "SKU编码", "SKU名称", "品类",
             "昨日现货可售库存(件)", "昨日可售状态", "快照时间"],
            rows,
            fmts={7: INT_FMT, 9: DT_FMT},
            widths=[16, 10, 20, 11, 44, 10, 16, 12, 18],
            title=f"{ENTITY} · 附件05 上一日可售状态快照（{SNAPSHOT_DATE.isoformat()} 23:59，{N_CELLS}行）",
            notes=["口径：昨日现货可售库存按昨日池净可售/配额/锁定快照口径计算；"
                   "昨日可售状态为昨日批次最终推送状态（含昨日冻结/限售覆盖）；"
                   "今日状态与昨日状态不一致即构成状态变更，纳入变更清单。"])
ws2 = wb.create_sheet("口径说明")
fd_rows = [
    ["渠道SKU键", "渠道编码|SKU编码 拼接键，与附件04渠道台账行一一对应"],
    ["昨日现货可售库存", "昨日批次按昨日库存参数计算的现货可售库存（件，下限0）"],
    ["昨日可售状态", "昨日批次推送的六态之一：现货可售/低库存警戒/预售可售/区域限售/缺货下架/人工冻结"],
    ["快照时间", "昨日批次快照时点 2026-10-14 23:59"],
    ["变更判定", "今日状态≠昨日状态即为变更；回滚校验以本快照为回退基准"],
]
write_table(ws2, 1, ["字段", "口径说明"], fd_rows, widths=[16, 110],
            title=f"{ENTITY} · 附件05 上一日可售状态快照口径")
wb.save(os.path.join(ATT, "附件05_上一日可售状态快照.xlsx"))
print("att05 done")

# ============================================================
# 十二、交付物：多渠道商品可售状态日更底稿（真实公式+缓存）
# ============================================================
FORMULA_CACHE.clear()
wb = openpyxl.Workbook()
ws_sum = wb.active
ws_sum.title = "可售状态日更结论总览"
ws_det = wb.create_sheet("SKU×渠道状态判定明细")
ws_chg = wb.create_sheet("状态变更清单")
ws_mat = wb.create_sheet("状态迁移矩阵")
ws_ana = wb.create_sheet("变更原因与影响分析")
ws_snp = wb.create_sheet("昨日可售状态快照")
ws_rep = wb.create_sheet("日更报告与建议")

DET = "'SKU×渠道状态判定明细'"
SNP = "'昨日可售状态快照'"
CHG = "'状态变更清单'"
D_FIRST, D_LAST = 4, 4 + N_CELLS - 1          # 4..183
SNP_FIRST, SNP_LAST = 4, 4 + N_CELLS - 1
# 明细列位（A=1..AG=33）
C_KEY, C_CH, C_CHN, C_CHT, C_SKU, C_SKUN, C_CAT = 1, 2, 3, 4, 5, 6, 7
C_SAF, C_PRE, C_PQ, C_TRA, C_FRZ, C_FT = 8, 9, 10, 11, 12, 13
C_EP, C_EL, C_PK, C_PL, C_QU, C_LK = 14, 15, 16, 17, 18, 19
C_RG, C_RN, C_RT, C_POOL, C_GROSS, C_EFF = 20, 21, 22, 23, 24, 25
C_TODAY, C_YEST_ST, C_YEST_PK, C_CHG, C_RANK_T, C_RANK_Y, C_DIR, C_EDGE = \
    26, 27, 28, 29, 30, 31, 32, 33
L = lambda col: get_column_letter(col)

# ---- Sheet: 昨日可售状态快照（输入事实，供 VLOOKUP）----
snp_head = ["渠道SKU键", "渠道编码", "渠道名称", "SKU编码", "SKU名称", "品类",
            "昨日现货可售库存(件)", "昨日可售状态", "快照时间"]
for ccol, h in enumerate(snp_head, 1):
    put(ws_snp, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_snp.cell(row=1, column=1,
            value=f"{ENTITY} · 昨日可售状态快照（{SNAPSHOT_DATE.isoformat()} 23:59，{N_CELLS}行）").font = TITLE_FONT
ws_snp.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(snp_head))
for i, c in enumerate(CELLS):
    rr = SNP_FIRST + i
    put(ws_snp, rr, 1, c["key"])
    put(ws_snp, rr, 2, c["chan"])
    put(ws_snp, rr, 3, c["chan_name"])
    put(ws_snp, rr, 4, c["sku"])
    put(ws_snp, rr, 5, c["sku_name"])
    put(ws_snp, rr, 6, c["cat_name"])
    put(ws_snp, rr, 7, c["gross_y"], fmt=INT_FMT)
    put(ws_snp, rr, 8, c["status_y"])
    put(ws_snp, rr, 9, SNAPSHOT_TIME, fmt=DT_FMT)
autowidth(ws_snp, [16, 10, 20, 11, 44, 10, 16, 12, 18])
wrap_all(ws_snp)
print("snapshot sheet done")

# ---- Sheet: SKU×渠道状态判定明细（180行核心判定表）----
det_head = ["渠道SKU键", "渠道编码", "渠道名称", "渠道类型", "SKU编码", "SKU名称", "品类",
            "安全库存(件)", "预售开关", "预售可售量(件)", "在途补货量(件)", "人工冻结标记",
            "冻结生效时间", "电商共享池库存(件)", "电商池锁定库存(件)", "门店自提库存(件)",
            "自提锁定库存(件)", "渠道配额(件)", "渠道锁定库存(件)", "区域限售标记",
            "限售区域", "限售生效时间", "池净可售(件)", "现货可售库存(件)", "有效预售量(件)",
            "今日可售状态", "昨日现货可售库存(件)", "昨日可售状态", "是否变更",
            "今日卖力指数", "昨日卖力指数", "变更方向", "恰压线标记"]
for ccol, h in enumerate(det_head, 1):
    put(ws_det, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_det.cell(row=1, column=1,
            value=f"{ENTITY} · SKU×渠道可售状态判定明细（{N_SKU}SKU×{N_CH}渠道={N_CELLS}格，{UPDATE_DATE.isoformat()}日更）").font = TITLE_FONT
ws_det.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(det_head))
ws_det.row_dimensions[3].height = 42

RANK_F = ('=IF({c}="现货可售",5,IF({c}="低库存警戒",4,IF({c}="预售可售",3,'
          'IF({c}="缺货下架",2,IF({c}="区域限售",1,0)))))')
for i, c in enumerate(CELLS):
    r = D_FIRST + i
    k = lambda col: f"{L(col)}{r}"
    vals = [
        c["key"], c["chan"], c["chan_name"], c["chan_type"], c["sku"], c["sku_name"], c["cat_name"],
        c["safety"], c["presale_on"], c["presale_qty"], c["in_transit"],
        "是" if c["frozen"] else "否",
        dt(c["freeze_time"]) if c["freeze_time"] else "",
        c["ecom_pool"], c["ecom_locked"], c["pickup"], c["pickup_locked"],
        c["quota"], c["lock"],
        "是" if c["region"] else "否", c["region_name"] or "—",
        dt(c["region_time"]) if c["region"] else "",
        # W 池净可售
        (f'=IF({k(C_CHT)}="电商共享池",MAX(0,{k(C_EP)}-{k(C_EL)}),MAX(0,{k(C_PK)}-{k(C_PL)}))',
         c["pool_avail"]),
        # X 现货可售库存
        (f"=MAX(0,MIN({k(C_POOL)},{k(C_QU)})-{k(C_LK)})", c["gross_today"]),
        # Y 有效预售量
        (f'=IF({k(C_CHT)}="电商共享池",MIN({k(C_PQ)},{k(C_TRA)}),0)',
         c["eff_presale"] if c["chan"] != MT_CODE else 0),
        # Z 今日可售状态
        (f'=IF({k(C_FRZ)}="是","{ST_FROZEN}",IF({k(C_RG)}="是","{ST_REGION}",'
         f'IF({k(C_CHT)}="门店自提",'
         f'IF({k(C_GROSS)}<=0,"{ST_OOS}",IF({k(C_GROSS)}<={k(C_SAF)},"{ST_LOW}","{ST_IN_STOCK}")),'
         f'IF({k(C_GROSS)}<=0,IF(AND({k(C_PRE)}="开",{k(C_EFF)}>0),"{ST_PRESALE}","{ST_OOS}"),'
         f'IF({k(C_GROSS)}<={k(C_SAF)},"{ST_LOW}","{ST_IN_STOCK}")))))',
         c["status_today"]),
        # AA 昨日现货可售库存 / AB 昨日可售状态
        (f"=VLOOKUP({k(C_KEY)},{SNP}!$A${SNP_FIRST}:$I${SNP_LAST},7,0)", c["gross_y"]),
        (f"=VLOOKUP({k(C_KEY)},{SNP}!$A${SNP_FIRST}:$I${SNP_LAST},8,0)", c["status_y"]),
        # AC 是否变更 / AD AE 卖力 / AF 方向 / AG 恰压线
        (f'=IF({k(C_TODAY)}<>{k(C_YEST_ST)},"是","否")',
         "是" if c["status_today"] != c["status_y"] else "否"),
        (RANK_F.format(c=k(C_TODAY)), SELL_RANK[c["status_today"]]),
        (RANK_F.format(c=k(C_YEST_ST)), SELL_RANK[c["status_y"]]),
        (f'=IF({k(C_CHG)}="否","—",IF({k(C_RANK_T)}>{k(C_RANK_Y)},"卖力上升","卖力下降"))',
         "—" if c["status_today"] == c["status_y"]
         else ("卖力上升" if SELL_RANK[c["status_today"]] > SELL_RANK[c["status_y"]] else "卖力下降")),
        (f'=IF(AND({k(C_GROSS)}>0,{k(C_GROSS)}={k(C_SAF)},{k(C_TODAY)}="{ST_LOW}"),"是","否")',
         "是" if (c["gross_today"] == c["safety"] and c["gross_today"] > 0
                  and c["status_today"] == ST_LOW and not c["frozen"] and not c["region"]) else "否"),
    ]
    fmts = {8: INT_FMT, 10: INT_FMT, 11: INT_FMT, 13: DT_FMT, 14: INT_FMT, 15: INT_FMT,
            16: INT_FMT, 17: INT_FMT, 18: INT_FMT, 19: INT_FMT, 22: DT_FMT,
            23: INT_FMT, 24: INT_FMT, 25: INT_FMT, 27: INT_FMT, 30: INT_FMT, 31: INT_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_det, r, col, val, fmt=fmts.get(col))
autowidth(ws_det, [15, 9, 18, 12, 10, 42, 9, 11, 9, 11, 11, 11, 17, 14, 14, 13, 13,
                    11, 12, 11, 16, 17, 11, 11, 12, 12, 15, 12, 9, 10, 10, 10, 11])
wrap_all(ws_det)
print("detail sheet done")

# ---- 变更原因与生效时间（Python 生成，供清单使用）----
def change_reason(c):
    prev, new = c["status_y"], c["status_today"]
    gy, gt = c["gross_y"], c["gross_today"]
    s = c["safety"]
    if new == ST_FROZEN:
        body = f"SKU人工作冻结标记{c['freeze_time']}生效，全渠道暂停销售"
    elif new == ST_REGION:
        body = f"渠道区域限售标记生效（限售区域：{c['region_name']}，{c['region_time']}）"
    else:
        if new == ST_PRESALE:
            body = (f"现货可售库存{gt}件≤0，预售开关开启且有效预售量{c['eff_presale']}件>0，"
                    f"转入预售可售")
        elif new == ST_OOS:
            if c["presale_on"] != "开":
                why = "预售开关关闭"
            elif c["eff_presale"] <= 0:
                why = "有效预售量=0（在途补货不足）"
            else:
                why = "渠道不支持预售"
            body = f"现货可售库存{gt}件≤0且{why}，判缺货下架"
        elif new == ST_LOW:
            body = f"现货可售库存{gt}件≤安全库存{s}件，进入低库存警戒"
        else:  # ST_IN_STOCK
            body = f"现货可售库存{gt}件>安全库存{s}件，恢复现货可售"
        body += f"（昨日可售库存{gy}件→今日{gt}件）"
    return f"由「{prev}」转入：{body}"


def effective_time(c):
    if c["status_today"] == ST_FROZEN and c["freeze_time"]:
        return dt(c["freeze_time"])
    if c["status_today"] == ST_REGION and c["region_time"]:
        return dt(c["region_time"])
    return BATCH_TIME


# ---- Sheet: 状态变更清单 ----
changed_sorted = [c for c in CELLS if c["status_today"] != c["status_y"]]
det_row_of = {id(c): D_FIRST + i for i, c in enumerate(CELLS)}
chg_head = ["序号", "渠道SKU键", "渠道编码", "渠道名称", "SKU编码", "SKU名称", "品类",
            "昨日可售状态", "今日可售状态", "变更方向", "昨日现货可售库存(件)",
            "今日现货可售库存(件)", "变更原因", "生效时间",
            "回滚校验-快照", "回滚校验-字段", "回滚校验-时效", "回滚校验结果"]
for ccol, h in enumerate(chg_head, 1):
    put(ws_chg, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_chg.cell(row=1, column=1,
            value=f"{ENTITY} · SKU×渠道可售状态变更清单（{UPDATE_DATE.isoformat()}日更，{len(changed_sorted)}条变更）").font = TITLE_FONT
ws_chg.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(chg_head))
ws_chg.row_dimensions[3].height = 42
CHG_FIRST = 4
N_CHG = len(changed_sorted)
for ri, c in enumerate(changed_sorted, CHG_FIRST):
    d = det_row_of[id(c)]
    ref = lambda col: f"{DET}!{col}{d}"   # col 为列字母（AB/Z/AF/AA/X/M/V）
    et = effective_time(c)
    vals = [
        ri - CHG_FIRST + 1, c["key"], c["chan"], c["chan_name"], c["sku"], c["sku_name"],
        c["cat_name"],
        (f"={ref('AB')}", c["status_y"]),
        (f"={ref('Z')}", c["status_today"]),
        (f"={ref('AF')}",
         "—" if c["status_today"] == c["status_y"]
         else ("卖力上升" if SELL_RANK[c["status_today"]] > SELL_RANK[c["status_y"]] else "卖力下降")),
        (f"={ref('AA')}", c["gross_y"]),
        (f"={ref('X')}", c["gross_today"]),
        change_reason(c),
        # N 生效时间：冻结->冻结时间；限售->限售时间；其余->日更批次
        (f'=IF({ref("Z")}="{ST_FROZEN}",{ref("M")},'
         f'IF({ref("Z")}="{ST_REGION}",{ref("V")},DATE(2026,10,15)+TIME(6,0,0)))',
         excel_serial_dt(et)),
        # O 快照校验：昨日快照中该键唯一存在
        (f'=IF(COUNTIF({SNP}!$A${SNP_FIRST}:$A${SNP_LAST},B{ri})=1,"通过","不通过")',
         "通过"),
        # P 字段完整
        (f'=IF(AND(I{ri}<>"",H{ri}<>"",M{ri}<>""),"通过","不通过")', "通过"),
        # Q 时效：生效时间在2026-10-15内
        (f'=IF(AND(N{ri}>=DATE(2026,10,15),N{ri}<DATE(2026,10,16)),"通过","不通过")', "通过"),
        # R 结果
        (f'=IF(AND(O{ri}="通过",P{ri}="通过",Q{ri}="通过"),'
         f'IF(OR(I{ri}="{ST_FROZEN}",I{ri}="{ST_REGION}"),"需人工复核","通过"),"不通过")',
         "需人工复核" if c["status_today"] in (ST_FROZEN, ST_REGION) else "通过"),
    ]
    fmts = {11: INT_FMT, 12: INT_FMT, 14: DT_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_chg, ri, col, val, fmt=fmts.get(col))
CHG_LAST = CHG_FIRST + N_CHG - 1
# 合计行：回滚校验结果分布
tr = CHG_LAST + 1
put(ws_chg, tr, 1, "合计", bold=True)
put(ws_chg, tr, 15, (f'=COUNTIF({CHG}!$O${CHG_FIRST}:$O${CHG_LAST},"通过")',
                     sum(1 for _ in changed_sorted)), fmt=INT_FMT)
put(ws_chg, tr, 18, (f'=COUNTIF({CHG}!$R${CHG_FIRST}:$R${CHG_LAST},"通过")',
                     sum(1 for c in changed_sorted
                         if c["status_today"] not in (ST_FROZEN, ST_REGION))), fmt=INT_FMT)
autowidth(ws_chg, [7, 15, 9, 18, 10, 42, 9, 12, 12, 10, 14, 14, 60, 17,
                   12, 12, 12, 12])
wrap_all(ws_chg)
print("change list sheet done")

# ---- Sheet: 状态迁移矩阵（6×6）----
ws = ws_mat
ws.cell(row=1, column=1,
        value=f"{ENTITY} · 昨日→今日可售状态迁移矩阵（{N_CELLS}格）").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=8)
mat_head = ["昨日状态＼今日状态"] + STATES + ["行合计"]
for ccol, h in enumerate(mat_head, 1):
    put(ws, 3, ccol, h, bold=True, fill=HDR_FILL)
ws.row_dimensions[3].height = 30
trans = Counter((c["status_y"], c["status_today"]) for c in CELLS)
for ri, st_y in enumerate(STATES, 4):
    put(ws, ri, 1, st_y)
    row_total = 0
    for ci, st_t in enumerate(STATES, 2):
        n = trans.get((st_y, st_t), 0)
        row_total += n
        put(ws, ri, ci,
            (f"=COUNTIFS({DET}!$AB${D_FIRST}:$AB${D_LAST},$A{ri},"
             f"{DET}!$Z${D_FIRST}:$Z${D_LAST},{L(ci)}$3)", n), fmt=INT_FMT)
    put(ws, ri, 8, (f"=SUM(B{ri}:G{ri})", row_total), fmt=INT_FMT, bold=True)
M_LAST = 4 + len(STATES)   # 数据行4..9，合计行10
put(ws, M_LAST, 1, "列合计", bold=True)
for ci in range(2, 8):
    col_total = sum(trans.get((sy, STATES[ci - 2]), 0) for sy in STATES)
    put(ws, M_LAST, ci, (f"=SUM({L(ci)}4:{L(ci)}{M_LAST - 1})", col_total),
        fmt=INT_FMT, bold=True)
put(ws, M_LAST, 8, (f"=SUM(H4:H{M_LAST - 1})", N_CELLS), fmt=INT_FMT, bold=True)
autowidth(ws_mat, [14, 11, 11, 11, 11, 11, 11, 11])
wrap_all(ws_mat)
print("matrix sheet done")
# ---- Sheet: 变更原因与影响分析 ----
ws = ws_ana
ws.cell(row=1, column=1,
        value=f"{ENTITY} · 状态变更原因与影响分析（{len(changed_sorted)}条变更）").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=5)
N_CHG = len(changed_sorted)


def share_formula(cell_ref):
    """占变更比公式：cell_ref/变更总数（字面量）。"""
    return f"={cell_ref}/{N_CHG}"


def share_cache(n):
    return round(n / N_CHG, 6) if N_CHG else 0


r = 3
sections = []
# 一、按渠道维度
put(ws, r, 1, "一、按渠道维度", bold=True)
r += 1
for ccol, h in enumerate(["渠道编码", "渠道名称", "变更数", "占变更比", "备注"], 1):
    put(ws, r, ccol, h, bold=True, fill=HDR_FILL)
r += 1
ch_first = r
for ch in CHANNELS:
    n = sum(1 for c in changed_sorted if c["chan"] == ch[0])
    put(ws, r, 1, ch[0])
    put(ws, r, 2, ch[1])
    put(ws, r, 3, (f"=COUNTIFS({DET}!$B${D_FIRST}:$B${D_LAST},A{r},"
                   f"{DET}!$AC${D_FIRST}:$AC${D_LAST},\"是\")", n), fmt=INT_FMT)
    put(ws, r, 4, (share_formula(f"C{r}"), share_cache(n)), fmt="0.00%")
    put(ws, r, 5, "—")
    r += 1
ch_last = r - 1
put(ws, r, 1, "合计", bold=True)
put(ws, r, 3, (f"=SUM(C{ch_first}:C{ch_last})", N_CHG), fmt=INT_FMT, bold=True)
r += 2
# 二、按品类维度
put(ws, r, 1, "二、按品类维度", bold=True)
r += 1
for ccol, h in enumerate(["品类", "变更数", "占变更比", "主要变更去向", "备注"], 1):
    put(ws, r, ccol, h, bold=True, fill=HDR_FILL)
r += 1
cat_first = r
cat_names = [CAT_NAME[c[0]] for c in CATS]
for cat in cat_names:
    cells_cat = [c for c in changed_sorted if c["cat_name"] == cat]
    n = len(cells_cat)
    top_to = Counter(c["status_today"] for c in cells_cat).most_common(1)
    top_txt = f"{top_to[0][0]}×{top_to[0][1]}" if top_to else "—"
    put(ws, r, 1, cat)
    put(ws, r, 2, (f"=COUNTIFS({DET}!$G${D_FIRST}:$G${D_LAST},A{r},"
                   f"{DET}!$AC${D_FIRST}:$AC${D_LAST},\"是\")", n), fmt=INT_FMT)
    put(ws, r, 3, (share_formula(f"B{r}"), share_cache(n)), fmt="0.00%")
    put(ws, r, 4, top_txt)
    put(ws, r, 5, "—")
    r += 1
cat_last = r - 1
put(ws, r, 1, "合计", bold=True)
put(ws, r, 2, (f"=SUM(B{cat_first}:B{cat_last})", N_CHG), fmt=INT_FMT, bold=True)
r += 2
# 三、按变更后状态分布
put(ws, r, 1, "三、按变更后状态分布", bold=True)
r += 1
for ccol, h in enumerate(["今日可售状态", "变更数", "占变更比"], 1):
    put(ws, r, ccol, h, bold=True, fill=HDR_FILL)
r += 1
st_first = r
for st in STATES:
    n = sum(1 for c in changed_sorted if c["status_today"] == st)
    put(ws, r, 1, st)
    put(ws, r, 2, (f"=COUNTIFS({DET}!$Z${D_FIRST}:$Z${D_LAST},A{r},"
                   f"{DET}!$AC${D_FIRST}:$AC${D_LAST},\"是\")", n), fmt=INT_FMT)
    put(ws, r, 3, (share_formula(f"B{r}"), share_cache(n)), fmt="0.00%")
    r += 1
st_last = r - 1
put(ws, r, 1, "合计", bold=True)
put(ws, r, 2, (f"=SUM(B{st_first}:B{st_last})", N_CHG), fmt=INT_FMT, bold=True)
r += 2
# 四、按变更方向
put(ws, r, 1, "四、按变更方向", bold=True)
r += 1
for ccol, h in enumerate(["变更方向", "变更数", "占变更比"], 1):
    put(ws, r, ccol, h, bold=True, fill=HDR_FILL)
r += 1
dir_first = r
for dname, pred in [("卖力上升", lambda a, b: SELL_RANK[a] > SELL_RANK[b]),
                    ("卖力下降", lambda a, b: SELL_RANK[a] < SELL_RANK[b])]:
    n = sum(1 for c in changed_sorted if pred(c["status_today"], c["status_y"]))
    put(ws, r, 1, dname)
    put(ws, r, 2, (f'=COUNTIF({DET}!$AF${D_FIRST}:$AF${D_LAST},A{r})', n), fmt=INT_FMT)
    put(ws, r, 3, (share_formula(f"B{r}"), share_cache(n)), fmt="0.00%")
    r += 1
dir_last = r - 1
put(ws, r, 1, "合计", bold=True)
put(ws, r, 2, (f"=SUM(B{dir_first}:B{dir_last})", N_CHG), fmt=INT_FMT, bold=True)
autowidth(ws_ana, [22, 46, 12, 18, 30])
wrap_all(ws_ana)
print("analysis sheet done")

# ---- Sheet: 可售状态日更结论总览 ----
ws = ws_sum
ws.cell(row=1, column=1,
        value=f"{ENTITY} · 多渠道商品可售状态日更结论总览（{UPDATE_DATE.isoformat()}）").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=4)
for ccol, h in enumerate(["指标", "数值", "单位", "口径"], 1):
    put(ws, 3, ccol, h, bold=True, fill=HDR_FILL)

frozen_skus = sorted({c["sku"] for c in CELLS if c["frozen"]})
region_cells_n = sum(1 for c in CELLS if c["status_today"] == ST_REGION)
presale_blocked_n = len(presale_blocked)
edge_n = sum(1 for c in CELLS if c["gross_today"] == c["safety"] and c["gross_today"] > 0
             and not c["frozen"] and not c["region"])
summary_rows = [
    ("判定单元格总数", (f"=COUNTA({DET}!$A${D_FIRST}:$A${D_LAST})", N_CELLS), "格", "36SKU×5渠道"),
    ("SKU数", (f"=COUNTA({DET}!$E${D_FIRST}:$E${D_LAST})/5", N_SKU), "个", "明细E列去重等价（每SKU5行）"),
    ("渠道数", (f"=COUNTA({DET}!$B${D_FIRST}:$B${D_LAST})/" f"{N_SKU}", N_CH), "个", "明细B列去重等价"),
    ("今日现货可售", (f"=COUNTIF({DET}!$Z${D_FIRST}:$Z${D_LAST},\"{ST_IN_STOCK}\")",
                   today_counts.get(ST_IN_STOCK, 0)), "格", "可售库存>安全库存"),
    ("今日低库存警戒", (f"=COUNTIF({DET}!$Z${D_FIRST}:$Z${D_LAST},\"{ST_LOW}\")",
                     today_counts.get(ST_LOW, 0)), "格", "0<可售库存≤安全库存"),
    ("今日预售可售", (f"=COUNTIF({DET}!$Z${D_FIRST}:$Z${D_LAST},\"{ST_PRESALE}\")",
                   today_counts.get(ST_PRESALE, 0)), "格", "现货=0且预售开关开且有效预售量>0"),
    ("今日区域限售", (f"=COUNTIF({DET}!$Z${D_FIRST}:$Z${D_LAST},\"{ST_REGION}\")",
                   today_counts.get(ST_REGION, 0)), "格", "限售标记覆盖，不看库存"),
    ("今日缺货下架", (f"=COUNTIF({DET}!$Z${D_FIRST}:$Z${D_LAST},\"{ST_OOS}\")",
                   today_counts.get(ST_OOS, 0)), "格", "现货=0且预售不可用"),
    ("今日人工冻结", (f"=COUNTIF({DET}!$Z${D_FIRST}:$Z${D_LAST},\"{ST_FROZEN}\")",
                   today_counts.get(ST_FROZEN, 0)), "格", "冻结标记覆盖，不看库存"),
    ("昨日现货可售", (f"=COUNTIF({DET}!$AB${D_FIRST}:$AB${D_LAST},\"{ST_IN_STOCK}\")",
                   y_counts.get(ST_IN_STOCK, 0)), "格", "昨日快照状态"),
    ("昨日低库存警戒", (f"=COUNTIF({DET}!$AB${D_FIRST}:$AB${D_LAST},\"{ST_LOW}\")",
                     y_counts.get(ST_LOW, 0)), "格", "昨日快照状态"),
    ("昨日预售可售", (f"=COUNTIF({DET}!$AB${D_FIRST}:$AB${D_LAST},\"{ST_PRESALE}\")",
                   y_counts.get(ST_PRESALE, 0)), "格", "昨日快照状态"),
    ("昨日区域限售", (f"=COUNTIF({DET}!$AB${D_FIRST}:$AB${D_LAST},\"{ST_REGION}\")",
                   y_counts.get(ST_REGION, 0)), "格", "昨日快照状态"),
    ("昨日缺货下架", (f"=COUNTIF({DET}!$AB${D_FIRST}:$AB${D_LAST},\"{ST_OOS}\")",
                   y_counts.get(ST_OOS, 0)), "格", "昨日快照状态"),
    ("昨日人工冻结", (f"=COUNTIF({DET}!$AB${D_FIRST}:$AB${D_LAST},\"{ST_FROZEN}\")",
                   y_counts.get(ST_FROZEN, 0)), "格", "昨日快照状态"),
    ("状态变更总数", (f"=COUNTIF({DET}!$AC${D_FIRST}:$AC${D_LAST},\"是\")", N_CHG),
     "格", "今日状态≠昨日状态"),
    ("变更率", (f"=B19/B4", round(N_CHG / N_CELLS, 6)), "比例", "变更数÷180格"),
    ("卖力上升变更", (f"=COUNTIF({DET}!$AF${D_FIRST}:$AF${D_LAST},\"卖力上升\")",
                  sum(1 for c in changed_sorted
                      if SELL_RANK[c["status_today"]] > SELL_RANK[c["status_y"]])),
     "格", "变更后卖力指数上升"),
    ("卖力下降变更", (f"=COUNTIF({DET}!$AF${D_FIRST}:$AF${D_LAST},\"卖力下降\")",
                  sum(1 for c in changed_sorted
                      if SELL_RANK[c["status_today"]] < SELL_RANK[c["status_y"]])),
     "格", "变更后卖力指数下降"),
    ("恰压线警戒单元格", (f"=COUNTIF({DET}!$AG${D_FIRST}:$AG${D_LAST},\"是\")", edge_n),
     "格", "现货可售库存=安全库存判警戒"),
    ("预售阻断单元格", (
        f"=COUNTIFS({DET}!$I${D_FIRST}:$I${D_LAST},\"开\","
        f"{DET}!$K${D_FIRST}:$K${D_LAST},0,"
        f"{DET}!$Y${D_FIRST}:$Y${D_LAST},\"<=0\","
        f"{DET}!$D${D_FIRST}:$D${D_LAST},\"电商共享池\","
        f"{DET}!$Z${D_FIRST}:$Z${D_LAST},\"{ST_OOS}\")", presale_blocked_n),
     "格", "预售开但在途=0仍判缺货下架"),
    ("池分离SKU数", len(pool_sep_skus), "个",
     "、".join(pool_sep_skus) + "：电商池缺货但自提池可售"),
    ("人工冻结SKU数", len(frozen_skus), "个", "、".join(frozen_skus)),
    ("区域限售单元格", (f"=COUNTIF({DET}!$Z${D_FIRST}:$Z${D_LAST},\"{ST_REGION}\")",
                    region_cells_n), "格", "限售标记覆盖"),
    ("回滚校验-通过", (f"=COUNTIF({CHG}!$R${CHG_FIRST}:$R${CHG_LAST},\"通过\")",
                   sum(1 for c in changed_sorted
                       if c["status_today"] not in (ST_FROZEN, ST_REGION))), "条", "三项校验全过且非人工态"),
    ("回滚校验-需人工复核", (f"=COUNTIF({CHG}!$R${CHG_FIRST}:$R${CHG_LAST},\"需人工复核\")",
                        sum(1 for c in changed_sorted
                            if c["status_today"] in (ST_FROZEN, ST_REGION))), "条", "新状态为冻结/限售"),
    ("回滚校验-不通过", (f"=COUNTIF({CHG}!$R${CHG_FIRST}:$R${CHG_LAST},\"不通过\")", 0),
     "条", "须为0，否则阻断推送"),
]
# 修正两处 None 占位（池分离SKU数/人工冻结SKU数用纯值）
for ri, row in enumerate(summary_rows, 4):
    for col, val in enumerate(row, 1):
        fmt = None
        if col == 2 and isinstance(val, tuple) and val[0] is not None:
            fmt = "0.00%" if ri == 20 else (INT_FMT if abs(val[1]) >= 100 or val[1] == int(val[1]) else "0.000000")
        elif col == 2 and isinstance(val, int):
            fmt = INT_FMT
        put(ws, ri, col, val, fmt=fmt)
autowidth(ws, [22, 18, 6, 60])
wrap_all(ws)
print("summary sheet done")

# ---- Sheet: 日更报告与建议 ----
ws = ws_rep
ws.cell(row=1, column=1,
        value=f"{ENTITY} · 多渠道商品可售状态日更报告（{UPDATE_DATE.isoformat()}）").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=2)

chg_by_chan = Counter(c["chan"] for c in changed_sorted)
chg_by_dir = Counter(
    "卖力上升" if SELL_RANK[c["status_today"]] > SELL_RANK[c["status_y"]] else "卖力下降"
    for c in changed_sorted)
rep_lines = [
    ("一、日更范围与口径",
     f"本次日更覆盖{N_SKU}个SKU×{N_CH}个渠道共{N_CELLS}个可售状态单元格，"
     f"渠道为天猫旗舰店、京东自营旗舰店、抖音官方旗舰店、微信小程序商城、美团闪购·门店自提。"
     f"昨日快照基准{SNAPSHOT_DATE.isoformat()} 23:59，日更批次统一生效时点{BATCH_TIME.strftime('%Y-%m-%d %H:%M')}。"
     "判定优先级：人工冻结>区域限售>库存口径（现货可售/低库存警戒/预售可售/缺货下架）；"
     "电商共享池渠道按MIN(池净可售,渠道配额)-渠道锁定折算现货可售库存，美团闪购仅用门店自提池且不支持预售。"),
    ("二、总体结论",
     f"今日{ST_IN_STOCK}{today_counts.get(ST_IN_STOCK, 0)}格、{ST_LOW}{today_counts.get(ST_LOW, 0)}格、"
     f"{ST_PRESALE}{today_counts.get(ST_PRESALE, 0)}格、{ST_REGION}{today_counts.get(ST_REGION, 0)}格、"
     f"{ST_OOS}{today_counts.get(ST_OOS, 0)}格、{ST_FROZEN}{today_counts.get(ST_FROZEN, 0)}格，"
     f"合计{N_CELLS}格。相对昨日快照共{N_CHG}格发生状态变更，变更率{N_CHG / N_CELLS:.2%}，"
     f"其中卖力上升{chg_by_dir.get('卖力上升', 0)}格、卖力下降{chg_by_dir.get('卖力下降', 0)}格。"),
    ("三、渠道维度发现",
     "变更数按渠道：" + "、".join(f"{CH_BY_CODE[ch][1]}{n}格" for ch, n in chg_by_chan.most_common())
     + "。电商共享池四渠道共享同一库存池，状态变更呈联动特征；"
     "美团闪购走独立自提池，池分离SKU（电商池缺货但自提池可售）在自提渠道保持可售，不受电商缺货传导。"),
    ("四、状态迁移特征",
     "主要迁移为现货可售↔低库存警戒（库存水位波动）、现货可售/低库存警戒→缺货下架（库存耗尽）、"
     "缺货下架→预售可售（预售开关开启且在途补货到位）。"
     f"恰压线判例{edge_n}格：现货可售库存恰等于安全库存，按规则判低库存警戒而非现货可售；"
     f"预售阻断判例{len(presale_blocked)}格：预售开关开启但在途补货为0，有效预售量=0仍判缺货下架。"),
    ("五、人工覆盖状态",
     f"人工冻结SKU共{len(frozen_skus)}个（{'、'.join(frozen_skus)}），冻结单元格{today_counts.get(ST_FROZEN, 0)}格，"
     f"其中{len(frozen_with_stock)}格冻结时现货可售库存仍高于安全库存，冻结优先级高于库存口径；"
     f"区域限售单元格{region_cells_n}格，其中{len(region_with_stock)}格限售时现货可售库存仍高于安全库存，"
     "限售为渠道维度覆盖，不改变SKU全局库存事实。"),
    ("六、归集闭合验证",
     f"判定明细{N_CELLS}格逐格给出昨日/今日状态与变更标记，状态变更清单{N_CHG}条与明细「是否变更=是」行一一对应；"
     "状态迁移矩阵6×6行列合计与昨日、今日状态分布完全一致（行列合计均=180格）；"
     "结论总览各项指标均由明细层COUNTIF/COUNTIFS公式归集，与Python复算结果一致，归集闭合。"),
    ("七、回滚校验结论",
     f"变更清单{N_CHG}条逐条执行三项回滚校验（昨日快照键唯一命中、字段完整、生效时间在{UPDATE_DATE.isoformat()}当日），"
     "全部通过基础校验；进入人工冻结/区域限售的新状态标记「需人工复核」，其余标记「通过」，"
     "「不通过」计数为0，可按清单生效时间点统一推送各渠道。"),
    ("八、运营建议",
     "1. 缺货下架SKU优先安排补货：预售开关已开但在途=0的阻断格需催办在途单；\n"
     "2. 低库存警戒格按安全库存1.5倍补货水位预警，恰压线格优先补至安全库存以上；\n"
     "3. 冻结/限售覆盖格恢复销售前须人工复核库存与合规状态，禁止自动回滚；\n"
     "4. 池分离SKU（电商缺货/自提可售）评估是否开通自提专属库存或调整电商配额；\n"
     "5. 日更批次生效后24小时内复核渠道侧实际状态与系统下发状态一致性。"),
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
        ws.row_dimensions[r].height = max(30, 16 * (len(para) // 60 + 1))
        r += 1
    r += 1
autowidth(ws, [22, 110])
print("report sheet done")

# ============================================================
# 十四、保存交付物并做语义复核
# ============================================================
deliv_path = os.path.join(DEL, "棉朵BloomBaby_多渠道SKU可售状态日更底稿.xlsx")
expected_cache = save_with_cache(wb, deliv_path)
cache_errors = verify_formula_cache(deliv_path, expected_cache)
assert not cache_errors, "公式缓存回读误差: " + "; ".join(cache_errors[:10])
print("deliverable saved; formula cache verified")

# 语义复核：重读交付物，对缓存值做 Python 复算比对
wb2 = openpyxl.load_workbook(deliv_path, data_only=False)
wbv = openpyxl.load_workbook(deliv_path, data_only=True)
ws_d2 = wb2["SKU×渠道状态判定明细"]
ws_c2 = wb2["状态变更清单"]
ws_m2 = wb2["状态迁移矩阵"]
ws_a2 = wb2["变更原因与影响分析"]
ws_k2 = wb2["昨日可售状态快照"]
ws_u2 = wb2["可售状态日更结论总览"]
ws_dv = wbv["SKU×渠道状态判定明细"]
ws_cv = wbv["状态变更清单"]
ws_mv = wbv["状态迁移矩阵"]
ws_av = wbv["变更原因与影响分析"]
ws_kv = wbv["昨日可售状态快照"]
ws_uv = wbv["可售状态日更结论总览"]

errors = []
# 1) 明细行数与状态分布
n_det = sum(1 for i in range(D_FIRST, D_LAST + 1) if ws_dv.cell(row=i, column=1).value)
if n_det != N_CELLS:
    errors.append(f"明细行数 {n_det} != {N_CELLS}")
det_today = Counter(ws_dv.cell(row=i, column=26).value for i in range(D_FIRST, D_LAST + 1))
det_yest = Counter(ws_dv.cell(row=i, column=28).value for i in range(D_FIRST, D_LAST + 1))
det_chg = sum(1 for i in range(D_FIRST, D_LAST + 1)
              if ws_dv.cell(row=i, column=29).value == "是")
if det_today != today_counts:
    errors.append(f"今日状态分布不符: {dict(det_today)}")
if det_yest != y_counts:
    errors.append(f"昨日状态分布不符: {dict(det_yest)}")
if det_chg != N_CHG:
    errors.append(f"明细变更数 {det_chg} != {N_CHG}")
# 2) 变更清单行数与回滚校验
n_chg_rows = sum(1 for i in range(CHG_FIRST, CHG_LAST + 1)
                 if ws_cv.cell(row=i, column=2).value)
if n_chg_rows != N_CHG:
    errors.append(f"变更清单行数 {n_chg_rows} != {N_CHG}")
rb_fail = sum(1 for i in range(CHG_FIRST, CHG_LAST + 1)
              if ws_cv.cell(row=i, column=18).value == "不通过")
if rb_fail != 0:
    errors.append(f"回滚校验不通过 {rb_fail} 条")
rb_manual = sum(1 for i in range(CHG_FIRST, CHG_LAST + 1)
                if ws_cv.cell(row=i, column=18).value == "需人工复核")
rb_manual_exp = sum(1 for c in changed_sorted
                    if c["status_today"] in (ST_FROZEN, ST_REGION))
if rb_manual != rb_manual_exp:
    errors.append(f"需人工复核 {rb_manual} != {rb_manual_exp}")
# 3) 迁移矩阵行列合计
if ws_mv.cell(row=M_LAST, column=8).value != N_CELLS:
    errors.append(f"矩阵总计 {ws_mv.cell(row=M_LAST, column=8).value} != {N_CELLS}")
for ri, st in enumerate(STATES, 4):
    y_exp = y_counts.get(st, 0)
    if ws_mv.cell(row=ri, column=8).value != y_exp:
        errors.append(f"矩阵行{ri}合计 {ws_mv.cell(row=ri, column=8).value} != {y_exp}")
for ci, st in enumerate(STATES, 2):
    t_exp = today_counts.get(st, 0)
    if ws_mv.cell(row=M_LAST, column=ci).value != t_exp:
        errors.append(f"矩阵列{ci}合计 {ws_mv.cell(row=M_LAST, column=ci).value} != {t_exp}")
# 4) 快照行数与键唯一
n_snp = sum(1 for i in range(SNP_FIRST, SNP_LAST + 1) if ws_kv.cell(row=i, column=1).value)
if n_snp != N_CELLS:
    errors.append(f"快照行数 {n_snp} != {N_CELLS}")
snp_keys = [ws_kv.cell(row=i, column=1).value for i in range(SNP_FIRST, SNP_LAST + 1)]
if len(set(snp_keys)) != N_CELLS:
    errors.append("快照键不唯一")
# 5) 总览关键值
sum_checks = [
    (4, 2, N_CELLS), (19, 2, N_CHG),
    (7, 2, today_counts.get(ST_IN_STOCK, 0)),
    (12, 2, today_counts.get(ST_FROZEN, 0)),
]
for rr, cc, exp in sum_checks:
    v = ws_uv.cell(row=rr, column=cc).value
    if v != exp:
        errors.append(f"总览行{rr}={v} 期望{exp}")
v_rate = ws_uv.cell(row=20, column=2).value
if v_rate is None or abs(float(v_rate) - N_CHG / N_CELLS) > 1e-6:
    errors.append(f"总览变更率 {v_rate} != {N_CHG / N_CELLS}")
# 6) 影响分析各分组合计行 = 变更数（渠道合计在C列、其余在B列）
ana_totals = set()
for i in range(4, 80):
    if ws_av.cell(row=i, column=1).value == "合计":
        for cc in (2, 3):
            v = ws_av.cell(row=i, column=cc).value
            if isinstance(v, (int, float)):
                ana_totals.add(v)
if N_CHG not in ana_totals:
    errors.append(f"影响分析合计缺 {N_CHG}: {ana_totals}")
assert not errors, "语义复核失败: " + "; ".join(errors)
print("semantic recheck OK")

# ============================================================
# 十五、统计与断言
# ============================================================
stats = {
    "tid": TID,
    "entity": ENTITY,
    "legal_entity": LEGAL_ENTITY,
    "generated": UPDATE_DATE.isoformat(),
    "snapshot_date": SNAPSHOT_DATE.isoformat(),
    "batch_time": BATCH_TIME.strftime("%Y-%m-%d %H:%M"),
    "sku_count": N_SKU,
    "channel_count": N_CH,
    "cell_count": N_CELLS,
    "status_taxonomy": STATES,
    "today_distribution": {k: today_counts.get(k, 0) for k in STATES},
    "yesterday_distribution": {k: y_counts.get(k, 0) for k in STATES},
    "change_count": N_CHG,
    "change_rate": round(N_CHG / N_CELLS, 6),
    "direction_counts": dict(chg_by_dir),
    "boundary_cases": {
        "boundary_low": len(boundary_low),
        "presale_blocked": len(presale_blocked),
        "presale_live": len(presale_live),
        "pool_sep_skus": pool_sep_skus,
        "frozen_with_stock": len(frozen_with_stock),
        "region_with_stock": len(region_with_stock),
        "frozen_skus": frozen_skus,
    },
    "attachments": [
        "附件01_可售状态日更任务总账.xlsx",
        "附件02_可售状态判定与库存口径规范.xlsx",
        "附件03_SKU库存参数台账.xlsx",
        "附件04_渠道库存与限售台账.xlsx",
        "附件05_上一日可售状态快照.xlsx",
    ],
    "deliverable": "棉朵BloomBaby_多渠道SKU可售状态日更底稿.xlsx",
    "assertions": {
        "cells_eq_180": N_CELLS == 180,
        "sku_eq_36": N_SKU == 36,
        "chan_eq_5": N_CH == 5,
        "today_all_states_present": all(today_counts.get(s, 0) > 0 for s in STATES),
        "changes_in_range": 20 <= N_CHG <= 45,
        "boundary_low_ge_3": len(boundary_low) >= 3,
        "presale_blocked_ge_4": len(presale_blocked) >= 4,
        "presale_live_ge_15": len(presale_live) >= 15,
        "pool_sep_ge_1": len(pool_sep_skus) >= 1,
        "frozen_with_stock_ge_3": len(frozen_with_stock) >= 3,
        "region_with_stock_ge_3": len(region_with_stock) >= 3,
        "matrix_grand_total_180": ws_mv.cell(row=M_LAST, column=8).value == N_CELLS,
        "chg_rows_eq_changes": n_chg_rows == N_CHG,
        "rollback_no_fail": rb_fail == 0,
        "snapshot_keys_unique": len(set(snp_keys)) == N_CELLS,
        "detail_status_match": det_today == today_counts and det_yest == y_counts,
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
for _p in [os.path.join(ATT, f) for f in sorted(os.listdir(ATT)) if f.endswith(".xlsx")] + [deliv_path]:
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
