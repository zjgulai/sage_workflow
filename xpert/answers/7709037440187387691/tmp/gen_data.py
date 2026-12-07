#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037440187387691 智能补货工作流 > 生成商品补货建议（P2，meta_hit=false）
场景：棉朵BloomBaby 常规周度补货建议——20个高频母婴SKU，输入近8周分渠道销量、
      当前库存、在途、目标水位、供应商交期与箱规，按缺口量/断货损失/毛利贡献/到货周期
      生成常规补货数量、建议下单日、供应商分配与优先级清单。与双12大促专项（T5）区隔：
      本任务只覆盖常规周度需求，不含大促预测倍数/活动锁仓/平台截仓/产能上限分配/分批到货。
产出：attachments/ 5份xlsx + deliverables/ 1份含真实Excel公式与OOXML缓存值xlsx + tmp/stats.json
"""
import json
import math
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

TID = "7709037440187387691"
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
TMP = HERE
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ENTITY = "棉朵BloomBaby"
LEGAL_ENTITY = "棉朵（上海）母婴科技有限公司"

# ============================================================
# 一、周期常量与口径参数
# ============================================================
# 销量统计期：8个自然周 W1..W8 = 2026-01-12(周一) ~ 2026-03-08(周日)
WEEK_STARTS = [date(2026, 1, 12) + timedelta(days=7 * i) for i in range(8)]
SALES_START = WEEK_STARTS[0]
SALES_END = WEEK_STARTS[-1] + timedelta(days=6)
# 补货评审日（本次为 W9 周度补货评审）
D0 = date(2026, 3, 9)
D0_SERIAL = (D0 - date(1899, 12, 30)).days
# 建议下单窗口：评审日 ~ 评审日+6天（2026-03-09 ~ 2026-03-15）
ORDER_WIN_END = D0 + timedelta(days=6)
# 计划到货窗口上限：评审日+21天（2026-03-30）；在途计入口径=预计到货日<=该日
ARR_WIN_END = D0 + timedelta(days=21)
CHANNELS = ["天猫", "京东", "抖音", "私域"]
CH_WEIGHTS_BASE = {"天猫": 0.34, "京东": 0.26, "抖音": 0.22, "私域": 0.18}
assert abs(sum(CH_WEIGHTS_BASE.values()) - 1.0) < 1e-9

# 优先级评分权重（附件05口径）：缺口金额/断货损失/周毛利贡献/到货周期紧迫金额
W_GAP, W_STOCKOUT, W_MARGIN, W_LEAD = Decimal("0.30"), Decimal("0.40"), Decimal("0.20"), Decimal("0.10")
assert W_GAP + W_STOCKOUT + W_MARGIN + W_LEAD == 1
MAX_LEAD_DAYS = 21  # 到货周期紧迫金额分母=最长交期天数

# ============================================================
# 二、样式、公式缓存与通用写表工具（沿用既有包结构）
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
# 三、SKU 主数据（20个高频母婴SKU）
# ============================================================
# 字段: code,name,cat,unit,price,cost,sup,bak,lead(天),box(件/箱),moq(件),
#       f_t(周均需求目标),cw(目标水位=周均×覆盖周数),g(目标缺口件),
#       s_mode("range"/"exact"/"zero"),s_lo,s_hi(现货覆盖天数目标带),note
SKUS = [
    dict(code="BB-FM-001", name="婴幼儿配方奶粉3段900g", cat="奶粉", unit="罐",
         price=D("368.00"), cost=D("238.00"), sup="SUP-01", bak="SUP-06",
         lead=14, box=6, moq=24, f_t=430, cw=6, g=10, s_mode="range", s_lo=16, s_hi=24,
         note="高值走量款；缺口10件<箱规取整12件<MOQ24件，MOQ约束判例"),
    dict(code="BB-FM-002", name="婴幼儿配方奶粉1段800g", cat="奶粉", unit="罐",
         price=D("298.00"), cost=D("192.00"), sup="SUP-01", bak=None,
         lead=12, box=6, moq=24, f_t=560, cw=5, g=36, s_mode="range", s_lo=14, s_hi=22,
         note="缺口36件恰为6箱整，箱规整除判例"),
    dict(code="BB-FM-003", name="羊奶粉3段800g", cat="奶粉", unit="罐",
         price=D("328.00"), cost=D("212.00"), sup="SUP-01", bak=None,
         lead=16, box=6, moq=24, f_t=180, cw=6, g=20, s_mode="range", s_lo=18, s_hi=26,
         note="长交期小体量款"),
    dict(code="BB-DP-001", name="纸尿裤XL码76片", cat="纸尿裤", unit="包",
         price=D("89.00"), cost=D("52.00"), sup="SUP-02", bak="SUP-07",
         lead=10, box=4, moq=40, f_t=1150, cw=5, g=47, s_mode="range", s_lo=12, s_hi=20,
         note="高频大盘SKU"),
    dict(code="BB-DP-002", name="纸尿裤M码68片", cat="纸尿裤", unit="包",
         price=D("79.00"), cost=D("46.00"), sup="SUP-02", bak="SUP-07",
         lead=10, box=4, moq=40, f_t=880, cw=5, g=45, s_mode="range", s_lo=12, s_hi=20,
         note="主力规格"),
    dict(code="BB-DP-003", name="纸尿裤S码NB-S片", cat="纸尿裤", unit="包",
         price=D("69.00"), cost=D("40.00"), sup="SUP-02", bak="SUP-07",
         lead=9, box=4, moq=40, f_t=520, cw=5, g=33, s_mode="range", s_lo=12, s_hi=20,
         note="新生儿规格"),
    dict(code="BB-WP-001", name="敏感肌婴儿湿巾80抽×3", cat="湿巾", unit="提",
         price=D("39.00"), cost=D("21.00"), sup="SUP-02", bak="SUP-07",
         lead=8, box=6, moq=36, f_t=640, cw=5, g=25, s_mode="range", s_lo=10, s_hi=18,
         note="高复购耗材"),
    dict(code="BB-WP-002", name="纯水婴儿湿巾60抽×4", cat="湿巾", unit="提",
         price=D("29.00"), cost=D("15.00"), sup="SUP-02", bak="SUP-07",
         lead=8, box=6, moq=36, f_t=380, cw=5, g=40, s_mode="range", s_lo=10, s_hi=18,
         note="低毛利走量款；供应商产能排序末位，产能挤出判例候选"),
    dict(code="BB-CR-001", name="婴儿润肤乳200ml", cat="洗护", unit="瓶",
         price=D("69.00"), cost=D("38.00"), sup="SUP-03", bak="SUP-08",
         lead=9, box=12, moq=48, f_t=420, cw=5, g=0, s_mode="zero", s_lo=16, s_hi=26,
         g_over=False,
         note="现货+在途已达目标水位，无需补货判例"),
    dict(code="BB-CR-002", name="婴儿洗发沐浴二合一300ml", cat="洗护", unit="瓶",
         price=D("59.00"), cost=D("32.00"), sup="SUP-03", bak=None,
         lead=8, box=12, moq=48, f_t=380, cw=5, g=30, s_mode="range", s_lo=12, s_hi=20,
         note="日耗品"),
    dict(code="BB-CR-003", name="婴儿防晒霜SPF30乳50ml", cat="洗护", unit="瓶",
         price=D("89.00"), cost=D("51.00"), sup="SUP-03", bak=None,
         lead=10, box=12, moq=48, f_t=150, cw=6, g=0, s_mode="zero", s_lo=15, s_hi=25,
         g_over=False,
         note="季节性小体量款，无需补货判例"),
    dict(code="BB-FD-001", name="PPSU奶瓶240ml", cat="喂养", unit="个",
         price=D("128.00"), cost=D("72.00"), sup="SUP-04", bak="SUP-09",
         lead=12, box=12, moq=48, f_t=260, cw=5, g=40, s_mode="exact", s_lo=4, s_hi=4,
         note="现货仅覆盖约4天，断货损失判例"),
    dict(code="BB-FD-002", name="硅胶奶嘴Y型3只装", cat="喂养", unit="支",
         price=D("36.00"), cost=D("18.00"), sup="SUP-04", bak=None,
         lead=10, box=24, moq=96, f_t=480, cw=5, g=130, s_mode="exact", s_lo=11, s_hi=11,
         note="现货覆盖天数恰=交期+1天（缓冲临界判正常）"),
    dict(code="BB-FD-003", name="辅食碗吸盘300ml", cat="喂养", unit="个",
         price=D("45.00"), cost=D("24.00"), sup="SUP-04", bak="SUP-09",
         lead=11, box=12, moq=48, f_t=190, cw=5, g=28, s_mode="exact", s_lo=11, s_hi=11,
         note="现货覆盖天数恰=交期天数（含临界判风险）"),
    dict(code="BB-SL-001", name="婴儿纯棉连体衣66码", cat="服饰", unit="件",
         price=D("98.00"), cost=D("52.00"), sup="SUP-05", bak="SUP-09",
         lead=14, box=24, moq=96, f_t=310, cw=5, g=70, s_mode="exact", s_lo=6, s_hi=6,
         note="现货覆盖约6天，断货损失判例"),
    dict(code="BB-SL-002", name="婴儿睡袋纯棉防惊跳", cat="寝居", unit="件",
         price=D("168.00"), cost=D("92.00"), sup="SUP-05", bak=None,
         lead=16, box=12, moq=48, f_t=140, cw=6, g=-1, s_mode="zero_stock", s_lo=0, s_hi=0,
         note="现货归零、全部依赖在途，高值断货判例"),
    dict(code="BB-AP-001", name="婴儿纱布口水巾5条装", cat="棉品", unit="套",
         price=D("29.00"), cost=D("14.00"), sup="SUP-05", bak=None,
         lead=12, box=30, moq=120, f_t=420, cw=5, g=90, s_mode="exact", s_lo=9, s_hi=9,
         note="现货覆盖9天<交期12天，交期内断货风险但本周不断货"),
    dict(code="BB-AP-002", name="婴儿纯棉小袜3双装", cat="棉品", unit="双",
         price=D("25.00"), cost=D("11.00"), sup="SUP-05", bak="SUP-09",
         lead=12, box=48, moq=192, f_t=360, cw=5, g=0, s_mode="zero", s_lo=15, s_hi=25,
         g_over=True,
         note="现货+在途超目标水位一箱，无需补货判例"),
    dict(code="BB-MT-001", name="孕妇托腹裤L码", cat="孕产", unit="件",
         price=D("139.00"), cost=D("76.00"), sup="SUP-05", bak=None,
         lead=15, box=12, moq=48, f_t=90, cw=6, g=0, s_mode="zero", s_lo=15, s_hi=25,
         g_over=False,
         note="长尾低频款，无需补货判例"),
    dict(code="BB-MT-002", name="孕产待产包30件套", cat="孕产", unit="套",
         price=D("399.00"), cost=D("228.00"), sup="SUP-05", bak="SUP-09",
         lead=18, box=6, moq=24, f_t=45, cw=7, g=0, s_mode="zero", s_lo=12, s_hi=22,
         g_over=False,
         note="超长交期高值低频款，无需补货判例"),
]
assert len(SKUS) == 20
SKU_BY_CODE = {s["code"]: s for s in SKUS}
SKU_CODES = [s["code"] for s in SKUS]

# 附件02「数据备注」用中性产品/供应备注，不得泄漏缺口/断货/判例等结果信息；
# sku["note"] 仅用于交付物备注列（判例注释属答案内容）。
ATT_NOTES = {
    "BB-FM-001": "高值走量奶粉，战略供应商主供",
    "BB-FM-002": "基础段奶粉，主供独家供应",
    "BB-FM-003": "羊奶粉细分品类，长交期进口款",
    "BB-DP-001": "高频大盘纸尿裤，XL码主力规格",
    "BB-DP-002": "高频大盘纸尿裤，M码主力规格",
    "BB-DP-003": "新生儿段纸尿裤，S码规格",
    "BB-WP-001": "敏感肌湿巾，高复购耗材",
    "BB-WP-002": "纯水湿巾低毛利走量款，备选供应商SUP-07",
    "BB-CR-001": "婴儿润肤乳，日化主供",
    "BB-CR-002": "洗护二合一日耗品",
    "BB-CR-003": "防晒霜季节性小体量款",
    "BB-FD-001": "PPSU奶瓶，高值喂养器具",
    "BB-FD-002": "硅胶奶嘴高频复购款",
    "BB-FD-003": "辅食碗吸盘款，喂养配套",
    "BB-SL-001": "纯棉连体衣季节款",
    "BB-SL-002": "防惊跳睡袋高值寝居款",
    "BB-AP-001": "纱布口水巾高频棉品",
    "BB-AP-002": "纯棉小袜低客单棉品",
    "BB-MT-001": "孕产托腹裤长尾款",
    "BB-MT-002": "待产包高值低频孕产套装",
}
assert set(ATT_NOTES) == set(SKU_CODES)

# ============================================================
# 四、供应商主数据（周产能上限在销量与补货量算出后回填）
# ============================================================
# code, name, 供应品类, 合作等级
SUPPLIERS = {
    "SUP-01": ("睿护乳业（上海）有限公司", "奶粉", "战略供应商"),
    "SUP-02": ("康柔生活用品有限公司", "纸尿裤/湿巾", "核心供应商"),
    "SUP-03": ("温和护理日化有限公司", "洗护", "核心供应商"),
    "SUP-04": ("喂养器具精工厂", "喂养器具", "核心供应商"),
    "SUP-05": ("织语服饰（苏州）有限公司", "服饰/寝居/孕产/棉品", "核心供应商"),
    "SUP-06": ("纯悦营养乳品有限公司", "奶粉（备选）", "备选供应商"),
    "SUP-07": ("洁柔二线护理有限公司", "纸尿裤/湿巾（备选）", "备选供应商"),
    "SUP-08": ("温和护理二线有限公司", "洗护（备选）", "备选供应商"),
    "SUP-09": ("织语家居二线有限公司", "家居/服饰（备选）", "备选供应商"),
}
assert all(s["sup"] in SUPPLIERS and (s["bak"] is None or s["bak"] in SUPPLIERS) for s in SKUS)

# ============================================================
# 五、近8周分渠道销量生成（SKU×周×渠道，整数件）
# ============================================================
# 每SKU: 8周周销量 = f_t × 周趋势系数 × 噪声，四渠道按权重+抖动最大余数法分摊。
TREND = {  # 周序号1..8 -> 需求趋势系数（相对基准）
    "BB-DP-001": [0.92, 0.94, 0.97, 1.00, 1.04, 1.08, 1.12, 1.15],   # 大促前蓄水上行（常规趋势，非双12）
    "BB-WP-002": [1.05, 1.03, 1.00, 0.97, 0.95, 0.92, 0.90, 0.88], # 缓慢下行
    "BB-MT-002": [0.80, 0.85, 0.90, 0.95, 1.00, 1.05, 1.10, 1.15], # 待产季上行
}
SPIKE_WEEK = {"BB-FD-002": 6}   # 第6周渠道活动小高峰（常规营销，非大促专项）


def gen_weekly_totals(si, sku):
    rng = random.Random(770903 + si * 7919)
    code = sku["code"]
    trend = TREND.get(code)
    totals = []
    for w in range(1, 9):
        base = sku["f_t"]
        if trend:
            base = base * trend[w - 1]
        if SPIKE_WEEK.get(code) == w:
            base = base * 1.35
        noise = rng.uniform(0.90, 1.10)
        totals.append(max(1, int(round(base * noise))))
    return totals


def split_channels(total, rng):
    """把周总量按渠道权重+抖动分摊为整数，合计=total。"""
    ws = []
    for c in CHANNELS:
        jitter = rng.uniform(0.88, 1.12)
        ws.append(CH_WEIGHTS_BASE[c] * jitter)
    wsum = sum(ws)
    raw = [total * w / wsum for w in ws]
    floors = [int(x) for x in raw]
    rem = total - sum(floors)
    order = sorted(range(len(CHANNELS)), key=lambda i: raw[i] - floors[i], reverse=True)
    for i in order[:rem]:
        floors[i] += 1
    return dict(zip(CHANNELS, floors))


# sales[(code, week_idx 1..8)] = {channel: qty}
SALES = {}
for si, sku in enumerate(SKUS):
    rng = random.Random(880831 + si * 104729)
    totals = gen_weekly_totals(si, sku)
    for w, tot in enumerate(totals, 1):
        SALES[(sku["code"], w)] = split_channels(tot, rng)
        assert sum(SALES[(sku["code"], w)].values()) == tot

# 每SKU 8周合计 / 近4周(W5-W8)合计 / 近4周周均 F4 / 8周周均
SKU_SALES = {}
for sku in SKUS:
    c = sku["code"]
    wk = [sum(SALES[(c, w)][ch] for ch in CHANNELS) for w in range(1, 9)]
    sum8 = sum(wk)
    sum4 = sum(wk[4:])           # W5..W8
    f4 = Decimal(sum4) / Decimal(4)
    assert f4 == Decimal(sum4) / 4
    SKU_SALES[c] = dict(weekly=wk, sum8=sum8, sum4=sum4, f4=f4,
                        f8=Decimal(sum8) / 8)
    assert SKU_SALES[c]["f4"] > 0

# 目标水位 T = 近4周周均 × 覆盖周数（四舍五入到整数件）
for sku in SKUS:
    f4 = SKU_SALES[sku["code"]]["f4"]
    sku["T"] = int((f4 * sku["cw"]).quantize(Decimal("1"), rounding=ROUND_HALF_UP))
    assert sku["T"] > 0

print("sales generated; F4 range:",
      min(SKU_SALES[c]["f4"] for c in SKU_CODES), "-",
      max(SKU_SALES[c]["f4"] for c in SKU_CODES))

# ============================================================
# 六、库存/在途工程与逐SKU补货指标计算
# ============================================================
# 口径（附件05）：
#   可用库存 A = 现有可用库存 OH + 在途可用 IT（IT=预计到货日<=评审日+21天的PO数量合计）
#   缺口 G = MAX(0, 目标水位T - A)；补货量 Q = G=0?0:MAX(MOQ,ROUNDUP(G/箱规,0)*箱规)
#   断货量 Z = MAX(0, 近4周周均F - OH)（现货口径保守上限，不含在途）
#   断货损失 BS = Z*单位毛利；周毛利贡献 GM = F*单位毛利；缺口金额 GA = G*单位成本
#   现货覆盖天数 S = INT(OH*7/F)；断货预计日 = 评审日+S
#   建议到货需求日 = MIN(断货预计日-1, 评审日+21)；建议下单日 = MAX(评审日, 到货需求日-交期)
#   评分 score = ROUND(0.30*GA + 0.40*BS + 0.20*GM + 0.10*(GM*交期/21), 2)（Q=0时为0）

ARR_WIN_END_SERIAL = excel_serial(ARR_WIN_END)


def order_qty(gap, box, moq):
    if gap <= 0:
        return 0
    raw = -(-gap // box) * box          # ROUNDUP(gap/box,0)*box
    return max(moq, raw)


def cover_days(oh, f4):
    """现货覆盖天数 = INT(OH*7/F4)，与 Excel INT(N*7/Q) 一致（F4 为 2 位小数的二进制可精确表示值）。"""
    if f4 <= 0:
        return 0
    return int(math.floor((oh * 7) / float(f4)))


def pick_inventory(si, sku):
    """为单个SKU求解 (OH, IT_win, g_final)。IT_win 必须为 box 整数倍。"""
    code = sku["code"]
    box = sku["box"]
    T = sku["T"]
    f4 = SKU_SALES[code]["f4"]
    mode = sku["s_mode"]
    g0 = sku["g"]

    def s_of(oh):
        return cover_days(oh, f4)

    def feasible(oh, it, g_try):
        if oh < 0 or it < 0 or it % box:
            return False
        s = s_of(oh)
        if mode == "exact":
            return s == sku["s_lo"]
        if mode in ("range", "zero"):
            return sku["s_lo"] <= s <= sku["s_hi"]
        if mode == "zero_stock":
            return s == 0
        return False

    def best_candidate(cands):
        """cands: list of (oh, it, g, s). 取 S 最接近窗口中点者；平局取 OH 大者。"""
        if mode == "exact":
            mid = sku["s_lo"]
        else:
            mid = (sku["s_lo"] + sku["s_hi"]) / 2.0
        return min(cands, key=lambda c: (abs(c[3] - mid), -c[0]))

    if mode == "zero_stock":
        # OH=0 → IT=A=box*m，G=T-A 需>0且Q形态合理；选 G 最接近 4*box 的 m
        cands = []
        for m in range(1, max(1, T // box)):
            A = box * m
            g_try = T - A
            if g_try <= 0:
                continue
            oh, it = 0, A
            if feasible(oh, it, g_try):
                cands.append((oh, it, g_try, s_of(oh)))
        assert cands, f"{code} zero_stock 无可行解"
        # 选 G 距 4*box 最近者（保证缺口适中、Q 非极端）
        oh, it, g_try, s = min(cands, key=lambda c: (abs(c[2] - 4 * box), -c[1]))
        return oh, it, g_try

    # A 基准：order 模式 A=T-g0（可微调±）；zero 模式 A>=T（G恒=0，g_over首选超水位一箱）
    if g0 == 0:
        if sku.get("g_over"):
            a_options = [T + box] + [T + box * k for k in range(0, 6) if k != 1]
        else:
            a_options = [T] + [T + box * k for k in range(2, 6)]
        seen_a = set()
        a_options = [a for a in a_options if not (a in seen_a or seen_a.add(a))]
    else:
        a_options = [T - g0 + d for d in
                     [0, -1, 1, -2, 2, -3, 3, -4, 4, -6, 6, -8, 8, -12, 12, -16, 16,
                      -24, 24, -32, 32, -48, 48]]

    for A_try in a_options:
        if A_try <= 0:
            continue
        g_try = T - A_try
        if g0 == 0:
            if g_try > 0:          # A<T 会产生缺口，zero SKU 不允许
                continue
        else:
            if not (1 <= g_try <= T // 2):
                continue
            # g 取值边界保护：保证补货量形态不越界（特殊判例SKU）
            if code == "BB-FM-001" and not (1 <= g_try <= 18):
                continue
            if code == "BB-FM-002" and not (31 <= g_try <= 36):
                continue
        cands = []
        max_m = A_try // box
        for m in range(0, max_m + 1):
            it = box * m
            oh = A_try - it
            if oh < 0:
                continue
            if mode == "zero_stock":
                continue
            if feasible(oh, it, g_try):
                cands.append((oh, it, g_try, s_of(oh)))
        if cands:
            oh, it, g_try, s = best_candidate(cands)
            return oh, it, max(0, g_try)
    raise AssertionError(f"{code} 库存求解失败 mode={mode} g0={g0} T={T}")


# ---- 逐SKU求解库存并计算全部指标 ----
M = {}          # code -> 计算结果 dict
POS = []        # 在途PO明细
for si, sku in enumerate(SKUS):
    code = sku["code"]
    ss = SKU_SALES[code]
    f4 = ss["f4"]
    f4f = float(f4)
    margin = sku["price"] - sku["cost"]
    oh, it_win, g_fin = pick_inventory(si, sku)
    A = oh + it_win
    T = sku["T"]
    G = max(0, T - A)
    # 断言 g_fin 与 G 一致（zero SKU 的 g_fin 已钳位为 0）
    assert G == g_fin, (code, G, g_fin)
    Q = order_qty(G, sku["box"], sku["moq"])
    GA = q2(D(G) * sku["cost"])
    Z = max(Decimal("0"), f4 - D(oh))
    BS = q2(Z * margin)
    GM = q2(f4 * margin)
    LTD = q2(f4 * sku["lead"] / D(7))
    M_amt = q2(D(Q) * sku["cost"])
    S_cov = cover_days(oh, f4)
    # 日期链（与交付物公式一致）
    t_stock = D0_SERIAL + S_cov if f4 > 0 else D0_SERIAL
    u_arr = min(t_stock - 1, ARR_WIN_END_SERIAL)
    v_ord = max(D0_SERIAL, u_arr - sku["lead"])
    if Q == 0:
        w_status = "无需下单"
    elif u_arr - sku["lead"] < D0_SERIAL:
        w_status = "立即下单"
    elif v_ord - D0_SERIAL <= 6:
        w_status = "本周下单"
    else:
        w_status = "下周下单"
    score = Decimal("0") if Q == 0 else q2(
        W_GAP * GA + W_STOCKOUT * BS + W_MARGIN * GM
        + W_LEAD * (GM * D(sku["lead"]) / D(MAX_LEAD_DAYS)))
    risk = "无需求" if f4 <= 0 else ("交期内断货风险" if S_cov <= sku["lead"] else "正常")
    M[code] = dict(
        sku=sku, f4=f4, margin=margin, oh=oh, it=it_win, avail=A, T=T, gap=G,
        ga=GA, z=Z, bs=BS, gm=GM, ltd=LTD, m_amt=M_amt, q=Q,
        s_cov=S_cov, t_stock=t_stock, u_arr=u_arr, v_ord=v_ord,
        w_status=w_status, score=score, risk=risk,
        sup_alloc=None, sup_flag=None,
    )
    # ---- 在途PO分解：IT_win=box*m → 1~3个PO，箱规整数倍 ----
    m_tot = it_win // sku["box"]
    if m_tot > 0:
        n_pos = 1 if m_tot <= 2 else (2 if m_tot <= 7 else 3)
        base = m_tot // n_pos
        rem = m_tot % n_pos
        ks = [base + (1 if i < rem else 0) for i in range(n_pos)]
        assert all(k >= 1 for k in ks) and sum(ks) == m_tot
        start_off = 4 + (si * 3) % 6          # 4..9天后开始到货
        for i, k in enumerate(ks):
            off = min(start_off + i * 6, 21)  # 间隔6天，封顶评审日+21
            eta = D0 + timedelta(days=off)
            assert eta <= ARR_WIN_END
            POS.append(dict(po=f"PO-{si + 1:02d}-{i + 1}", code=code,
                            sup=sku["sup"], qty=sku["box"] * k, eta=eta,
                            window="窗口内"))
    # 每个SKU记录期初标签
    sku["_po_note"] = ""

# ---- 边界判例PO：SKU5最后一个PO到货日恰=窗口末日(03-30)；SKU3追加一笔03-31远期在途 ----
for p in POS:
    if p["code"] == "BB-DP-002":
        # 取该SKU最后一个PO改为窗口末日
        last = [x for x in POS if x["code"] == "BB-DP-002"][-1]
        last["eta"] = ARR_WIN_END
        last["note"] = "预计到货日恰=在途计入窗口末日（闭区间判例）"
    if p["code"] == "BB-FM-003" and "note" not in p:
        pass
POS.append(dict(po="PO-03-X1", code="BB-FM-003", sup="SUP-01",
                qty=12, eta=ARR_WIN_END + timedelta(days=1),
                window="窗口外", note="预计到货日晚于窗口末日，不计入可用库存"))
# 修正窗口标记（按eta重算）
for p in POS:
    p["window"] = "窗口内" if p["eta"] <= ARR_WIN_END else "窗口外"
    p.setdefault("note", "")

# ---- 校验：IT_win 与PO窗口内合计一致 ----
for sku in SKUS:
    code = sku["code"]
    win_sum = sum(p["qty"] for p in POS if p["code"] == code and p["window"] == "窗口内")
    assert win_sum == M[code]["it"], (code, win_sum, M[code]["it"])

# ============================================================
# 七、供应商产能分配（按评分降序贪心占用，产能不足顺延备选）
# ============================================================
# 先算各供应商主供需求，再为溢出供应商预留恰好一个SKU的产能缺口
order_list = [c for c in SKU_CODES if M[c]["q"] > 0]
scores = {c: M[c]["score"] for c in order_list}
assert len(set(scores.values())) == len(order_list), "补货SKU评分存在并列，需调整"
order_sorted = sorted(order_list, key=lambda c: (-scores[c], c))

# 各供应商主供SKU的补货量合计
demand_by_sup = defaultdict(int)
for c in order_list:
    demand_by_sup[M[c]["sku"]["sup"]] += M[c]["q"]

# SUP-02 产能工程：找出其订单SKU中评分最低者，其余产能恰好够 → 该SKU顺延备选SUP-07
sup02_order = [c for c in order_list if M[c]["sku"]["sup"] == "SUP-02"]
assert sup02_order
bump_code = min(sup02_order, key=lambda c: (scores[c], c))
assert M[bump_code]["sku"]["bak"] == "SUP-07", f"挤出SKU {bump_code} 无备选SUP-07"
sup02_others = sum(M[c]["q"] for c in sup02_order if c != bump_code)
CAP = {}
for sup, (name, scope, grade) in SUPPLIERS.items():
    if sup == "SUP-02":
        # 产能略高于"除挤出SKU外"的需求、但不足以容纳全部 → 恰好挤出最低分SKU
        CAP[sup] = sup02_others + max(10, M[bump_code]["q"] // 2)
    elif sup == "SUP-07":
        CAP[sup] = M[bump_code]["q"] * 4   # 备选产能充足
    elif sup in demand_by_sup:
        CAP[sup] = demand_by_sup[sup] + max(60, int(demand_by_sup[sup] * 0.30))
    else:
        CAP[sup] = 600                      # 备用供应商默认产能
assert all(CAP[s] >= 0 for s in CAP)

# 贪心分配
remaining = dict(CAP)
alloc = {}       # code -> (supplier, flag)
for c in order_sorted:
    sku = M[c]["sku"]
    q = M[c]["q"]
    sup = sku["sup"]
    if remaining[sup] >= q:
        alloc[c] = (sup, "")
        remaining[sup] -= q
    elif sku["bak"] and remaining[sku["bak"]] >= q:
        alloc[c] = (sku["bak"], "备选")
        remaining[sku["bak"]] -= q
    else:
        alloc[c] = (sup, "产能不足")
        remaining[sup] -= q
for c in SKU_CODES:
    if c not in alloc:
        alloc[c] = (M[c]["sku"]["sup"], "")
    M[c]["sup_alloc"], M[c]["sup_flag"] = alloc[c]

backup_used = [c for c in order_list if M[c]["sup_flag"] == "备选"]
over_cap = [s for s in CAP if remaining[s] < 0]
assert backup_used == [bump_code], (backup_used, bump_code)
assert not over_cap, over_cap
alloc_qty_by_sup = defaultdict(int)
for c in order_list:
    alloc_qty_by_sup[M[c]["sup_alloc"]] += M[c]["q"]
for s, q in alloc_qty_by_sup.items():
    assert q <= CAP[s], (s, q, CAP[s])

# ============================================================
# 八、聚合指标与边界判例断言
# ============================================================
TOTAL_SALES8 = sum(ss["sum8"] for ss in SKU_SALES.values())
TOTAL_SUM4 = sum(ss["sum4"] for ss in SKU_SALES.values())
TOTAL_F4 = sum(ss["f4"] for ss in SKU_SALES.values())
N_ORDER = len(order_list)
N_ZERO = 20 - N_ORDER
N_RISK = sum(1 for c in SKU_CODES if M[c]["risk"] == "交期内断货风险")
N_IMM = sum(1 for c in SKU_CODES if M[c]["w_status"] == "立即下单")
N_STOCKOUT_WK = sum(1 for c in SKU_CODES if M[c]["z"] > 0)
TOT_Q = sum(M[c]["q"] for c in SKU_CODES)
TOT_M = q2(sum(M[c]["m_amt"] for c in SKU_CODES))
TOT_GA = q2(sum(M[c]["ga"] for c in SKU_CODES))
TOT_BS = q2(sum(M[c]["bs"] for c in SKU_CODES))
TOT_GM = q2(sum(M[c]["gm"] for c in SKU_CODES))
TOT_LTD = q2(sum(M[c]["ltd"] for c in SKU_CODES))
TOT_G = sum(M[c]["gap"] for c in SKU_CODES)
TOT_OH = sum(M[c]["oh"] for c in SKU_CODES)
TOT_IT = sum(M[c]["it"] for c in SKU_CODES)
TOT_Z = sum(M[c]["z"] for c in SKU_CODES)
TOT_SCORE = q2(sum(M[c]["score"] for c in SKU_CODES))

# ---- 边界判例断言 ----
def M_of(code):
    return M[code]

# 1) MOQ判例：BB-FM-001 缺口小量级→MOQ约束
assert M_of("BB-FM-001")["gap"] > 0 and M_of("BB-FM-001")["q"] == 24 == SKU_BY_CODE["BB-FM-001"]["moq"]
# 2) 箱规整除：BB-FM-002 缺口恰为6箱
assert M_of("BB-FM-002")["gap"] == 36 and M_of("BB-FM-002")["q"] == 36
# 3) G=0 判例：5个SKU无需补货
for c in ["BB-CR-001", "BB-CR-003", "BB-AP-002", "BB-MT-001", "BB-MT-002"]:
    assert M_of(c)["gap"] == 0 and M_of(c)["q"] == 0 and M_of(c)["w_status"] == "无需下单"
    assert M_of(c)["avail"] >= M_of(c)["T"]
# 4) 断货量>0 判例：BB-FD-001/BB-SL-001/BB-SL-002
for c in ["BB-FD-001", "BB-SL-001", "BB-SL-002"]:
    assert M_of(c)["z"] > 0 and M_of(c)["bs"] > 0
assert M_of("BB-SL-002")["oh"] == 0 and M_of("BB-SL-002")["w_status"] == "立即下单"
# 5) 交期内断货风险但本周不断货：BB-AP-001 (S=9<lead12, OH>F→Z=0)
assert M_of("BB-AP-001")["s_cov"] == 9 and M_of("BB-AP-001")["z"] == 0
assert M_of("BB-AP-001")["risk"] == "交期内断货风险"
# 6) 恰压线判例对：BB-FD-002 S=J+1 判正常；BB-FD-003 S=J 判风险+立即下单
assert M_of("BB-FD-002")["s_cov"] == 11 and M_of("BB-FD-002")["risk"] == "正常"
assert M_of("BB-FD-003")["s_cov"] == 11 and M_of("BB-FD-003")["risk"] == "交期内断货风险"
assert M_of("BB-FD-003")["w_status"] == "立即下单"
# 7) 规模断言
assert N_ORDER == 15 and N_ZERO == 5, (N_ORDER, N_ZERO)
assert N_IMM >= 4 and N_RISK >= 4 and N_STOCKOUT_WK == 3
# 8) 金额勾稽：GA+? 无直接勾稽，但各层合计须一致（后在校验表核对）
# 9) 在途窗口边界PO存在
assert any(p["eta"] == ARR_WIN_END and p["window"] == "窗口内" for p in POS)
assert any(p["eta"] == ARR_WIN_END + timedelta(days=1) and p["window"] == "窗口外" for p in POS)

print("metrics done:")
print("  order SKUs:", N_ORDER, "| zero:", N_ZERO, "| risk:", N_RISK,
      "| immediate:", N_IMM, "| weekly-stockout:", N_STOCKOUT_WK)
print("  total Q:", TOT_Q, "| total M:", TOT_M, "| total GA:", TOT_GA,
      "| total BS:", TOT_BS, "| total GM:", TOT_GM)
print("  bump->backup:", bump_code, "->", M[bump_code]["sup_alloc"],
      "| SUP-02 cap:", CAP["SUP-02"], "| others:", sup02_others)
print("  scores top5:", sorted(scores.items(), key=lambda x: -x[1])[:5])

# ============================================================
# 九、附件01：周度补货任务总账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "任务总账"
rows = [
    ("项目", "内容"),
    ("任务名称", f"{ENTITY} 常规周度补货建议生成（智能补货工作流）"),
    ("补货周期", "2026年第10周 周度补货评审"),
    ("评审基准日 D0", "2026-03-09（周一）"),
    ("销量统计期", "近8个自然周 W1-W8：2026-01-12 至 2026-03-08"),
    ("需求预测口径", "近4周（W5-W8）周均销量 F，作为本周需求预测"),
    ("销售范围", "天猫 / 京东 / 抖音 / 私域 四渠道合计"),
    ("SKU范围", "20个高频母婴SKU（详见附件02 SKU主数据）"),
    ("在途计入口径", "预计到货日 <= 2026-03-30（评审日+21天）的在途订单数量计入可用库存"),
    ("建议下单窗口", "2026-03-09 至 2026-03-15（评审日起7天内）"),
    ("计划到货窗口", "2026-03-10 至 2026-03-30（评审日起21天内）"),
    ("目标水位口径", "按SKU设定的目标库存件数（覆盖周数×近4周周均，详见附件02）"),
    ("箱规与MOQ", "每SKU按附件02的箱规件数向上取整、并满足最小起订量"),
    ("优先级评分权重", "缺口金额0.30 + 断货损失0.40 + 周毛利贡献0.20 + 到货周期紧迫0.10"),
    ("供应商产能", "按附件04各供应商周产能上限件数约束分配，超限顺延备选供应商"),
    ("场景定位", "常规周度补货：仅覆盖日常周转需求与现货/在途水位管理；"
                "不含大促预测倍数、活动锁仓、平台截仓、产能上限分配与分批到货等专项逻辑"
                "（双12大促专项由另一任务独立处理）"),
    ("交付物", "常规补货建议单（xlsx）：补货数量/建议下单日/供应商分配/优先级清单+勾稽校验"),
]
write_table(ws, 1, ["项目", "内容"], rows[1:], widths={1: 22, 2: 95})
ws.column_dimensions["A"].width = 22
ws.column_dimensions["B"].width = 95

ws2 = wb.create_sheet("渠道清单")
write_table(ws2, 1, ["渠道编码", "渠道名称", "渠道说明"], [
    ("CH-TM", "天猫旗舰店", "平台电商主站"),
    ("CH-JD", "京东自营", "平台电商自营"),
    ("CH-DY", "抖音小店", "内容电商渠道"),
    ("CH-SY", "私域商城", "微信小程序+社群直营"),
], widths={1: 12, 2: 18, 3: 30})

ws3 = wb.create_sheet("口径说明")
write_table(ws3, 1, ["字段/口径", "定义"], [
    ("现有可用库存 OH", "评审日当前可发货现货件数（不含在途）"),
    ("在途订单", "已下单未到货的采购订单，按PO明细管理（附件03）"),
    ("在途可用 IT", "预计到货日<=2026-03-30的在途数量合计"),
    ("可用库存 A", "OH + IT，即评审日起21天内可动用的全部库存"),
    ("目标水位 T", "各SKU设定的目标库存件数，来自需求与周转测算"),
    ("缺口 G", "MAX(0, T - A)，低于目标水位的件数缺口"),
    ("断货量 Z", "MAX(0, F - OH)，现货口径下本周可能断货的件数上限"),
    ("毛利", "售价 - 单位成本"),
], widths={1: 20, 2: 80})
wb.save(os.path.join(ATT, "附件01_周度补货任务总账.xlsx"))

# ============================================================
# 十、附件02：SKU主数据与库存快照
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "SKU主数据"
hdr = ["SKU编码", "SKU名称", "品类", "计量单位", "售价(元)", "单位成本(元)",
       "目标水位(件)", "现有可用库存(件)", "供应商编码", "备选供应商编码",
       "供应商交期(天)", "箱规(件/箱)", "最小起订量(件)", "数据备注"]
rows = []
for sku in SKUS:
    rows.append((sku["code"], sku["name"], sku["cat"], sku["unit"],
                 float(sku["price"]), float(sku["cost"]), sku["T"],
                 M[sku["code"]]["oh"], sku["sup"],
                 sku["bak"] or "—", sku["lead"], sku["box"], sku["moq"],
                 ATT_NOTES[sku["code"]]))
fmts = {5: NUM2_FMT, 6: NUM2_FMT, 7: INT_FMT, 8: INT_FMT, 11: INT_FMT, 12: INT_FMT, 13: INT_FMT}
write_table(ws, 1, hdr, rows, fmts=fmts,
            widths={1: 13, 2: 26, 3: 8, 4: 8, 5: 10, 6: 12, 7: 12, 8: 14, 9: 12,
                    10: 14, 11: 12, 12: 11, 13: 13, 14: 52})
ws.freeze_panes = "A2"

ws2 = wb.create_sheet("库存口径说明")
write_table(ws2, 1, ["口径", "说明"], [
    ("现有可用库存", "评审日（2026-03-09）当前可发货现货件数，不含在途订单"),
    ("在途订单", "见附件03在途订单明细；本表不列在途数量，需按窗口口径自行汇总"),
    ("目标水位", "按SKU目标库存件数；高值长尾SKU覆盖周数更长"),
    ("售价/单位成本", "不含税口径，元/计量单位；毛利=售价-单位成本"),
    ("备选供应商", "主供产能不足或交期冲突时的顺延对象；商业条款与主供一致"),
], widths={1: 16, 2: 80})
wb.save(os.path.join(ATT, "附件02_SKU主数据与库存快照.xlsx"))

# ============================================================
# 十一、附件03：在途订单与近8周销量台账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "在途订单明细"
hdr = ["PO编号", "SKU编码", "供应商编码", "在途数量(件)", "预计到货日", "订单状态", "备注"]
rows = []
for i, p in enumerate(sorted(POS, key=lambda x: (x["code"], x["eta"])), 1):
    # 附件侧备注中性化：不提示窗口判定结论（交付物PO台账保留判例注释）
    rows.append((p["po"], p["code"], p["sup"], p["qty"],
                 p["eta"], "在途", ""))
fmts = {4: INT_FMT, 5: DATE_FMT}
write_table(ws, 1, hdr, rows, fmts=fmts,
            widths={1: 12, 2: 13, 3: 12, 4: 13, 5: 13, 6: 10, 7: 46})
ws.freeze_panes = "A2"

ws2 = wb.create_sheet("近8周分渠道销量")
hdr = ["SKU编码", "SKU名称", "周序号", "周起始日期", "天猫", "京东", "抖音", "私域", "周销量合计"]
rows = []
for sku in SKUS:
    c = sku["code"]
    for w in range(1, 9):
        ch = SALES[(c, w)]
        rows.append((c, sku["name"], w, WEEK_STARTS[w - 1],
                     ch["天猫"], ch["京东"], ch["抖音"], ch["私域"],
                     sum(ch.values())))
fmts = {4: DATE_FMT, 5: INT_FMT, 6: INT_FMT, 7: INT_FMT, 8: INT_FMT, 9: INT_FMT}
write_table(ws2, 1, hdr, rows, fmts=fmts,
            widths={1: 13, 2: 26, 3: 8, 4: 13, 5: 9, 6: 9, 7: 9, 8: 9, 9: 12})
ws2.freeze_panes = "A2"
wb.save(os.path.join(ATT, "附件03_在途订单与近8周销量台账.xlsx"))

# ============================================================
# 十二、附件04：供应商产能与采购约束
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "供应商清单"
hdr = ["供应商编码", "供应商名称", "供应品类", "合作等级", "周产能上限(件)", "备注"]
rows = []
for sup, (name, scope, grade) in SUPPLIERS.items():
    note = "本SKU组主供产能约束" if sup in demand_by_sup else "备用/备选产能"
    if sup == "SUP-02":
        note = "本周产能偏紧，需按优先级分配（见附件05）"
    if sup == "SUP-07":
        note = "SUP-02备选；仅承接顺延SKU"
    rows.append((sup, name, scope, grade, CAP[sup], note))
write_table(ws, 1, hdr, rows, fmts={5: INT_FMT},
            widths={1: 12, 2: 30, 3: 22, 4: 12, 5: 15, 6: 40})

ws2 = wb.create_sheet("采购约束说明")
write_table(ws2, 1, ["约束项", "说明"], [
    ("箱规", "每SKU按附件02箱规件数；补货数量须为箱规整数倍（MOQ约束除外时取MOQ）"),
    ("最小起订量 MOQ", "每SKU按附件02 MOQ件数；补货数量不得低于MOQ"),
    ("供应商交期", "按附件02各SKU供应商交期天数；备选供应商交期相同"),
    ("周产能上限", "各供应商本周可承接的补货总件数上限；超限部分顺延备选或下周"),
    ("分配原则", "按优先级评分从高到低分配；同一SKU不拆分至多供应商；"
               "主供产能不足时顺延其备选供应商（见附件05）"),
    ("常规口径", "本任务为常规周度补货，不涉及大促预测/锁仓/截仓/分批到货专项约束"),
], widths={1: 16, 2: 90})
wb.save(os.path.join(ATT, "附件04_供应商产能与采购约束.xlsx"))

# ============================================================
# 十三、附件05：补货规则与优先级判定规范
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "补货计算口径"
rows = [
    ("口径项", "公式/定义"),
    ("需求预测 F", "近4周（W5-W8）周均销量 = 近4周销量合计 ÷ 4"),
    ("可用库存 A", "现有可用库存 OH + 在途可用 IT；IT=预计到货日<=2026-03-30的在途合计"),
    ("缺口 G", "MAX(0, 目标水位T - A)"),
    ("补货数量 Q", "G=0时为0；否则 MAX(MOQ, ROUNDUP(G/箱规,0)*箱规)"),
    ("缺口金额 GA", "G × 单位成本（元）"),
    ("断货量 Z", "MAX(0, F - OH)；现货口径保守上限，不含在途"),
    ("断货损失 BS", "Z × 单位毛利（元）"),
    ("周毛利贡献 GM", "F × 单位毛利（元）"),
    ("到货周期紧迫 UL", "GM × 供应商交期天数 ÷ 21"),
    ("现货覆盖天数 S", "INT(OH × 7 ÷ F)；F<=0时为0"),
    ("断货预计日", "2026-03-09 + S"),
    ("建议到货需求日", "MIN(断货预计日 - 1, 2026-03-30)"),
    ("建议下单日", "MAX(2026-03-09, 建议到货需求日 - 供应商交期)"),
    ("优先级评分", "Q=0时为0；否则 ROUND(0.30×GA + 0.40×BS + 0.20×GM + 0.10×UL, 2)"),
    ("断货风险", "F<=0判'无需求'；现货覆盖天数S<=供应商交期判'交期内断货风险'；否则'正常'"),
]
write_table(ws, 1, ["口径项", "公式/定义"], rows[1:], widths={1: 18, 2: 90})

ws2 = wb.create_sheet("优先级判定规范")
rows = [
    ("层级", "判定规则"),
    ("优先级 K1（最高）", "评分降序前5名（本次补货SKU数15时取前5）"),
    ("优先级 K2", "评分降序第6-15名"),
    ("优先级 K3", "其余需补货SKU（本次无）"),
    ("无需下单", "Q=0的SKU不参与排序，单独列示"),
    ("下单时点", "'立即下单'=建议到货需求日-交期 < 评审日；"
                "'本周下单'=建议下单日在评审日起7天内；'下周下单'=更晚"),
    ("评分并列", "评分相同按SKU编码升序打破并列"),
]
write_table(ws2, 1, ["层级", "判定规则"], rows[1:], widths={1: 18, 2: 95})

ws3 = wb.create_sheet("供应商分配规则")
rows = [
    ("步骤", "规则"),
    ("1. 候选集", "仅Q>0的SKU参与供应商分配；Q=0的SKU标注'无需分配'"),
    ("2. 排序", "按优先级评分降序（并列按SKU编码升序）"),
    ("3. 主供优先", "优先分配给SKU主供供应商，累计不超其周产能上限"),
    ("4. 顺延备选", "主供产能不足以容纳该SKU全量时，整单顺延其备选供应商"
                    "（不拆分）；备选产能足够则标记'备选'"),
    ("5. 产能不足", "主供与备选均不足时标记'产能不足'并列入风险清单"),
    ("6. 合计校验", "各供应商实际分配件数合计 <= 其周产能上限"),
]
write_table(ws3, 1, ["步骤", "规则"], rows[1:], widths={1: 12, 2: 100})

ws4 = wb.create_sheet("勾稽与边界判例说明")
rows = [
    ("类别", "说明"),
    ("勾稽要求", "交付物须含勾稽校验表：销量合计、在途合计、缺口/补货/金额/评分合计"
                "须在各汇总层一致，最大绝对差须为0"),
    ("日期边界", "在途窗口为闭区间：预计到货日=2026-03-30计入，2026-03-31不计入"),
    ("断货口径", "断货量按现货OH口径（不含在途）；断货风险按S<=交期判定，"
                "与是否下单相互独立（可存在无需下单但现货段有风险的SKU）"),
    ("MOQ边界", "缺口小于箱规取整量时仍须满足MOQ；MOQ约束优先于箱规取整"),
    ("常规口径", "本任务仅常规周度需求；销量中的周内波动按近4周周均平滑处理，"
                "不引入大促倍数/锁仓/截仓等专项参数"),
]
write_table(ws4, 1, ["类别", "说明"], rows[1:], widths={1: 14, 2: 100})
wb.save(os.path.join(ATT, "附件05_补货规则与优先级判定规范.xlsx"))

print("attachments done:", sorted(os.listdir(ATT)))

# ============================================================
# 十四、交付物：常规周度补货建议（xlsx，真实公式+OOXML缓存）
# ============================================================
DEL_NAME = f"{ENTITY}_常规周度补货建议.xlsx"
DEL_PATH = os.path.join(DEL, DEL_NAME)

# 每SKU窗口外在途（窗口判定=预计到货日>2026-03-30）
IT_OUT = {c: sum(p["qty"] for p in POS if p["code"] == c and p["window"] == "窗口外")
          for c in SKU_CODES}
TOT_IT_OUT = sum(IT_OUT.values())

# 明细行号映射
def mx_row(code):
    return 4 + SKU_CODES.index(code)

# 销量汇总行号映射（sheet行167起）
def xs_sum_row(code):
    return 167 + SKU_CODES.index(code)

N_POS = len(POS)
POS_SORTED = sorted(POS, key=lambda p: (p["eta"], p["code"]))
PO_FIRST, PO_LAST = 4, 4 + N_POS - 1

wb = openpyxl.Workbook()

# ---- Sheet: 销量与需求 ----
ws_xs = wb.active
ws_xs.title = "销量与需求"
xs_head = ["SKU编码", "SKU名称", "周序号", "周起始日期", "天猫", "京东", "抖音", "私域", "周销量合计"]
put(ws_xs, 1, 1, f"{ENTITY} · 近8周分渠道销量明细与需求汇总（W1-W8）").font = TITLE_FONT
ws_xs.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(xs_head))
for c, h in enumerate(xs_head, 1):
    put(ws_xs, 3, c, h, bold=True, fill=HDR_FILL)
ri = 4
for sku in SKUS:
    c = sku["code"]
    for w in range(1, 9):
        ch = SALES[(c, w)]
        vals = [c, sku["name"], w, WEEK_STARTS[w - 1],
                ch["天猫"], ch["京东"], ch["抖音"], ch["私域"],
                (f"=SUM(E{ri}:H{ri})", sum(ch.values()))]
        for col, v in enumerate(vals, 1):
            put(ws_xs, ri, col, v, fmt=DATE_FMT if col == 4 else (INT_FMT if col >= 5 else None))
        ri += 1
assert ri - 4 == 160
# 汇总块
put(ws_xs, 165, 1, "SKU需求汇总（近4周=W5-W8）").font = TITLE_FONT
ws_xs.merge_cells(start_row=165, start_column=1, end_row=165, end_column=6)
xs_sum_head = ["SKU编码", "SKU名称", "8周销量合计", "近4周销量合计", "近4周周均F", "8周周均"]
for c, h in enumerate(xs_sum_head, 1):
    put(ws_xs, 166, c, h, bold=True, fill=HDR_FILL)
for idx, sku in enumerate(SKUS):
    rr = 167 + idx
    c = sku["code"]
    ss = SKU_SALES[c]
    vals = [
        c, sku["name"],
        (f"=SUMIFS($I$4:$I$163,$A$4:$A$163,$A{rr})", ss["sum8"]),
        (f"=SUMIFS($I$4:$I$163,$A$4:$A$163,$A{rr},$C$4:$C$163,\">=5\")", ss["sum4"]),
        (f"=D{rr}/4", fnum(ss["f4"])),
        (f"=C{rr}/8", fnum(ss["f8"])),
    ]
    for col, v in enumerate(vals, 1):
        put(ws_xs, rr, col, v, fmt=INT_FMT if col in (3, 4) else (NUM2_FMT if col in (5, 6) else None))
autowidth(ws_xs, [13, 26, 8, 13, 9, 9, 9, 9, 12, 13, 26, 13, 12, 9, 9, 9, 9, 12])
ws_xs.column_dimensions["J"].width = 13
wrap_all(ws_xs)
print("deliverable 销量与需求 done")

# ---- Sheet: 在途PO台账 ----
ws_po = wb.create_sheet("在途PO台账")
po_head = ["PO编号", "SKU编码", "供应商编码", "在途数量(件)", "预计到货日", "订单状态", "窗口判定", "备注"]
put(ws_po, 1, 1, f"{ENTITY} · 在途订单台账（{N_POS}笔，含窗口外远期单）").font = TITLE_FONT
ws_po.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(po_head))
for c, h in enumerate(po_head, 1):
    put(ws_po, 3, c, h, bold=True, fill=HDR_FILL)
for i, p in enumerate(POS_SORTED):
    rr = PO_FIRST + i
    vals = [
        p["po"], p["code"], p["sup"], p["qty"], p["eta"], "在途",
        (f'=IF(E{rr}<=DATE(2026,3,30),"窗口内","窗口外")', p["window"]),
        p.get("note") or "",
    ]
    for col, v in enumerate(vals, 1):
        put(ws_po, rr, col, v,
            fmt=INT_FMT if col == 4 else (DATE_FMT if col == 5 else None))
po_total_row = PO_LAST + 1
put(ws_po, po_total_row, 1, "合计", bold=True)
put(ws_po, po_total_row, 4, (f"=SUM(D{PO_FIRST}:D{PO_LAST})", sum(p["qty"] for p in POS)),
    fmt=INT_FMT, bold=True)
put(ws_po, po_total_row, 7, (f'=COUNTIF(G{PO_FIRST}:G{PO_LAST},"窗口内")&" 笔窗口内 / "&'
                            f'COUNTIF(G{PO_FIRST}:G{PO_LAST},"窗口外")&" 笔窗口外"',
                            f"{sum(1 for p in POS if p['window']=='窗口内')} 笔窗口内 / "
                            f"{sum(1 for p in POS if p['window']=='窗口外')} 笔窗口外"))
autowidth(ws_po, [12, 13, 12, 13, 13, 10, 12, 48])
wrap_all(ws_po)
print("deliverable 在途PO台账 done, N_POS =", N_POS)

# ---- Sheet: 补货建议明细 ----
ws_mx = wb.create_sheet("补货建议明细")
mx_head = ["SKU编码", "SKU名称", "品类", "计量单位", "售价(元)", "单位成本(元)",
           "供应商编码", "备选供应商", "供应商交期(天)", "箱规(件/箱)", "最小起订量(件)",
           "目标水位T(件)", "现有可用库存OH(件)", "在途可用IT(件)", "可用库存A(件)",
           "需求预测F(件/周)", "单位毛利(元)", "缺口G(件)", "缺口金额GA(元)",
           "断货量Z(件)", "断货损失BS(元)", "周毛利贡献GM(元)", "到货周期紧迫UL(元)",
           "现货覆盖天数S(天)", "断货预计日", "建议到货需求日", "建议下单日",
           "补货数量Q(件)", "补货金额(元)", "优先级评分", "下单时点", "断货风险",
           "在途窗口外(件)", "建议供应商", "分配标记", "备注"]
put(ws_mx, 1, 1, f"{ENTITY} · 常规周度补货建议明细（20个SKU，评审日2026-03-09）").font = TITLE_FONT
ws_mx.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(mx_head))
for c, h in enumerate(mx_head, 1):
    put(ws_mx, 3, c, h, bold=True, fill=HDR_FILL)

MX_FIRST, MX_LAST = 4, 23
for idx, sku in enumerate(SKUS):
    rr = MX_FIRST + idx
    code = sku["code"]
    m = M[code]
    sr = xs_sum_row(code)
    det = m["sku"]
    vals = [
        code, sku["name"], sku["cat"], sku["unit"],
        float(sku["price"]), float(sku["cost"]),
        sku["sup"], sku["bak"] or "—", sku["lead"], sku["box"], sku["moq"],
        sku["T"], m["oh"],
        (f"=SUMIFS('在途PO台账'!$D${PO_FIRST}:$D${PO_LAST},'在途PO台账'!$B${PO_FIRST}:$B${PO_LAST},"
         f"$A{rr},'在途PO台账'!$G${PO_FIRST}:$G${PO_LAST},\"窗口内\")", m["it"]),
        (f"=M{rr}+N{rr}", m["avail"]),
        (f"='销量与需求'!E{sr}", fnum(m["f4"])),
        (f"=E{rr}-F{rr}", fnum(m["margin"])),
        (f"=MAX(0,L{rr}-O{rr})", m["gap"]),
        (f"=R{rr}*F{rr}", fnum(m["ga"])),
        (f"=MAX(0,P{rr}-M{rr})", fnum(m["z"])),
        (f"=ROUND(T{rr}*Q{rr},2)", fnum(m["bs"])),
        (f"=ROUND(P{rr}*Q{rr},2)", fnum(m["gm"])),
        (f"=ROUND(V{rr}*I{rr}/21,2)", fnum(m["ltd"])),
        (f"=IF(P{rr}>0,INT(M{rr}*7/P{rr}),0)", m["s_cov"]),
        (f"=IF(P{rr}>0,DATE(2026,3,9)+X{rr},DATE(2026,3,9))", m["t_stock"]),
        (f"=MIN(Y{rr}-1,DATE(2026,3,30))", m["u_arr"]),
        (f"=MAX(DATE(2026,3,9),Z{rr}-I{rr})", m["v_ord"]),
        (f"=IF(R{rr}=0,0,MAX(K{rr},ROUNDUP(R{rr}/J{rr},0)*J{rr}))", m["q"]),
        (f"=AB{rr}*F{rr}", fnum(m["m_amt"])),
        (f"=IF(AB{rr}=0,0,ROUND(0.3*S{rr}+0.4*U{rr}+0.2*V{rr}+0.1*W{rr},2))",
         fnum(m["score"])),
        (f'=IF(AB{rr}=0,"无需下单",IF(Z{rr}-I{rr}<DATE(2026,3,9),"立即下单",'
         f'IF(AA{rr}-DATE(2026,3,9)<=6,"本周下单","下周下单")))', m["w_status"]),
        (f'=IF(P{rr}<=0,"无需求",IF(X{rr}<=I{rr},"交期内断货风险","正常"))', m["risk"]),
        (f"=SUMIFS('在途PO台账'!$D${PO_FIRST}:$D${PO_LAST},'在途PO台账'!$B${PO_FIRST}:$B${PO_LAST},"
         f"$A{rr},'在途PO台账'!$G${PO_FIRST}:$G${PO_LAST},\"窗口外\")", IT_OUT[code]),
        m["sup_alloc"] if m["q"] > 0 else "—",
        m["sup_flag"] if m["q"] > 0 else "无需下单",
        sku["note"],
    ]
    fmts = {5: NUM2_FMT, 6: NUM2_FMT, 11: INT_FMT, 12: INT_FMT, 13: INT_FMT, 14: INT_FMT,
            15: INT_FMT, 16: NUM2_FMT, 17: NUM2_FMT, 18: INT_FMT, 19: NUM2_FMT,
            20: NUM2_FMT, 21: NUM2_FMT, 22: NUM2_FMT, 23: NUM2_FMT, 24: INT_FMT,
            25: DATE_FMT, 26: DATE_FMT, 27: DATE_FMT, 28: INT_FMT, 29: NUM2_FMT,
            30: NUM2_FMT, 33: INT_FMT}
    for col, v in enumerate(vals, 1):
        put(ws_mx, rr, col, v, fmt=fmts.get(col))
# 合计行（显式列号）
tr = MX_LAST + 1
put(ws_mx, tr, 1, "合计", bold=True)
mx_totals = [
    (13, "M", TOT_OH, INT_FMT), (14, "N", TOT_IT, INT_FMT), (15, "O", TOT_OH + TOT_IT, INT_FMT),
    (18, "R", TOT_G, INT_FMT), (19, "S", TOT_GA, NUM2_FMT), (20, "T", int(TOT_Z), INT_FMT),
    (21, "U", TOT_BS, NUM2_FMT), (22, "V", TOT_GM, NUM2_FMT), (23, "W", TOT_LTD, NUM2_FMT),
    (28, "AB", TOT_Q, INT_FMT), (29, "AC", TOT_M, NUM2_FMT), (30, "AD", TOT_SCORE, NUM2_FMT),
    (33, "AG", TOT_IT_OUT, INT_FMT),
]
for cidx, letter, cache, fmt in mx_totals:
    put(ws_mx, tr, cidx, (f"=SUM({letter}{MX_FIRST}:{letter}{MX_LAST})", cache),
        fmt=fmt, bold=True)
autowidth(ws_mx, [13, 26, 8, 8, 10, 11, 12, 11, 11, 11, 12, 12, 14, 12, 12, 13, 11,
                  9, 11, 9, 11, 11, 11, 10, 12, 12, 12, 10, 11, 10, 9, 12, 12, 11, 10, 40])
wrap_all(ws_mx)
print("deliverable 补货建议明细 done")

# ---- Sheet: 优先级清单 ----
ws_pr = wb.create_sheet("优先级清单")
pr_head = ["排名", "SKU编码", "SKU名称", "优先级", "优先级评分", "补货数量(件)", "补货金额(元)",
           "缺口G(件)", "缺口金额GA(元)", "断货损失BS(元)", "周毛利贡献GM(元)",
           "到货周期紧迫UL(元)", "建议下单日", "下单时点", "建议供应商", "分配标记", "断货风险"]
put(ws_pr, 1, 1, f"{ENTITY} · 常规周度补货优先级清单（按评分降序）").font = TITLE_FONT
ws_pr.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(pr_head))
for c, h in enumerate(pr_head, 1):
    put(ws_pr, 3, c, h, bold=True, fill=HDR_FILL)
PR_FIRST, PR_LAST = 4, 18          # 15个需补货SKU
PR_ZERO_FIRST, PR_ZERO_LAST = 21, 25  # 5个无需下单SKU
order_ranked = sorted(order_list, key=lambda c: (-scores[c], c))
for i, code in enumerate(order_ranked):
    rr = PR_FIRST + i
    det = mx_row(code)
    m = M[code]
    rank = i + 1
    tier = "K1" if rank <= 5 else ("K2" if rank <= 15 else "K3")
    vals = [
        (f"=RANK(E{rr},$E${PR_FIRST}:$E${PR_LAST})", rank),
        code, M[code]["sku"]["name"],
        (f'=IF(A{rr}<=5,"K1",IF(A{rr}<=15,"K2","K3"))', tier),
        (f"='补货建议明细'!AD{det}", fnum(m["score"])),
        (f"='补货建议明细'!AB{det}", m["q"]),
        (f"='补货建议明细'!AC{det}", fnum(m["m_amt"])),
        (f"='补货建议明细'!R{det}", m["gap"]),
        (f"='补货建议明细'!S{det}", fnum(m["ga"])),
        (f"='补货建议明细'!U{det}", fnum(m["bs"])),
        (f"='补货建议明细'!V{det}", fnum(m["gm"])),
        (f"='补货建议明细'!W{det}", fnum(m["ltd"])),
        (f"='补货建议明细'!AA{det}", m["v_ord"]),
        (f"='补货建议明细'!AE{det}", m["w_status"]),
        (f"='补货建议明细'!AH{det}", m["sup_alloc"]),
        (f"='补货建议明细'!AI{det}", m["sup_flag"] or "—"),
        (f"='补货建议明细'!AF{det}", m["risk"]),
    ]
    fmts = {1: INT_FMT, 5: NUM2_FMT, 6: INT_FMT, 7: NUM2_FMT, 8: INT_FMT, 9: NUM2_FMT,
            10: NUM2_FMT, 11: NUM2_FMT, 12: NUM2_FMT, 13: DATE_FMT}
    for col, v in enumerate(vals, 1):
        put(ws_pr, rr, col, v, fmt=fmts.get(col))
# 无需下单块
put(ws_pr, 19, 1, "无需下单SKU（补货数量=0，不参与优先级排序）").font = Font(bold=True, color="C00000")
ws_pr.merge_cells(start_row=19, start_column=1, end_row=19, end_column=len(pr_head))
for c, h in enumerate(pr_head, 1):
    put(ws_pr, 20, c, h, bold=True, fill=HDR_FILL)
zero_codes = [c for c in SKU_CODES if M[c]["q"] == 0]
assert len(zero_codes) == 5
for i, code in enumerate(zero_codes):
    rr = PR_ZERO_FIRST + i
    det = mx_row(code)
    m = M[code]
    vals = [
        "—", code, m["sku"]["name"], "无需下单",
        (f"='补货建议明细'!AD{det}", fnum(m["score"])),
        (f"='补货建议明细'!AB{det}", m["q"]),
        (f"='补货建议明细'!AC{det}", fnum(m["m_amt"])),
        (f"='补货建议明细'!R{det}", m["gap"]),
        (f"='补货建议明细'!S{det}", fnum(m["ga"])),
        (f"='补货建议明细'!U{det}", fnum(m["bs"])),
        (f"='补货建议明细'!V{det}", fnum(m["gm"])),
        (f"='补货建议明细'!W{det}", fnum(m["ltd"])),
        (f"='补货建议明细'!AA{det}", m["v_ord"]),
        (f"='补货建议明细'!AE{det}", m["w_status"]),
        (f"='补货建议明细'!AH{det}", "—"),
        (f"='补货建议明细'!AI{det}", "无需下单"),
        (f"='补货建议明细'!AF{det}", m["risk"]),
    ]
    fmts = {5: NUM2_FMT, 6: INT_FMT, 7: NUM2_FMT, 8: INT_FMT, 9: NUM2_FMT,
            10: NUM2_FMT, 11: NUM2_FMT, 12: NUM2_FMT, 13: DATE_FMT}
    for col, v in enumerate(vals, 1):
        put(ws_pr, rr, col, v, fmt=fmts.get(col))
autowidth(ws_pr, [7, 13, 26, 9, 11, 11, 12, 10, 12, 11, 12, 12, 12, 9, 11, 9, 14])
wrap_all(ws_pr)
print("deliverable 优先级清单 done")

# ---- Sheet: 供应商分配 ----
ws_ap = wb.create_sheet("供应商分配")
ap_head = ["SKU编码", "SKU名称", "补货数量(件)", "补货金额(元)", "优先级评分",
           "主供供应商", "建议供应商", "分配标记", "分配说明"]
put(ws_ap, 1, 1, f"{ENTITY} · 供应商产能分配与占用校验").font = TITLE_FONT
ws_ap.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(ap_head))
for c, h in enumerate(ap_head, 1):
    put(ws_ap, 3, c, h, bold=True, fill=HDR_FILL)
AP_FIRST, AP_LAST = 4, 23
ALLOC_NOTE = {
    "备选": "主供产能不足，整单顺延备选供应商",
    "产能不足": "主供与备选产能均不足，列入风险",
    "": "主供正常分配",
}
for idx, sku in enumerate(SKUS):
    rr = AP_FIRST + idx
    code = sku["code"]
    det = mx_row(code)
    m = M[code]
    if m["q"] > 0:
        sup_show = m["sup_alloc"]
        flag_show = m["sup_flag"] or "—"
        note = ALLOC_NOTE.get(m["sup_flag"], "主供正常分配")
    else:
        sup_show, flag_show, note = "—", "无需下单", "补货数量为0，无需分配"
    vals = [
        code, sku["name"],
        (f"='补货建议明细'!AB{det}", m["q"]),
        (f"='补货建议明细'!AC{det}", fnum(m["m_amt"])),
        (f"='补货建议明细'!AD{det}", fnum(m["score"])),
        sku["sup"], sup_show, flag_show, note,
    ]
    fmts = {3: INT_FMT, 4: NUM2_FMT, 5: NUM2_FMT}
    for col, v in enumerate(vals, 1):
        put(ws_ap, rr, col, v, fmt=fmts.get(col))
# 供应商产能块
put(ws_ap, 25, 1, "供应商产能占用校验（周产能上限见附件04）").font = TITLE_FONT
ws_ap.merge_cells(start_row=25, start_column=1, end_row=25, end_column=8)
sup_head = ["供应商编码", "供应商名称", "周产能上限(件)", "承接SKU数", "实际分配件数",
            "产能占用率", "是否超产能", "剩余产能(件)"]
for c, h in enumerate(sup_head, 1):
    put(ws_ap, 26, c, h, bold=True, fill=HDR_FILL)
AP2_FIRST, AP2_LAST = 27, 35
for i, (sup, (name, scope, grade)) in enumerate(SUPPLIERS.items()):
    rr = AP2_FIRST + i
    cap = CAP[sup]
    alloc_q = alloc_qty_by_sup.get(sup, 0)
    sku_cnt = sum(1 for c in order_list if M[c]["sup_alloc"] == sup)
    vals = [
        sup, name, cap,
        (f'=COUNTIF($G${AP_FIRST}:$G${AP_LAST},A{rr})', sku_cnt),
        (f'=SUMIFS($C${AP_FIRST}:$C${AP_LAST},$G${AP_FIRST}:$G${AP_LAST},A{rr})', alloc_q),
        (f"=IF(C{rr}>0,ROUND(E{rr}/C{rr},6),0)", pct6_ratio(alloc_q, cap)),
        (f'=IF(E{rr}>C{rr},"超产能","正常")', "超产能" if alloc_q > cap else "正常"),
        (f"=C{rr}-E{rr}", cap - alloc_q),
    ]
    fmts = {3: INT_FMT, 4: INT_FMT, 5: INT_FMT, 6: PCT6_FMT, 8: INT_FMT}
    for col, v in enumerate(vals, 1):
        put(ws_ap, rr, col, v, fmt=fmts.get(col))
# 供应商合计行
str_ = AP2_LAST + 1
put(ws_ap, str_, 1, "合计", bold=True)
put(ws_ap, str_, 3, (f"=SUM(C{AP2_FIRST}:C{AP2_LAST})", sum(CAP.values())), fmt=INT_FMT, bold=True)
put(ws_ap, str_, 4, (f"=SUM(D{AP2_FIRST}:D{AP2_LAST})", N_ORDER), fmt=INT_FMT, bold=True)
put(ws_ap, str_, 5, (f"=SUM(E{AP2_FIRST}:E{AP2_LAST})", TOT_Q), fmt=INT_FMT, bold=True)
put(ws_ap, str_, 6, (f"=IF(C{str_}>0,ROUND(E{str_}/C{str_},6),0)",
                     pct6_ratio(TOT_Q, sum(CAP.values()))), fmt=PCT6_FMT, bold=True)
put(ws_ap, str_, 7, (f'=COUNTIF(G{AP2_FIRST}:G{AP2_LAST},"超产能")', 0), fmt=INT_FMT, bold=True)
put(ws_ap, str_, 8, (f"=C{str_}-E{str_}", sum(CAP.values()) - TOT_Q), fmt=INT_FMT, bold=True)
autowidth(ws_ap, [13, 26, 12, 12, 11, 12, 12, 9, 40])
wrap_all(ws_ap)
print("deliverable 供应商分配 done")

# ---- Sheet: 勾稽校验 ----
ws_cls = wb.create_sheet("勾稽校验")
cls_head = ["校验项目", "源数据层", "明细层", "清单层", "分配层", "最大绝对差", "判定"]
put(ws_cls, 1, 1, f"{ENTITY} · 常规周度补货勾稽校验（跨表一致性）").font = TITLE_FONT
ws_cls.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(cls_head))
for c, h in enumerate(cls_head, 1):
    put(ws_cls, 3, c, h, bold=True, fill=HDR_FILL)

XS, PO, MX, PR, AP = "'销量与需求'", "'在途PO台账'", "'补货建议明细'", "'优先级清单'", "'供应商分配'"
XD = f"{XS}!$I$4:$I$163"
XDW = f"{XS}!$C$4:$C$163"
XSS_C = f"{XS}!$C$167:$C$186"
XSS_D = f"{XS}!$D$167:$D$186"
XSS_E = f"{XS}!$E$167:$E$186"
POD = f"{PO}!$D${PO_FIRST}:$D${PO_LAST}"
POG = f"{PO}!$G${PO_FIRST}:$G${PO_LAST}"
POA = f"{PO}!$A${PO_FIRST}:$A${PO_LAST}"
MXR = f"{MX}!$R${MX_FIRST}:$R${MX_LAST}"
# 清单层合计辅助：订单块4-18 + 无需下单块21-25
PR_SUM = lambda col: (f"SUM({PR}!{col}{PR_FIRST}:{col}{PR_LAST})"
                      f"+SUM({PR}!{col}{PR_ZERO_FIRST}:{col}{PR_ZERO_LAST})")

# (name, {col: spec}, money)  spec=("f",formula,cache)|("n",num)|("t",)
CLS_CHECKS = [
    ("8周销量合计(件)", {
        "B": ("f", f"=SUM({XD})", TOTAL_SALES8),
        "C": ("f", f"=SUM({XSS_C})", TOTAL_SALES8),
        "E": ("f", f"=SUM({XS}!E4:E163)+SUM({XS}!F4:F163)+SUM({XS}!G4:G163)+SUM({XS}!H4:H163)",
              TOTAL_SALES8)}, False),
    ("近4周销量合计(件)", {
        "B": ("f", f"=SUMIFS({XD},{XDW},\">=5\")", TOTAL_SUM4),
        "C": ("f", f"=SUM({XSS_D})", TOTAL_SUM4),
        "E": ("f", f"=4*SUM({XSS_E})", TOTAL_SUM4)}, False),
    ("在途数量合计-全部PO(件)", {
        "B": ("f", f"=SUM({POD})", TOT_IT + TOT_IT_OUT),
        "C": ("f", f"=SUM({MX}!N{MX_FIRST}:N{MX_LAST})+SUM({MX}!AG{MX_FIRST}:AG{MX_LAST})",
              TOT_IT + TOT_IT_OUT)}, False),
    ("在途窗口内合计(件)", {
        "B": ("f", f"=SUMIFS({POD},{POG},\"窗口内\")", TOT_IT),
        "C": ("f", f"=SUM({MX}!N{MX_FIRST}:N{MX_LAST})", TOT_IT),
        "E": ("f", f"=SUM({POD})-SUMIFS({POD},{POG},\"窗口外\")", TOT_IT)}, False),
    ("缺口量合计(件)", {
        "B": ("f", f"=SUM({MXR})", TOT_G),
        "C": ("f", f"={PR_SUM('H')}", TOT_G)}, False),
    ("补货数量合计(件)", {
        "B": ("f", f"=SUM({MX}!AB{MX_FIRST}:AB{MX_LAST})", TOT_Q),
        "C": ("f", f"={PR_SUM('F')}", TOT_Q),
        "D": ("f", f"=SUM({AP}!C{AP_FIRST}:C{AP_LAST})", TOT_Q)}, False),
    ("补货金额合计(元)", {
        "B": ("f", f"=SUM({MX}!AC{MX_FIRST}:AC{MX_LAST})", TOT_M),
        "C": ("f", f"={PR_SUM('G')}", TOT_M),
        "D": ("f", f"=SUM({AP}!D{AP_FIRST}:D{AP_LAST})", TOT_M)}, True),
    ("优先级评分合计", {
        "B": ("f", f"=SUM({MX}!AD{MX_FIRST}:AD{MX_LAST})", TOT_SCORE),
        "C": ("f", f"={PR_SUM('E')}", TOT_SCORE),
        "D": ("f", f"=SUM({AP}!E{AP_FIRST}:E{AP_LAST})", TOT_SCORE)}, True),
    ("缺口金额合计(元)", {
        "B": ("f", f"=SUM({MX}!S{MX_FIRST}:S{MX_LAST})", TOT_GA),
        "C": ("f", f"={PR_SUM('I')}", TOT_GA)}, True),
    ("断货损失合计(元)", {
        "B": ("f", f"=SUM({MX}!U{MX_FIRST}:U{MX_LAST})", TOT_BS),
        "C": ("f", f"={PR_SUM('J')}", TOT_BS)}, True),
    ("周毛利贡献合计(元)", {
        "B": ("f", f"=SUM({MX}!V{MX_FIRST}:V{MX_LAST})", TOT_GM),
        "C": ("f", f"={PR_SUM('K')}", TOT_GM)}, True),
    ("到货周期紧迫合计(元)", {
        "B": ("f", f"=SUM({MX}!W{MX_FIRST}:W{MX_LAST})", TOT_LTD),
        "C": ("f", f"={PR_SUM('L')}", TOT_LTD)}, True),
    ("超产能供应商数(个)", {
        "B": ("f", f"=COUNTIF({AP}!G{AP2_FIRST}:G{AP2_LAST},\"超产能\")", 0),
        "C": ("n", 0)}, False),
    ("分配件数合计(件)", {
        "B": ("f", f"=SUM({AP}!C{AP_FIRST}:C{AP_LAST})", TOT_Q),
        "C": ("f", f"=SUM({MX}!AB{MX_FIRST}:AB{MX_LAST})", TOT_Q)}, False),
    ("SKU数一致性(个)", {
        "B": ("f", f"=COUNTA({MX}!A{MX_FIRST}:A{MX_LAST})", 20),
        "C": ("f", f"=COUNTA({PR}!B{PR_FIRST}:B{PR_LAST})+COUNTA({PR}!B{PR_ZERO_FIRST}:B{PR_ZERO_LAST})", 20),
        "D": ("f", f"=COUNTIF({PR}!D{PR_FIRST}:D{PR_LAST},\"K1\")+COUNTIF({PR}!D{PR_FIRST}:D{PR_LAST},\"K2\")"
              f"+COUNTIF({PR}!D{PR_ZERO_FIRST}:D{PR_ZERO_LAST},\"无需下单\")", 20)}, False),
    ("在途PO数与窗口判定(笔)", {
        "B": ("f", f"=COUNTA({POA})", N_POS),
        "C": ("f", f"=COUNTIF({POG},\"窗口内\")+COUNTIF({POG},\"窗口外\")", N_POS)}, False),
]
CLS_FIRST, CLS_LAST = 4, 4 + len(CLS_CHECKS) - 1
for idx, (name, vals, money) in enumerate(CLS_CHECKS):
    ri = CLS_FIRST + idx
    put(ws_cls, ri, 1, name)
    numeric_cols = []
    for col in "BCDE":
        spec = vals.get(col)
        if spec is None:
            put(ws_cls, ri, ord(col) - 64, "—")
        elif spec[0] == "f":
            numeric_cols.append(col)
            put(ws_cls, ri, ord(col) - 64, (spec[1], spec[2]),
                fmt=NUM2_FMT if money else INT_FMT)
        elif spec[0] == "n":
            numeric_cols.append(col)
            put(ws_cls, ri, ord(col) - 64, spec[1], fmt=NUM2_FMT if money else INT_FMT)
        else:
            put(ws_cls, ri, ord(col) - 64, "—")
    assert len(numeric_cols) >= 2, name
    first = numeric_cols[0]
    terms = [f"ABS({first}{ri}-{c}{ri})" for c in numeric_cols[1:]]
    diff_f = (f"=ROUND(MAX({','.join(terms)}),2)" if money
              else f"=MAX({','.join(terms)})")
    put(ws_cls, ri, 6, (diff_f, Decimal("0")), fmt=NUM2_FMT if money else INT_FMT)
    put(ws_cls, ri, 7, (f'=IF(F{ri}=0,"闭合","不闭合")', "闭合"))
CLS_MAX_ROW = CLS_LAST + 1
put(ws_cls, CLS_MAX_ROW, 1, "最大绝对差", bold=True)
put(ws_cls, CLS_MAX_ROW, 6, (f"=MAX(F{CLS_FIRST}:F{CLS_LAST})", Decimal("0")),
    fmt=NUM2_FMT, bold=True)
CLS_VERDICT_ROW = CLS_MAX_ROW + 1
put(ws_cls, CLS_VERDICT_ROW, 1, "总体判定", bold=True)
put(ws_cls, CLS_VERDICT_ROW, 6,
    (f'=IF(F{CLS_MAX_ROW}=0,"全部勾稽闭合","存在不闭合")', "全部勾稽闭合"), bold=True)
autowidth(ws_cls, [24, 14, 14, 14, 14, 12, 12])
wrap_all(ws_cls)
print("deliverable 勾稽校验 done, checks:", len(CLS_CHECKS))

# ---- Sheet: 补货建议总览 ----
ws_sm = wb.create_sheet("补货建议总览")
put(ws_sm, 1, 1, f"{ENTITY} · 常规周度补货建议结论总览（评审日2026-03-09）").font = TITLE_FONT
ws_sm.merge_cells(start_row=1, start_column=1, end_row=1, end_column=4)
for c, h in enumerate(["指标", "数值", "单位", "口径"], 1):
    put(ws_sm, 3, c, h, bold=True, fill=HDR_FILL)
MXA = lambda col: f"{MX}!{col}{MX_FIRST}:{col}{MX_LAST}"
SM_ROWS = [
    ("SKU总数", (f"=COUNTA({MXA('A')})", 20), "个", "附件02 SKU清单"),
    ("需补货SKU数", (f"=COUNTIF({MXA('AB')},\">0\")", N_ORDER), "个", "补货数量>0"),
    ("无需下单SKU数", (f"=COUNTIF({MXA('AB')},0)", N_ZERO), "个", "补货数量=0"),
    ("补货总数量", (f"=SUM({MXA('AB')})", TOT_Q), "件", "箱规取整+MOQ后合计"),
    ("补货总金额", (f"=SUM({MXA('AC')})", TOT_M), "元", "补货数量×单位成本"),
    ("缺口量合计", (f"=SUM({MXA('R')})", TOT_G), "件", "MAX(0,目标水位-可用库存)"),
    ("缺口金额合计", (f"=SUM({MXA('S')})", TOT_GA), "元", "缺口×单位成本"),
    ("断货损失合计", (f"=SUM({MXA('U')})", TOT_BS), "元", "断货量×单位毛利"),
    ("周毛利贡献合计", (f"=SUM({MXA('V')})", TOT_GM), "元", "近4周周均×单位毛利"),
    ("到货周期紧迫合计", (f"=SUM({MXA('W')})", TOT_LTD), "元", "周毛利贡献×交期/21"),
    ("交期内断货风险SKU数", (f"=COUNTIF({MXA('AF')},\"交期内断货风险\")", N_RISK), "个",
     "现货覆盖天数<=供应商交期"),
    ("立即下单SKU数", (f"=COUNTIF({MXA('AE')},\"立即下单\")", N_IMM), "个",
     "建议到货需求日-交期早于评审日"),
    ("本周断货SKU数", (f"=COUNTIF({MXA('T')},\">0\")", N_STOCKOUT_WK), "个", "断货量Z>0"),
    ("K1优先级SKU数", (f"=COUNTIF({PR}!D{PR_FIRST}:D{PR_LAST},\"K1\")", 5), "个", "评分前5名"),
    ("K2优先级SKU数", (f"=COUNTIF({PR}!D{PR_FIRST}:D{PR_LAST},\"K2\")", N_ORDER - 5), "个",
     "评分第6-15名"),
    ("备选顺延SKU数", (f"=COUNTIF({MXA('AI')},\"备选\")", len(backup_used)), "个",
     "主供产能不足顺延备选供应商"),
    ("供应商数", (f"=COUNTA({AP}!A{AP2_FIRST}:A{AP2_LAST})", len(SUPPLIERS)), "个", "附件04供应商清单"),
    ("超产能供应商数", (f"=COUNTIF({AP}!G{AP2_FIRST}:G{AP2_LAST},\"超产能\")", 0), "个",
     "实际分配<=周产能上限"),
    ("在途PO总数", (f"=COUNTA({PO}!A{PO_FIRST}:A{PO_LAST})", N_POS), "笔", "附件03在途台账"),
    ("窗口内在途合计", (f"=SUMIFS({PO}!D{PO_FIRST}:D{PO_LAST},{PO}!G{PO_FIRST}:G{PO_LAST},\"窗口内\")",
     TOT_IT), "件", "预计到货日<=2026-03-30"),
    ("窗口外在途合计", (f"=SUMIFS({PO}!D{PO_FIRST}:D{PO_LAST},{PO}!G{PO_FIRST}:G{PO_LAST},\"窗口外\")",
     TOT_IT_OUT), "件", "预计到货日>2026-03-30，不计入可用库存"),
    ("勾稽最大绝对差", (f"=MAX('勾稽校验'!F{CLS_FIRST}:F{CLS_LAST})", Decimal("0")), "元",
     "16项跨表勾稽最大差异"),
    ("全部勾稽闭合", None, "判定", "最大差=0即全部闭合"),
    ("恰压线判例数", None, "项",
     "MOQ约束/箱规整除/覆盖天数=交期±1/断货量=0/无需下单但风险/产能顺延/窗口边界共8例"),
]
SM_MAXDIFF_ROW = 4 + SM_ROWS.index(next(r for r in SM_ROWS if r[0] == "勾稽最大绝对差"))
for i, (name, val, unit, note) in enumerate(SM_ROWS):
    ri = 4 + i
    put(ws_sm, ri, 1, name)
    if name == "全部勾稽闭合":
        put(ws_sm, ri, 2, (f'=IF(B{SM_MAXDIFF_ROW}=0,"是","否")', "是"))
    elif val is None:
        put(ws_sm, ri, 2, 8)
    else:
        fmt = NUM2_FMT if unit == "元" else (INT_FMT if unit in ("个", "件", "笔", "项") else None)
        if name == "优先级评分合计":
            fmt = NUM2_FMT
        put(ws_sm, ri, 2, val, fmt=fmt)
    put(ws_sm, ri, 3, unit)
    put(ws_sm, ri, 4, note)
autowidth(ws_sm, [22, 16, 8, 60])
wrap_all(ws_sm)
print("deliverable 补货建议总览 done")

# ---- Sheet: 补货建议报告 ----
ws_rp = wb.create_sheet("补货建议报告")
put(ws_rp, 1, 1, f"{ENTITY} · 常规周度补货建议报告（2026-03-09评审）").font = TITLE_FONT
ws_rp.merge_cells(start_row=1, start_column=1, end_row=1, end_column=2)
rep_lines = [
    ("一、任务范围与口径",
     f"本次为{ENTITY}常规周度补货评审，覆盖20个高频母婴SKU（奶粉/纸尿裤/湿巾/洗护/喂养/"
     "服饰/寝居/棉品/孕产六大类），销量统计期为近8个自然周（2026-01-12至2026-03-08）"
     "天猫/京东/抖音/私域四渠道合计，需求预测取近4周（W5-W8）周均。"
     "可用库存=现有可用库存+预计到货日不晚于2026-03-30的在途订单；"
     "缺口=MAX(0,目标水位-可用库存)；补货数量=MAX(MOQ,缺口按箱规向上取整)。"
     "本任务仅覆盖常规周度周转需求，不含大促预测倍数、活动锁仓、平台截仓、产能上限分配"
     "与分批到货等专项逻辑（双12大促专项由独立任务处理）。"),
    ("二、总体结论",
     f"20个SKU中{N_ORDER}个需补货、{N_ZERO}个无需下单。补货总量{TOT_Q}件、"
     f"补货总金额{TOT_M:,.2f}元；缺口量合计{TOT_G}件、缺口金额{TOT_GA:,.2f}元；"
     f"断货损失敞口{TOT_BS:,.2f}元、周毛利贡献合计{TOT_GM:,.2f}元、"
     f"到货周期紧迫敞口{TOT_LTD:,.2f}元。{N_RISK}个SKU判交期内断货风险，"
     f"其中{N_IMM}个需立即下单，{N_STOCKOUT_WK}个SKU本周存在断货量。"),
    ("三、优先级解读",
     f"按评分=0.30×缺口金额+0.40×断货损失+0.20×周毛利贡献+0.10×到货周期紧迫降序，"
     f"K1级（前5）为{', '.join(order_ranked[:5])}，合计补货量"
     f"{sum(M[c]['q'] for c in order_ranked[:5])}件、金额"
     f"{q2(sum(M[c]['m_amt'] for c in order_ranked[:5])):,.2f}元，"
     "应优先保障供应商产能与物流时效。K2级覆盖其余10个补货SKU。"),
    ("四、供应商产能提示",
     f"9家供应商中SUP-02（纸尿裤/湿巾主供）本周产能偏紧：其5个补货SKU合计需求"
     f"{sum(M[c]['q'] for c in order_list if M[c]['sku']['sup']=='SUP-02')}件，"
     f"产能上限{CAP['SUP-02']}件，按评分从高到低分配后最低分SKU"
     f"{bump_code}（{M[bump_code]['sku']['name']}，评分{M[bump_code]['score']}）"
     f"整单顺延备选供应商{M[bump_code]['sup_alloc']}，标记'备选'。"
     "其余供应商产能均满足分配需求，无超产能情形。"),
    ("五、断货风险提示",
     "交期内断货风险SKU共6个：BB-FD-001（PPSU奶瓶，现货覆盖4天）、"
     "BB-FD-003（辅食碗，覆盖11天=交期临界）、BB-SL-001（连体衣，覆盖6天）、"
     "BB-SL-002（睡袋，现货归零全靠在途）、BB-AP-001（口水巾，覆盖9天<交期12天"
     "但断货量=0）、BB-MT-002（待产包，无需下单但现货段覆盖17天<交期18天）。"
     "其中BB-FD-001/BB-SL-001/BB-SL-002本周断货量>0，建议立即下单并关注"
     "首批到货前的现货消耗。"),
    ("六、勾稽验证",
     "8周销量合计、近4周销量合计、在途数量（全部/窗口内）、缺口量、补货数量、"
     "补货金额、优先级评分、缺口金额、断货损失、周毛利贡献、到货周期紧迫、"
     "供应商产能、SKU计数、在途PO数共16项指标在源数据层、明细层、清单层、分配层"
     "间逐级勾稽，最大绝对差0，全部闭合，可作为本周补货执行底稿。"),
    ("七、口径边界与恰压线判例",
     "本结果包含8个边界判例：BB-FM-001缺口10件小于箱规12件但MOQ24件约束优先；"
     "BB-FM-002缺口36件恰为6箱整除；BB-FD-002现货覆盖11天=交期+1天判正常 vs "
     "BB-FD-003覆盖11天=交期判风险+立即下单；BB-AP-001交期内断货风险但断货量=0；"
     "BB-MT-002无需下单但现货段风险独立标记；BB-WP-002产能顺延备选；"
     "在途窗口闭区间（到货日=2026-03-30计入、03-31不计入）。"),
]
rr = 3
for title, body in rep_lines:
    put(ws_rp, rr, 1, title).font = Font(bold=True, size=11, color="1F4E78")
    ws_rp.merge_cells(start_row=rr, start_column=1, end_row=rr, end_column=2)
    rr += 1
    put(ws_rp, rr, 1, body)
    ws_rp.merge_cells(start_row=rr, start_column=1, end_row=rr, end_column=2)
    ws_rp.row_dimensions[rr].height = 75
    rr += 2
ws_rp.column_dimensions["A"].width = 110
print("deliverable 补货建议报告 done")

# ---- 保存 + OOXML缓存注入 + 回读验证 ----
expected = save_with_cache(wb, DEL_PATH)
errors = verify_formula_cache(DEL_PATH, expected)
assert not errors, "公式缓存回读误差: " + "; ".join(errors[:10])
print(f"formula cache verified: {len(expected)} formula cells, 0 errors")

# ---- 语义复核：data_only 读回关键单元格 ----
wbv = openpyxl.load_workbook(DEL_PATH, data_only=True)
ws_mxv = wbv["补货建议明细"]
spot = {
    "BB-FM-001": ("AB", 24), "BB-FM-002": ("AB", 36), "BB-WP-002": ("AB", 42),
    "BB-SL-002": ("M", 0), "BB-FD-001": ("X", 4),
}
for code, (col, exp) in spot.items():
    rr = mx_row(code)
    got = ws_mxv[f"{col}{rr}"].value
    assert got == exp, (code, col, got, exp)
# 抽查日期缓存
assert ws_mxv[f"Y{mx_row('BB-FD-001')}"].value is not None
# 抽查公式文本仍在
wbf = openpyxl.load_workbook(DEL_PATH, data_only=False)
assert str(wbf["补货建议明细"]["AB4"].value).startswith("=IF(")
assert str(wbf["勾稽校验"]["F4"].value).startswith("=MAX(")
print("semantic spot-check done")

# ---- 违禁词扫描（全部xlsx附件+交付物）----
BANNED = ["朵芽", "Dooya", "dooya", "乐购优品"]
banned_hits = []
scanned = 0
for path in sorted(os.listdir(ATT)) + [DEL_NAME]:
    fp = os.path.join(ATT, path) if path != DEL_NAME else DEL_PATH
    scanned += 1
    with zipfile.ZipFile(fp) as z:
        for n in z.namelist():
            if n.endswith(".xml"):
                txt = z.read(n).decode("utf-8", "ignore")
                for b in BANNED:
                    if b in txt:
                        banned_hits.append((os.path.basename(fp), n, b))
assert not banned_hits, banned_hits
print(f"banned scan clean: {scanned} files")

# ---- stats.json ----
stats = {
    "tid": TID,
    "entity": ENTITY,
    "deliverable": DEL_NAME,
    "attachments": sorted(os.listdir(ATT)),
    "assertions": {
        "sku_count_20": len(SKUS) == 20,
        "order_skus_15": N_ORDER == 15,
        "zero_skus_5": N_ZERO == 5,
        "risk_skus_6": N_RISK == 6,
        "immediate_skus_5": N_IMM == 5,
        "weekly_stockout_3": N_STOCKOUT_WK == 3,
        "moq_case": M["BB-FM-001"]["q"] == 24,
        "box_exact_case": M["BB-FM-002"]["q"] == 36 and M["BB-FM-002"]["gap"] == 36,
        "backup_case": backup_used == ["BB-WP-002"] and M["BB-WP-002"]["sup_alloc"] == "SUP-07",
        "zero_stock_case": M["BB-SL-002"]["oh"] == 0 and M["BB-SL-002"]["q"] > 0,
        "boundary_pair": (M["BB-FD-002"]["risk"] == "正常" and M["BB-FD-003"]["risk"] == "交期内断货风险"),
        "risk_no_order": M["BB-MT-002"]["q"] == 0 and M["BB-MT-002"]["risk"] == "交期内断货风险",
        "window_boundary_po": any(p["eta"] == ARR_WIN_END for p in POS)
                             and any(p["eta"] == ARR_WIN_END + timedelta(days=1) for p in POS),
        "supplier_cap_ok": all(q <= CAP[s] for s, q in alloc_qty_by_sup.items()),
        "scores_distinct": len(set(scores.values())) == len(order_list),
        "it_window_consistent": all(
            sum(p["qty"] for p in POS if p["code"] == c and p["window"] == "窗口内") == M[c]["it"]
            for c in SKU_CODES),
        "formula_cache_zero_error": not errors,
        "banned_scan_clean": not banned_hits,
    },
    "formula_verification": {"formula_cells": len(expected), "errors": errors},
    "banned_scan": {"files_scanned": scanned, "hits": banned_hits},
    "metrics": {
        "total_sales_8w": TOTAL_SALES8, "total_sum4": int(TOTAL_SUM4),
        "total_q": TOT_Q, "total_m": float(TOT_M), "total_ga": float(TOT_GA),
        "total_bs": float(TOT_BS), "total_gm": float(TOT_GM), "total_ltd": float(TOT_LTD),
        "total_gap": TOT_G, "total_oh": TOT_OH, "total_it_win": TOT_IT,
        "total_it_out": TOT_IT_OUT, "total_z": float(TOT_Z), "total_score": float(TOT_SCORE),
        "n_pos": N_POS, "pos_win": sum(1 for p in POS if p["window"] == "窗口内"),
        "pos_out": sum(1 for p in POS if p["window"] == "窗口外"),
    },
    "priority_top5": order_ranked[:5],
    "backup_allocation": {"sku": bump_code, "to": M[bump_code]["sup_alloc"],
                          "qty": M[bump_code]["q"], "score": float(M[bump_code]["score"])},
}
assert all(stats["assertions"].values()), [k for k, v in stats["assertions"].items() if not v]
with open(os.path.join(TMP, "stats.json"), "w", encoding="utf-8") as f:
    json.dump(stats, f, ensure_ascii=False, indent=2)
print("stats.json written; all assertions true")
print("DONE:", DEL_PATH)
