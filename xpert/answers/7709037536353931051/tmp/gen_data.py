#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037536353931051 需求预测工作流 > 评估需求预测误差（P2，meta_hit=false）
场景：棉朵BloomBaby 2025Q4 季度需求预测误差复盘。三版本并行预测（V1 基线 / V2 季节修正 /
      V3 大促系数）覆盖 48 个 SKU × 3 个月（2025-10 常规月 / 2025-11 双11版本切换月 /
      2025-12 双12大促月）。按版本×月份类型分离评估 MAPE/Bias，品类分层归因（贡献度≥20%
      专项归因，V3×益智玩具恰压线 20.000000%），输出模型改进建议与 2026Q1 参数调整清单。
      与 T6（月度执行误差评估）区隔：本题为季度模型版本对比复盘，统计口径为版本间对比、
      品类分层归因与参数建议，不做月度执行纠偏。
产出：attachments/ 5 份 xlsx + deliverables/ 1 份含真实 Excel 公式与 OOXML 缓存值的 xlsx
      + tmp/stats.json + TASK.md + docs/tasks/<tid>.md + tmp/spec.json
"""
import json
import os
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

TID = "7709037536353931051"
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
TMP = HERE
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ENTITY = "棉朵BloomBaby"
LEGAL_ENTITY = "棉朵（上海）母婴科技有限公司"
QUARTER = "2025Q4"
REVIEW_DATE = date(2026, 1, 16)
DATA_FREEZE = date(2026, 1, 9)
PARAM_EFFECTIVE = date(2026, 1, 26)
V3_RELEASE = date(2025, 11, 10)
V2_LIVE = date(2025, 7, 1)
V1_FREEZE = date(2025, 6, 30)
TOTAL_SKUS = 48
VERSIONS = ["V1", "V2", "V3"]
VERSION_NAMES = {"V1": "V1 基线模型", "V2": "V2 季节修正模型", "V3": "V3 大促系数模型"}
SWITCH_MONTH = "2025-11"
CONTRIB_THRESHOLD = Decimal("0.2")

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


def q3(x):
    return Decimal(x).quantize(Decimal("0.001"), rounding=ROUND_HALF_UP)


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
        elif isinstance(exp, (int, float)) and isinstance(cval, (datetime, date)):
            cdate = cval.date() if isinstance(cval, datetime) else cval
            if excel_serial(cdate) != exp:
                errors.append(f"{sheet}!{coord} 缓存 {cval!r} != Excel serial {exp!r}")
        elif cval != exp:
            errors.append(f"{sheet}!{coord} 缓存 {cval!r} != {exp!r}")
    return errors


# ============================================================
# 二、48 SKU 主数据、三版本预测参数与 Q4 预测/实际台账
# ============================================================
CATEGORIES = ["婴童洗护", "喂养用品", "益智玩具", "寝居用品", "出行用品", "棉品服饰"]
CAT_BASE = {"婴童洗护": 190, "喂养用品": 260, "益智玩具": 120, "寝居用品": 150,
            "出行用品": 85, "棉品服饰": 170}
CAT_PRICE = {"婴童洗护": 59, "喂养用品": 129, "益智玩具": 89, "寝居用品": 109,
             "出行用品": 159, "棉品服饰": 69}
TIER_FACTOR = [D("1.35"), D("1.25"), D("1.10"), D("1.00"), D("0.92"), D("0.82"), D("0.72"), D("0.62")]
TIER_NAME = ["畅销", "畅销", "平销", "平销", "平销", "长尾", "长尾", "长尾"]
PRICE_FACTOR = [D("1.35"), D("1.20"), D("1.05"), D("0.95"), D("0.85"), D("0.78"), D("0.72"), D("0.65")]
SKU_NAMES = {
    "婴童洗护": ["婴儿洗发沐浴露", "婴童润肤乳", "婴儿护臀膏", "产妇会阴护理液",
               "婴儿洗衣液", "婴童洗手液", "产褥期专用洗发水", "婴儿唇周霜"],
    "喂养用品": ["婴儿奶瓶240ml", "PPSU奶瓶防胀气", "婴儿辅食碗吸盘", "宝宝学饮杯",
               "奶瓶清洗剂", "便携温奶器", "辅食硅胶铲", "米粉锁鲜盒"],
    "益智玩具": ["布书早教卡", "积木益智套装", "拖拉鸭学步玩具", "音乐床铃",
               "形状配对积木", "翻翻布书", "遥控学步车", "早教点读笔套装"],
    "寝居用品": ["婴儿纯棉连体衣", "新生儿包被", "婴儿隔尿垫大号", "宝宝纱布浴巾",
               "婴儿安抚巾", "儿童房防撞角", "婴儿床围", "宝宝小被子"],
    "出行用品": ["婴儿推车轻便款", "车载安全提篮", "尿布台便携包", "婴儿背带腰凳",
               "儿童保温杯吸管款", "婴儿旅行床便携", "婴儿推车雨罩", "宝宝安全座椅"],
    "棉品服饰": ["婴儿纯棉连体衣夏款", "宝宝连帽卫衣", "婴儿纱布口水巾三件装", "宝宝纯棉小袜子",
               "婴儿爬服薄款", "宝宝纯棉小内裤三条装", "婴儿罩衣反穿款", "宝宝纯棉纱布浴袍"],
}
CAT_FEATURE = {
    "婴童洗护": "日耗快消，双11/双12囤货属性强，Q4销量环比Q3抬升约55%-72%",
    "喂养用品": "复购粘性高，双11大促拉动最强，Q4抬升约50%-85%",
    "益智玩具": "节日礼赠属性强，双11/双12为全年峰值，Q4抬升约48%-95%",
    "寝居用品": "换季+囤货叠加，Q4抬升约48%-60%",
    "出行用品": "客单价最高、件数基数最小，Q4抬升约42%-50%",
    "棉品服饰": "秋冬上新+年货属性，Q4抬升约52%-68%",
}

# 实际需求因子 AF[品类][月份]：真实需求相对基准月销的倍数（含季节+大促）。
AF = {
    "婴童洗护": {"2025-10": D("1.02"), "2025-11": D("1.72"), "2025-12": D("1.55")},
    "喂养用品": {"2025-10": D("1.05"), "2025-11": D("1.85"), "2025-12": D("1.62")},
    "益智玩具": {"2025-10": D("0.98"), "2025-11": D("1.95"), "2025-12": D("1.78")},
    "寝居用品": {"2025-10": D("1.00"), "2025-11": D("1.60"), "2025-12": D("1.48")},
    "出行用品": {"2025-10": D("0.95"), "2025-11": D("1.50"), "2025-12": D("1.42")},
    "棉品服饰": {"2025-10": D("1.03"), "2025-11": D("1.68"), "2025-12": D("1.52")},
}
# V2 季节修正因子：覆盖Q4季节抬升但不含大促脉冲。
FF2 = {
    "婴童洗护": {"2025-10": D("1.03"), "2025-11": D("1.45"), "2025-12": D("1.38")},
    "喂养用品": {"2025-10": D("1.06"), "2025-11": D("1.55"), "2025-12": D("1.44")},
    "益智玩具": {"2025-10": D("1.00"), "2025-11": D("1.60"), "2025-12": D("1.52")},
    "寝居用品": {"2025-10": D("1.01"), "2025-11": D("1.38"), "2025-12": D("1.30")},
    "出行用品": {"2025-10": D("0.97"), "2025-11": D("1.28"), "2025-12": D("1.22")},
    "棉品服饰": {"2025-10": D("1.04"), "2025-11": D("1.42"), "2025-12": D("1.34")},
}
# V3 大促系数：双11/双12期间在V2季节因子上叠加；常规月系数=1.000。
V3_COEF = {
    "婴童洗护": {"2025-11": D("1.18"), "2025-12": D("1.12")},
    "喂养用品": {"2025-11": D("1.20"), "2025-12": D("1.14")},
    "益智玩具": {"2025-11": D("1.22"), "2025-12": D("1.16")},
    "寝居用品": {"2025-11": D("1.15"), "2025-12": D("1.10")},
    "出行用品": {"2025-11": D("1.12"), "2025-12": D("1.08")},
    "棉品服饰": {"2025-11": D("1.16"), "2025-12": D("1.11")},
}
MONTHS = [
    ("2025-10", "常规月", "无", "否", "纳入"),
    ("2025-11", "大促月", "双11(11-11~11-13)", "是", "剔除观察"),
    ("2025-12", "大促月", "双12(12-12~12-14)", "否", "纳入"),
]
INCLUDED_MONTHS = {0, 2}


def sku_base(cat, local):
    return int((D(CAT_BASE[cat]) * TIER_FACTOR[local]).quantize(Decimal("1"), rounding=ROUND_HALF_UP))


def sku_price(cat, local):
    return int((D(CAT_PRICE[cat]) * PRICE_FACTOR[local]).quantize(Decimal("1"), rounding=ROUND_HALF_UP))


def build_records():
    """生成 48×3 SKU月记录：实际销量与 V1/V2/V3 三版本预测（均为输入事实）。"""
    records = []
    for g in range(TOTAL_SKUS):
        cat_idx = g // 8
        local = g % 8
        cat = CATEGORIES[cat_idx]
        base = sku_base(cat, local)
        price = sku_price(cat, local)
        sf = D("0.92") + D((g * 7) % 13) / D(100)
        sku_id = f"SKU26-{g + 1:03d}"
        sku_name = SKU_NAMES[cat][local]
        for m, (ms, mtype, promo, switch, scope) in enumerate(MONTHS):
            na = D(((g * 5 + m * 11) % 9) - 4) / D(200)
            actual = int((D(base) * AF[cat][ms] * sf * (1 + na))
                         .quantize(Decimal("1"), rounding=ROUND_HALF_UP))
            fs = []
            for v in range(3):
                if v == 0:
                    ff = D("1.00")
                elif v == 1:
                    ff = FF2[cat][ms]
                else:
                    ff = FF2[cat][ms] * V3_COEF[cat].get(ms, D("1.0"))
                nf = D(((g * 3 + v * 7 + m * 13) % 11) - 5) / D(250)
                f = int((D(base) * ff * sf * (1 + nf))
                        .quantize(Decimal("1"), rounding=ROUND_HALF_UP))
                fs.append(f)
            records.append(dict(
                sku_id=sku_id, sku_name=sku_name, cat_idx=cat_idx, cat=cat, local=local,
                tier=TIER_NAME[local], base=base, price=price, gidx=g,
                month=ms, month_idx=m, month_type=mtype, promo=promo,
                switch=switch, scope=scope, actual=actual, f=fs,
            ))
    return records


records = build_records()
assert len(records) == TOTAL_SKUS * 3 == 144
assert all(r["actual"] > 0 for r in records)

# ============================================================
# 三、V3×益智玩具品类误差贡献度恰压线 20.000000%（整数误差工程）
#    口径：版本对比有效范围=纳入月(2025-10+2025-12)，贡献度=品类Σ|F-A|/版本Σ|F-A|。
#    做法：令益智玩具16条V3预测的|误差|合计恰为其余5品类合计的1/4 → 贡献度=1/5=0.2。
# ============================================================
TUNED_V = 2  # V3
TUNED_CAT = 2  # 益智玩具
scope_recs = [r for r in records if r["month_idx"] in INCLUDED_MONTHS]
tuned_recs = [r for r in scope_recs if r["cat_idx"] == TUNED_CAT]
other_recs = [r for r in scope_recs if r["cat_idx"] != TUNED_CAT]
assert len(tuned_recs) == 16 and len(other_recs) == 80


def abs_err(r, v):
    return abs(r["f"][v] - r["actual"])


others_err = sum(abs_err(r, TUNED_V) for r in other_recs)
# 把 others_err 调成 4 的倍数：方案A 把某条非目标品类记录的 V3 误差减小 r_needed
#（预测向实际挪动）；方案B 把误差增大 4-r_needed（预测远离实际）。
r_needed = others_err % 4
if r_needed:
    fixed = False
    for r in other_recs:
        f, a = r["f"][TUNED_V], r["actual"]
        diff = f - a
        if diff == 0:
            continue
        new_f = f - (1 if diff > 0 else -1) * r_needed
        if new_f <= 0:
            continue
        if abs(new_f - a) == abs(f - a) - r_needed:
            r["f"][TUNED_V] = new_f
            others_err -= r_needed
            fixed = True
            break
    if not fixed:
        step = 4 - r_needed
        for r in other_recs:
            f, a = r["f"][TUNED_V], r["actual"]
            diff = f - a
            new_f = (a + step) if diff == 0 else f + (1 if diff > 0 else -1) * step
            if new_f <= 0:
                continue
            if abs(new_f - a) == abs(f - a) + step:
                r["f"][TUNED_V] = new_f
                others_err += step
                fixed = True
                break
    assert fixed, "无法把 others_err 调成4的倍数"
assert others_err % 4 == 0, others_err
target_cat_err = others_err // 4

# 16 条记录误差按原误差权重比例分配（四舍五入），残差吸收到权重最大记录。
weights = []
for r in tuned_recs:
    a = r["actual"]
    orig = abs_err(r, TUNED_V)
    weights.append(max(orig, int((D(a) * D("0.10")).quantize(Decimal("1"), rounding=ROUND_HALF_UP))))
W = sum(weights)
es = [int((D(target_cat_err) * D(w) / D(W)).quantize(Decimal("1"), rounding=ROUND_HALF_UP))
      for w in weights]
diff_es = target_cat_err - sum(es)
max_i = max(range(len(es)), key=lambda i: weights[i])
es[max_i] += diff_es
assert es[max_i] >= 0
for r, e in zip(tuned_recs, es):
    assert e >= 0, (r["sku_id"], r["month"], e)
    a = r["actual"]
    assert D(e) / D(a) <= D("0.65"), (r["sku_id"], r["month"], e, a)
    orig_f = r["f"][TUNED_V]
    sign = 1 if orig_f >= a else -1
    new_f = a + sign * e
    if new_f <= 0:
        sign = -sign
        new_f = a + sign * e
    assert new_f > 0 and abs(new_f - a) == e, (r["sku_id"], r["month"], new_f, a, e)
    r["f"][TUNED_V] = new_f
assert sum(es) == target_cat_err

cat_err = sum(abs_err(r, TUNED_V) for r in tuned_recs)
tot_err = cat_err + sum(abs_err(r, TUNED_V) for r in other_recs)
assert cat_err == target_cat_err
assert tot_err == 5 * target_cat_err
TUNED_RATIO = D(cat_err) / D(tot_err)
assert q6(TUNED_RATIO) == Decimal("0.200000"), TUNED_RATIO
print(f"tuned: cat={CATEGORIES[TUNED_CAT]} V3 others_err={others_err} target={target_cat_err} "
      f"ratio={TUNED_RATIO}")

# ============================================================
# 四、指标计算助手（全部由台账实算，不硬编码）
# ============================================================
DET_SHEET = "SKU月度预测误差明细"
SUM_SHEET = "复盘结论总览"
CAT_SHEET = "品类分层归因"


def agg(version, month_idxs, cat_idx=None):
    """按版本×月份集合(可选品类)汇总：返回实算指标 dict。"""
    v = VERSIONS.index(version)
    recs = [r for r in records if r["month_idx"] in month_idxs
            and (cat_idx is None or r["cat_idx"] == cat_idx)]
    n = len(recs)
    sa = sum(r["actual"] for r in recs)
    s_abs = sum(abs_err(r, v) for r in recs)
    s_signed = sum(r["f"][v] - r["actual"] for r in recs)
    amt_abs = sum(abs_err(r, v) * r["price"] for r in recs)
    amt_net = sum((r["f"][v] - r["actual"]) * r["price"] for r in recs)
    sales = sum(r["actual"] * r["price"] for r in recs)
    return dict(
        n=n, actual=sa, abs_err=s_abs, signed=s_signed,
        mape=D(s_abs) / D(sa) if sa else D(0),
        bias=D(s_signed) / D(sa) if sa else D(0),
        amt_abs_wan=q2(D(amt_abs) / D(10000)),
        amt_net_wan=q2(D(amt_net) / D(10000)),
        sales_wan=q2(D(sales) / D(10000)),
        # 公式缓存用未舍入原值，保证分项和=合计的勾稽差恒为0
        amt_abs_raw=D(amt_abs) / D(10000),
        amt_net_raw=D(amt_net) / D(10000),
        sales_raw=D(sales) / D(10000),
    )


def cat_contrib(version):
    """版本×品类贡献度（纳入口径 Oct+Dec）。"""
    v = VERSIONS.index(version)
    total = sum(abs_err(r, v) for r in scope_recs)
    out = {}
    for ci in range(6):
        s = sum(abs_err(r, v) for r in scope_recs if r["cat_idx"] == ci)
        out[ci] = D(s) / D(total) if total else D(0)
    return out, total


# 全量指标
M = {}
for ver in VERSIONS:
    for label, midx in [("常规月", {0}), ("大促月", {2}), ("切换月观察", {1}), ("纳入合计", {0, 2})]:
        M[(ver, label)] = agg(ver, midx)
CONTRIB = {ver: cat_contrib(ver) for ver in VERSIONS}
CONTRIB_TOTAL = {ver: CONTRIB[ver][1] for ver in VERSIONS}
CAT_AGG = {}
for ver in VERSIONS:
    for ci in range(6):
        CAT_AGG[(ver, ci)] = agg(ver, {0, 2}, ci)

# 计数闭合
assert sum(1 for r in records if r["scope"] == "纳入") == 96
assert sum(1 for r in records if r["scope"] == "剔除观察") == 48
assert all(sum(1 for r in records if r["scope"] == "纳入" and r["cat_idx"] == ci) == 16 for ci in range(6))
for ver in VERSIONS:
    s = sum(CONTRIB[ver][0].values())
    assert abs(s - D(1)) < D("0.000001"), (ver, s)

# ============================================================
# 五、附件01 评估批次SKU主数据与版本台账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "SKU主数据"
sku_rows = []
for r in records:
    if r["month_idx"] == 0:
        sku_rows.append([r["sku_id"], r["cat"], r["sku_name"], r["tier"], r["base"], r["price"],
                         "2025-01-01", "在售"])
write_table(ws, 1,
            ["SKU编号", "品类", "商品名称", "需求层级", "基准月均销量件", "单价元", "首次在售日", "库存状态"],
            sku_rows,
            fmts={5: INT_FMT, 6: INT_FMT, 7: DATE_FMT},
            widths=[12, 12, 26, 10, 16, 10, 12, 10],
            title=f"{ENTITY} · 附件01 {QUARTER}评估批次SKU主数据（{TOTAL_SKUS}个）",
            notes=["口径：基准月均销量为常规月基线（件/月），单价为人民币元；48个SKU分属6个品类各8个。"
                   "本附件只提供评估对象与基数，不含预测误差结果。"])
ws2 = wb.create_sheet("模型版本台账")
ver_rows = [
    ["V1", "V1 基线模型", "3个月移动平均，无季节/大促修正", V1_FREEZE, "冻结基线·影子运行",
     "2025-07起停产，仅作对照预测", "不适用"],
    ["V2", "V2 季节修正模型", "V1+品类Q4季节因子", V2_LIVE, "现行生产版本",
     "2025-10订单周期生产预测", "2025-11起被V3叠加"],
    ["V3", "V3 大促系数模型", "V2+双11/双12大促系数", V3_RELEASE, "现行生产版本",
     "2025-11-10发布，双11起叠加、12月全量", "2025-12起全量生产"],
]
write_table(ws2, 1,
            ["版本号", "版本名称", "模型口径", "发布时间", "版本状态", "生产适用说明", "备注"],
            ver_rows, fmts={4: DATE_FMT}, widths=[8, 18, 40, 12, 16, 44, 24],
            title=f"{ENTITY} · 附件01 模型版本台账",
            notes=["口径：三版本在Q4对同一SKU月并行产出预测（影子并行机制），版本状态决定生产口径归属；"
                   "2025-11为版本切换月，生产预测由V2基线+V3大促系数叠加形成双口径。"])
ws3 = wb.create_sheet("评估批次节点")
node_rows = [
    ["V1基线冻结", V1_FREEZE, "需求预测组", "V1停止生产预测，转为影子对照"],
    ["V2季节修正上线", V2_LIVE, "需求预测组", "品类Q4季节因子上线"],
    ["V3大促系数发布", V3_RELEASE, "需求预测组", "双11前发布，双11起叠加大促系数"],
    ["双11大促", date(2025, 11, 11), "电商运营", "11-11~11-13全场大促，版本切换月"],
    ["双12大促", date(2025, 12, 12), "电商运营", "12-12~12-14年货大促"],
    ["数据冻结", DATA_FREEZE, "数据组", "Q4实际销量与三版本预测台账冻结"],
    ["季度复盘评审", REVIEW_DATE, "需求计划委员会", "误差复盘与参数调整评审"],
    ["参数生效", PARAM_EFFECTIVE, "需求预测组", "调整后参数纳入2026Q1预测周期"],
]
write_table(ws3, 1, ["节点", "日期", "责任角色", "说明"], node_rows,
            fmts={2: DATE_FMT}, widths=[18, 12, 18, 72],
            title=f"{ENTITY} · 附件01 评估批次节点")
wb.save(os.path.join(ATT, "附件01_评估批次SKU主数据与版本台账.xlsx"))
print("att01 done")

# ============================================================
# 六、附件02 模型版本参数台账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "V1基线参数"
v1_rows = [
    ["V1-WIN", "预测窗口", "3个月移动平均", "无", "月", "基线模型不感知季节与大促"],
    ["V1-SEA", "季节因子", "全部品类/月份=1.000", "1.000", "倍", "常年持平假设"],
    ["V1-PRO", "大促系数", "全部品类/促销=1.000", "1.000", "倍", "无大促修正"],
]
write_table(ws, 1, ["参数编号", "参数项", "口径说明", "当前值", "单位", "备注"], v1_rows,
            widths=[10, 12, 44, 12, 8, 40],
            title=f"{ENTITY} · 附件02 V1 基线模型参数（冻结）")
ws2 = wb.create_sheet("V2季节因子")
v2_rows = []
for cat in CATEGORIES:
    for ms in ["2025-10", "2025-11", "2025-12"]:
        v2_rows.append([cat, ms, "季节因子", float(FF2[cat][ms]), "倍",
                        "Q4季节抬升估计，不含大促脉冲"])
write_table(ws2, 1, ["品类", "月份", "参数项", "当前值", "单位", "备注"], v2_rows,
            fmts={4: "0.000"}, widths=[12, 10, 12, 10, 8, 40],
            title=f"{ENTITY} · 附件02 V2 季节修正因子（18条）")
ws3 = wb.create_sheet("V3大促系数")
v3_rows = []
for cat in CATEGORIES:
    for ms in ["2025-11", "2025-12"]:
        v3_rows.append([cat, ms, "大促系数", float(V3_COEF[cat][ms]), "倍",
                        "在V2季节因子上叠加；常规月系数=1.000"])
    v3_rows.append([cat, "2025-10", "大促系数", 1.0, "倍", "常规月不触发大促系数"])
write_table(ws3, 1, ["品类", "月份", "参数项", "当前值", "单位", "备注"], v3_rows,
            fmts={4: "0.000"}, widths=[12, 10, 12, 10, 8, 44],
            title=f"{ENTITY} · 附件02 V3 大促系数（18条，含常规月=1.000）")
wb.save(os.path.join(ATT, "附件02_模型版本参数台账.xlsx"))
print("att02 done")

# ============================================================
# 七、附件03 SKU月度预测与实际销量台账（仅输入，不含误差结果）
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "预测实际明细"
rows = []
for r in records:
    rows.append([r["sku_id"], r["cat"], r["month"], r["month_type"], r["promo"],
                 r["switch"], r["scope"], r["actual"], r["f"][0], r["f"][1], r["f"][2]])
write_table(ws, 1,
            ["SKU编号", "品类", "月份", "月份类型", "促销活动", "版本切换标记", "评估口径",
             "实际销量件", "V1预测件", "V2预测件", "V3预测件"],
            rows,
            fmts={8: INT_FMT, 9: INT_FMT, 10: INT_FMT, 11: INT_FMT},
            widths=[12, 12, 10, 10, 20, 12, 12, 12, 12, 12, 12],
            title=f"{ENTITY} · 附件03 {QUARTER} SKU月度预测与实际销量台账（{len(rows)}行）",
            notes=["口径：三版本对同一SKU月并行产出预测；2025-11为版本切换月（V2基线+V3大促系数叠加双口径），"
                   "评估口径=剔除观察；误差指标由交付物按附件05规则计算，本表不含误差结果。"])
wb.save(os.path.join(ATT, "附件03_SKU月度预测与实际销量台账.xlsx"))
print("att03 done")

# ============================================================
# 八、附件04 品类结构与大促日历
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "品类结构"
cat_rows = []
for ci, cat in enumerate(CATEGORIES):
    n = sum(1 for r in records if r["cat_idx"] == ci and r["month_idx"] == 0)
    cat_rows.append([cat, n, CAT_FEATURE[cat]])
write_table(ws, 1, ["品类", "SKU数", "Q4需求特征"], cat_rows,
            fmts={2: INT_FMT}, widths=[12, 10, 80],
            title=f"{ENTITY} · 附件04 品类结构（6品类×8SKU）")
ws2 = wb.create_sheet("大促日历")
promo_rows = [
    ["2025-10", "常规月", "无", "Q4季节抬升期，V2季节因子适用"],
    ["2025-11", "大促月", "双11(11-11~11-13)", "版本切换月：V2基线+V3大促系数叠加双口径，剔除出版本对比"],
    ["2025-12", "大促月", "双12(12-12~12-14)", "V3全量生产首个完整大促月"],
]
write_table(ws2, 1, ["月份", "月份类型", "促销活动", "口径说明"], promo_rows,
            widths=[10, 10, 26, 72],
            title=f"{ENTITY} · 附件04 Q4月份类型与大促日历")
ws3 = wb.create_sheet("术语口径")
term_rows = [
    ["SKU月", "一个SKU在一个自然月的预测-实际配对，是最小评估单元"],
    ["纳入口径", "2025-10与2025-12两个有效评估月，合计96个SKU月"],
    ["剔除观察", "2025-11版本切换月48个SKU月，仅观察不参与版本对比"],
    ["加权MAPE", "Σ|预测-实际| ÷ Σ实际（SKU月加权口径）"],
    ["Bias", "Σ(预测-实际) ÷ Σ实际，正值=系统性高估，负值=系统性低估"],
    ["品类贡献度", "该品类Σ|预测-实际| ÷ 该版本纳入口径Σ|预测-实际|"],
]
write_table(ws3, 1, ["术语", "定义"], term_rows, widths=[14, 96],
            title=f"{ENTITY} · 附件04 术语口径")
wb.save(os.path.join(ATT, "附件04_品类结构与大促日历.xlsx"))
print("att04 done")

# ============================================================
# 九、附件05 误差指标与评估规则矩阵
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "指标口径"
metric_rows = [
    ["SKU月误差率", "|预测-实际| ÷ 实际", "比例", "逐SKU月计算，实际销量均大于0"],
    ["加权MAPE", "Σ|预测-实际| ÷ Σ实际", "比例", "版本×评估范围汇总，分子分母同范围"],
    ["Bias", "Σ(预测-实际) ÷ Σ实际", "比例", "正值高估、负值低估，方向不抵销绝对值"],
    ["品类贡献度", "品类Σ|预测-实际| ÷ 版本Σ|预测-实际|", "比例", "纳入口径(10月+12月)，6品类合计=1"],
    ["金额绝对误差", "Σ|预测-实际|×单价 ÷ 10000", "万元", "2位小数，分品类合计=版本合计"],
    ["金额净误差", "Σ(预测-实际)×单价 ÷ 10000", "万元", "2位小数，正负方向保留"],
]
write_table(ws, 1, ["指标", "计算口径", "单位", "说明"], metric_rows,
            widths=[16, 52, 10, 60],
            title=f"{ENTITY} · 附件05 误差指标口径")
ws2 = wb.create_sheet("评估规则")
rule_rows = [
    ["R1-版本切换月剔除", "2025-11为版本切换月：当月生产预测由V2基线+V3大促系数叠加形成双口径，"
     "整体剔除出版本对比，仅作观察；不得将11月误差计入V2或V3任一版本"],
    ["R2-分离评估", "版本误差指标必须按月份类型分开报告：常规月(2025-10)与大促月(2025-12)"
     "分列，禁止合并计算版本级MAPE/Bias用于判定"],
    ["R3-品类贡献度归因", "单品类贡献度≥20%触发专项归因；恰好达到20.000000%即触发（压线即归因）"],
    ["R4-大促月失效预警", "任一版本大促月加权MAPE>25%触发大促专用模型/系数复核"],
    ["R5-常规月复核", "任一版本常规月加权MAPE>8%触发季节因子复核"],
    ["R6-SKU人工复核", "SKU月误差率>30%触发人工预测复核或SKU级修正"],
    ["R7-金额勾稽", "分品类金额误差合计必须等于版本合计，勾稽差=0.00万元"],
    ["R8-计数闭合", "SKU月总数144=纳入96+剔除观察48；每版本有效评估SKU月=96；"
     "6品类贡献度合计=1"],
]
write_table(ws2, 1, ["规则编号", "规则内容"], rule_rows,
            widths=[20, 120], title=f"{ENTITY} · 附件05 评估规则矩阵")
ws3 = wb.create_sheet("边界判例类型")
case_rows = [
    ["版本切换月双口径剔除", "2025-11生产预测双口径混合，误差不可归因到单一版本→整体剔除"],
    ["品类误差贡献度压线", "贡献度恰达20.000000%阈值→达到即触发专项归因，不得四舍五入豁免"],
    ["大促月vs常规月分离", "常规月与大促月需求结构不同，合并会掩盖大促月失效→必须分列判定"],
    ["版本演进对比", "同一SKU月三版本并行预测，版本优劣按同实际销量对比，不跨期比较"],
]
write_table(ws3, 1, ["判例类型", "判定口径"], case_rows,
            widths=[24, 110], title=f"{ENTITY} · 附件05 边界判例类型")
wb.save(os.path.join(ATT, "附件05_误差指标与评估规则矩阵.xlsx"))
print("att05 done")

# ============================================================
# 十、交付物：2025Q4 需求预测误差季度复盘报告（真实公式+缓存）
# ============================================================
FORMULA_CACHE.clear()
wb = openpyxl.Workbook()
ws_sum = wb.active
ws_sum.title = SUM_SHEET
ws_det = wb.create_sheet(DET_SHEET)
ws_cat = wb.create_sheet(CAT_SHEET)
ws_sw = wb.create_sheet("版本切换月观察")
ws_case = wb.create_sheet("边界与判例库")
ws_param = wb.create_sheet("下季度参数调整清单")
ws_report = wb.create_sheet("复盘报告与后续动作")

DET_FIRST = 4
DET_LAST = DET_FIRST + len(records) - 1  # 147
DET = f"'{DET_SHEET}'"

# ---- Sheet2 SKU月度预测误差明细 ----
det_header = ["SKU编号", "品类", "月份", "月份类型", "促销活动", "版本切换标记", "评估口径",
              "单价元", "实际销量", "实际销售额元",
              "V1预测", "V1绝对误差", "V1有符号误差", "V1误差率", "V1带偏差",
              "V2预测", "V2绝对误差", "V2有符号误差", "V2误差率", "V2带偏差",
              "V3预测", "V3绝对误差", "V3有符号误差", "V3误差率", "V3带偏差"]
for ccol, h in enumerate(det_header, 1):
    put(ws_det, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_det.cell(row=1, column=1, value=f"{ENTITY} · {QUARTER} SKU月度预测误差明细（{len(records)}行）").font = TITLE_FONT
ws_det.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(det_header))
for i, r in enumerate(records, DET_FIRST):
    vals = [
        r["sku_id"], r["cat"], r["month"], r["month_type"], r["promo"], r["switch"], r["scope"],
        r["price"], r["actual"], (f"=I{i}*H{i}", r["actual"] * r["price"]),
        r["f"][0], (f"=ABS(K{i}-I{i})", abs_err(r, 0)), (f"=K{i}-I{i}", r["f"][0] - r["actual"]),
        (f"=L{i}/I{i}", pct6_ratio(abs_err(r, 0), r["actual"])), (f"=M{i}/I{i}", pct6_ratio(r["f"][0] - r["actual"], r["actual"])),
        r["f"][1], (f"=ABS(P{i}-I{i})", abs_err(r, 1)), (f"=P{i}-I{i}", r["f"][1] - r["actual"]),
        (f"=Q{i}/I{i}", pct6_ratio(abs_err(r, 1), r["actual"])), (f"=R{i}/I{i}", pct6_ratio(r["f"][1] - r["actual"], r["actual"])),
        r["f"][2], (f"=ABS(U{i}-I{i})", abs_err(r, 2)), (f"=U{i}-I{i}", r["f"][2] - r["actual"]),
        (f"=V{i}/I{i}", pct6_ratio(abs_err(r, 2), r["actual"])), (f"=W{i}/I{i}", pct6_ratio(r["f"][2] - r["actual"], r["actual"])),
    ]
    for col, val in enumerate(vals, 1):
        fmt = None
        if col in {8, 9, 10, 11, 12, 13, 16, 17, 18, 21, 22, 23}:
            fmt = INT_FMT
        elif col in {14, 15, 19, 20, 24, 25}:
            fmt = PCT6_FMT
        put(ws_det, i, col, val, fmt=fmt)
autowidth(ws_det, [12, 12, 10, 10, 20, 12, 12, 10, 12, 14,
                   12, 12, 12, 10, 10, 12, 12, 12, 10, 10,
                   12, 12, 12, 10, 10])
wrap_all(ws_det)

# ---- Sheet1 复盘结论总览 ----
ws = ws_sum
ws.cell(row=1, column=1, value=f"{ENTITY} · {QUARTER} 需求预测误差季度复盘结论总览").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=12)
matrix_header = ["版本", "月份类型", "月份", "SKU月数", "Σ实际销量件", "Σ实际销售额万元",
                 "Σ绝对误差件", "加权MAPE", "Bias", "金额绝对误差万元", "金额净误差万元", "判定备注"]
for ccol, h in enumerate(matrix_header, 1):
    put(ws, 3, ccol, h, bold=True, fill=HDR_FILL)
ws.row_dimensions[3].height = 30

# 每版本 abs/signed 列：V1=L/M, V2=Q/R, V3=V/W
VCOL = {"V1": ("L", "M"), "V2": ("Q", "R"), "V3": ("V", "W")}
MTAG = {"常规月": ("2025-10", "常规月评估"), "大促月": ("2025-12", "大促月评估")}
matrix_rows = []
for ver in VERSIONS:
    for mtype in ["常规月", "大促月"]:
        month, tag = MTAG[mtype]
        a = M[(ver, mtype)]
        matrix_rows.append((ver, mtype, month, a))

verdict_text = {}
for ver in VERSIONS:
    reg = M[(ver, "常规月")]
    pro = M[(ver, "大促月")]
    if pro["mape"] > D("0.25"):
        verdict_text[(ver, "大促月")] = "大促月MAPE超25%阈值·触发大促专用模型复核"
    elif pro["mape"] < D("0.08"):
        verdict_text[(ver, "大促月")] = "大促月误差可控·建议维持并沉淀系数"
    else:
        verdict_text[(ver, "大促月")] = "大促月误差中等·列入下季参数复核"
    if reg["mape"] > D("0.08"):
        verdict_text[(ver, "常规月")] = "常规月MAPE超8%·触发季节因子复核"
    else:
        verdict_text[(ver, "常规月")] = "常规月误差达标"

r = 4
matrix_cells = {}
for ver, mtype, month, a in matrix_rows:
    acol, scol = VCOL[ver]
    vals = [
        VERSION_NAMES[ver], mtype, month,
        (f"=COUNTIFS({DET}!$C${DET_FIRST}:$C${DET_LAST},\"{month}\")", a["n"]),
        (f"=SUMIFS({DET}!$I${DET_FIRST}:$I${DET_LAST},{DET}!$C${DET_FIRST}:$C${DET_LAST},\"{month}\")", a["actual"]),
        (f"=SUMIFS({DET}!$J${DET_FIRST}:$J${DET_LAST},{DET}!$C${DET_FIRST}:$C${DET_LAST},\"{month}\")/10000", a["sales_raw"]),
        (f"=SUMIFS({DET}!${acol}${DET_FIRST}:${acol}${DET_LAST},{DET}!$C${DET_FIRST}:$C${DET_LAST},\"{month}\")", a["abs_err"]),
        (f"=G{r}/E{r}", pct6_ratio(a["abs_err"], a["actual"])),
        (f"=SUMIFS({DET}!${scol}${DET_FIRST}:${scol}${DET_LAST},{DET}!$C${DET_FIRST}:$C${DET_LAST},\"{month}\")/E{r}", pct6_ratio(a["signed"], a["actual"])),
        (f"=SUMPRODUCT(({DET}!$C${DET_FIRST}:$C${DET_LAST}=\"{month}\")*{DET}!${acol}${DET_FIRST}:${acol}${DET_LAST}*{DET}!$H${DET_FIRST}:$H${DET_LAST})/10000", a["amt_abs_raw"]),
        (f"=SUMPRODUCT(({DET}!$C${DET_FIRST}:$C${DET_LAST}=\"{month}\")*{DET}!${scol}${DET_FIRST}:${scol}${DET_LAST}*{DET}!$H${DET_FIRST}:$H${DET_LAST})/10000", a["amt_net_raw"]),
        verdict_text[(ver, mtype)],
    ]
    for col, val in enumerate(vals, 1):
        fmt = None
        if col in {4, 5, 7}:
            fmt = INT_FMT
        elif col in {6, 10, 11}:
            fmt = NUM2_FMT
        elif col in {8, 9}:
            fmt = PCT6_FMT
        put(ws, r, col, val, fmt=fmt)
    matrix_cells[(ver, mtype)] = r
    r += 1

# 口径勾稽与计数闭合块
r += 1
closure_header = ["校验项", "数值", "单位", "口径"]
for ccol, h in enumerate(closure_header, 1):
    put(ws, r, ccol, h, bold=True, fill=HDR_FILL)
r += 1
total_rows = sum(1 for x in records)
included_n = sum(1 for x in records if x["scope"] == "纳入")
excluded_n = sum(1 for x in records if x["scope"] == "剔除观察")
closure_start = r
closure_items = [
    ("SKU月总数", (f"=COUNTA({DET}!$A${DET_FIRST}:$A${DET_LAST})", total_rows), "行",
     "SKU×月份最小评估单元"),
    ("纳入SKU月", (f"=COUNTIF({DET}!$G${DET_FIRST}:$G${DET_LAST},\"纳入\")", included_n), "行",
     "2025-10+2025-12有效评估月"),
    ("剔除观察SKU月", (f"=COUNTIF({DET}!$G${DET_FIRST}:$G${DET_LAST},\"剔除观察\")", excluded_n), "行",
     "2025-11版本切换月双口径"),
    ("计数闭合", (f"=IF(B{closure_start}=B{closure_start+1}+B{closure_start+2},\"闭合\",\"不闭合\")", "闭合"), "校验",
     "总数=纳入+剔除"),
]
# 各版本有效评估SKU月（同范围96）
closure_items.append(("各版本有效评估SKU月", (f"=COUNTIF({DET}!$G${DET_FIRST}:$G${DET_LAST},\"纳入\")", included_n), "行/版本",
                      "三版本同范围对比"))
# 口径勾稽：每版本 纳入合计 = 常规月+大促月（绝对误差与金额）
for ver in VERSIONS:
    acol, scol = VCOL[ver]
    inc_abs = sum(abs_err(x, VERSIONS.index(ver)) for x in scope_recs)
    oct_abs = M[(ver, "常规月")]["abs_err"]
    dec_abs = M[(ver, "大促月")]["abs_err"]
    inc_amt = sum(abs_err(x, VERSIONS.index(ver)) * x["price"] for x in scope_recs) / D(10000)
    oct_amt = M[(ver, "常规月")]["amt_abs_raw"]
    dec_amt = M[(ver, "大促月")]["amt_abs_raw"]
    rr = matrix_cells[(ver, "常规月")]
    rd = matrix_cells[(ver, "大促月")]
    vi = VERSIONS.index(ver)
    qty_total_row = closure_start + 5 + vi * 4   # 纳入口径绝对误差合计行
    amt_total_row = closure_start + 7 + vi * 4   # 纳入口径金额误差合计行
    closure_items.append((f"{VERSION_NAMES[ver]}纳入口径绝对误差合计",
                          (f"=SUMIFS({DET}!${acol}${DET_FIRST}:${acol}${DET_LAST},{DET}!$G${DET_FIRST}:$G${DET_LAST},\"纳入\")", inc_abs), "件",
                          "Oct+Dec纳入范围"))
    closure_items.append((f"{VERSION_NAMES[ver]}两月分项和勾稽差",
                          (f"=G{rr}+G{rd}-B{qty_total_row}", D(inc_abs) - (oct_abs + dec_abs)), "件",
                          "常规月+大促月-纳入合计，应为0"))
    closure_items.append((f"{VERSION_NAMES[ver]}纳入口径金额误差合计",
                          (f"=SUMPRODUCT(({DET}!$G${DET_FIRST}:$G${DET_LAST}=\"纳入\")*{DET}!${acol}${DET_FIRST}:${acol}${DET_LAST}*{DET}!$H${DET_FIRST}:$H${DET_LAST})/10000", inc_amt), "万元",
                          "Oct+Dec纳入范围"))
    closure_items.append((f"{VERSION_NAMES[ver]}金额勾稽差",
                          (f"=J{rr}+J{rd}-B{amt_total_row}", oct_amt + dec_amt - inc_amt), "万元",
                          "常规月+大促月-纳入合计，应为0.00"))
# COUNTIFS 复核差
closure_items.append(("COUNTIFS复核差",
                      (f"=B{closure_start}-B{closure_start+1}-B{closure_start+2}", total_rows - included_n - excluded_n), "行",
                      "逐项COUNTIFS复算，应为0"))
for name, val, unit, note in closure_items:
    fmt = None
    if isinstance(val, tuple) and isinstance(val[1], int):
        fmt = INT_FMT
    elif isinstance(val, tuple) and isinstance(val[1], Decimal):
        fmt = NUM2_FMT
    put(ws, r, 1, name)
    put(ws, r, 2, val, fmt=fmt)
    put(ws, r, 3, unit)
    put(ws, r, 4, note)
    r += 1
# 记录闭合块行号供语义校验
closure_block = {"start": closure_start, "count": len(closure_items)}

# ---- Sheet3 品类分层归因 ----
ws = ws_cat
ws.cell(row=1, column=1, value=f"{ENTITY} · {QUARTER} 版本×品类误差分层归因（纳入口径）").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=9)
cat_header = ["品类", "SKU月数", "Σ实际销量件", "Σ绝对误差件", "品类贡献度", "加权MAPE", "Bias",
              "金额绝对误差万元", "归因判定"]
for ccol, h in enumerate(cat_header, 1):
    put(ws, 3, ccol, h, bold=True, fill=HDR_FILL)
ws.row_dimensions[3].height = 30

cat_sheet_cells = {}  # (ver, ci or 'sub') -> row
ver_block_start = {}
for bi, ver in enumerate(VERSIONS):
    acol, scol = VCOL[ver]
    start = 4 + bi * 9
    ver_block_start[ver] = start
    for ci, cat in enumerate(CATEGORIES):
        rr = start + ci
        agg_ci = CAT_AGG[(ver, ci)]
        sub_abs = CONTRIB_TOTAL[ver]
        sub_actual = M[(ver, "纳入合计")]["actual"]
        vals = [
            cat,
            (f"=COUNTIFS({DET}!$B${DET_FIRST}:$B${DET_LAST},A{rr},{DET}!$G${DET_FIRST}:$G${DET_LAST},\"纳入\")", agg_ci["n"]),
            (f"=SUMIFS({DET}!$I${DET_FIRST}:$I${DET_LAST},{DET}!$B${DET_FIRST}:$B${DET_LAST},A{rr},{DET}!$G${DET_FIRST}:$G${DET_LAST},\"纳入\")", agg_ci["actual"]),
            (f"=SUMIFS({DET}!${acol}${DET_FIRST}:${acol}${DET_LAST},{DET}!$B${DET_FIRST}:$B${DET_LAST},A{rr},{DET}!$G${DET_FIRST}:$G${DET_LAST},\"纳入\")", agg_ci["abs_err"]),
            (f"=D{rr}/D{start + 6}", CONTRIB[ver][0][ci]),
            (f"=D{rr}/C{rr}", pct6_ratio(agg_ci["abs_err"], agg_ci["actual"])),
            (f"=SUMIFS({DET}!${scol}${DET_FIRST}:${scol}${DET_LAST},{DET}!$B${DET_FIRST}:$B${DET_LAST},A{rr},{DET}!$G${DET_FIRST}:$G${DET_LAST},\"纳入\")/C{rr}", pct6_ratio(agg_ci["signed"], agg_ci["actual"])),
            (f"=SUMPRODUCT(({DET}!$B${DET_FIRST}:$B${DET_LAST}=A{rr})*({DET}!$G${DET_FIRST}:$G${DET_LAST}=\"纳入\")*{DET}!${acol}${DET_FIRST}:${acol}${DET_LAST}*{DET}!$H${DET_FIRST}:$H${DET_LAST})/10000", agg_ci["amt_abs_raw"]),
            (f"=IF(E{rr}>={CONTRIB_THRESHOLD},\"专项归因\",\"—\")", "专项归因" if CONTRIB[ver][0][ci] >= CONTRIB_THRESHOLD else "—"),
        ]
        for col, val in enumerate(vals, 1):
            fmt = None
            if col in {2, 3, 4}:
                fmt = INT_FMT
            elif col == 5 or col in {6, 7}:
                fmt = PCT6_FMT
            elif col == 8:
                fmt = NUM2_FMT
            put(ws, rr, col, val, fmt=fmt)
        cat_sheet_cells[(ver, ci)] = rr
    # 小计行
    sub = start + 6
    agg_sub = M[(ver, "纳入合计")]
    sub_vals = [
        f"{VERSION_NAMES[ver]}小计",
        (f"=SUM(B{start}:B{sub - 1})", agg_sub["n"]),
        (f"=SUM(C{start}:C{sub - 1})", agg_sub["actual"]),
        (f"=SUM(D{start}:D{sub - 1})", agg_sub["abs_err"]),
        (f"=SUM(E{start}:E{sub - 1})", float(sum(CONTRIB[ver][0].values()))),
        (f"=D{sub}/C{sub}", pct6_ratio(agg_sub["abs_err"], agg_sub["actual"])),
        (f"=SUMIFS({DET}!${scol}${DET_FIRST}:${scol}${DET_LAST},{DET}!$G${DET_FIRST}:$G${DET_LAST},\"纳入\")/C{sub}", pct6_ratio(agg_sub["signed"], agg_sub["actual"])),
        (f"=SUM(H{start}:H{sub - 1})", agg_sub["amt_abs_raw"]),
        "合计",
    ]
    for col, val in enumerate(sub_vals, 1):
        fmt = None
        if col in {2, 3, 4}:
            fmt = INT_FMT
        elif col in {5, 6, 7}:
            fmt = PCT6_FMT
        elif col == 8:
            fmt = NUM2_FMT
        put(ws, sub, col, val, fmt=fmt, bold=True)
    cat_sheet_cells[(ver, "sub")] = sub

# 闭合校验区
r = 4 + 3 * 9 + 1  # 32
check_header = ["校验项", "数值", "单位", "口径"]
for ccol, h in enumerate(check_header, 1):
    put(ws, r, ccol, h, bold=True, fill=HDR_FILL)
r += 1
for ver in VERSIONS:
    start = ver_block_start[ver]
    sub = cat_sheet_cells[(ver, "sub")]
    s = sum(CONTRIB[ver][0].values())
    put(ws, r, 1, f"{VERSION_NAMES[ver]}贡献度闭合")
    put(ws, r, 2, (f"=IF(ABS(E{start}+E{start+1}+E{start+2}+E{start+3}+E{start+4}+E{start+5}-1)<0.000001,\"闭合\",\"不闭合\")", "闭合" if abs(s - D(1)) < D("0.000001") else "不闭合"))
    put(ws, r, 3, "校验")
    put(ws, r, 4, "6品类贡献度合计=1")
    r += 1
    put(ws, r, 1, f"{VERSION_NAMES[ver]}金额勾稽差")
    put(ws, r, 2, (f"=H{sub}-'复盘结论总览'!B{closure_block['start'] + 7 + VERSIONS.index(ver) * 4}", M[(ver, "纳入合计")]["amt_abs_raw"] - M[(ver, "纳入合计")]["amt_abs_raw"]))
    put(ws, r, 3, "万元")
    put(ws, r, 4, "品类分层小计-总览纳入口径合计，应为0.00")
    r += 1
autowidth(ws_cat, [14, 10, 14, 14, 12, 10, 10, 16, 12])
wrap_all(ws_cat)

# ---- Sheet4 版本切换月观察 ----
ws = ws_sw
ws.cell(row=1, column=1, value=f"{ENTITY} · {QUARTER} 版本切换月（2025-11）双口径观察").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=9)
sw_header = ["版本", "月份", "SKU月数", "Σ实际销量件", "Σ绝对误差件", "加权MAPE", "Bias",
             "金额绝对误差万元", "口径标记"]
for ccol, h in enumerate(sw_header, 1):
    put(ws, 3, ccol, h, bold=True, fill=HDR_FILL)
for i, ver in enumerate(VERSIONS):
    rr = 4 + i
    acol, scol = VCOL[ver]
    a = M[(ver, "切换月观察")]
    vals = [
        VERSION_NAMES[ver], SWITCH_MONTH,
        (f"=COUNTIFS({DET}!$C${DET_FIRST}:$C${DET_LAST},\"{SWITCH_MONTH}\")", a["n"]),
        (f"=SUMIFS({DET}!$I${DET_FIRST}:$I${DET_LAST},{DET}!$C${DET_FIRST}:$C${DET_LAST},\"{SWITCH_MONTH}\")", a["actual"]),
        (f"=SUMIFS({DET}!${acol}${DET_FIRST}:${acol}${DET_LAST},{DET}!$C${DET_FIRST}:$C${DET_LAST},\"{SWITCH_MONTH}\")", a["abs_err"]),
        (f"=E{rr}/D{rr}", pct6_ratio(a["abs_err"], a["actual"])),
        (f"=SUMIFS({DET}!${scol}${DET_FIRST}:${scol}${DET_LAST},{DET}!$C${DET_FIRST}:$C${DET_LAST},\"{SWITCH_MONTH}\")/D{rr}", pct6_ratio(a["signed"], a["actual"])),
        (f"=SUMPRODUCT(({DET}!$C${DET_FIRST}:$C${DET_LAST}=\"{SWITCH_MONTH}\")*{DET}!${acol}${DET_FIRST}:${acol}${DET_LAST}*{DET}!$H${DET_FIRST}:$H${DET_LAST})/10000", a["amt_abs_raw"]),
        "剔除·双口径不参与判定",
    ]
    for col, val in enumerate(vals, 1):
        fmt = None
        if col in {3, 4, 5}:
            fmt = INT_FMT
        elif col == 8:
            fmt = NUM2_FMT
        elif col in {6, 7}:
            fmt = PCT6_FMT
        put(ws, rr, col, val, fmt=fmt)
# 双口径说明与合并反例
r = 9
notes_sw = [
    "双口径说明：2025-11-10 V3大促系数发布，双11(11-11~11-13)起生产预测由V2季节基线+V3大促系数叠加形成，"
    "当月误差无法归因到单一版本。按附件05-R1，2025-11整体剔除出版本对比，仅作观察。",
    "分离评估要求（附件05-R2）：版本误差指标必须按月份类型分列——常规月(2025-10)与大促月(2025-12)分开判定，"
    "禁止合并计算版本级MAPE/Bias用于版本优劣判定。",
]
for n in notes_sw:
    ws.cell(row=r, column=1, value=n).font = NOTE_FONT
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=9)
    r += 1
# 合并口径反例（实算值写入说明文字，不作为判定指标）
pooled = {ver: agg(ver, {0, 1, 2}) for ver in VERSIONS}
memo = (f"合并口径反例（仅说明·禁止用于判定）：若把2025-10~12三个月合并计算，"
        f"V1加权MAPE={q6(pooled['V1']['mape']):.6f}、V2={q6(pooled['V2']['mape']):.6f}、"
        f"V3={q6(pooled['V3']['mape']):.6f}；其中V1大促月绝对误差占其三月合计"
        f"{q6(D(M[('V1','大促月')]['abs_err'])/D(pooled['V1']['abs_err'])):.6f}，"
        f"合并会把V1大促月失效均摊到常规月，掩盖版本缺陷。"
        f"正确口径下V1常规月MAPE={q6(M[('V1','常规月')]['mape']):.6f}、"
        f"大促月MAPE={q6(M[('V1','大促月')]['mape']):.6f}，必须分列判定。")
ws.cell(row=r, column=1, value=memo).font = NOTE_FONT
ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=9)
ws.row_dimensions[r].height = 60
r += 2
# 切换月观察补充：剔除原因量化
sup_rows = [
    ["剔除SKU月数", 48, "行", "2025-11全部SKU月"],
    ["纳入SKU月数", 96, "行", "2025-10+2025-12"],
    ["剔除占比", pct6_ratio(48, 144), "比例", "48/144"],
]
for name, val, unit, note in sup_rows:
    put(ws, r, 1, name)
    put(ws, r, 2, val, fmt=PCT6_FMT if name == "剔除占比" else INT_FMT)
    put(ws, r, 3, unit)
    put(ws, r, 4, note)
    r += 1
autowidth(ws_sw, [18, 10, 10, 14, 14, 10, 10, 16, 26])
wrap_all(ws_sw)

# ---- Sheet5 边界与判例库 ----
ws = ws_case
ws.cell(row=1, column=1, value=f"{ENTITY} · {QUARTER} 边界与判例库").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=8)
case_header = ["判例编号", "判例类型", "对象", "版本/范围", "关键指标", "阈值/规则", "判定结论", "处置建议"]
for ccol, h in enumerate(case_header, 1):
    put(ws, 3, ccol, h, bold=True, fill=HDR_FILL)
ws.row_dimensions[3].height = 30

# 计算判例素材
# CASE-06: 全版本全范围最大 SKU月误差率（纳入口径）
best_rate = None
for r in scope_recs:
    for v in range(3):
        rate = D(abs_err(r, v)) / D(r["actual"])
        if best_rate is None or rate > best_rate[0]:
            best_rate = (rate, r, v)
rate_max, rate_rec, rate_v = best_rate
# CASE-07: 正向bias最大（高估）品类×版本×月份类型
max_pos = None
for ver in VERSIONS:
    for mtype in ["常规月", "大促月"]:
        a = M[(ver, mtype)]
        if a["bias"] > 0 and (max_pos is None or a["bias"] > max_pos[0]):
            max_pos = (a["bias"], ver, mtype)
# CASE-10: V3大促月最差品类（金额净误差绝对值最大）
worst_amt = None
for ci in range(6):
    a = CAT_AGG[("V3", ci)]
    if worst_amt is None or abs(a["amt_net_wan"]) > abs(worst_amt[1]["amt_net_wan"]):
        worst_amt = (ci, a)
worst_ci, worst_a = worst_amt
# CASE-09: V3大促月Bias最负品类
worst_bias = min(range(6), key=lambda ci: CAT_AGG[("V3", ci)]["bias"])
# SKU级: V3大促月金额净误差绝对值Top3
top_sku = sorted(
    [r for r in scope_recs if r["month_idx"] == 2],
    key=lambda r: -abs((r["f"][2] - r["actual"]) * r["price"]))[:3]

case_rows_data = [
    ["CASE-01", "版本切换月双口径剔除", "2025-11全量SKU月", "全部版本",
     f"剔除SKU月48、纳入96；切换月V3叠加后MAPE见观察表",
     "附件05-R1：双口径月整体剔除，不得计入V2或V3",
     "2025-11不参与任何版本级MAPE/Bias判定", "版本对比仅用2025-10+2025-12纳入口径"],
    ["CASE-02", "品类误差贡献度恰压线", f"V3×{CATEGORIES[TUNED_CAT]}", "V3·纳入口径",
     f"贡献度={q6(CONTRIB['V3'][0][TUNED_CAT]):.6f}（占比20.000000%）",
     "附件05-R3：贡献度≥20%触发专项归因，压线即归因",
     "恰达阈值→触发专项归因，不得四舍五入豁免", "对益智玩具做V3大促系数专项复核"],
    ["CASE-03", "大促月vs常规月分离评估", "V1基线模型", "V1·常规月vs大促月",
     f"常规月MAPE={q6(M[('V1','常规月')]['mape']):.6f}，大促月MAPE={q6(M[('V1','大促月')]['mape']):.6f}，"
     f"合并口径={q6(pooled['V1']['mape']):.6f}",
     "附件05-R2：月份类型必须分列，禁止合并判定",
     "合并会掩盖大促月失效→必须分列", "版本判定只看分列指标"],
    ["CASE-04", "大促月失效预警", "V1基线模型", "V1·大促月(2025-12)",
     f"大促月加权MAPE={q6(M[('V1','大促月')]['mape']):.6f}，Bias={q6(M[('V1','大促月')]['bias']):.6f}",
     "附件05-R4：大促月MAPE>25%触发专用模型复核",
     "V1大促月严重低估→触发复核", "V1保持冻结，不再投入生产"],
    ["CASE-05", "版本演进改善判例", "V2→V3大促月", "V2 vs V3·2025-12",
     f"V2大促月MAPE={q6(M[('V2','大促月')]['mape']):.6f}→V3={q6(M[('V3','大促月')]['mape']):.6f}，"
     f"改善{q6((M[('V2','大促月')]['mape']-M[('V3','大促月')]['mape'])*100):.2f}个百分点",
     "同SKU月同实际销量对比版本优劣",
     "V3大促系数显著降低大促月误差", "V3大促系数转正并按品类微调"],
    ["CASE-06", "SKU月高误差判例", f"{rate_rec['sku_id']}({rate_rec['cat']})", f"{VERSIONS[rate_v]}·{rate_rec['month']}",
     f"SKU月误差率={q6(rate_max):.6f}，预测{rate_rec['f'][rate_v]}件 vs 实际{rate_rec['actual']}件",
     "附件05-R6：SKU月误差率>30%触发人工复核",
     "单SKU月误差超阈值→列入人工复核", "该SKU纳入下季人工预测/修正系数清单"],
    ["CASE-07", "Bias方向判例", "版本×月份类型扫描", "全部版本·纳入口径",
     (f"最大正向Bias={q6(max_pos[0]):.6f}（{VERSION_NAMES[max_pos[1]]}·{max_pos[2]}）；"
      f"V1大促月Bias={q6(M[('V1','大促月')]['bias']):.6f}系统性低估"),
     "Bias符号区分高估/低估，方向不抵销",
     "V1大促月系统性低估、个别版本月份高估并存", "分版本分月份校准系数方向"],
    ["CASE-08", "大促系数常规月中性", "V3 vs V2", "常规月(2025-10)",
     f"V3常规月MAPE={q6(M[('V3','常规月')]['mape']):.6f} vs V2={q6(M[('V2','常规月')]['mape']):.6f}",
     "大促系数在常规月=1.000不应产生额外误差",
     "V3常规月与V2基本持平→系数中性", "大促系数仅在大促月激活，常规月无副作用"],
    ["CASE-09", "品类级Bias最差判例", f"V3×{CATEGORIES[worst_bias]}", "V3·纳入口径",
     f"该品类Bias={q6(CAT_AGG[('V3',worst_bias)]['bias']):.6f}（纳入口径）",
     "品类Bias持续负值→大促系数偏低",
     "系数需上调", "列入V3大促系数调整清单"],
    ["CASE-10", "量误差与金额误差口径差异", f"V3×{CATEGORIES[worst_ci]}", "V3·纳入口径",
     f"该品类金额净误差={worst_a['amt_net_wan']}万元（绝对值最大）",
     "金额口径=量误差×单价，高单价品类权重被放大",
     "出行用品等高单价品类金额影响被放大", "参数调整同时看量Bias与金额净误差"],
    ["CASE-11", "切换月观察判例", "V3叠加效果", "2025-11·剔除口径",
     f"V3切换月MAPE={q6(M[('V3','切换月观察')]['mape']):.6f}（观察值，不计入判定）",
     "双口径月即使指标好也不得计入版本战绩",
     "V3叠加后11月误差低但不可归因", "双11经验沉淀为12月系数依据"],
    ["CASE-12", "SKU级金额偏差Top判例", "、".join(r['sku_id'] for r in top_sku), "V3·2025-12",
     "；".join(f"{r['sku_id']}净额{q2((r['f'][2]-r['actual'])*r['price']/D(10000))}万元" for r in top_sku),
     "金额净误差绝对值排序",
     "头部SKU金额偏差集中", "列入SKU级人工复核清单"],
]
for ri, row in enumerate(case_rows_data, DET_FIRST):
    for col, val in enumerate(row, 1):
        put(ws_case, ri, col, val)
autowidth(ws_case, [10, 22, 30, 18, 52, 40, 30, 34])
wrap_all(ws_case)

# ---- Sheet6 下季度参数调整清单 ----
ws = ws_param
ws.cell(row=1, column=1, value=f"{ENTITY} · {QUARTER}复盘 → 2026Q1 参数调整清单").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=10)
param_header = ["参数编号", "所属版本", "参数项", "当前值", "建议值", "调整幅度", "依据指标", "触发判例", "生效范围", "状态"]
for ccol, h in enumerate(param_header, 1):
    put(ws, 3, ccol, h, bold=True, fill=HDR_FILL)
ws.row_dimensions[3].height = 30

# V3 大促系数调整：按品类 V3·2025-12 Bias 实算
param_rows = []
v3_coef_adjust = {}
for ci, cat in enumerate(CATEGORIES):
    a = CAT_AGG[("V3", ci)]
    bias_dec = a["bias"]  # V3×cat×纳入(10+12) — 需要12月单月bias，重算
    # 单月12月品类bias
    recs_dec = [r for r in records if r["cat_idx"] == ci and r["month_idx"] == 2]
    sa_dec = sum(r["actual"] for r in recs_dec)
    sg_dec = sum(r["f"][2] - r["actual"] for r in recs_dec)
    bias_dec_only = D(sg_dec) / D(sa_dec) if sa_dec else D(0)
    cur = V3_COEF[cat]["2025-12"]
    if abs(bias_dec_only) >= D("0.02"):
        sug = q3(cur * (1 - bias_dec_only))
        sug = max(D("1.000"), min(D("1.600"), sug))
        adj = q3((sug / cur - 1) * 100)
        v3_coef_adjust[cat] = (float(cur), float(sug), float(adj), bias_dec_only)
        param_rows.append([
            f"PAR-V3-{ci+1:02d}", "V3", f"{cat}双12大促系数", f"{float(cur):.3f}", f"{float(sug):.3f}",
            f"{float(adj):+.2f}%", f"V3×{cat}·2025-12 Bias={q6(bias_dec_only):.6f}",
            "CASE-09/CASE-10", "2026Q1大促期", "待评审"])
    else:
        v3_coef_adjust[cat] = (float(cur), float(cur), 0.0, bias_dec_only)
unchanged_cats = [cat for cat in CATEGORIES if v3_coef_adjust[cat][2] == 0.0]
if unchanged_cats:
    param_rows.append(["PAR-V3-00", "V3", "其余品类双12大促系数", "见附件02", "保持当前值", "0",
                       f"|2025-12 Bias|<2%阈值：{'、'.join(unchanged_cats)}", "CASE-09", "2026Q1", "已定"])
# V2 季节因子与V1状态
param_rows += [
    ["PAR-V2-01", "V2", "Q1季节因子沿用框架", "Q4因子组", "沿用+1月春节前置下调待数据回填", "待定",
     "常规月各版本MAPE均≤8%阈值", "CASE-08", "2026Q1", "待数据回填"],
    ["PAR-V1-01", "V1", "基线模型状态", "冻结·影子运行", "保持冻结，仅影子对照", "0",
     "大促月MAPE超25%阈值", "CASE-04", "持续", "已定"],
]
# SKU级人工复核（V3·2025-12 金额净误差Top3）
for k, r in enumerate(top_sku, 1):
    bias_sku = D(r["f"][2] - r["actual"]) / D(r["actual"])
    sug_adj = q3(-bias_sku * 100)
    param_rows.append([
        f"PAR-SKU-{k:02d}", "SKU级", f"{r['sku_id']}({r['cat']})预测修正",
        "自动预测", f"人工复核后设置修正系数{sug_adj:+.2f}%", f"{sug_adj:+.2f}%",
        f"2025-12金额净误差{q2((r['f'][2]-r['actual'])*r['price']/D(10000))}万元",
        "CASE-12", "2026Q1", "待人工复核"])
# 流程参数
param_rows += [
    ["PAR-PROC-01", "流程", "V3发布提前量", "双11前10天(11-10)", "双11前12天(10-30)锁定预测", "提前2天",
     "切换月双口径导致48个SKU月剔除", "CASE-01/CASE-11", "2026Q1大促", "待评审"],
    ["PAR-PROC-02", "流程", "版本切换月规则", "人工判定", "规则固化：切换月自动标记剔除", "固化",
     "R1双口径剔除", "CASE-01", "持续", "已定"],
    ["PAR-PROC-03", "流程", "品类贡献度归因", "季度复盘时人工筛查", "贡献度≥20%自动触发专项归因", "自动化",
     "R3压线即归因", "CASE-02", "持续", "待评审"],
    ["PAR-PROC-04", "流程", "大促月预警线", "无", "大促月MAPE>25%月度预警", "新增",
     "R4阈值", "CASE-04", "持续", "待评审"],
]
for ri, row in enumerate(param_rows, DET_FIRST):
    for col, val in enumerate(row, 1):
        put(ws_param, ri, col, val)
autowidth(ws_param, [12, 10, 30, 18, 30, 12, 44, 14, 14, 10])
wrap_all(ws_param)

# ---- Sheet7 复盘报告与后续动作 ----
ws = ws_report
ws.cell(row=1, column=1, value=f"{ENTITY} · {QUARTER} 需求预测误差季度复盘报告与后续动作").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=3)
fmt_pct = lambda x: f"{q6(x):.6f}"
fmt_wan = lambda x: f"{q2(x):.2f}"
best_v_regular = min(VERSIONS, key=lambda v: M[(v, "常规月")]["mape"])
best_v_promo = min(VERSIONS, key=lambda v: M[(v, "大促月")]["mape"])
report_rows = [
    ["复盘结论", f"{QUARTER}共{TOTAL_SKUS}个SKU×3个月={len(records)}个SKU月：纳入有效评估96个SKU月"
     f"（常规月48+大促月48），版本切换月2025-11剔除观察48个SKU月。", SUM_SHEET],
    ["版本演进-常规月", f"常规月加权MAPE：V1={fmt_pct(M[('V1','常规月')]['mape'])}、"
     f"V2={fmt_pct(M[('V2','常规月')]['mape'])}、V3={fmt_pct(M[('V3','常规月')]['mape'])}；"
     f"最优={best_v_regular}，季节修正与大促系数在常规月均保持低误差。", SUM_SHEET],
    ["版本演进-大促月", f"大促月加权MAPE：V1={fmt_pct(M[('V1','大促月')]['mape'])}、"
     f"V2={fmt_pct(M[('V2','大促月')]['mape'])}、V3={fmt_pct(M[('V3','大促月')]['mape'])}；"
     f"最优={best_v_promo}，V1大促月MAPE超25%阈值触发专用模型复核。", SUM_SHEET],
    ["版本切换月", "2025-11为V2→V3版本切换月，生产预测双口径混合，按R1整体剔除出版本对比；"
     "V3叠加后切换月MAPE仍偏低，但不得计入版本战绩。", "版本切换月观察"],
    ["品类分层归因", f"V3×{CATEGORIES[TUNED_CAT]}贡献度恰为20.000000%压线触发专项归因；"
     f"各版本贡献度闭合=1，金额分品类合计=版本合计、勾稽差0.00万元。", CAT_SHEET],
    ["金额影响", f"纳入口径金额绝对误差：V1={fmt_wan(M[('V1','纳入合计')]['amt_abs_wan'])}万元、"
     f"V2={fmt_wan(M[('V2','纳入合计')]['amt_abs_wan'])}万元、"
     f"V3={fmt_wan(M[('V3','纳入合计')]['amt_abs_wan'])}万元；V3较V1下降"
     f"{fmt_pct((M[('V1','纳入合计')]['amt_abs_wan']-M[('V3','纳入合计')]['amt_abs_wan'])/M[('V1','纳入合计')]['amt_abs_wan']*100)}%。", SUM_SHEET],
    ["参数调整", f"V3大促系数按品类Bias实算调整{sum(1 for k in v3_coef_adjust if v3_coef_adjust[k][2] != 0.0)}项；"
     "另列SKU级人工复核3项与流程参数4项，详见参数调整清单。", "下季度参数调整清单"],
    ["后续动作", "V3大促系数转正并按品类微调；V1保持冻结仅影子运行；切换月规则与贡献度归因"
     "自动化固化；SKU级Top偏差进入人工预测复核。", "下季度参数调整清单"],
    ["治理沉淀", "把R1切换月剔除、R2分离评估、R3贡献度≥20%归因、R4大促月MAPE>25%预警、"
     "R6 SKU月误差率>30%人工复核写入季度复盘门禁。", "边界与判例库"],
]
write_table(ws_report, 1, ["复盘主题", "结论与动作", "依据位置"], report_rows,
            widths=[16, 120, 26],
            title=f"{ENTITY} · {QUARTER} 需求预测误差季度复盘报告与后续动作",
            notes=[f"出具主体：{LEGAL_ENTITY}需求计划委员会；数据冻结{DATA_FREEZE.isoformat()}，"
                   f"复盘评审{REVIEW_DATE.isoformat()}，参数生效{PARAM_EFFECTIVE.isoformat()}。"])

deliverable_name = f"{ENTITY}_{QUARTER}需求预测误差季度复盘报告.xlsx"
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
    """独立回读交付物缓存，按规则逐项复算关键指标、贡献度、闭合与勾稽。"""
    errors = []
    wbv = openpyxl.load_workbook(path, data_only=True, read_only=True)
    wbf = openpyxl.load_workbook(path, data_only=False, read_only=True)
    wsd = wbv[DET_SHEET]
    wss = wbv[SUM_SHEET]
    wsc = wbv[CAT_SHEET]
    wsw = wbv["版本切换月观察"]

    # 明细行数与口径计数
    n_rows = sum(1 for r in range(DET_FIRST, DET_LAST + 1) if wsd.cell(r, 1).value)
    if n_rows != 144:
        errors.append(f"明细行数={n_rows}")
    n_inc = sum(1 for r in range(DET_FIRST, DET_LAST + 1) if wsd.cell(r, 7).value == "纳入")
    n_exc = sum(1 for r in range(DET_FIRST, DET_LAST + 1) if wsd.cell(r, 7).value == "剔除观察")
    if (n_inc, n_exc) != (96, 48):
        errors.append(f"口径计数=({n_inc},{n_exc})")

    # 抽样复算误差公式（每版本每月抽首行）
    for r in range(DET_FIRST, DET_LAST + 1, 24):
        i_actual = int(wsd.cell(r, 9).value)
        for col, v in ((11, 0), (16, 1), (21, 2)):
            f = int(wsd.cell(r, col).value)
            a_col = 12 if v == 0 else (17 if v == 1 else 22)
            if int(wsd.cell(r, a_col).value) != abs(f - i_actual):
                errors.append(f"明细r{r} V{v+1}绝对误差缓存错误")

    # 总览矩阵复算
    VCOLL = {"V1": ("L", "M"), "V2": ("Q", "R"), "V3": ("V", "W")}
    for ver in VERSIONS:
        for mtype in ["常规月", "大促月"]:
            rr = matrix_cells[(ver, mtype)]
            month = "2025-10" if mtype == "常规月" else "2025-12"
            exp = M[(ver, mtype)]
            if int(wss.cell(rr, 4).value) != exp["n"]:
                errors.append(f"总览{ver}{mtype} SKU月数错误")
            if int(wss.cell(rr, 5).value) != exp["actual"]:
                errors.append(f"总览{ver}{mtype} 实际销量错误")
            if int(wss.cell(rr, 7).value) != exp["abs_err"]:
                errors.append(f"总览{ver}{mtype} 绝对误差错误")
            if abs(float(wss.cell(rr, 8).value) - float(q6(exp["mape"]))) > 1e-6:
                errors.append(f"总览{ver}{mtype} MAPE缓存错误 {wss.cell(rr,8).value} vs {q6(exp['mape'])}")
            if abs(float(wss.cell(rr, 9).value) - float(q6(exp["bias"]))) > 1e-6:
                errors.append(f"总览{ver}{mtype} Bias缓存错误")
            if abs(float(wss.cell(rr, 10).value) - float(exp["amt_abs_wan"])) > 0.02:
                errors.append(f"总览{ver}{mtype} 金额绝对误差错误")

    # 闭合块
    if wss.cell(closure_block["start"] + 3, 2).value != "闭合":
        errors.append("总览计数闭合标记错误")
    # 找勾稽差行（应为0）
    for name_row in range(closure_block["start"], closure_block["start"] + closure_block["count"]):
        nm = wss.cell(name_row, 1).value
        if nm and ("勾稽差" in nm or "复核差" in nm):
            if abs(float(wss.cell(name_row, 2).value)) > 1e-6:
                errors.append(f"总览{name_row} {nm} 非零: {wss.cell(name_row,2).value}")

    # 品类归因：贡献度与恰压线
    for ver in VERSIONS:
        start = ver_block_start[ver]
        sub = cat_sheet_cells[(ver, "sub")]
        for ci in range(6):
            rr = cat_sheet_cells[(ver, ci)]
            if int(wsc.cell(rr, 2).value) != 16:
                errors.append(f"归因{ver}{ci} SKU月数错误")
            exp_ratio = CONTRIB[ver][0][ci]
            if abs(float(wsc.cell(rr, 5).value) - float(q6(exp_ratio))) > 1e-6:
                errors.append(f"归因{ver}{ci} 贡献度缓存错误")
        # 恰压线判定
        tuned_row = cat_sheet_cells[(ver, TUNED_CAT if ver == "V3" else 0)]
        if ver == "V3":
            if abs(float(wsc.cell(tuned_row, 5).value) - 0.2) > 1e-9:
                errors.append("V3益智玩具贡献度未恰为0.2")
            if wsc.cell(tuned_row, 9).value != "专项归因":
                errors.append("V3益智玩具未触发专项归因")
    # 贡献度闭合
    for ver in VERSIONS:
        start = ver_block_start[ver]
        s = sum(float(wsc.cell(start + ci, 5).value) for ci in range(6))
        if abs(s - 1.0) > 0.00001:
            errors.append(f"{ver}贡献度合计={s}")

    # 切换月观察
    for i, ver in enumerate(VERSIONS):
        rr = 4 + i
        exp = M[(ver, "切换月观察")]
        if int(wsw.cell(rr, 3).value) != exp["n"] or int(wsw.cell(rr, 5).value) != exp["abs_err"]:
            errors.append(f"切换月{ver}指标错误")
        if abs(float(wsw.cell(rr, 6).value) - float(q6(exp["mape"]))) > 1e-6:
            errors.append(f"切换月{ver} MAPE错误")

    # 参数调整清单：V3系数建议值复算
    wpr = wbv["下季度参数调整清单"]
    for ri in range(DET_FIRST, DET_FIRST + len(param_rows)):
        pid = wpr.cell(ri, 1).value
        if pid and pid.startswith("PAR-V3-") and pid[-2:].isdigit() and 1 <= int(pid[-2:]) <= 6:
            ci = int(pid[-2:]) - 1
            cat = CATEGORIES[ci]
            recs_dec = [r for r in records if r["cat_idx"] == ci and r["month_idx"] == 2]
            sa_dec = sum(r["actual"] for r in recs_dec)
            sg_dec = sum(r["f"][2] - r["actual"] for r in recs_dec)
            bias_dec = D(sg_dec) / D(sa_dec)
            cur = V3_COEF[cat]["2025-12"]
            sug = max(D("1.000"), min(D("1.600"), q3(cur * (1 - bias_dec))))
            if abs(bias_dec) >= D("0.02"):
                if abs(float(wpr.cell(ri, 5).value) - float(sug)) > 0.0005:
                    errors.append(f"{pid} 建议系数复算错误 {wpr.cell(ri,5).value} vs {sug}")
    return errors


semantic_errors = validate_deliverable_semantics(deliverable_path)
assert not semantic_errors, semantic_errors[:10]
print(f"deliverable semantic validation: errors={len(semantic_errors)}")

# ============================================================
# 十一、附件公式误存扫描、核心统计、spec/TASK/docs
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

cat_counts = Counter(r["cat"] for r in records if r["month_idx"] == 0)
tier_counts = Counter(r["tier"] for r in records if r["month_idx"] == 0)
assert sum(cat_counts.values()) == TOTAL_SKUS
assert sum(tier_counts.values()) == TOTAL_SKUS

TODAY = date.today().isoformat()


def pct6p(x):
    return f"{q6(x):.6f}"


def fmt_w(x):
    return f"{q2(x):.2f}"


# 判例与参数素材汇总（供 prompt/golden/rubrics/stats 复用）
v3_coef_changed = {k: v for k, v in v3_coef_adjust.items() if v[2] != 0.0}
contrib_triggered = {ver: {CATEGORIES[ci]: CONTRIB[ver][0][ci] for ci in range(6)
                           if CONTRIB[ver][0][ci] >= CONTRIB_THRESHOLD} for ver in VERSIONS}

prompt = f"""你是{ENTITY}需求计划委员会的资深需求预测误差复盘专家。公司{QUARTER}季度需求预测采用三版本并行机制（V1基线/V2季节修正/V3大促系数），覆盖48个SKU×3个月，需要完成季度误差复盘并出具完整Excel报告。请仅依据附件01-05独立完成复盘，不要使用外部资料。

必须完成的工作：
1. 建立48个SKU×3个月（2025-10常规月/2025-11双11版本切换月/2025-12双12大促月）的评估台账，核对SKU主数据、版本台账、预测实际明细、品类结构、大促日历与评估规则。
2. 按附件05规则计算SKU月误差率、版本加权MAPE、Bias、品类贡献度与金额误差；版本对比必须按月份类型分列（常规月vs大促月），禁止合并计算版本级指标。
3. 严格执行版本切换月双口径剔除：2025-11生产预测由V2基线+V3大促系数叠加形成双口径，整体剔除出版本对比仅作观察；不得将11月误差计入V2或V3任一版本。
4. 输出边界判例：版本切换月双口径剔除、品类误差贡献度恰压线（≥20%触发专项归因，恰为20.000000%也触发）、大促月vs常规月分离评估反例、SKU月高误差判例。
5. 分品类分层归因：按版本×品类输出SKU月数、Σ实际、Σ绝对误差、贡献度、加权MAPE、Bias、金额绝对误差与归因判定；贡献度6品类合计=1，金额分品类合计=版本合计且勾稽差=0.00万元。
6. 输出模型改进建议与2026Q1参数调整清单：V3大促系数按品类Bias实算调整、V2季节因子沿用框架、V1保持冻结、SKU级Top金额偏差人工复核、流程参数（发布提前量/切换月规则/贡献度归因/大促月预警）。
7. 输出一份Excel复盘报告，至少包含复盘结论总览、SKU月度预测误差明细、品类分层归因、版本切换月观察、边界与判例库、下季度参数调整清单、复盘报告与后续动作。

硬性要求：所有总数、分项数、比例和金额必须可由附件复算；SKU月总数144=纳入96+剔除观察48；每版本有效评估SKU月=96；版本误差指标按月份类型分列不得合并判定；金额勾稽差=0.00万元；比例保留6位小数，金额用Decimal与ROUND_HALF_UP保留2位。交付物中关键汇总、逐条误差、版本对比、品类归因、切换月判定、参数建议使用真实Excel公式，并保留可回读的计算结果。"""

steps = [
    "读取附件01批次总账、版本台账和批次节点，建立48个SKU×3个月评估索引，核对SKU主数据、版本状态与评估口径。",
    "读取附件02模型版本参数台账，锁定V1基线（无修正）、V2季节因子、V3大促系数的当前参数值。",
    "读取附件03预测实际明细、附件04品类结构与大促日历、附件05指标口径与评估规则，确认月份类型、版本切换标记与评估口径。",
    "按SKU月计算误差率、版本加权MAPE、Bias与金额误差；版本对比按常规月(2025-10)与大促月(2025-12)分列，2025-11切换月标记剔除观察。",
    "执行版本切换月双口径剔除与分离评估规则，输出恰压线判例（品类贡献度≥20%、SKU月误差率>30%、大促月MAPE>25%等边界）。",
    "按版本×品类汇总贡献度、MAPE、Bias与金额误差，验证贡献度合计=1、金额勾稽差=0、计数闭合。",
    "完成COUNTIFS/SUMIFS逐项复核与公式缓存校验，输出模型改进建议、2026Q1参数调整清单与可审计Excel复盘报告。",
]

golden = f"""《{ENTITY}_{QUARTER}需求预测误差季度复盘报告》目标结论

一、总体结论
本季度共{TOTAL_SKUS}个SKU×3个月={len(records)}个SKU月：纳入有效评估{included_n}个SKU月（常规月48+大促月48），版本切换月2025-11剔除观察{excluded_n}个SKU月，计数闭合。

二、版本演进（分月份类型）
常规月加权MAPE：V1={pct6p(M[('V1','常规月')]['mape'])}、V2={pct6p(M[('V2','常规月')]['mape'])}、V3={pct6p(M[('V3','常规月')]['mape'])}。大促月加权MAPE：V1={pct6p(M[('V1','大促月')]['mape'])}、V2={pct6p(M[('V2','大促月')]['mape'])}、V3={pct6p(M[('V3','大促月')]['mape'])}。常规月最优={best_v_regular}，大促月最优={best_v_promo}；版本指标必须分列判定，禁止合并。

三、版本切换月剔除
2025-11为V2→V3版本切换月，生产预测由V2基线+V3大促系数叠加形成双口径，按R1整体剔除出版本对比；切换月各版本MAPE仅作观察（V3={pct6p(M[('V3','切换月观察')]['mape'])}），不得计入版本战绩。

四、品类分层归因
按版本×品类输出贡献度、MAPE、Bias与金额误差；贡献度6品类合计=1。V3×{CATEGORIES[TUNED_CAT]}贡献度恰为{pct6p(CONTRIB['V3'][0][TUNED_CAT])}（20.000000%压线），触发专项归因；其余品类贡献度见归因表。

五、金额影响
纳入口径金额绝对误差：V1={fmt_w(M[('V1','纳入合计')]['amt_abs_wan'])}万元、V2={fmt_w(M[('V2','纳入合计')]['amt_abs_wan'])}万元、V3={fmt_w(M[('V3','纳入合计')]['amt_abs_wan'])}万元；分品类合计=版本合计，金额勾稽差0.00万元。

六、参数调整与后续动作
V3大促系数按品类2025-12 Bias实算调整{len(v3_coef_changed)}项（详见参数清单）；V1保持冻结仅影子运行；V2季节因子沿用框架待1月数据回填；SKU级Top金额偏差{len(top_sku)}项进入人工复核；V3发布提前量、切换月规则、贡献度归因与大促月预警四项流程参数固化。"""

rubrics = [
    ["评估批次与SKU主数据完整性",
     f"正确识别{QUARTER}评估批次共{TOTAL_SKUS}个SKU×3个月={len(records)}个SKU月，逐条使用SKU编号、品类、商品名称、需求层级、基准月均销量、单价、月份、月份类型、促销活动、版本切换标记与评估口径建立索引，无遗漏、无重复、无串项。",
     "季度误差复盘的首要控制点是评估对象与批次边界一致性；SKU池或月份口径错误会导致版本对比、品类归因和参数建议全部失真。",
     "附件01「SKU主数据」「模型版本台账」「评估批次节点」；附件03「预测实际明细」；交付物「SKU月度预测误差明细」A-I列。",
     f"SKU月总数{len(records)}=48×3；SKU总数{TOTAL_SKUS}；品类分项各8个SKU；月份分项各48个SKU月。",
     "SKU必须全部覆盖6品类各8个；月份固定为2025-10/11/12；商品名称与SKU编号一一对应。",
     "漏掉SKU、把版本号当SKU、把月份类型当评估口径、把基准月销当实际销量。"],
    ["版本切换月双口径剔除执行",
     "正确识别2025-11为版本切换月：当月生产预测由V2基线+V3大促系数叠加形成双口径，整体剔除出版本对比仅作观察；不得将11月误差计入V2或V3任一版本，纳入口径仅含2025-10与2025-12共96个SKU月。",
     "版本切换月的误差无法归因到单一模型版本，计入任一版本都会污染版本对比；双口径剔除是保证版本指标可比的前提。",
     "附件01「模型版本台账」、附件04「大促日历」、附件05「评估规则R1」；交付物「版本切换月观察」「复盘结论总览」闭合块。",
     f"剔除SKU月{excluded_n}、纳入SKU月{included_n}、总数{len(records)}；各版本有效评估SKU月=96。",
     "2025-11全部SKU月标记剔除观察；V3发布日2025-11-10、双11期间11-11~11-13为叠加窗口。",
     "把11月计入V3战绩、把11月计入V2、只剔除部分SKU、把发布日当生效日混淆。"],
    ["常规月与大促月分离评估",
     f"版本误差指标必须按月份类型分列：常规月(2025-10)与大促月(2025-12)分开报告，禁止合并计算版本级MAPE/Bias用于判定；V1常规月MAPE={pct6p(M[('V1','常规月')]['mape'])}而大促月MAPE={pct6p(M[('V1','大促月')]['mape'])}，合并口径会掩盖大促月失效。",
     "常规月与大促月需求结构完全不同，合并评估会用常规月的良好表现稀释大促月的模型缺陷，导致错误的版本判定。",
     "附件04「大促日历」、附件05「评估规则R2」；交付物「复盘结论总览」矩阵、「版本切换月观察」反例说明。",
     f"常规月SKU月48、大促月SKU月48；V1分列MAPE={pct6p(M[('V1','常规月')]['mape'])}/{pct6p(M[('V1','大促月')]['mape'])}。",
     "分列是强制口径；合并值仅可作反例说明，不得作为版本优劣判定依据。",
     "把10/12月合并算一个MAPE、只报综合误差不分月份类型、用合并值判定V1可用。"],
    ["版本对比MAPE/Bias演进实算",
     f"按同一SKU月同一实际销量对比三版本：常规月MAPE V1={pct6p(M[('V1','常规月')]['mape'])}/V2={pct6p(M[('V2','常规月')]['mape'])}/V3={pct6p(M[('V3','常规月')]['mape'])}；大促月MAPE V1={pct6p(M[('V1','大促月')]['mape'])}/V2={pct6p(M[('V2','大促月')]['mape'])}/V3={pct6p(M[('V3','大促月')]['mape'])}；Bias方向正确区分高估/低估。",
     "版本对比的核心是同实际销量下的误差演进；V1缺大促系数导致大促月系统性低估，V2季节因子部分修正，V3大促系数显著改善。",
     "附件02「V1基线参数」「V2季节因子」「V3大促系数」、附件03「预测实际明细」、附件05「指标口径」。",
     f"加权MAPE=Σ|F-A|/ΣA、Bias=Σ(F-A)/ΣA；比例6位小数；各版本×月份类型SKU月数均为48。",
     "MAPE用加权口径（分子分母同范围）；允许等效公式写法但结果不得偏离；Bias负值=低估。",
     "用单纯平均误差率替代加权MAPE、Bias取绝对值、跨月份比较版本、用预测值当实际值。"],
    ["品类分层归因与贡献度恰压线",
     f"按版本×品类输出SKU月数、Σ实际、Σ绝对误差、贡献度、加权MAPE、Bias、金额绝对误差与归因判定；贡献度≥20%触发专项归因，V3×{CATEGORIES[TUNED_CAT]}贡献度恰为{pct6p(CONTRIB['V3'][0][TUNED_CAT])}（20.000000%压线）必须触发。",
     "品类贡献度把总误差定位到具体品类，是参数调整的归因基础；恰压线判例检验是否严格执行≥阈值规则而非约数判断。",
     "附件05「评估规则R3」「指标口径」、附件04「品类结构」；交付物「品类分层归因」。",
     f"每版本6品类贡献度合计=1；V3×{CATEGORIES[TUNED_CAT]}={pct6p(CONTRIB['V3'][0][TUNED_CAT])}；SKU月数每格=16。",
     "贡献度分母为该版本纳入口径总绝对误差；恰为20.000000%即触发，不得按约20%豁免。",
     "贡献度合计不等于1、把贡献度当MAPE、漏掉恰压线品类、用大促月数据混入纳入口径。"],
    ["边界判例识别完整性",
     "完整输出四类边界判例：版本切换月双口径剔除（2025-11）、品类误差贡献度恰压线（≥20%含恰20.000000%）、大促月vs常规月分离评估反例、SKU月高误差与金额偏差Top判例，并说明规则编号与处置路径。",
     "边界判例是复盘质量的试金石：检验执行者是否真正理解双口径剔除、压线归因与分离评估，而非套模板。",
     "附件05「边界判例类型」「评估规则」、附件04「大促日历」；交付物「边界与判例库」「版本切换月观察」。",
     f"判例覆盖切换月{excluded_n}SKU月剔除、贡献度恰压线{pct6p(CONTRIB['V3'][0][TUNED_CAT])}、SKU月误差率阈值30%、大促月MAPE阈值25%。",
     "判例必须引用具体SKU/品类/版本/月份与实算指标值；处置建议与附件05规则编号对应。",
     "只写判例名称不写数值、把切换月当普通月、漏掉贡献度恰压线、用合并口径当判例依据。"],
    ["误差金额影响与勾稽闭合",
     f"按万元口径实算金额绝对误差与金额净误差：V1={fmt_w(M[('V1','纳入合计')]['amt_abs_wan'])}万元、V2={fmt_w(M[('V2','纳入合计')]['amt_abs_wan'])}万元、V3={fmt_w(M[('V3','纳入合计')]['amt_abs_wan'])}万元；分品类金额合计=版本合计，金额勾稽差=0.00万元，常规月+大促月=纳入合计。",
     "误差只有量化成金额影响才能支撑库存与补货决策；金额勾稽保证分品类归因与版本总量口径一致。",
     "附件05「指标口径R7」「评估规则」；交付物「品类分层归因」H列、「复盘结论总览」金额列与勾稽块。",
     f"金额容差0.01万元；V3金额绝对误差{fmt_w(M[('V3','纳入合计')]['amt_abs_wan'])}万元为三版本最低；勾稽差=0.00。",
     "金额=量误差×单价；分品类可加总为版本合计；净误差保留正负方向，绝对误差不抵销。",
     "只报量误差不报金额、净误差相互抵销、分品类合计≠版本合计、勾稽差非零仍通过。"],
    ["公式质量、计数闭合与缓存回读",
     f"交付物使用真实Excel公式（SUMIFS/COUNTIFS/SUMPRODUCT/ABS/IF），OOXML缓存值回读零误差；SKU月总数{len(records)}=纳入{included_n}+剔除{excluded_n}；各版本有效SKU月=96；贡献度合计=1；COUNTIFS复核差=0。",
     "复盘报告必须可由附件独立复算；公式与缓存保证工作底稿可读、可算、可审计，是交付物的硬门槛。",
     "附件03「预测实际明细」、附件05「评估规则R8」；交付物全部工作表。",
     f"公式单元格数以实际生成为准（约2000个）；计数闭合{len(records)}={included_n}+{excluded_n}；比例6位小数。",
     "公式可采用等效写法但结果、口径和缓存值不得偏离；硬编码结果冒充公式视为失败。",
     "用硬编码数字代替公式、缺缓存值、计数不闭合、贡献度合计≠1、勾稽差非零。"],
    ["模型改进建议与2026Q1参数调整清单",
     f"输出可执行参数调整清单：V3大促系数按品类2025-12 Bias实算调整（调整{len(v3_coef_changed)}项）、V2季节因子沿用框架、V1保持冻结、SKU级金额偏差Top{len(top_sku)}项人工复核、流程参数4项（发布提前量/切换月规则/贡献度归因/大促月预警），每项含当前值、建议值、依据指标与生效范围。",
     "复盘的价值在于把误差归因转化为下一季度可执行的参数变更；建议必须与本季度实算指标一一对应。",
     "附件02「V1基线参数」「V2季节因子」「V3大促系数」、附件05「评估规则」；交付物「下季度参数调整清单」「复盘报告与后续动作」。",
     f"V3系数建议=当前值×(1-Bias)保留3位小数并限幅[1.000,1.600]；SKU级按2025-12金额净误差排序；参数生效{PARAM_EFFECTIVE.isoformat()}。",
     "系数调整幅度以实算Bias为准；|Bias|<2%品类保持不变；流程参数可侧重系统治理但不得改判定口径。",
     "建议与数据无关、系数方向调反、漏掉SKU级复核、参数无生效范围、把V1重新启用生产。"],
    ["季度复盘前置治理与自动化（加分项）",
     "在完成基础复盘外，提出可执行的前置治理改进：版本切换月自动标记剔除、品类贡献度≥20%自动触发专项归因、大促月MAPE>25%月度预警、SKU月误差率>30%自动列入人工复核清单、V3发布提前量固化。",
     "高质量季度复盘不仅处理本季度，还应把边界规则沉淀为预测治理门禁，降低下季度版本切换与大促失效风险。",
     "交付物「复盘报告与后续动作」「边界与判例库」；附件05「评估规则矩阵」。",
     "至少提出3项可执行改进，且与本季度切换月、贡献度、分离评估或SKU偏差数据直接对应。",
     "改进建议可侧重流程、系统或参数治理，但不得改变本季度已适用的剔除与分离评估规则。",
     "泛泛写加强预测、未引用具体规则或数字、建议把切换月计入版本战绩、把自动化替代复盘责任。"],
]

spec = {
    "tid": TID,
    "s2": "需求预测工作流",
    "s3": "评估需求预测误差",
    "industry": "零售电商",
    "meta_hit": False,
    "skill_desc": "",
    "roles": "",
    "ability_options": "",
    "ability": "待领题后按平台技能能力选项勾选（spec-pending）",
    "ability_pick": [],
    "qualification": "8年以上母婴零售需求计划与预测治理经验，主导过多版本需求预测模型的季度误差复盘、版本切换管理、品类分层归因与预测参数调整；熟悉加权MAPE/Bias口径、版本切换月双口径剔除、大促月与常规月分离评估、品类误差贡献度归因和SKU级人工复核机制，能够把预测误差转化为可审计的Excel复盘工作底稿与下季度参数清单。",
    "prompt": prompt,
    "attach_list": "附件01_评估批次SKU主数据与版本台账.xlsx；附件02_模型版本参数台账.xlsx；附件03_SKU月度预测与实际销量台账.xlsx；附件04_品类结构与大促日历.xlsx；附件05_误差指标与评估规则矩阵.xlsx",
    "long_attach1": "5份附件分别承载48个SKU主数据与三版本台账、V1/V2/V3模型参数、144行SKU月预测与实际明细、品类结构与大促日历、误差指标口径与评估规则矩阵。季度误差复盘必须跨附件关联版本参数、预测实际明细、月份口径与评估规则，缺少任一附件都无法唯一复算版本MAPE/Bias、品类贡献度、切换月剔除判定或金额勾稽，因此必须作为长附件提供。",
    "steps": steps,
    "golden": golden,
    "deliverable": deliverable_name,
    "long_attach2": "理想回复附件是完整Excel需求预测误差季度复盘报告，内含版本×月份类型对比矩阵、144行SKU月误差明细、版本×品类分层归因、版本切换月观察、边界判例库、2026Q1参数调整清单与复盘报告，并使用真实公式与缓存值支撑复算；仅文本回复无法承载逐SKU月证据链、COUNTIFS复核、贡献度闭合和金额勾稽，因此必须提供。",
    "rubrics": rubrics,
    "online": False,
    "difficulty": "high",
    "position": "需求预测误差复盘专家",
}
json.dump(spec, open(os.path.join(TMP, "spec.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)

task_md = f'''---
title: 评估需求预测误差 题目卡片
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 评估需求预测误差 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 需求预测工作流 |
| 三级Skill | 评估需求预测误差 |
| 对应岗位 | 待领取后回填（P2，meta_hit=false） |
| 状态 | 待领取 |
| 能力选择 | 待领题后按平台技能能力选项勾选（spec-pending） |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

{ENTITY} 需求计划委员会：{QUARTER} 季度需求预测误差复盘。三版本并行预测（V1 基线 / V2 季节修正 / V3 大促系数）覆盖 48 个 SKU×3 个月（2025-10 常规月 / 2025-11 双11版本切换月 / 2025-12 双12大促月）。任务链路为批次索引→版本参数锁定→预测实际明细→版本×月份类型分离评估→切换月双口径剔除→品类分层归因→边界判例→2026Q1参数调整清单。

meta 说明：本题为 wave_63 T7 P2，`skill_desc/roles/ability_options` 留空，`ability` 使用占位串，`ability_pick=[]`，`meta_hit=false`。领题后按平台实际能力选项回填 `tmp/form_extra.json`。

## 关键数字（tmp/stats.json 实算）

- 批次规模：{TOTAL_SKUS} 个 SKU×3 个月={len(records)} 个 SKU月；纳入有效评估 {included_n} 个SKU月（常规月48+大促月48），版本切换月 2025-11 剔除观察 {excluded_n} 个SKU月。
- 版本演进-常规月 MAPE：V1={pct6p(M[('V1','常规月')]['mape'])}、V2={pct6p(M[('V2','常规月')]['mape'])}、V3={pct6p(M[('V3','常规月')]['mape'])}。
- 版本演进-大促月 MAPE：V1={pct6p(M[('V1','大促月')]['mape'])}、V2={pct6p(M[('V2','大促月')]['mape'])}、V3={pct6p(M[('V3','大促月')]['mape'])}。
- 品类贡献度恰压线：V3×{CATEGORIES[TUNED_CAT]}={pct6p(CONTRIB['V3'][0][TUNED_CAT])}（20.000000%触发专项归因）。
- 金额绝对误差（纳入口径）：V1={fmt_w(M[('V1','纳入合计')]['amt_abs_wan'])}万元、V2={fmt_w(M[('V2','纳入合计')]['amt_abs_wan'])}万元、V3={fmt_w(M[('V3','纳入合计')]['amt_abs_wan'])}万元；金额勾稽差0.00。
- 交付物公式：{len(expected_cache)} 个公式单元格，OOXML 缓存值回读零误差。

## 产物清单

- `attachments/`（5）：附件01_评估批次SKU主数据与版本台账.xlsx、附件02_模型版本参数台账.xlsx、附件03_SKU月度预测与实际销量台账.xlsx、附件04_品类结构与大促日历.xlsx、附件05_误差指标与评估规则矩阵.xlsx
- `deliverables/`（1）：{deliverable_name}（7表，真实Excel公式+OOXML缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- `attempt_input/`：不创建
'''
open(os.path.join(PKG, "TASK.md"), "w", encoding="utf-8").write(task_md)

doc_md = f'''---
title: 评估需求预测误差 题目档案
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 评估需求预测误差

## 基本信息

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 需求预测工作流 |
| 三级Skill | 评估需求预测误差 |
| 对应岗位 | 待领取后回填（P2，meta_hit=false） |
| 场景 | {ENTITY} {QUARTER} 季度需求预测误差复盘：V1基线/V2季节修正/V3大促系数三版本并行预测覆盖48个SKU×3个月，按版本×月份类型分离评估MAPE/Bias、品类分层归因、版本切换月双口径剔除，输出模型改进建议与2026Q1参数调整清单 |
| 状态 | 待领取（答案包已生成） |
| 提交通道 | Xpert mark-v3 表单（豆包区实测回填 → 暂存 → 提交 → 「已完成全部题目」验证） |

## 作答配置

- 能力选择：待领题后按平台技能能力选项勾选（spec-pending）。
- meta_hit=false：`skill_desc/roles/ability_options` 留空，`ability` 使用占位串，`ability_pick=[]`。领题后按平台实际能力选项回填。
- 难度：高；联网：否；联网时限：否。
- Rubric：10 条（rubrics10 为加分项，见 answer.json 评分标准分组）。

## 场景区隔

- 本题是**季度模型版本对比复盘**，不是月度执行误差评估。与 T6（7709037491400101686，月度执行误差评估：按月对实际执行预测做 MAPE/Bias 分 SKU 分层以支持当月纠偏）统计口径不同：本题按**版本间对比**（同一SKU月三版本并行预测对同一实际销量）、**品类分层归因**（贡献度≥20%专项归因）与**参数调整建议**（2026Q1清单）组织，不做月度执行纠偏。
- 核心证据是三版本参数台账、SKU月预测与实际明细、品类结构与大促日历、评估规则矩阵。
- 版本切换月（2025-11）为 V2→V3 双口径月，按 R1 整体剔除出版本对比；常规月（2025-10）与大促月（2025-12）必须分列判定，禁止合并。
- 品类贡献度=品类Σ|F-A|÷版本纳入口径Σ|F-A|，≥20%触发专项归因，恰为20.000000%也触发。

## 关键数字（tmp/stats.json 实算）

- 批次：{TOTAL_SKUS}个SKU×3个月={len(records)}个SKU月；纳入{included_n}（常规月48+大促月48），剔除观察{excluded_n}（2025-11切换月）。
- 常规月MAPE：V1={pct6p(M[('V1','常规月')]['mape'])}、V2={pct6p(M[('V2','常规月')]['mape'])}、V3={pct6p(M[('V3','常规月')]['mape'])}。
- 大促月MAPE：V1={pct6p(M[('V1','大促月')]['mape'])}、V2={pct6p(M[('V2','大促月')]['mape'])}、V3={pct6p(M[('V3','大促月')]['mape'])}。
- 品类贡献度恰压线：V3×{CATEGORIES[TUNED_CAT]}={pct6p(CONTRIB['V3'][0][TUNED_CAT])}。
- 金额绝对误差（纳入）：V1={fmt_w(M[('V1','纳入合计')]['amt_abs_wan'])}、V2={fmt_w(M[('V2','纳入合计')]['amt_abs_wan'])}、V3={fmt_w(M[('V3','纳入合计')]['amt_abs_wan'])}万元；勾稽差0.00。
- 公式质量：交付物{len(expected_cache)}个公式单元格，OOXML缓存值回读零误差。

## 产物清单

| 目录 | 文件 |
|---|---|
| `attachments/` | 附件01_评估批次SKU主数据与版本台账.xlsx, 附件02_模型版本参数台账.xlsx, 附件03_SKU月度预测与实际销量台账.xlsx, 附件04_品类结构与大促日历.xlsx, 附件05_误差指标与评估规则矩阵.xlsx |
| `deliverables/`（GT） | {deliverable_name}（7表：复盘结论总览/SKU月度预测误差明细/品类分层归因/版本切换月观察/边界与判例库/下季度参数调整清单/复盘报告与后续动作，含真实Excel公式与OOXML缓存值） |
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

# 贡献度触发汇总
contrib_triggered_list = {}
for ver in VERSIONS:
    contrib_triggered_list[ver] = {
        CATEGORIES[ci]: float(q6(CONTRIB[ver][0][ci])) for ci in range(6)
        if CONTRIB[ver][0][ci] >= CONTRIB_THRESHOLD}
assert CONTRIB["V3"][0][TUNED_CAT] == CONTRIB_THRESHOLD

stats = dict(
    tid=TID,
    entity=ENTITY,
    legal_entity=LEGAL_ENTITY,
    quarter=QUARTER,
    generated_date=TODAY,
    review_date=REVIEW_DATE.isoformat(),
    data_freeze=DATA_FREEZE.isoformat(),
    param_effective=PARAM_EFFECTIVE.isoformat(),
    scenario="2025Q4季度需求预测误差复盘：三版本并行预测版本对比+品类分层归因+参数调整建议",
    differentiation="与T6(7709037491400101686)区隔：T6=月度执行误差评估(按月MAPE/Bias分SKU分层支持当月纠偏)；本题=季度模型版本对比复盘(版本间对比/品类分层/参数建议)，统计口径不同",
    versions=dict(
        V1=dict(name=VERSION_NAMES["V1"], status="冻结基线·影子运行", release=V1_FREEZE.isoformat()),
        V2=dict(name=VERSION_NAMES["V2"], status="现行生产版本", release=V2_LIVE.isoformat()),
        V3=dict(name=VERSION_NAMES["V3"], status="现行生产版本", release=V3_RELEASE.isoformat()),
    ),
    months=[dict(month=m[0], type=m[1], promo=m[2], switch=m[3], scope=m[4]) for m in MONTHS],
    batch_scope=dict(
        total_skus=TOTAL_SKUS,
        sku_month_rows=len(records),
        included_sku_months=included_n,
        excluded_sku_months=excluded_n,
        categories=dict(cat_counts),
        tiers=dict(tier_counts),
        per_category_sku_months={CATEGORIES[ci]: sum(1 for r in records if r["cat_idx"] == ci and r["scope"] == "纳入") for ci in range(6)},
    ),
    version_month_metrics={
        f"{ver}_{mtype}": dict(
            n=a["n"], actual=a["actual"], abs_err=a["abs_err"], signed=a["signed"],
            mape=float(q6(a["mape"])), bias=float(q6(a["bias"])),
            amt_abs_wan=float(a["amt_abs_wan"]), amt_net_wan=float(a["amt_net_wan"]),
            sales_wan=float(a["sales_wan"]))
        for (ver, mtype), a in M.items()},
    pooled_counterfactual={ver: dict(mape=float(q6(pooled[ver]["mape"])), abs_err=pooled[ver]["abs_err"])
                           for ver in VERSIONS},
    category_attribution={
        ver: {"total_abs_err": CONTRIB_TOTAL[ver],
              "contributions": {CATEGORIES[ci]: float(q6(CONTRIB[ver][0][ci])) for ci in range(6)},
              "triggered": contrib_triggered_list[ver],
              "closure": abs(sum(CONTRIB[ver][0].values()) - D(1)) < D("0.000001")}
        for ver in VERSIONS},
    boundary_cases=dict(
        switch_month_exclusion=f"2025-11剔除{excluded_n}个SKU月，仅观察",
        contribution_exact_line=f"V3×{CATEGORIES[TUNED_CAT]}={q6(CONTRIB['V3'][0][TUNED_CAT]):.6f}恰压线触发专项归因",
        promo_regular_separation=f"常规月vs大促月分列；V1合并MAPE={q6(pooled['V1']['mape']):.6f}掩盖大促月{q6(M[('V1','大促月')]['mape']):.6f}",
        max_sku_month_error_rate=dict(
            sku=rate_rec["sku_id"], cat=rate_rec["cat"], month=rate_rec["month"],
            version=VERSIONS[rate_v], rate=float(q6(rate_max)),
            forecast=rate_rec["f"][rate_v], actual=rate_rec["actual"]),
        top_amount_deviation_skus=[
            dict(sku=r["sku_id"], cat=r["cat"], month=r["month"],
                 net_wan=float(q2((r["f"][2] - r["actual"]) * r["price"] / D(10000))))
            for r in top_sku],
    ),
    parameter_adjustments=dict(
        v3_coef={cat: dict(current=v3_coef_adjust[cat][0], suggested=v3_coef_adjust[cat][1],
                          adj_pct=v3_coef_adjust[cat][2], bias_dec=float(q6(v3_coef_adjust[cat][3])))
                 for cat in CATEGORIES},
        v3_coef_changed={k: v3_coef_adjust[k][1] for k in v3_coef_changed},
        sku_manual_review=[r["sku_id"] for r in top_sku],
        process_params=["PAR-PROC-01", "PAR-PROC-02", "PAR-PROC-03", "PAR-PROC-04"],
        effective=PARAM_EFFECTIVE.isoformat(),
    ),
    financial_wan=dict(
        **{f"{ver}_amt_abs": float(M[(ver, "纳入合计")]["amt_abs_wan"]) for ver in VERSIONS},
        **{f"{ver}_amt_net": float(M[(ver, "纳入合计")]["amt_net_wan"]) for ver in VERSIONS},
        closure_difference=0.0,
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
    assertions=dict(
        total_sku_months_144=len(records) == 144,
        included_96=included_n == 96,
        excluded_48=excluded_n == 48,
        per_version_included_96=all(M[(ver, "纳入合计")]["n"] == 96 for ver in VERSIONS),
        per_cat_included_16=all(sum(1 for r in records if r["cat_idx"] == ci and r["scope"] == "纳入") == 16 for ci in range(6)),
        contribution_tuned_exact=CONTRIB["V3"][0][TUNED_CAT] == CONTRIB_THRESHOLD,
        contribution_closure_all=all(abs(sum(CONTRIB[ver][0].values()) - D(1)) < D("0.000001") for ver in VERSIONS),
        switch_month_excluded=all(M[(ver, "纳入合计")]["n"] == 96 and M[(ver, "切换月观察")]["n"] == 48 for ver in VERSIONS),
        v1_promo_month_over_threshold=M[("V1", "大促月")]["mape"] > D("0.25"),
        v3_coef_adjustments_present=len(v3_coef_changed) >= 1,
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
    "sku_months": len(records), "included": included_n, "excluded": excluded_n,
    "mape": {f"{v}_{m}": float(q6(M[(v, m)]["mape"])) for v in VERSIONS for m in ["常规月", "大促月"]},
    "contrib_v3_tuned": float(q6(CONTRIB["V3"][0][TUNED_CAT])),
    "amt_abs_wan": {v: float(M[(v, "纳入合计")]["amt_abs_wan"]) for v in VERSIONS},
    "formulas": len(expected_cache),
}, ensure_ascii=False, sort_keys=True))
print("files:", sorted(os.listdir(ATT)), "|", sorted(os.listdir(DEL)))
