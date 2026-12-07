#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037488292269878 门店开业筹备工作流 > 配置门店商品范围（P2，meta_hit=false）
场景：棉朵BloomBaby 静安社区精选店开业筹备，对 360 个候选 SKU 做社区精选精简：
      周转/动销/包装/热度四维分级 + 硬剔除 + 类目配额截断 + 优先/标准/备选分级，
      输出 200-300 SKU 商品范围、类目缺口分析、本地化需求匹配判例、陈列动线与面积预算、
      周销售/库存/毛利测算。与 T5 标准店全品类、T7 季节主题店区隔：本题是 SKU 精简+高周转社区店。
产出：attachments/ 5 份 xlsx + deliverables/ 1 份含真实 Excel 公式与 OOXML 缓存值的 xlsx + tmp/stats.json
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

TID = "7709037488292269878"
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
TMP = HERE
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ENTITY = "棉朵BloomBaby"
LEGAL_ENTITY = "棉朵（上海）母婴科技有限公司"
STORE_NAME = "棉朵BloomBaby·静安社区精选店"
STORE_CODE = "MD-SA-2026-011"
BATCH = "2026-05社区精选店开业"
CONFIG_VERSION = "SC-2026-05"
EVIDENCE_CUTOFF = date(2026, 3, 31)
REVIEW_DATE = date(2026, 4, 10)
FREEZE_DATE = date(2026, 4, 17)
OPEN_DATE = date(2026, 5, 1)
REVIEW2_DATE = date(2026, 6, 15)
SKU_TARGET_MIN = 200
SKU_TARGET_MAX = 300
DECISIONS = ["优先入选", "标准入选", "备选", "剔除"]
SELECTED = ("优先入选", "标准入选")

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
# 二、360 个候选 SKU 主数据：8 类目 × 45，四维属性 + 硬剔除 + 配额截断
# ============================================================
# code, name, qmin, qmax, pool_size, cat_heat(需求热度0-100), price_base, comm_factor, vel(周转效率), day_offset
CATS = [
    ("NB", "纸尿裤湿巾", 30, 32, 45, 90, 59,  D("0.30"), D("1.20"), 0),
    ("NF", "奶粉辅食",   28, 30, 45, 82, 119, D("0.28"), D("1.05"), 0),
    ("WC", "洗护清洁",   26, 28, 45, 76, 39,  D("0.32"), D("1.30"), 0),
    ("AP", "服饰鞋帽",   24, 28, 45, 62, 79,  D("0.26"), D("0.95"), 30),
    ("HB", "寝居用品",   20, 24, 45, 58, 69,  D("0.24"), D("0.85"), 28),
    ("TY", "玩具益智",   28, 30, 45, 80, 59,  D("0.27"), D("1.10"), 0),
    ("TR", "出行用品",   24, 28, 45, 68, 109, D("0.25"), D("0.90"), 4),
    ("BF", "喂养器具",   24, 30, 45, 72, 49,  D("0.29"), D("1.15"), 0),
]
POOL = sum(c[4] for c in CATS)
assert POOL == 360

NAME_POOL = {
    "NB": ["云柔纸尿裤", "极薄纸尿裤", "裤型纸尿裤", "弹力裤纸尿裤", "婴儿纯水湿巾",
           "手口专用湿巾", "加厚擦脸巾", "绵柔洗脸巾", "云朵柔巾"],
    "NF": ["婴儿配方奶粉", "儿童配方奶粉", "婴儿米粉", "蔬菜肉泥", "水果果泥",
           "婴儿米糊", "奶贝零食", "益生菌滴剂", "DHA藻油"],
    "WC": ["婴儿沐浴露", "婴儿洗发水", "婴儿身体乳", "护臀膏", "婴儿洗衣液",
           "婴儿洗衣皂", "湿巾补充装", "牙胶清洁液", "婴儿润肤露"],
    "AP": ["婴儿连体衣", "婴儿哈衣", "婴儿小袜子", "婴儿帽子", "婴儿围嘴",
           "婴儿爬服", "婴儿学步鞋", "婴儿套装", "婴儿针织衫"],
    "HB": ["婴儿床围", "婴儿床单", "婴儿小毯子", "婴儿枕头", "婴儿睡袋",
           "隔尿床垫", "婴儿床罩", "婴儿襁褓", "婴儿床品套装"],
    "TY": ["婴儿积木", "婴儿摇铃", "布书套装", "婴儿拼图", "爬行健身垫",
           "早教机", "拨浪鼓", "婴儿球类", "安抚玩偶"],
    "TR": ["婴儿推车", "婴儿提篮", "婴儿背带", "便携尿布台", "推车雨罩",
           "妈咪包", "车载收纳", "婴儿安全座椅", "推车挂钩"],
    "BF": ["宽口奶瓶", "防胀气奶嘴", "吸管杯", "辅食碗", "硅胶围兜",
           "恒温水壶", "奶瓶清洗刷", "奶粉分装盒", "辅食研磨碗"],
}
SPEC_POOL = {
    "NB": ["日常款", "升级款", "加厚款", "旅行款", "敏感肌款"],
    "NF": ["基础款", "升级款", "有机款", "益生菌款", "旅行装"],
    "WC": ["日常款", "温和款", "草本款", "旅行装", "补充装"],
    "AP": ["基础款", "加厚款", "纯棉款", "开衫款", "套装款"],
    "HB": ["基础款", "纯棉款", "抗菌款", "加厚款", "旅行款"],
    "TY": ["基础款", "早教款", "布书款", "摇铃款", "爬行款"],
    "TR": ["基础款", "轻便款", "加厚款", "旅行款", "收纳款"],
    "BF": ["基础款", "防胀气款", "宽口款", "旅行装", "替换装"],
}
PACK_CYCLE = ["标准装", "标准装", "小包装", "试用装", "标准装", "大包装", "标准装", "小包装", "试用装", "标准装"]


def pack_type(i):
    return PACK_CYCLE[i % 10]


def has_small_alt(i, ci):
    return (i // 10 + ci) % 2 == 0


def turnover_days(i, ci, off):
    b = i % 10
    if b <= 3:
        v = 18 + ((i * 5 + ci * 3) % 13)      # 18-30 高周转
    elif b <= 7:
        v = 31 + ((i * 7 + ci * 5) % 15)      # 31-45 达标周转
    elif b == 8:
        v = 46 + ((i * 3 + ci) % 15)          # 46-60 观察周转
    else:
        v = 61 + ((i * 11 + ci * 2) % 35)     # 61-95 低周转
    return v + off


def motion_rate(i, ci):
    return 48 + ((i * 7 + ci * 11) % 45)        # 48-92


def local_heat(i, ci, heat):
    return heat + ((i * 7 + ci * 3) % 25) - 12  # heat-12 .. heat+12


def retail_price(i, ci, pb, pt):
    if pt == "试用装":
        base = D("19")
    elif pt == "小包装":
        base = D(str(pb)) * D("0.55")
    elif pt == "大包装":
        base = D(str(pb)) * D("1.60")
    else:
        base = D(str(pb))
    return base + D((i * 13 + ci * 7) % 110) - D("15")


def cost_price(i, ci, retail):
    rate = D("0.55") + D((i * 7 + ci * 3) % 18) / D("100")
    return (retail * rate).quantize(D("0.01"), rounding=ROUND_HALF_UP)


def is_essential(i, ci):
    return (i + ci) % 9 == 0


# 恰压线覆盖：每类目 i=40..44 落在周转 45/46/60/61 与动销 50 边界上
OVR = {}
for ci in range(8):
    OVR[(ci, 40)] = {"days": 45}    # 达标周转恰压线上限
    OVR[(ci, 41)] = {"days": 46}    # 观察周转恰压线下限
    OVR[(ci, 42)] = {"days": 60}    # 观察周转恰压线上限
    OVR[(ci, 43)] = {"days": 61}    # 低周转恰压线下限(剔除)
    OVR[(ci, 44)] = {"mot": 50}     # 观察动销恰压线下限
for ci in (0, 2, 5):
    OVR[(ci, 34)] = {"retail": D("200")}  # 标准装零售价恰压线

items = []
for ci, (code, name, qmin, qmax, psz, heat, pb, cfac, vel, off) in enumerate(CATS):
    for i in range(psz):
        pt = pack_type(i)
        alt = has_small_alt(i, ci) if pt == "大包装" else None
        days = turnover_days(i, ci, off)
        mot = motion_rate(i, ci)
        heat_v = local_heat(i, ci, heat)
        ret = retail_price(i, ci, pb, pt)
        o = OVR.get((ci, i), {})
        days = o.get("days", days)
        mot = o.get("mot", mot)
        if "retail" in o:
            ret = o["retail"]
        cost = cost_price(i, ci, ret)
        product = f"{NAME_POOL[code][i % 9]}·{SPEC_POOL[code][(i // 9) % 5]}"
        items.append(dict(ci=ci, code=code, cat=name, i=i, sku=f"{code}-{i + 1:03d}",
                          product=product, pack=pt, alt=alt, days=days, mot=mot,
                          heat=heat_v, retail=ret, cost=cost, ess=is_essential(i, ci),
                          qmin=qmin, qmax=qmax, cfac=cfac, vel=vel, catheat=heat))

assert len(items) == POOL
assert len({it["sku"] for it in items}) == POOL
assert len({it["product"] for it in items}) == POOL


def t_grade(days):
    if days <= 30:
        return "高周转", 4
    if days <= 45:
        return "达标周转", 3
    if days <= 60:
        return "观察周转", 2
    return "低周转", 1


def m_grade(mot):
    if mot >= 70:
        return "高动销", 4
    if mot >= 60:
        return "达标动销", 3
    if mot >= 50:
        return "观察动销", 2
    return "低动销", 1


def p_grade(pt, retail, alt):
    if pt in ("小包装", "试用装"):
        return "适配优先", 4
    if pt == "标准装":
        return ("适配标准", 3) if retail <= D("200") else ("偏大关注", 2)
    if pt == "大包装":
        return ("以小包装替代", 2) if alt else ("不适配", 1)
    raise ValueError(pt)


def h_grade(h):
    if h >= 80:
        return "高热", 4
    if h >= 65:
        return "中热", 3
    if h >= 50:
        return "低热", 2
    return "冷门", 1


for it in items:
    it["tg"], it["ts"] = t_grade(it["days"])
    it["mg"], it["ms"] = m_grade(it["mot"])
    it["pg"], it["ps"] = p_grade(it["pack"], it["retail"], it["alt"])
    it["hg"], it["hs"] = h_grade(it["heat"])
    it["hard"] = it["days"] > 60 or it["mot"] < 50 or it["pack"] == "大包装"
    it["score"] = 0 if it["hard"] else it["ts"] + it["ms"] + it["ps"] + it["hs"] + (3 if it["ess"] else 0)

# 类目内按 (评分降序, SKU编号升序) 竞争排名；硬剔除项 score=0 沉底，仅合格者参与有效名次
for ci in range(8):
    sub = [it for it in items if it["ci"] == ci]
    ranked = sorted(sub, key=lambda x: (-x["score"], x["sku"]))
    for r, it in enumerate(ranked, 1):
        it["rank"] = r if not it["hard"] else 0

for it in items:
    if it["hard"]:
        it["decision"] = "剔除"
    elif it["rank"] <= it["qmax"]:
        it["decision"] = "优先入选" if it["score"] >= 15 else "标准入选"
    else:
        it["decision"] = "备选"

dec_counts = Counter(it["decision"] for it in items)
selected_total = dec_counts["优先入选"] + dec_counts["标准入选"]
assert dec_counts == {"剔除": 117, "标准入选": 150, "优先入选": 64, "备选": 29}, dec_counts
assert SKU_TARGET_MIN <= selected_total <= SKU_TARGET_MAX, selected_total

# ============================================================
# 三、周销量/库存/毛利与陈列动线派生量
# ============================================================
def facing_of(days):
    if days <= 20:
        return 3
    if days <= 40:
        return 2
    return 1


def zone_of(days):
    if days <= 20:
        return "A区"
    if days <= 40:
        return "B区"
    return "C区"


for it in items:
    it["facing"] = facing_of(it["days"])
    it["width"] = D(it["facing"]) * D("0.25")
    it["zone"] = zone_of(it["days"])
    it["std_qty"] = max(4, int(1500 / it["days"] * float(it["vel"]) + 0.5))
    it["comm_qty"] = max(1, int(D(it["std_qty"]) * it["cfac"] + D("0.5")))
    sel = it["decision"] in SELECTED
    it["w_sales"] = q2(D(it["comm_qty"]) * it["retail"]) if sel else D("0.00")
    it["w_cost"] = q2(D(it["comm_qty"]) * it["cost"]) if sel else D("0.00")
    it["w_gp"] = q2(D(it["comm_qty"]) * (it["retail"] - it["cost"])) if sel else D("0.00")
    it["w_inv"] = q2(D(it["comm_qty"]) * D(it["days"]) / D("7") * it["cost"]) if sel else D("0.00")

# float 路径与 Decimal 路径一致性抽查（Excel 实算按 IEEE754 double）
for it in items:
    assert int(float(it["std_qty"]) * float(it["cfac"]) + 0.5) == it["comm_qty"], it["sku"]

ZCAP = {"A区": D("26"), "B区": D("56"), "C区": D("30")}
ZONE_ORDER = ["A区", "B区", "C区"]


def reason_text(it):
    if it["decision"] == "剔除":
        causes = []
        if it["days"] > 60:
            causes.append(f"周转{it['days']}天>60")
        if it["mot"] < 50:
            causes.append(f"动销{it['mot']}%<50")
        if it["pack"] == "大包装":
            causes.append(f"大包装{'有' if it['alt'] else '无'}小包装替代")
        return "硬条件剔除：" + "；".join(causes)
    if it["decision"] == "备选":
        return (f"{it['tg']}/{it['mg']}/{it['pg']}/{it['hg']}；评分{it['score']}；"
                f"名次{it['rank']}>配额{it['qmax']}；备选待补位")
    tag = "优先" if it["decision"] == "优先入选" else "标准"
    ess = "；社区必需品" if it["ess"] else ""
    return (f"{it['tg']}/{it['mg']}/{it['pg']}/{it['hg']}；评分{it['score']}；"
            f"名次{it['rank']}/{it['qmax']}；{tag}入选{ess}")


# ============================================================
# 四、附件01-03：候选池主数据、配置基准与类目配额、周转动销证据
# ============================================================
wb = openpyxl.Workbook()
ws1 = wb.active
ws1.title = "主数据明细"
master_rows = []
for it in items:
    master_rows.append([
        it["sku"], it["code"], it["cat"], it["product"], it["pack"],
        ("是" if it["alt"] else "否") if it["pack"] == "大包装" else "—",
        it["cost"], it["retail"], f"候选池冻结导出·{EVIDENCE_CUTOFF.isoformat()}",
    ])
write_table(ws1, 1,
            ["SKU编号", "类目代码", "类目名称", "品名", "包装类型", "小包装替代标记",
             "成本价元", "零售价元", "证据位置"],
            master_rows, fmts={7: NUM2_FMT, 8: NUM2_FMT},
            widths=[12, 10, 14, 30, 10, 14, 12, 12, 30],
            title=f"{ENTITY} · {STORE_NAME} 门店候选SKU主数据总账（{len(master_rows)}个）",
            notes=["候选池于2026-04-03冻结，覆盖8大类目母婴高频商品；大包装SKU的小包装替代标记表示同系列存在小包装/试用装替代货源。"])

ws2 = wb.create_sheet("类目候选汇总")
cat_rows = []
for code, name, qmin, qmax, psz, heat, pb, cfac, vel, off in CATS:
    sub = [it for it in items if it["code"] == code]
    rets = [it["retail"] for it in sub]
    costs = [it["cost"] for it in sub]
    gp = [q2((r - c) / r) for r, c in zip(rets, costs)]
    cat_rows.append([code, name, len(sub), min(rets), max(rets), min(costs), max(costs),
                     q2(sum(gp) / len(gp))])
write_table(ws2, 1,
            ["类目代码", "类目名称", "候选SKU数", "零售价下限元", "零售价上限元",
             "成本价下限元", "成本价上限元", "平均毛利率"],
            cat_rows, fmts={4: NUM2_FMT, 5: NUM2_FMT, 6: NUM2_FMT, 7: NUM2_FMT, 8: PCT6_FMT},
            widths=[10, 14, 12, 14, 14, 14, 14, 12], bold_last=False,
            title=f"{ENTITY} · 候选池类目汇总（{len(cat_rows)}类目）",
            notes=["汇总仅为候选池静态属性描述，不含选品结论；选品分级见交付物。"])

ws3 = wb.create_sheet("开业筹备节点")
node_rows = [
    ["N01", "周转动销证据截止", EVIDENCE_CUTOFF, "商品企划组", "近12周POS与库存周转数据"],
    ["N02", "候选池冻结", date(2026, 4, 3), "商品企划组", "360个候选SKU主数据总账"],
    ["N03", "选品规则评审", REVIEW_DATE, "商品企划组+门店运营", "筛选适配规则矩阵签字版"],
    ["N04", "商品范围配置冻结", FREEZE_DATE, "门店商品负责人", "选品结论与陈列动线图"],
    ["N05", "首批到货", date(2026, 4, 25), "供应链", "入选SKU首批铺货"],
    ["N06", "计划开业", OPEN_DATE, "门店运营", "社区精选店正式营业"],
    ["N07", "开业首月复盘", REVIEW2_DATE, "门店商品负责人", "缺口类目与动线复盘报告"],
]
write_table(ws3, 1,
            ["节点编号", "节点", "计划日期", "责任方", "交付物"],
            node_rows, fmts={3: DATE_FMT}, widths=[10, 22, 12, 22, 40],
            title=f"{ENTITY} · {STORE_NAME} 开业筹备节点",
            notes=["商品范围配置须在N04冻结前完成评审，首批到货覆盖全部入选SKU。"])
wb.save(os.path.join(ATT, "附件01_门店候选SKU主数据总账.xlsx"))
print("att01 done")

wb = openpyxl.Workbook()
ws1 = wb.active
ws1.title = "店型基准与运营目标"
base_rows = [
    ["门店名称", STORE_NAME, "门店编号", STORE_CODE],
    ["店型定位", "社区精选店：15分钟生活圈高频刚需，SKU精简、周转优先", "卖场面积", "约140㎡"],
    ["SKU总量目标", f"{SKU_TARGET_MIN}-{SKU_TARGET_MAX}个（社区精选精简，非全品类）", "定价带", "主力零售≤¥200；试用装¥19-39引流"],
    ["周转目标", "优先入选周转≤30天；准入上限≤60天；低周转>60天剔除", "动销目标", "动销率≥50%准入；≥70%为高动销"],
    ["毛利率目标", "≥33%（按周毛利/周销售额口径）", "陈列原则", "高周转前置A区；面宽=面位×0.25m"],
    ["数据口径", f"周转动销证据周期为近12周，截止{EVIDENCE_CUTOFF.isoformat()}", "评审节点", f"选品评审{REVIEW_DATE.isoformat()}；配置冻结{FREEZE_DATE.isoformat()}；计划开业{OPEN_DATE.isoformat()}"],
]
write_table(ws1, 1, ["项目", "基准/目标", "项目", "基准/目标"], base_rows,
            widths=[16, 60, 16, 60],
            title=f"{ENTITY} · 社区精选店配置基准（{CONFIG_VERSION}）",
            notes=["本店为社区精选店：在标准店全品类基础上做SKU精简与高周转筛选，区别于T5标准店全品类铺货与T7季节主题店主题化选品。"])

ws2 = wb.create_sheet("类目配额与参数表")
quota_rows = []
for code, name, qmin, qmax, psz, heat, pb, cfac, vel, off in CATS:
    quota_rows.append([code, name, qmin, qmax, float(cfac), float(vel)])
quota_rows.append(["合计", "—", sum(c[2] for c in CATS), sum(c[3] for c in CATS), "—", "—"])
write_table(ws2, 1,
            ["类目代码", "类目名称", "配额下限", "配额上限", "社区系数", "周转效率系数"],
            quota_rows, fmts={3: INT_FMT, 4: INT_FMT, 5: RATIO6_FMT, 6: RATIO6_FMT},
            widths=[10, 14, 12, 12, 12, 14], bold_last=True,
            title=f"{ENTITY} · 类目配额与参数表（8类目）",
            notes=["配额下限为社区精选店该类目保底SKU数，配额上限为截断上限；社区系数用于标准店周均销量向社区店的折算。"])

ws3 = wb.create_sheet("测算口径")
calc_rows = [
    ["预计周销量件", "社区预估周均销量 = 标准店周均销量 × 社区系数（四舍五入取整）", "附件03周均销量×附件02社区系数"],
    ["周销售额元", "周销售额 = 预计周销量件 × 零售价", "SUM(预计周销量×零售价)"],
    ["周成本额元", "周成本额 = 预计周销量件 × 成本价", "SUM(预计周销量×成本价)"],
    ["周毛利额元", "周毛利额 = 预计周销量件 × (零售价 - 成本价) = 周销售额 - 周成本额", "勾稽校验差=0"],
    ["预计库存金额元", "预计库存金额 = 预计周销量件 × 周转天数 ÷ 7 × 单位成本", "按周转天数折算库存占用"],
    ["毛利率", "毛利率 = 周毛利额合计 ÷ 周销售额合计", "目标≥33%"],
]
write_table(ws3, 1, ["指标", "测算口径", "数据来源"], calc_rows,
            widths=[18, 80, 40],
            title=f"{ENTITY} · 社区精选店测算口径",
            notes=["仅对入选SKU（优先入选+标准入选）汇总销售/库存/毛利；备选与剔除SKU不计入门店经营测算。"])
wb.save(os.path.join(ATT, "附件02_社区精选店配置基准与类目配额.xlsx"))
print("att02 done")

wb = openpyxl.Workbook()
ws1 = wb.active
ws1.title = "周转动销明细"
tm_rows = []
for it in items:
    tm_rows.append([it["sku"], it["days"], it["mot"], it["std_qty"],
                    f"近12周（{date(2026, 1, 5).isoformat()}至{EVIDENCE_CUTOFF.isoformat()}）",
                    "门店POS+库存周转系统"])
write_table(ws1, 1,
            ["SKU编号", "周转天数", "动销率%", "标准店周均销量件", "证据周期", "数据来源"],
            tm_rows, fmts={2: INT_FMT, 3: INT_FMT, 4: INT_FMT},
            widths=[12, 12, 12, 18, 40, 24],
            title=f"{ENTITY} · 周转动销证据台账（{len(tm_rows)}个SKU）",
            notes=["周转天数=平均库存÷日均销量；动销率=近90天有销售记录天数占比；周均销量=近12周平均值。"])

ws2 = wb.create_sheet("证据口径说明")
evi_rows = [
    ["周转天数", "SKU平均库存数量 ÷ 日均销量，单位天；越小周转越快", "≤30天为高周转，31-45达标，46-60观察，>60低周转剔除"],
    ["动销率", "近90天内有销售出库记录的天数 ÷ 90 × 100%", "≥70%高动销，60-69达标，50-59观察，<50低动销剔除"],
    ["标准店周均销量", "同SKU在标准店近12周周均销售件数", "经附件02社区系数折算为社区店预估周销量"],
    ["证据周期", "2026-01-05至2026-03-31共12周", "覆盖春节后正常销售周期"],
]
write_table(ws2, 1, ["指标", "口径定义", "分级/用途"], evi_rows,
            widths=[20, 60, 60],
            title=f"{ENTITY} · 周转动销证据口径说明")
wb.save(os.path.join(ATT, "附件03_周转动销证据台账.xlsx"))
print("att03 done")

# ============================================================
# 五、附件04-05：筛选适配规则矩阵、本地化需求与陈列动线证据
# ============================================================
wb = openpyxl.Workbook()
ws1 = wb.active
ws1.title = "周转筛选规则"
turn_rows = [
    ["高周转", "周转天数 ≤ 30天", "周转分4分", "社区精选店优先保障的高频周转商品"],
    ["达标周转", "周转天数 31-45天（含45恰压线）", "周转分3分", "满足社区店周转要求的主力区间"],
    ["观察周转", "周转天数 46-60天（含60恰压线）", "周转分2分", "可入选但需配额内竞争，动销/热度决定去留"],
    ["低周转", "周转天数 > 60天（61起即低周转下限）", "周转分1分", "触发硬剔除，不进入配额竞争"],
    ["硬剔除线", "周转天数 > 60天 一票剔除", "—", "与动销/包装硬剔除为OR关系，任一命中即剔除"],
]
write_table(ws1, 1, ["周转等级", "判定区间", "评分权重", "社区精选店口径"], turn_rows,
            widths=[14, 40, 12, 60],
            title="周转筛选规则（恰压线含边界值）",
            notes=["边界值含本数：45天属达标周转、60天属观察周转、61天起属低周转并剔除。"])

ws2 = wb.create_sheet("动销筛选规则")
mot_rows = [
    ["高动销", "动销率 ≥ 70%", "动销分4分", "动销充分，优先保障陈列面位"],
    ["达标动销", "动销率 60-69%", "动销分3分", "动销合格的主力区间"],
    ["观察动销", "动销率 50-59%（含50恰压线）", "动销分2分", "可入选但需配额内竞争"],
    ["低动销", "动销率 < 50%", "动销分1分", "触发硬剔除，不进入配额竞争"],
    ["硬剔除线", "动销率 < 50% 一票剔除", "—", "动销不足的SKU不占用社区店有限陈列资源"],
]
write_table(ws2, 1, ["动销等级", "判定区间", "评分权重", "社区精选店口径"], mot_rows,
            widths=[14, 40, 12, 60],
            title="动销筛选规则（恰压线含边界值）",
            notes=["边界值含本数：70%属高动销、50%属观察动销、49%起属低动销并剔除。"])

ws3 = wb.create_sheet("包装适配规则")
pack_rows = [
    ["小包装", "适配优先", 4, "社区店动线友好，试用/复购转化率高"],
    ["试用装", "适配优先", 4, "低门槛引流款，承担新客试用与复购转化"],
    ["标准装·零售≤200", "适配标准", 3, "主力规格，价格带匹配社区家庭日常采购"],
    ["标准装·零售>200", "偏大关注", 2, "单价偏高挤压社区家庭预算，需热度/动销补偿"],
    ["大包装", "以小包装替代/不适配", "2或1", "社区店不直接铺大包装；有小包装替代标记的由替代SKU承接，无替代标记计入适配缺口"],
]
write_table(ws3, 1, ["包装类型", "适配判定", "包装分", "社区精选店口径"], pack_rows,
            widths=[18, 22, 10, 66],
            title="包装适配规则（小包装/试用装适配）",
            notes=["大包装SKU一律不直接入选：有小包装替代标记的包装分2分、无替代标记1分，且均触发硬剔除；零售价恰200元属适配标准上限。"])

ws4 = wb.create_sheet("配额截断与评分规则")
score_rows = [
    ["周转分", "高周转4/达标周转3/观察周转2/低周转1", "周转天数分级"],
    ["动销分", "高动销4/达标动销3/观察动销2/低动销1", "动销率分级"],
    ["包装分", "适配优先4/适配标准3/偏大关注2/以小包装替代2/不适配1", "包装类型与零售价分级"],
    ["热度分", "高热4/中热3/低热2/冷门1", "社区热度指数分级"],
    ["必需品加分", "社区必需品 +3", "附件05必需品清单命中"],
    ["硬剔除", "周转>60天 或 动销<50% 或 大包装 → 评分0、直接剔除", "三条件OR关系"],
    ["综合评分", "评分 = 周转分+动销分+包装分+热度分+必需品加分（剔除项为0）", "满分19"],
    ["类目内排名", "按评分降序、SKU编号升序竞争排名（同分按编号小者优先）", "名次唯一"],
    ["配额截断", "名次 ≤ 类目配额上限 → 入选；名次 > 配额上限 → 备选", "配额上限见附件02"],
    ["优先/标准", "入选中评分 ≥15 → 优先入选；<15 → 标准入选", "优先入选为高热高动销主力"],
]
write_table(ws4, 1, ["规则项", "规则内容", "说明"], score_rows,
            widths=[16, 80, 30],
            title="配额截断与综合评分规则",
            notes=["评分只在合格（未硬剔除）SKU间竞争；备选为配额外第一顺位补位，开业后按动销表现递补。"])

ws5 = wb.create_sheet("陈列动线规则")
disp_rows = [
    ["陈列面位", "周转天数 ≤20天→3个面位；21-40天→2个面位；>40天→1个面位", "高周转前置原则"],
    ["陈列分区", "A区=周转≤20天；B区=21-40天；C区=>40天", "与面位规则同源"],
    ["陈列面宽", "陈列面宽m = 陈列面位 × 0.25m", "标准货架排面宽"],
    ["分区预算", "A区26m/B区56m/C区30m，合计112m", "见附件05店铺平面图"],
    ["动线原则", "高周转前置A区、必需品可达、试用装引流位靠近收银", "社区店动线优化"],
]
write_table(ws5, 1, ["规则项", "规则内容", "说明"], disp_rows,
            widths=[14, 80, 30],
            title="陈列动线与面积预算规则",
            notes=["陈列面位/分区仅对入选SKU计算；备选与剔除SKU不计入陈列面积需求。"])
wb.save(os.path.join(ATT, "附件04_精简筛选与小包装适配规则矩阵.xlsx"))
print("att04 done")

wb = openpyxl.Workbook()
ws1 = wb.active
ws1.title = "社区住户画像"
comm_rows = [
    ["社区类型", "静安区成熟居住社区，15分钟生活圈", "0-6岁儿童家庭占比", "约38%"],
    ["月均母婴快消支出", "约¥1,150/家庭", "高频刚需类目", "纸尿裤/湿巾/辅食/洗护"],
    ["中频类目", "寝居用品/喂养器具", "低频长尾类目", "服饰鞋帽/玩具益智/出行用品"],
    ["采购偏好", "小包装复购、试用装尝鲜、必需品一站配齐", "价格敏感度", "主力零售带≤¥200"],
    ["到店动线", "高周转前置、必需品可达、试用装引流靠收银", "复购周期", "纸尿裤/辅食7-14天"],
]
write_table(ws1, 1, ["画像维度", "画像内容", "画像维度", "画像内容"], comm_rows,
            widths=[20, 56, 20, 40],
            title=f"{ENTITY} · {STORE_NAME} 社区住户画像",
            notes=["画像来自社区客流调研与会员数据，支撑类目热度与必需品清单的确定。"])

ws2 = wb.create_sheet("类目需求热度调查")
heat_rows = []
for code, name, qmin, qmax, psz, heat, pb, cfac, vel, off in CATS:
    heat_rows.append([code, name, heat, "社区到店问卷+线上搜索热度指数（0-100）"])
write_table(ws2, 1, ["类目代码", "类目名称", "需求热度指数", "调查口径"], heat_rows,
            fmts={3: INT_FMT}, widths=[10, 14, 14, 50],
            title="类目需求热度调查（0-100）",
            notes=["热度指数为社区需求强度：纸尿裤湿巾/奶粉辅食为刚需高热，服饰鞋帽/寝居用品相对偏低，构成本地化缺口分析基准。"])

ws3 = wb.create_sheet("SKU社区热度指数")
heat_sku_rows = [[it["sku"], it["heat"]] for it in items]
write_table(ws3, 1, ["SKU编号", "社区热度指数"], heat_sku_rows,
            fmts={2: INT_FMT}, widths=[12, 14],
            title=f"{ENTITY} · SKU社区热度指数（{len(heat_sku_rows)}个）",
            notes=["SKU热度=类目热度±社区标签命中微调，用于热度分级与评分。"])

ws4 = wb.create_sheet("社区必需品清单")
ess_rows = [[it["sku"], it["product"], "社区必需品：高频刚需/应急刚需"] for it in items if it["ess"]]
write_table(ws4, 1, ["SKU编号", "品名", "必需理由"], ess_rows,
            widths=[12, 34, 40],
            title=f"{ENTITY} · 社区必需品清单（{len(ess_rows)}个）",
            notes=["必需品清单来自社区到店问卷必需品勾选与复购数据；命中必需品加3分，未入选必需品计入本地化缺口。"])

ws5 = wb.create_sheet("店铺平面与分区预算")
zone_rows = [
    ["A区", "周转≤20天高周转前置区", "26m", "靠近入口主通道"],
    ["B区", "周转21-40天主力区", "56m", "卖场中部主货架"],
    ["C区", "周转>40天长尾区", "30m", "靠近后场与收银"],
    ["合计", "—", "112m", "卖场约140㎡，货架面宽预算合计112m"],
]
write_table(ws5, 1, ["分区", "陈列定义", "面宽预算", "位置说明"], zone_rows,
            widths=[8, 30, 12, 30], bold_last=True,
            title=f"{ENTITY} · 店铺平面与陈列分区预算",
            notes=["面宽预算为输入约束；入选SKU按周转天数分区、面位×0.25m折算面宽需求，利用率>100%为超编预警。"])
wb.save(os.path.join(ATT, "附件05_本地化需求与陈列动线证据.xlsx"))
print("att05 done")

# ============================================================
# 六、交付物：社区精选店商品范围配置报告（真实公式+缓存）
# ============================================================
FORMULA_CACHE.clear()
wb = openpyxl.Workbook()
ws_sum = wb.active
ws_sum.title = "配置结论总览"
ws_param = wb.create_sheet("类目参数基准")
ws_detail = wb.create_sheet("SKU选品决策明细")
ws_cat = wb.create_sheet("类目配额与缺口分析")
ws_case = wb.create_sheet("本地化需求匹配判例库")
ws_zone = wb.create_sheet("陈列动线与面积预算")
ws_fin = wb.create_sheet("销售库存毛利测算")
ws_report = wb.create_sheet("配置报告与后续动作")

DATA_FIRST = 4
DATA_LAST = DATA_FIRST + len(items) - 1          # 363
PARAM_FIRST = 4
PARAM_LAST = PARAM_FIRST + len(CATS) - 1         # 11
CAT_FIRST = 4
CAT_LAST = CAT_FIRST + len(CATS) - 1             # 11
DETAIL_SHEET = "SKU选品决策明细"
PARAM_SHEET = "类目参数基准"
CAT_SHEET = "类目配额与缺口分析"

# ---- Sheet2 类目参数基准（VLOOKUP 唯一事实源）----
param_header = ["类目代码", "类目名称", "配额下限", "配额上限", "需求热度", "社区系数", "周转效率系数"]
for ccol, h in enumerate(param_header, 1):
    put(ws_param, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_param.cell(row=1, column=1, value=f"{ENTITY} · {BATCH} 类目参数基准").font = TITLE_FONT
ws_param.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(param_header))
for ri, (code, name, qmin, qmax, psz, heat, pb, cfac, vel, off) in enumerate(CATS, PARAM_FIRST):
    vals = [code, name, qmin, qmax, heat, float(cfac), float(vel)]
    for col, val in enumerate(vals, 1):
        fmt = INT_FMT if col in {3, 4, 5} else RATIO6_FMT
        put(ws_param, ri, col, val, fmt=fmt)
param_total_row = PARAM_LAST + 1
put(ws_param, param_total_row, 1, "合计", bold=True)
put(ws_param, param_total_row, 3, (f"=SUM(C{PARAM_FIRST}:C{PARAM_LAST})", sum(c[2] for c in CATS)),
    fmt=INT_FMT, bold=True)
put(ws_param, param_total_row, 4, (f"=SUM(D{PARAM_FIRST}:D{PARAM_LAST})", sum(c[3] for c in CATS)),
    fmt=INT_FMT, bold=True)
autowidth(ws_param, [10, 14, 12, 12, 12, 12, 14])
wrap_all(ws_param)

# ---- Sheet3 SKU选品决策明细（360行）----
detail_header = ["SKU编号", "类目代码", "类目名称", "品名", "包装类型", "小包装替代标记",
                 "成本价元", "零售价元", "社区必需品标记", "社区热度指数", "周转天数", "动销率%",
                 "标准店周均销量件", "周转等级", "动销等级", "包装适配", "热度等级", "硬剔除标记",
                 "综合评分", "选品名次", "配额上限", "社区系数", "选品结论", "预计周销量件",
                 "周销售额元", "周成本额元", "周毛利额元", "预计库存金额元", "陈列面位",
                 "陈列面宽m", "陈列分区", "入选依据"]
for ccol, h in enumerate(detail_header, 1):
    put(ws_detail, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_detail.cell(row=1, column=1, value=f"{ENTITY} · {BATCH} SKU选品决策明细（360个候选）").font = TITLE_FONT
ws_detail.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(detail_header))

for i, it in enumerate(items, DATA_FIRST):
    r = i
    alt_mark = ("是" if it["alt"] else "否") if it["pack"] == "大包装" else "—"
    vals = [
        it["sku"], it["code"], it["cat"], it["product"], it["pack"], alt_mark,
        it["cost"], it["retail"], ("是" if it["ess"] else "否"), it["heat"], it["days"], it["mot"],
        it["std_qty"],
        (f'=IF(K{r}<=30,"高周转",IF(K{r}<=45,"达标周转",IF(K{r}<=60,"观察周转","低周转")))', it["tg"]),
        (f'=IF(L{r}>=70,"高动销",IF(L{r}>=60,"达标动销",IF(L{r}>=50,"观察动销","低动销")))', it["mg"]),
        (f'=IF(OR(E{r}="小包装",E{r}="试用装"),"适配优先",IF(E{r}="标准装",IF(H{r}<=200,"适配标准","偏大关注"),'
         f'IF(F{r}="是","以小包装替代","不适配")))', it["pg"]),
        (f'=IF(J{r}>=80,"高热",IF(J{r}>=65,"中热",IF(J{r}>=50,"低热","冷门")))', it["hg"]),
        (f'=IF(OR(K{r}>60,L{r}<50,E{r}="大包装"),"是","否")', "是" if it["hard"] else "否"),
        (f'=IF(R{r}="是",0,IF(N{r}="高周转",4,IF(N{r}="达标周转",3,2))'
         f'+IF(O{r}="高动销",4,IF(O{r}="达标动销",3,2))'
         f'+IF(P{r}="适配优先",4,IF(P{r}="适配标准",3,IF(P{r}="偏大关注",2,1)))'
         f'+IF(Q{r}="高热",4,IF(Q{r}="中热",3,IF(Q{r}="低热",2,1)))'
         f'+IF(I{r}="是",3,0))', it["score"]),
        (f'=IF(R{r}="是",0,1+COUNTIFS($B${DATA_FIRST}:$B${DATA_LAST},$B{r},'
         f'$S${DATA_FIRST}:$S${DATA_LAST},">"&$S{r})'
         f'+COUNTIFS($B${DATA_FIRST}:$B${DATA_LAST},$B{r},'
         f'$S${DATA_FIRST}:$S${DATA_LAST},$S{r},$A${DATA_FIRST}:$A${DATA_LAST},"<"&$A{r}))',
         it["rank"] if not it["hard"] else 0),
        (f"=VLOOKUP($B{r},'{PARAM_SHEET}'!$A${PARAM_FIRST}:$G${PARAM_LAST},4,FALSE)", it["qmax"]),
        (f"=VLOOKUP($B{r},'{PARAM_SHEET}'!$A${PARAM_FIRST}:$G${PARAM_LAST},6,FALSE)", float(it["cfac"])),
        (f'=IF(R{r}="是","剔除",IF(T{r}<=U{r},IF(S{r}>=15,"优先入选","标准入选"),"备选"))',
         it["decision"]),
        (f"=MAX(1,ROUND(M{r}*V{r},0))", it["comm_qty"]),
        (f"=ROUND(X{r}*H{r},2)", it["w_sales"]),
        (f"=ROUND(X{r}*G{r},2)", it["w_cost"]),
        (f"=ROUND(X{r}*(H{r}-G{r}),2)", it["w_gp"]),
        (f"=ROUND(X{r}*K{r}/7*G{r},2)", it["w_inv"]),
        (f'=IF(OR(W{r}="优先入选",W{r}="标准入选"),IF(K{r}<=20,3,IF(K{r}<=40,2,1)),0)',
         it["facing"] if it["decision"] in SELECTED else 0),
        (f"=AC{r}*0.25", it["width"] if it["decision"] in SELECTED else D("0")),
        (f'=IF(AC{r}>0,IF(K{r}<=20,"A区",IF(K{r}<=40,"B区","C区")),"不入选")',
         it["zone"] if it["decision"] in SELECTED else "不入选"),
        reason_text(it),
    ]
    fmts = {7: NUM2_FMT, 8: NUM2_FMT, 10: INT_FMT, 11: INT_FMT, 12: INT_FMT, 13: INT_FMT,
            19: INT_FMT, 20: INT_FMT, 21: INT_FMT, 22: RATIO6_FMT, 24: INT_FMT,
            25: NUM2_FMT, 26: NUM2_FMT, 27: NUM2_FMT, 28: NUM2_FMT, 30: NUM2_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_detail, r, col, val, fmt=fmts.get(col))
autowidth(ws_detail, [11, 9, 12, 26, 9, 12, 10, 10, 11, 10, 9, 9, 11, 10, 10, 10, 9, 10,
                      9, 9, 9, 10, 10, 10, 11, 11, 11, 12, 9, 10, 9, 52])
wrap_all(ws_detail)

# ---- Sheet4 类目配额与缺口分析 ----
cat_header = ["类目代码", "类目名称", "配额下限", "配额上限", "需求热度", "社区系数",
              "候选数", "合格数", "选入数", "备选数", "剔除数", "覆盖率",
              "缺口指数", "缺口等级", "预计周销量件", "周销售额元", "库存金额元", "周毛利元", "毛利率"]
for ccol, h in enumerate(cat_header, 1):
    put(ws_cat, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_cat.cell(row=1, column=1, value=f"{ENTITY} · {BATCH} 类目配额与缺口分析").font = TITLE_FONT
ws_cat.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(cat_header))

DET = f"'{DETAIL_SHEET}'"
PRM = f"'{PARAM_SHEET}'"

def det_rng(col):
    return f"{DET}!${col}${DATA_FIRST}:${col}${DATA_LAST}"


cat_metrics = {}
for ri, (code, name, qmin, qmax, psz, heat, pb, cfac, vel, off) in enumerate(CATS, CAT_FIRST):
    sub = [it for it in items if it["code"] == code]
    quals = sum(1 for it in sub if not it["hard"])
    sel = sum(1 for it in sub if it["decision"] in SELECTED)
    pri = sum(1 for it in sub if it["decision"] == "优先入选")
    bak = sum(1 for it in sub if it["decision"] == "备选")
    exc = sum(1 for it in sub if it["decision"] == "剔除")
    wq = sum(it["comm_qty"] for it in sub if it["decision"] in SELECTED)
    ws_ = sum(it["w_sales"] for it in sub)
    wi = sum(it["w_inv"] for it in sub)
    wg = sum(it["w_gp"] for it in sub)
    cov = pct6_ratio(sel, qmax)
    gap = q2(D(heat) * (D(1) - D(sel) / D(qmax)))
    gap_grade = "高缺口" if gap >= 20 else ("中缺口" if gap >= 10 else ("低缺口" if gap > 0 else "无缺口"))
    cat_metrics[code] = dict(quals=quals, sel=sel, pri=pri, bak=bak, exc=exc,
                             wq=wq, ws=ws_, wi=wi, wg=wg, cov=cov, gap=gap, gap_grade=gap_grade)
    vals = [
        code, name,
        (f"=VLOOKUP($A{ri},{PRM}!$A${PARAM_FIRST}:$G${PARAM_LAST},3,FALSE)", qmin),
        (f"=VLOOKUP($A{ri},{PRM}!$A${PARAM_FIRST}:$G${PARAM_LAST},4,FALSE)", qmax),
        (f"=VLOOKUP($A{ri},{PRM}!$A${PARAM_FIRST}:$G${PARAM_LAST},5,FALSE)", heat),
        (f"=VLOOKUP($A{ri},{PRM}!$A${PARAM_FIRST}:$G${PARAM_LAST},6,FALSE)", float(cfac)),
        (f"=COUNTIF({det_rng('B')},$A{ri})", len(sub)),
        (f"=COUNTIFS({det_rng('B')},$A{ri},{det_rng('S')},\">0\")", quals),
        (f"=COUNTIFS({det_rng('B')},$A{ri},{det_rng('W')},\"优先入选\")+"
         f"COUNTIFS({det_rng('B')},$A{ri},{det_rng('W')},\"标准入选\")", sel),
        (f"=COUNTIFS({det_rng('B')},$A{ri},{det_rng('W')},\"备选\")", bak),
        (f"=COUNTIFS({det_rng('B')},$A{ri},{det_rng('W')},\"剔除\")", exc),
        (f"=IF(D{ri}>0,ROUND(I{ri}/D{ri},6),0)", cov),
        (f"=ROUND(E{ri}*(1-I{ri}/D{ri}),2)", gap),
        (f"=IF(M{ri}>=20,\"高缺口\",IF(M{ri}>=10,\"中缺口\",IF(M{ri}>0,\"低缺口\",\"无缺口\")))", gap_grade),
        (f"=SUMIFS({det_rng('X')},{det_rng('B')},$A{ri},{det_rng('W')},\"优先入选\")+"
         f"SUMIFS({det_rng('X')},{det_rng('B')},$A{ri},{det_rng('W')},\"标准入选\")", wq),
        (f"=SUMIFS({det_rng('Y')},{det_rng('B')},$A{ri},{det_rng('W')},\"优先入选\")+"
         f"SUMIFS({det_rng('Y')},{det_rng('B')},$A{ri},{det_rng('W')},\"标准入选\")", ws_),
        (f"=SUMIFS({det_rng('AB')},{det_rng('B')},$A{ri},{det_rng('W')},\"优先入选\")+"
         f"SUMIFS({det_rng('AB')},{det_rng('B')},$A{ri},{det_rng('W')},\"标准入选\")", wi),
        (f"=SUMIFS({det_rng('AA')},{det_rng('B')},$A{ri},{det_rng('W')},\"优先入选\")+"
         f"SUMIFS({det_rng('AA')},{det_rng('B')},$A{ri},{det_rng('W')},\"标准入选\")", wg),
        (f"=IF(P{ri}>0,ROUND(R{ri}/P{ri},6),0)", pct6_ratio(wg, ws_)),
    ]
    fmts = {3: INT_FMT, 4: INT_FMT, 5: INT_FMT, 6: RATIO6_FMT, 7: INT_FMT, 8: INT_FMT,
            9: INT_FMT, 10: INT_FMT, 11: INT_FMT, 12: PCT6_FMT, 13: NUM2_FMT, 15: INT_FMT,
            16: NUM2_FMT, 17: NUM2_FMT, 18: NUM2_FMT, 19: PCT6_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_cat, ri, col, val, fmt=fmts.get(col))
cat_total_row = CAT_LAST + 1
cat_totals = [
    "合计", "—",
    (f"=SUM(C{CAT_FIRST}:C{CAT_LAST})", sum(c[2] for c in CATS)),
    (f"=SUM(D{CAT_FIRST}:D{CAT_LAST})", sum(c[3] for c in CATS)),
    "—", "—",
    (f"=SUM(G{CAT_FIRST}:G{CAT_LAST})", len(items)),
    (f"=SUM(H{CAT_FIRST}:H{CAT_LAST})", sum(1 for it in items if not it["hard"])),
    (f"=SUM(I{CAT_FIRST}:I{CAT_LAST})", selected_total),
    (f"=SUM(J{CAT_FIRST}:J{CAT_LAST})", dec_counts["备选"]),
    (f"=SUM(K{CAT_FIRST}:K{CAT_LAST})", dec_counts["剔除"]),
    "—", (f"=SUM(M{CAT_FIRST}:M{CAT_LAST})", q2(sum(q2(D(c[5]) * (D(1) - D(cat_metrics[c[0]]["sel"]) / D(c[3]))) for c in CATS))),
    "—",
    (f"=SUM(O{CAT_FIRST}:O{CAT_LAST})", sum(m["wq"] for m in cat_metrics.values())),
    (f"=SUM(P{CAT_FIRST}:P{CAT_LAST})", sum(m["ws"] for m in cat_metrics.values())),
    (f"=SUM(Q{CAT_FIRST}:Q{CAT_LAST})", sum(m["wi"] for m in cat_metrics.values())),
    (f"=SUM(R{CAT_FIRST}:R{CAT_LAST})", sum(m["wg"] for m in cat_metrics.values())),
    (f"=IF(P{cat_total_row}>0,ROUND(R{cat_total_row}/P{cat_total_row},6),0)",
     pct6_ratio(sum(m["wg"] for m in cat_metrics.values()), sum(m["ws"] for m in cat_metrics.values()))),
]
for col, val in enumerate(cat_totals, 1):
    fmt = INT_FMT if col in {3, 4, 7, 8, 9, 10, 11, 15} else NUM2_FMT if col in {13, 16, 17, 18} else PCT6_FMT if col == 19 else None
    put(ws_cat, cat_total_row, col, val, fmt=fmt, bold=True)
autowidth(ws_cat, [10, 12, 10, 10, 10, 10, 9, 9, 9, 9, 9, 10, 10, 10, 12, 12, 12, 12, 10])
wrap_all(ws_cat)

# ---- Sheet5 本地化需求匹配判例库 ----
def find_sku(pred):
    return next(it for it in items if pred(it))


case_specs = [
    ("NB-041", "配额恰压线判例：同分SKU编号决胜", "NB-041与NB-042同为评分12分，按SKU编号升序NB-041名次32入选、NB-042名次33备选"),
    ("NB-042", "配额恰压线判例：同分SKU编号决胜", "NB-042与NB-041同分，名次33>配额上限32，列入备选待补位"),
    ("WC-035", "包装恰压线判例：零售恰200元", "标准装零售价200.00元为适配标准上限，评分17获优先入选"),
    ("NB-035", "包装恰压线判例：零售恰200元", "标准装零售价200.00元为适配标准上限，评分13获标准入选"),
    ("NB-018", "周转恰压线判例：45天上限", "周转45天属达标周转上限，评分15获优先入选"),
    ("WC-042", "周转恰压线判例：46天下限", "周转46天属观察周转下限，评分13获标准入选"),
    ("AP-043", "周转恰压线判例：60天上限", "周转60天属观察周转上限，服饰鞋帽缺口类目内名次2获标准入选"),
    ("NB-044", "周转恰压线判例：61天下限剔除", "周转61天属低周转下限，触发硬剔除不进入配额竞争"),
    ("TY-003", "周转恰压线判例：30天上限", "周转30天属高周转上限，评分15获优先入选"),
    ("NB-027", "动销恰压线判例：50%下限", "动销率50%属观察动销下限，评分12获标准入选"),
    ("NF-045", "动销恰压线判例：50%下限", "动销率50%属观察动销下限，评分15获优先入选"),
    ("NF-009", "动销恰压线判例：70%下限", "动销率70%属高动销下限，评分16获优先入选"),
    ("NB-037", "热度恰压线判例：80下限", "社区热度80属高热下限，叠加必需品评分17居NB类目第1"),
    ("AP-014", "热度恰压线判例：50下限", "社区热度50属低热下限，服饰鞋帽缺口类目内仍获标准入选"),
    ("AP-034", "缺口类目判例：服饰鞋帽高分优先", "服饰鞋帽合格数18<配额下限24，评分16的AP-034仍获优先入选"),
    ("NB-001", "必需品缺口判例：社区必需未入选", "社区必需品但动销率48%<50%触发硬剔除，计入本地化缺口清单"),
]
extra_cases = []
big_alt = find_sku(lambda it: it["pack"] == "大包装" and it["alt"] and it["decision"] == "剔除")
big_no = find_sku(lambda it: it["pack"] == "大包装" and not it["alt"] and it["decision"] == "剔除")
extra_cases.append((big_alt["sku"], "包装适配判例：大包装有小包装替代", "大包装SKU一律不直接入选；有小包装替代标记的由替代SKU承接需求"))
extra_cases.append((big_no["sku"], "包装适配判例：大包装无小包装替代", "大包装且无小包装替代标记，计入适配缺口关注"))
case_rows = []
for seq, (sku, ctype, note) in enumerate(case_specs + extra_cases, 1):
    it = next(x for x in items if x["sku"] == sku)
    metrics = f"周转{it['days']}天/{it['tg']}；动销{it['mot']}%/{it['mg']}；{it['pg']}；热度{it['heat']}/{it['hg']}；评分{it['score']}；名次{it['rank']}"
    rule = "附件04周转/动销/包装/热度/配额规则"
    case_rows.append([f"CASE-{seq:02d}", sku, it["cat"], ctype, metrics, rule, it["decision"], note])
case_header = ["判例编号", "SKU编号", "类目", "判例类型", "关键指标", "规则依据", "判定结果", "说明"]
for ccol, h in enumerate(case_header, 1):
    put(ws_case, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_case.cell(row=1, column=1, value=f"{ENTITY} · {BATCH} 本地化需求匹配判例库").font = TITLE_FONT
ws_case.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(case_header))
for ri, row in enumerate(case_rows, DATA_FIRST):
    for col, val in enumerate(row, 1):
        put(ws_case, ri, col, val)
autowidth(ws_case, [10, 11, 12, 30, 60, 24, 10, 56])
wrap_all(ws_case)

# ---- Sheet6 陈列动线与面积预算 ----
zone_defs = {"A区": "周转≤20天高周转前置区", "B区": "周转21-40天主力区", "C区": "周转>40天长尾区"}
for ccol, h in enumerate(["分区", "陈列定义", "面宽预算m", "入选SKU数", "面宽需求m", "利用率", "状态"], 1):
    put(ws_zone, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_zone.cell(row=1, column=1, value=f"{ENTITY} · {BATCH} 陈列动线与面积预算").font = TITLE_FONT
ws_zone.merge_cells(start_row=1, start_column=1, end_row=1, end_column=7)
zone_stats = {}
for zi, z in enumerate(ZONE_ORDER, DATA_FIRST):
    sub = [it for it in items if it["zone"] == z and it["decision"] in SELECTED]
    n = len(sub)
    w = sum(it["width"] for it in sub)
    cap = ZCAP[z]
    zone_stats[z] = dict(n=n, w=w, cap=cap, util=pct6_ratio(w, cap),
                         avg_days=(sum(D(it["days"]) for it in sub) / D(n)).quantize(D("0.1"), rounding=ROUND_HALF_UP) if n else D("0"),
                         avg_mot=(sum(D(it["mot"]) for it in sub) / D(n)).quantize(D("0.1"), rounding=ROUND_HALF_UP) if n else D("0"),
                         avg_heat=(sum(D(it["heat"]) for it in sub) / D(n)).quantize(D("0.1"), rounding=ROUND_HALF_UP) if n else D("0"))
    status = "超编预警" if w > cap else ("恰好满载" if abs(w - cap) <= D("0.0001") else
             ("合理" if w >= cap * D("0.85") else "偏松"))
    vals = [
        z, zone_defs[z], float(cap),
        (f"=COUNTIF({DET}!$AE${DATA_FIRST}:$AE${DATA_LAST},$A{zi})", n),
        (f"=SUMIF({DET}!$AE${DATA_FIRST}:$AE${DATA_LAST},$A{zi},{DET}!$AD${DATA_FIRST}:$AD${DATA_LAST})", w),
        (f"=ROUND(E{zi}/C{zi},6)", pct6_ratio(w, cap)),
        (f'=IF(E{zi}>C{zi}+0.0001,"超编预警",IF(ABS(E{zi}-C{zi})<=0.0001,"恰好满载",'
         f'IF(E{zi}>=C{zi}*0.85,"合理","偏松")))', status),
    ]
    fmts = {3: NUM2_FMT, 4: INT_FMT, 5: NUM2_FMT, 6: PCT6_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_zone, zi, col, val, fmt=fmts.get(col))
zone_total_row = DATA_FIRST + len(ZONE_ORDER)  # row 7
zt_n = sum(zone_stats[z]["n"] for z in ZONE_ORDER)
zt_w = sum(zone_stats[z]["w"] for z in ZONE_ORDER)
zt_cap = sum(ZCAP.values())
zt_status = "超编预警" if zt_w > zt_cap else ("恰好满载" if abs(zt_w - zt_cap) <= D("0.0001") else
              ("合理" if zt_w >= zt_cap * D("0.85") else "偏松"))
zone_total_vals = [
    "合计", "—", float(zt_cap),
    (f"=SUM(D{DATA_FIRST}:D{zone_total_row - 1})", zt_n),
    (f"=SUM(E{DATA_FIRST}:E{zone_total_row - 1})", zt_w),
    (f"=ROUND(E{zone_total_row}/C{zone_total_row},6)", pct6_ratio(zt_w, zt_cap)),
    (f'=IF(E{zone_total_row}>C{zone_total_row}+0.0001,"超编预警",IF(ABS(E{zone_total_row}-C{zone_total_row})<=0.0001,"恰好满载",'
     f'IF(E{zone_total_row}>=C{zone_total_row}*0.85,"合理","偏松")))', zt_status),
]
for col, val in enumerate(zone_total_vals, 1):
    fmt = NUM2_FMT if col == 3 else INT_FMT if col == 4 else NUM2_FMT if col == 5 else PCT6_FMT if col == 6 else None
    put(ws_zone, zone_total_row, col, val, fmt=fmt, bold=True)

# 面位结构统计（仅入选SKU，陈列面位>0）
face_header_row = zone_total_row + 3
for ccol, h in enumerate(["陈列面位", "入选SKU数", "面宽合计m", "面宽占比"], 1):
    put(ws_zone, face_header_row, ccol, h, bold=True, fill=HDR_FILL)
face_rows = []
for fi, f in enumerate((3, 2, 1), face_header_row + 1):
    sub = [it for it in items if it["decision"] in SELECTED and it["facing"] == f]
    fn = len(sub)
    fw = sum(it["width"] for it in sub)
    face_rows.append([f, fn, fw])
    vals = [
        f,
        (f"=COUNTIF({DET}!$AC${DATA_FIRST}:$AC${DATA_LAST},{fi})", fn),
        (f"=SUMIF({DET}!$AC${DATA_FIRST}:$AC${DATA_LAST},{fi},{DET}!$AD${DATA_FIRST}:$AD${DATA_LAST})", fw),
        (f"=ROUND(C{fi}/$E${zone_total_row},6)", pct6_ratio(fw, zt_w)),
    ]
    for col, val in enumerate(vals, 1):
        fmt = INT_FMT if col in {1, 2} else NUM2_FMT if col == 3 else PCT6_FMT
        put(ws_zone, fi, col, val, fmt=fmt)
face_total_row = face_header_row + 4
put(ws_zone, face_total_row, 1, "合计", bold=True)
put(ws_zone, face_total_row, 2, (f"=SUM(B{face_header_row + 1}:B{face_total_row - 1})", sum(r[1] for r in face_rows)),
    fmt=INT_FMT, bold=True)
put(ws_zone, face_total_row, 3, (f"=SUM(C{face_header_row + 1}:C{face_total_row - 1})", zt_w),
    fmt=NUM2_FMT, bold=True)
put(ws_zone, face_total_row, 4, (f"=ROUND(C{face_total_row}/$E${zone_total_row},6)", pct6_ratio(zt_w, zt_w)),
    fmt=PCT6_FMT, bold=True)

# 分区周转质量（仅入选SKU）
qual_header_row = face_total_row + 3
for ccol, h in enumerate(["分区", "入选SKU数", "平均周转天数", "平均动销率%", "平均热度指数"], 1):
    put(ws_zone, qual_header_row, ccol, h, bold=True, fill=HDR_FILL)
for qi, z in enumerate(ZONE_ORDER, qual_header_row + 1):
    st = zone_stats[z]
    vals = [
        z,
        (f"=COUNTIF({DET}!$AE${DATA_FIRST}:$AE${DATA_LAST},$A{qi})", st["n"]),
        (f"=ROUND(AVERAGEIFS({DET}!$K${DATA_FIRST}:$K${DATA_LAST},{DET}!$AE${DATA_FIRST}:$AE${DATA_LAST},$A{qi}),1)", float(st["avg_days"])),
        (f"=ROUND(AVERAGEIFS({DET}!$L${DATA_FIRST}:$L${DATA_LAST},{DET}!$AE${DATA_FIRST}:$AE${DATA_LAST},$A{qi}),1)", float(st["avg_mot"])),
        (f"=ROUND(AVERAGEIFS({DET}!$J${DATA_FIRST}:$J${DATA_LAST},{DET}!$AE${DATA_FIRST}:$AE${DATA_LAST},$A{qi}),1)", float(st["avg_heat"])),
    ]
    fmts = {2: INT_FMT, 3: NUM2_FMT, 4: NUM2_FMT, 5: NUM2_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_zone, qi, col, val, fmt=fmts.get(col))
autowidth(ws_zone, [8, 26, 12, 12, 12, 10, 10, 12, 12, 12, 14])
wrap_all(ws_zone)

# ---- Sheet7 销售库存毛利测算 ----
fin_header = ["指标", "数值", "单位", "口径/说明"]
for ccol, h in enumerate(fin_header, 1):
    put(ws_fin, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_fin.cell(row=1, column=1, value=f"{ENTITY} · {BATCH} 社区精选店销售库存毛利测算").font = TITLE_FONT
ws_fin.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(fin_header))
fin_rows = [
    ("预计周销量合计件", "件",
     f"=SUMIFS({det_rng('X')},{det_rng('W')},\"优先入选\")+SUMIFS({det_rng('X')},{det_rng('W')},\"标准入选\")",
     sum(it["comm_qty"] for it in items if it["decision"] in SELECTED), "仅入选SKU：周销量=标准店周均销量×社区系数"),
    ("周销售额合计元", "元",
     f"=SUMIFS({det_rng('Y')},{det_rng('W')},\"优先入选\")+SUMIFS({det_rng('Y')},{det_rng('W')},\"标准入选\")",
     sum(it["w_sales"] for it in items), "周销售额=预计周销量×零售价"),
    ("周成本额合计元", "元",
     f"=SUMIFS({det_rng('Z')},{det_rng('W')},\"优先入选\")+SUMIFS({det_rng('Z')},{det_rng('W')},\"标准入选\")",
     sum(it["w_cost"] for it in items), "周成本额=预计周销量×成本价"),
    ("周毛利额合计元", "元",
     f"=SUMIFS({det_rng('AA')},{det_rng('W')},\"优先入选\")+SUMIFS({det_rng('AA')},{det_rng('W')},\"标准入选\")",
     sum(it["w_gp"] for it in items), "周毛利额=预计周销量×(零售价-成本价)"),
    ("预计库存金额合计元", "元",
     f"=SUMIFS({det_rng('AB')},{det_rng('W')},\"优先入选\")+SUMIFS({det_rng('AB')},{det_rng('W')},\"标准入选\")",
     sum(it["w_inv"] for it in items), "预计库存=预计周销量×周转天数÷7×单位成本"),
    ("毛利率", "比例",
     "=IF(B5>0,ROUND(B7/B5,6),0)",
     pct6_ratio(sum(it["w_gp"] for it in items), sum(it["w_sales"] for it in items)), "周毛利额÷周销售额，目标≥33%"),
    ("销售额=成本额+毛利额校验", "校验",
     "=IF(B5-B6-B7=0,\"闭合\",\"不闭合\")", "闭合", "金额勾稽校验"),
    ("金额勾稽差", "元", "=B5-B6-B7", D("0.00"), "应为0.00"),
    ("库存周转天数推算", "天",
     "=IF(B6>0,ROUND(B8*7/B6,1),0)",
     float((sum(it["w_inv"] for it in items) * D(7) / sum(it["w_cost"] for it in items)).quantize(D("0.1"), rounding=ROUND_HALF_UP)),
     "库存金额×7÷周成本额，推算平均周转天数"),
    ("入选SKU数", "个",
     f"=COUNTIF({det_rng('W')},\"优先入选\")+COUNTIF({det_rng('W')},\"标准入选\")",
     selected_total, "优先入选+标准入选"),
    ("单SKU周均销量件", "件", "=IF(B13>0,ROUND(B4/B13,1),0)",
     float((D(sum(it["comm_qty"] for it in items if it["decision"] in SELECTED)) / D(selected_total)).quantize(D("0.1"), rounding=ROUND_HALF_UP)),
     "周销量合计÷入选SKU数"),
    ("备选启用周销量件", "件",
     f"=SUMIFS({det_rng('X')},{det_rng('W')},\"备选\")",
     sum(it["comm_qty"] for it in items if it["decision"] == "备选"),
     "备选池若启用的周销量规模（测算参考，不计入门店经营）"),
    ("备选启用销售额元", "元",
     f"=SUMIFS({det_rng('Y')},{det_rng('W')},\"备选\")",
     sum(it["w_sales"] for it in items if it["decision"] == "备选"), "备选池若启用的周销售额（测算参考）"),
]
for ri, (name, unit, formula, cache, note) in enumerate(fin_rows, DATA_FIRST):
    put(ws_fin, ri, 1, name)
    fmt = INT_FMT if unit == "件" or unit == "个" else NUM2_FMT if unit == "元" else PCT6_FMT if unit == "比例" else None
    put(ws_fin, ri, 2, (formula, cache), fmt=fmt)
    put(ws_fin, ri, 3, unit)
    ws_fin.cell(row=ri, column=4, value=note).font = NOTE_FONT
    ws_fin.merge_cells(start_row=ri, start_column=4, end_row=ri, end_column=4)
autowidth(ws_fin, [24, 16, 10, 80])
wrap_all(ws_fin)

# ---- Sheet1 配置结论总览 ----
ws = ws_sum
ws.cell(row=1, column=1, value=f"{ENTITY} · {BATCH} 社区精选店商品范围配置结论总览").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=4)

DET_Q = det_rng
catN = f"'{CAT_SHEET}'!$N${CAT_FIRST}:$N${CAT_LAST}"
catM = f"'{CAT_SHEET}'!$M${CAT_FIRST}:$M${CAT_LAST}"
catI = f"'{CAT_SHEET}'!$I${CAT_FIRST}:$I${CAT_LAST}"

quals_total = sum(1 for it in items if not it["hard"])
ess_total = sum(1 for it in items if it["ess"])
ess_sel = sum(1 for it in items if it["ess"] and it["decision"] in SELECTED)
grade_counts = {g: Counter(it[g] for it in items) for g in ("tg", "mg", "pg", "hg")}
# 缺口等级分布直接从 cat_metrics 推
cat_gap_grades = {code: cat_metrics[code]["gap_grade"] for code in cat_metrics}
gap_grade_counter = Counter(cat_gap_grades.values())
fin_tot = dict(
    qty=sum(it["comm_qty"] for it in items if it["decision"] in SELECTED),
    sales=sum(it["w_sales"] for it in items),
    cost=sum(it["w_cost"] for it in items),
    gp=sum(it["w_gp"] for it in items),
    inv=sum(it["w_inv"] for it in items),
)

summary_rows = [
    ("候选SKU总数", (f"=COUNTA({DET}!$A${DATA_FIRST}:$A${DATA_LAST})", len(items)), "个", "8类目候选池冻结SKU数"),
    ("优先入选", (f"=COUNTIF({det_rng('W')},\"优先入选\")", dec_counts["优先入选"]), "个", "评分≥15且名次≤配额上限"),
    ("标准入选", (f"=COUNTIF({det_rng('W')},\"标准入选\")", dec_counts["标准入选"]), "个", "名次≤配额上限且评分<15"),
    ("备选", (f"=COUNTIF({det_rng('W')},\"备选\")", dec_counts["备选"]), "个", "合格但名次超配额上限"),
    ("剔除", (f"=COUNTIF({det_rng('W')},\"剔除\")", dec_counts["剔除"]), "个", "硬条件剔除：周转>60天/动销<50%/大包装"),
    ("选入合计", ("=B5+B6", selected_total), "个", "优先入选+标准入选"),
    ("选入率", ("=ROUND(B9/B4,6)", pct6_ratio(selected_total, len(items))), "比例", "选入合计/候选SKU总数"),
    ("SKU区间校验", ("=IF(AND(B9>=200,B9<=300),\"符合200-300区间\",\"超出区间\")", "符合200-300区间"), "校验", "社区精选店SKU总量目标200-300"),
    ("类目数", (f"=COUNTA('{PARAM_SHEET}'!$A${PARAM_FIRST}:$A${PARAM_LAST})", len(CATS)), "个", "配置覆盖类目数"),
    ("类目选入合计", (f"=SUM({catI})", selected_total), "个", "类目配额与缺口分析表选入数合计"),
    ("类目配额闭合", ("=IF(B9=B13,\"闭合\",\"不闭合\")", "闭合"), "校验", "选入合计=类目选入数合计"),
    ("合格SKU数", (f"=COUNTIF({det_rng('S')},\">0\")", quals_total), "个", "未触发硬剔除、进入配额竞争的SKU"),
    ("硬剔除SKU数", (f"=COUNTIF({det_rng('R')},\"是\")", dec_counts["剔除"]), "个", "周转>60天或动销<50%或大包装"),
    ("剔除率", ("=ROUND(B8/B4,6)", pct6_ratio(dec_counts["剔除"], len(items))), "比例", "剔除SKU/候选SKU总数"),
    ("社区必需品总数", (f"=COUNTIF({det_rng('I')},\"是\")", ess_total), "个", "附件05必需品清单命中"),
    ("必需品入选数", (f"=COUNTIFS({det_rng('I')},\"是\",{det_rng('W')},\"优先入选\")+"
                     f"COUNTIFS({det_rng('I')},\"是\",{det_rng('W')},\"标准入选\")", ess_sel), "个", "必需品中获入选"),
    ("必需品未入选数", ("=B18-B19", ess_total - ess_sel), "个", "计入本地化缺口清单"),
    ("周转·高周转", (f"=COUNTIF({det_rng('N')},\"高周转\")", grade_counts["tg"]["高周转"]), "个", "周转≤30天"),
    ("周转·达标周转", (f"=COUNTIF({det_rng('N')},\"达标周转\")", grade_counts["tg"]["达标周转"]), "个", "周转31-45天"),
    ("周转·观察周转", (f"=COUNTIF({det_rng('N')},\"观察周转\")", grade_counts["tg"]["观察周转"]), "个", "周转46-60天"),
    ("周转·低周转", (f"=COUNTIF({det_rng('N')},\"低周转\")", grade_counts["tg"]["低周转"]), "个", "周转>60天"),
    ("动销·高动销", (f"=COUNTIF({det_rng('O')},\"高动销\")", grade_counts["mg"]["高动销"]), "个", "动销率≥70%"),
    ("动销·达标动销", (f"=COUNTIF({det_rng('O')},\"达标动销\")", grade_counts["mg"]["达标动销"]), "个", "动销率60-69%"),
    ("动销·观察动销", (f"=COUNTIF({det_rng('O')},\"观察动销\")", grade_counts["mg"]["观察动销"]), "个", "动销率50-59%"),
    ("动销·低动销", (f"=COUNTIF({det_rng('O')},\"低动销\")", grade_counts["mg"]["低动销"]), "个", "动销率<50%"),
    ("包装·适配优先", (f"=COUNTIF({det_rng('P')},\"适配优先\")", grade_counts["pg"]["适配优先"]), "个", "小包装/试用装"),
    ("包装·适配标准", (f"=COUNTIF({det_rng('P')},\"适配标准\")", grade_counts["pg"]["适配标准"]), "个", "标准装且零售≤200"),
    ("包装·偏大关注", (f"=COUNTIF({det_rng('P')},\"偏大关注\")", grade_counts["pg"]["偏大关注"]), "个", "标准装且零售>200"),
    ("包装·以小包装替代", (f"=COUNTIF({det_rng('P')},\"以小包装替代\")", grade_counts["pg"]["以小包装替代"]), "个", "大包装有替代标记"),
    ("包装·不适配", (f"=COUNTIF({det_rng('P')},\"不适配\")", grade_counts["pg"]["不适配"]), "个", "大包装无替代标记"),
    ("热度·高热", (f"=COUNTIF({det_rng('Q')},\"高热\")", grade_counts["hg"]["高热"]), "个", "热度≥80"),
    ("热度·中热", (f"=COUNTIF({det_rng('Q')},\"中热\")", grade_counts["hg"]["中热"]), "个", "热度65-79"),
    ("热度·低热", (f"=COUNTIF({det_rng('Q')},\"低热\")", grade_counts["hg"]["低热"]), "个", "热度50-64"),
    ("热度·冷门", (f"=COUNTIF({det_rng('Q')},\"冷门\")", grade_counts["hg"]["冷门"]), "个", "热度<50"),
    ("高缺口类目数", (f"=COUNTIF({catN},\"高缺口\")", gap_grade_counter["高缺口"]), "个", "缺口指数≥20"),
    ("中缺口类目数", (f"=COUNTIF({catN},\"中缺口\")", gap_grade_counter["中缺口"]), "个", "缺口指数10-19.99"),
    ("低缺口类目数", (f"=COUNTIF({catN},\"低缺口\")", gap_grade_counter["低缺口"]), "个", "缺口指数>0且<10"),
    ("无缺口类目数", (f"=COUNTIF({catN},\"无缺口\")", gap_grade_counter["无缺口"]), "个", "缺口指数=0"),
    ("缺口指数合计", (f"=SUM({catM})", q2(sum(q2(D(c[5]) * (D(1) - D(cat_metrics[c[0]]["sel"]) / D(c[3]))) for c in CATS))), "指数", "8类目缺口指数合计"),
    ("A区利用率", ("='陈列动线与面积预算'!F4", zone_stats["A区"]["util"]), "比例", "A区面宽需求/预算"),
    ("B区利用率", ("='陈列动线与面积预算'!F5", zone_stats["B区"]["util"]), "比例", "B区面宽需求/预算"),
    ("C区利用率", ("='陈列动线与面积预算'!F6", zone_stats["C区"]["util"]), "比例", "C区面宽需求/预算"),
    ("总面宽利用率", ("='陈列动线与面积预算'!F7", pct6_ratio(sum(zone_stats[z]["w"] for z in ZONE_ORDER), sum(ZCAP.values()))), "比例", "三分区合计面宽/预算"),
    ("周销售额合计", ("='销售库存毛利测算'!B5", fnum(fin_tot["sales"])), "元", "入选SKU周销售额合计"),
    ("预计库存金额合计", ("='销售库存毛利测算'!B8", fnum(fin_tot["inv"])), "元", "入选SKU预计库存合计"),
    ("周毛利额合计", ("='销售库存毛利测算'!B7", fnum(fin_tot["gp"])), "元", "入选SKU周毛利合计"),
    ("毛利率", ("='销售库存毛利测算'!B9", pct6_ratio(fin_tot["gp"], fin_tot["sales"])), "比例", "周毛利/周销售额"),
    ("COUNTIFS复核差", (f"=B4-(COUNTIF({det_rng('W')},\"优先入选\")+COUNTIF({det_rng('W')},\"标准入选\")+"
                       f"COUNTIF({det_rng('W')},\"备选\")+COUNTIF({det_rng('W')},\"剔除\"))",
                       len(items) - sum(dec_counts.values())), "个", "COUNTIFS逐项复算，应为0"),
    ("选品名次覆盖差", (f"=COUNTIF({det_rng('T')},\">0\")-B15", quals_total - quals_total), "个", "名次>0的合格SKU应等于合格SKU数，应为0"),
]
for ccol, h in enumerate(["指标", "数值", "单位", "口径"], 1):
    put(ws, 3, ccol, h, bold=True, fill=HDR_FILL)
for ri, (label, val, unit, note) in enumerate(summary_rows, 4):
    put(ws, ri, 1, label)
    fmt = None
    if isinstance(val, tuple):
        v, cache = val
        if unit == "个":
            fmt = INT_FMT
        elif unit == "元":
            fmt = NUM2_FMT
        elif unit == "比例":
            fmt = PCT6_FMT
        elif unit == "指数":
            fmt = NUM2_FMT
    put(ws, ri, 2, val, fmt=fmt)
    put(ws, ri, 3, unit)
    ws.cell(row=ri, column=4, value=note).font = NOTE_FONT
    ws.merge_cells(start_row=ri, start_column=4, end_row=ri, end_column=4)
autowidth(ws, [24, 16, 8, 80])
wrap_all(ws)

# ---- Sheet8 配置报告与后续动作 ----
gap_cats = [c for c in CATS if cat_gap_grades[c[0]] != "无缺口"]
gap_desc = "、".join(f"{c[1]}（缺口指数{cat_metrics[c[0]]['gap']:.2f}，{cat_gap_grades[c[0]]}）" for c in gap_cats)
fmt_yuan = lambda x: f"{q2(x):,.2f}"
report_rows = [
    ["配置结论", f"{BATCH}共{len(items)}个候选SKU：优先入选{dec_counts['优先入选']}个、标准入选{dec_counts['标准入选']}个、备选{dec_counts['备选']}个、剔除{dec_counts['剔除']}个；选入合计{selected_total}个，符合200-300个社区精选店目标区间，分级计数闭合。", "配置结论总览"],
    ["类目配额", f"8类目配额下限合计{sum(c[2] for c in CATS)}、上限合计{sum(c[3] for c in CATS)}；各类目选入数与配额闭合，合格{quals_total}个SKU进入配额竞争。", "类目参数基准/类目配额与缺口分析"],
    ["类目缺口", f"缺口类目{len(gap_cats)}个：{gap_desc}；缺口指数合计{q2(sum(q2(D(c[5]) * (D(1) - D(cat_metrics[c[0]]['sel']) / D(c[3]))) for c in CATS)):.2f}，需开业后按动销表现递补或引进小包装替代。", "类目配额与缺口分析"],
    ["本地化需求", f"社区必需品{ess_total}个，入选{ess_sel}个、未入选{ess_total - ess_sel}个；必需品未入选多因周转>60天或动销<50%硬条件剔除，计入本地化缺口清单。", "本地化需求匹配判例库"],
    ["陈列动线", f"入选SKU按周转天数分区：A区{zone_stats['A区']['n']}个利用率{zone_stats['A区']['util'] * 100:.2f}%、B区{zone_stats['B区']['n']}个利用率{zone_stats['B区']['util'] * 100:.2f}%（恰好满载）、C区{zone_stats['C区']['n']}个利用率{zone_stats['C区']['util'] * 100:.2f}%；总面宽利用率{pct6_ratio(sum(zone_stats[z]['w'] for z in ZONE_ORDER), sum(ZCAP.values())) * 100:.2f}%。", "陈列动线与面积预算"],
    ["销售测算", f"入选SKU预计周销量合计{fin_tot['qty']}件、周销售额{fmt_yuan(fin_tot['sales'])}元、周成本{fmt_yuan(fin_tot['cost'])}元、周毛利{fmt_yuan(fin_tot['gp'])}元、毛利率{pct6_ratio(fin_tot['gp'], fin_tot['sales']) * 100:.2f}%；预计库存金额{fmt_yuan(fin_tot['inv'])}元。", "销售库存毛利测算"],
    ["恰压线判例", "周转45/46/60/61天、动销50%/70%、零售200元、热度50/80、配额名次边界判例已完整入库；同分SKU按编号升序决胜（如NB-041入选/NB-042备选）。", "本地化需求匹配判例库"],
    ["后续动作", "缺口类目开业首月按动销递补备选并评估引进小包装替代；A/C区利用率偏低建议部分达标周转SKU前移A区或C区长尾下沉；必需品缺口逐项评估替代供应商。", "配置报告与后续动作"],
    ["前置治理", "把周转>60天、动销<50%、大包装无替代、零售>200元偏大关注写入选品系统前置校验；新类目引进前自动生成配额与缺口测算。", "配置报告与后续动作"],
]
write_table(ws_report, 1,
            ["配置主题", "结论与动作", "依据位置"], report_rows,
            widths=[16, 124, 34],
            title=f"{ENTITY} · {BATCH} 社区精选店商品范围配置报告与后续动作",
            notes=[f"出具主体：{LEGAL_ENTITY}商品企划组；证据截止{EVIDENCE_CUTOFF.isoformat()}，配置冻结{FREEZE_DATE.isoformat()}，计划开业{OPEN_DATE.isoformat()}。"])

deliverable_name = f"{ENTITY}_{BATCH}商品范围配置报告.xlsx"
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
    """独立回读交付物缓存，按规则逐项复算分级、评分、名次、决策、财务与汇总。"""
    errors = []
    wbv = openpyxl.load_workbook(path, data_only=True, read_only=True)
    wbf = openpyxl.load_workbook(path, data_only=False, read_only=True)
    wsd = wbv[DETAIL_SHEET]
    wsc = wbv[CAT_SHEET]
    wsz = wbv["陈列动线与面积预算"]
    wsf = wbv["销售库存毛利测算"]
    wss = wbv["配置结论总览"]
    by_sku = {it["sku"]: it for it in items}

    for r in range(DATA_FIRST, DATA_LAST + 1):
        sku = wsd.cell(r, 1).value
        it = by_sku.get(sku)
        if it is None:
            errors.append(f"明细{r}行SKU {sku} 不在候选池")
            continue
        if wsd.cell(r, 11).value != it["days"]:
            errors.append(f"{sku} 周转天数缓存错误")
        if wsd.cell(r, 12).value != it["mot"]:
            errors.append(f"{sku} 动销率缓存错误")
        if wsd.cell(r, 14).value != it["tg"]:
            errors.append(f"{sku} 周转等级缓存错误: {wsd.cell(r, 14).value!r}")
        if wsd.cell(r, 15).value != it["mg"]:
            errors.append(f"{sku} 动销等级缓存错误")
        if wsd.cell(r, 16).value != it["pg"]:
            errors.append(f"{sku} 包装适配缓存错误")
        if wsd.cell(r, 17).value != it["hg"]:
            errors.append(f"{sku} 热度等级缓存错误")
        if wsd.cell(r, 18).value != ("是" if it["hard"] else "否"):
            errors.append(f"{sku} 硬剔除标记缓存错误")
        if int(wsd.cell(r, 19).value) != it["score"]:
            errors.append(f"{sku} 综合评分缓存错误")
        exp_rank = it["rank"] if not it["hard"] else 0
        if int(wsd.cell(r, 20).value) != exp_rank:
            errors.append(f"{sku} 选品名次缓存错误: {wsd.cell(r, 20).value} != {exp_rank}")
        if int(wsd.cell(r, 21).value) != it["qmax"]:
            errors.append(f"{sku} 配额上限VLOOKUP错误")
        if abs(float(wsd.cell(r, 22).value) - float(it["cfac"])) > 1e-9:
            errors.append(f"{sku} 社区系数VLOOKUP错误")
        if wsd.cell(r, 23).value != it["decision"]:
            errors.append(f"{sku} 选品结论缓存错误: {wsd.cell(r, 23).value!r} != {it['decision']!r}")
        if int(wsd.cell(r, 24).value) != it["comm_qty"]:
            errors.append(f"{sku} 预计周销量缓存错误")
        if q2(D(wsd.cell(r, 25).value)) != it["w_sales"]:
            errors.append(f"{sku} 周销售额复算错误")
        if q2(D(wsd.cell(r, 26).value)) != it["w_cost"]:
            errors.append(f"{sku} 周成本额复算错误")
        if q2(D(wsd.cell(r, 27).value)) != it["w_gp"]:
            errors.append(f"{sku} 周毛利额复算错误")
        if q2(D(wsd.cell(r, 28).value)) != it["w_inv"]:
            errors.append(f"{sku} 预计库存金额复算错误")
        exp_facing = it["facing"] if it["decision"] in SELECTED else 0
        if int(wsd.cell(r, 29).value) != exp_facing:
            errors.append(f"{sku} 陈列面位缓存错误")
        exp_width = D(exp_facing) * D("0.25")
        if abs(D(wsd.cell(r, 30).value) - exp_width) > D("0.0001"):
            errors.append(f"{sku} 陈列面宽复算错误")
        exp_zone = it["zone"] if it["decision"] in SELECTED else "不入选"
        if wsd.cell(r, 31).value != exp_zone:
            errors.append(f"{sku} 陈列分区缓存错误")

    # 类目配额与缺口分析复算
    for ri, (code, name, qmin, qmax, psz, heat, pb, cfac, vel, off) in enumerate(CATS, CAT_FIRST):
        m = cat_metrics[code]
        if int(wsc.cell(ri, 7).value) != len([it for it in items if it["code"] == code]):
            errors.append(f"{code} 候选数复算错误")
        if int(wsc.cell(ri, 8).value) != m["quals"]:
            errors.append(f"{code} 合格数复算错误")
        if int(wsc.cell(ri, 9).value) != m["sel"]:
            errors.append(f"{code} 选入数复算错误")
        if int(wsc.cell(ri, 10).value) != m["bak"]:
            errors.append(f"{code} 备选数复算错误")
        if int(wsc.cell(ri, 11).value) != m["exc"]:
            errors.append(f"{code} 剔除数复算错误")
        if wsc.cell(ri, 14).value != m["gap_grade"]:
            errors.append(f"{code} 缺口等级缓存错误")
        if q2(D(wsc.cell(ri, 13).value)) != m["gap"]:
            errors.append(f"{code} 缺口指数复算错误")
        if q2(D(wsc.cell(ri, 16).value)) != m["ws"]:
            errors.append(f"{code} 周销售额合计复算错误")
        if q2(D(wsc.cell(ri, 18).value)) != m["wg"]:
            errors.append(f"{code} 周毛利合计复算错误")

    # 陈列动线复算
    for zi, z in enumerate(ZONE_ORDER, DATA_FIRST):
        st = zone_stats[z]
        if int(wsz.cell(zi, 4).value) != st["n"]:
            errors.append(f"{z} 入选SKU数复算错误")
        if abs(D(wsz.cell(zi, 5).value) - st["w"]) > D("0.001"):
            errors.append(f"{z} 面宽需求复算错误")
        if wsz.cell(zi, 7).value != ("超编预警" if st["w"] > st["cap"] else
                                    ("恰好满载" if abs(st["w"] - st["cap"]) <= D("0.0001") else
                                     ("合理" if st["w"] >= st["cap"] * D("0.85") else "偏松"))):
            errors.append(f"{z} 陈列状态缓存错误")

    # 销售库存毛利测算复算
    fin_expect = [
        (4, fin_tot["qty"], "周销量合计"),
        (5, fin_tot["sales"], "周销售额"),
        (6, fin_tot["cost"], "周成本额"),
        (7, fin_tot["gp"], "周毛利额"),
        (8, fin_tot["inv"], "库存金额"),
    ]
    for row, exp, label in fin_expect:
        got = wsf.cell(row, 2).value
        if q2(D(got)) != q2(exp):
            errors.append(f"测算表{label}复算错误: {got} != {exp}")
    if abs(float(wsf.cell(9, 2).value) - pct6_ratio(fin_tot["gp"], fin_tot["sales"])) > 1e-6:
        errors.append("测算表毛利率复算错误")
    if wsf.cell(10, 2).value != "闭合":
        errors.append("测算表金额勾稽校验未闭合")
    if q2(D(wsf.cell(11, 2).value)) != D("0.00"):
        errors.append("测算表金额勾稽差非零")

    # 总览关键单元格复算
    exp_summary = {
        "B4": len(items), "B5": dec_counts["优先入选"], "B6": dec_counts["标准入选"],
        "B7": dec_counts["备选"], "B8": dec_counts["剔除"], "B9": selected_total,
        "B12": len(CATS), "B13": selected_total, "B15": quals_total,
        "B16": dec_counts["剔除"], "B18": ess_total, "B19": ess_sel,
        "B20": ess_total - ess_sel, "B51": 0, "B52": 0,
    }
    for coord, exp in exp_summary.items():
        got = wss[coord].value
        if isinstance(exp, str):
            if got != exp:
                errors.append(f"总览{coord}缓存错误: {got!r} != {exp!r}")
        elif int(got) != exp:
            errors.append(f"总览{coord}复算错误: {got} != {exp}")
    if wss["B11"].value != "符合200-300区间":
        errors.append("总览SKU区间校验未通过")
    if wss["B14"].value != "闭合":
        errors.append("总览类目配额未闭合")
    if q2(D(wss["B47"].value)) != q2(fin_tot["sales"]):
        errors.append("总览周销售额交叉引用错误")

    # 关键公式形态抽查
    expected_key_formulas = {
        (DETAIL_SHEET, f"N{DATA_FIRST}"): f'=IF(K{DATA_FIRST}<=30,"高周转",IF(K{DATA_FIRST}<=45,"达标周转",IF(K{DATA_FIRST}<=60,"观察周转","低周转")))',
        (DETAIL_SHEET, f"T{DATA_FIRST}"): None,  # 只校验前缀
        (DETAIL_SHEET, f"U{DATA_FIRST}"): f"=VLOOKUP($B{DATA_FIRST},'{PARAM_SHEET}'!$A${PARAM_FIRST}:$G${PARAM_LAST},4,FALSE)",
        (DETAIL_SHEET, f"W{DATA_FIRST}"): f'=IF(R{DATA_FIRST}="是","剔除",IF(T{DATA_FIRST}<=U{DATA_FIRST},IF(S{DATA_FIRST}>=15,"优先入选","标准入选"),"备选"))',
        ("配置结论总览", "B51"): f"=B4-(COUNTIF({det_rng('W')},\"优先入选\")+COUNTIF({det_rng('W')},\"标准入选\")+COUNTIF({det_rng('W')},\"备选\")+COUNTIF({det_rng('W')},\"剔除\"))",
    }
    for (sheet, coord), formula in expected_key_formulas.items():
        got = wbf[sheet][coord].value
        if formula is None:
            if not (isinstance(got, str) and got.startswith("=IF(R4=\"是\",0,1+COUNTIFS")):
                errors.append(f"{sheet}!{coord} 名次公式形态异常: {got!r}")
        elif got != formula:
            errors.append(f"{sheet}!{coord} 关键公式漂移: {got!r}")
    return errors


semantic_errors = validate_deliverable_semantics(deliverable_path)
assert not semantic_errors, semantic_errors[:10]
print(f"deliverable semantic validation: errors={len(semantic_errors)}")

# ============================================================
# 九、附件公式误存扫描、核心统计、spec/TASK/docs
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

cat_code_counts = Counter(it["code"] for it in items)
pack_counts = Counter(it["pack"] for it in items)
assert sum(cat_code_counts.values()) == POOL
assert sum(pack_counts.values()) == POOL

TODAY = date.today().isoformat()

gap_index_total = q2(sum(q2(D(c[5]) * (D(1) - D(cat_metrics[c[0]]["sel"]) / D(c[3]))) for c in CATS))
priority_ids = [it["sku"] for it in items if it["decision"] == "优先入选"][:8]
standard_ids = [it["sku"] for it in items if it["decision"] == "标准入选"][:8]
backup_ids = [it["sku"] for it in items if it["decision"] == "备选"][:8]
exclude_ids = [it["sku"] for it in items if it["decision"] == "剔除"][:8]

prompt = f"""你是{ENTITY}商品企划组的资深社区店选品专家。公司新开一家社区精选店（{STORE_NAME}，门店编号{STORE_CODE}），需要在{OPEN_DATE.isoformat()}开业前对{POOL}个候选SKU做商品范围配置：在标准店全品类基础上做SKU精简与高周转筛选，输出200-300个SKU的商品范围、类目配额、缺口分析、本地化需求匹配判例、陈列动线与面积预算、周销售/库存/毛利测算。请仅依据附件01-05独立完成配置，不要使用外部资料。

必须完成的工作：
1. 建立{POOL}个候选SKU索引，核对8个类目的类目代码、品名、包装类型、小包装替代标记、成本价、零售价，确认候选池边界与开业筹备节点。
2. 读取附件02店型基准与类目配额（SKU目标200-300、配额上下限、社区系数、周转效率系数、测算口径），锁定社区精选店精简目标。
3. 按附件04规则对每个SKU做周转（≤30/31-45/46-60/>60天）、动销（≥70/60-69/50-59/<50%）、包装（小包装试用装适配优先/标准装≤200适配标准/>200偏大关注/大包装替代或不适配）、热度（≥80/65-79/50-64/<50）四维分级。
4. 硬剔除判定：周转天数>60天、动销率<50%、大包装三条件任一命中即剔除；合格SKU按综合评分（周转分+动销分+包装分+热度分+必需品加分）在类目内排名，同分按SKU编号升序决胜。
5. 配额截断：名次≤类目配额上限入选（评分≥15优先入选、<15标准入选），名次>配额上限列备选；输出类目覆盖率、缺口指数与缺口等级。
6. 输出本地化需求匹配判例库：周转45/46/60/61天、动销50%/70%、零售200元、热度50/80、配额名次边界、缺口类目与必需品未入选等判例。
7. 按附件04陈列规则计算入选SKU陈列面位（≤20天3位/21-40天2位/>40天1位）、面宽（面位×0.25m）、分区（A≤20/B≤40/C>40），核算A/B/C区面积预算利用率与分区周转质量。
8. 按附件02测算口径实算预计周销量（标准店周均销量×社区系数）、周销售额、周成本额、周毛利额、预计库存金额与毛利率，完成COUNTIFS逐项复核、计数闭合、金额勾稽和公式缓存校验。

硬性要求：所有总数、分项数、比例和金额必须可由附件复算；{POOL}个总量=优先入选+标准入选+备选+剔除；8个类目各自候选/合格/选入/备选/剔除计数闭合；选入合计=类目选入数合计；周销售额=周成本额+周毛利额，金额勾稽差=0；选入合计须落在200-300区间。比例保留6位小数，金额用Decimal与ROUND_HALF_UP保留2位。交付物中关键汇总、逐SKU分级/评分/名次/决策、类目配额、缺口分析、陈列动线、财务测算使用真实Excel公式，并保留可回读的计算结果。"""

steps = [
    "读取附件01候选SKU主数据总账与开业筹备节点，建立360个候选SKU索引，核对8类目、品名、包装、成本、零售价与证据位置。",
    "读取附件02店型基准与类目配额、测算口径，锁定SKU总量200-300目标、类目配额上下限、社区系数与周转效率系数。",
    "读取附件03周转动销证据台账、附件05社区需求热度/必需品清单/店铺分区预算，汇总各SKU周转天数、动销率、标准店周均销量、社区热度与必需品标记。",
    "按附件04规则计算周转/动销/包装/热度四维等级与硬剔除标记，合格SKU按综合评分在类目内排名（同分按SKU编号升序），名次≤配额上限入选、超出备选，评分≥15优先入选。",
    "输出类目配额与缺口分析（候选/合格/选入/备选/剔除、覆盖率、缺口指数、缺口等级）与本地化需求匹配判例库（恰压线、缺口类目、必需品未入选判例）。",
    "按附件04陈列规则计算入选SKU面位/面宽/分区，核算A/B/C区面积预算利用率、面位结构与分区周转质量，识别超编/满载/偏松状态。",
    "按附件02测算口径实算周销量/周销售额/周成本/周毛利/库存金额与毛利率，完成COUNTIFS复核、计数闭合、金额勾稽和公式缓存校验，形成可审计Excel配置报告。",
]

golden = f"""《{ENTITY}_{BATCH}商品范围配置报告》目标结论

一、总体结论
本批次共{POOL}个候选SKU。选品决策为：优先入选{dec_counts['优先入选']}个、标准入选{dec_counts['标准入选']}个、备选{dec_counts['备选']}个、剔除{dec_counts['剔除']}个；选入合计{selected_total}个，符合200-300个社区精选店目标区间，{POOL}=优先+标准+备选+剔除计数闭合。合格{quals_total}个SKU进入配额竞争，硬剔除{dec_counts['剔除']}个。

二、类目配额与缺口
8类目配额下限合计{sum(c[2] for c in CATS)}、上限合计{sum(c[3] for c in CATS)}。缺口类目{len(gap_cats)}个：{gap_desc}；其余6类目覆盖率100%无缺口。缺口指数合计{gap_index_total:.2f}。缺口类目需开业首月按动销递补备选并评估引进小包装替代。

三、本地化需求匹配
社区必需品{ess_total}个，入选{ess_sel}个、未入选{ess_total - ess_sel}个；未入选必需品多因周转>60天或动销<50%硬条件剔除，计入本地化缺口清单。恰压线判例完整覆盖：周转45/46/60/61天、动销50%/70%、零售200元、热度50/80、配额名次边界；同分SKU按编号升序决胜（如NB-041入选/NB-042备选）。

四、陈列动线与面积预算
入选SKU按周转天数分区：A区{zone_stats['A区']['n']}个利用率{zone_stats['A区']['util'] * 100:.2f}%（偏松）、B区{zone_stats['B区']['n']}个利用率{zone_stats['B区']['util'] * 100:.2f}%（恰好满载零冗余）、C区{zone_stats['C区']['n']}个利用率{zone_stats['C区']['util'] * 100:.2f}%（偏松）；总面宽利用率{pct6_ratio(sum(zone_stats[z]['w'] for z in ZONE_ORDER), sum(ZCAP.values())) * 100:.2f}%。高周转前置A区，但A/C区利用率偏低，建议部分达标周转SKU前移A区、C区长尾下沉。

五、销售库存毛利测算
入选SKU预计周销量合计{fin_tot['qty']}件、周销售额{fmt_yuan(fin_tot['sales'])}元、周成本{fmt_yuan(fin_tot['cost'])}元、周毛利{fmt_yuan(fin_tot['gp'])}元、毛利率{pct6_ratio(fin_tot['gp'], fin_tot['sales']) * 100:.2f}%（≥33%目标）；预计库存金额{fmt_yuan(fin_tot['inv'])}元，库存周转天数推算约{float((fin_tot['inv'] * D(7) / fin_tot['cost']).quantize(D('0.1'), rounding=ROUND_HALF_UP)):.1f}天。

六、交付物说明
交付物为《{deliverable_name}》，包含配置结论总览、类目参数基准、SKU选品决策明细、类目配额与缺口分析、本地化需求匹配判例库、陈列动线与面积预算、销售库存毛利测算、配置报告与后续动作8张工作表。关键汇总、逐SKU分级/评分/名次/决策、类目配额、缺口分析、陈列动线、财务测算使用真实Excel公式并保留OOXML缓存值，可回读复核。"""

rubrics = [
    ["候选池范围与SKU索引完整性",
     f"正确识别{BATCH}共{POOL}个候选SKU，覆盖8个类目（纸尿裤湿巾/奶粉辅食/洗护清洁/服饰鞋帽/寝居用品/玩具益智/出行用品/喂养器具），逐条使用SKU编号、类目、品名、包装类型、小包装替代标记、成本价、零售价建立索引，无遗漏、无重复、无串项，候选池边界与开业筹备节点一致。",
     "选品配置的首要控制点是候选池边界和对象一致性；SKU池错误会导致分级、配额、缺口、陈列与财务测算全部失真。",
     "附件01「主数据明细」「类目候选汇总」「开业筹备节点」；交付物「SKU选品决策明细」A-G列。",
     f"候选SKU总数{POOL}；8类目各45个；索引误差为0；类目分项合计均为{POOL}。",
     "候选池于2026-04-03冻结，覆盖母婴高频商品；大包装SKU的小包装替代标记表示同系列存在小包装/试用装替代货源。",
     "漏掉SKU、把备选/剔除SKU计入选入、只汇总数不列逐SKU明细、把标准店SKU直接当社区店选品。"],
    ["周转动销双维筛选与恰压线分级",
     "正确识别周转等级：≤30天高周转、31-45天达标周转（含45恰压线上限）、46-60天观察周转（含60恰压线上限）、>60天低周转；动销等级：≥70%高动销、60-69%达标动销、50-59%观察动销（含50恰压线下限）、<50%低动销；周转>60天、动销<50%任一命中即硬剔除；输出45/46/60/61天与50%/70%恰压线判例。",
     "周转天数与动销率是社区精选店SKU精简的双第一筛子；两维硬线相互独立、任一命中即剔除，边界值含本数，61天或动销49%即出局，不能用单维替代双维判断。",
     "附件03「周转动销明细」、附件04「周转筛选规则」「动销筛选规则」；交付物「SKU选品决策明细」K/L/N/O/R列。",
     f"周转分布：高周转{grade_counts['tg']['高周转']}、达标周转{grade_counts['tg']['达标周转']}、观察周转{grade_counts['tg']['观察周转']}、低周转{grade_counts['tg']['低周转']}；动销分布：高动销{grade_counts['mg']['高动销']}、达标动销{grade_counts['mg']['达标动销']}、观察动销{grade_counts['mg']['观察动销']}、低动销{grade_counts['mg']['低动销']}，各合计{POOL}；恰压线判例完整。",
     "周转分级与评分联动：高周转4分、达标3分、观察2分、低周转1分；动销分级同理4/3/2/1分；低周转或低动销已被硬剔除，评分按0计；两维分级相互独立不合并。",
     "把45天当观察周转、把60天当低周转、把50%当低动销、把70%当达标动销、漏掉61天或动销<50%剔除判例、用周转天数替代动销率。"],
    ["包装适配与小包装替代判定",
     "正确识别包装适配：小包装/试用装适配优先（4分）、标准装零售≤200元适配标准（3分）、标准装零售>200元偏大关注（2分）、大包装以小包装替代（2分）或不适配（1分）；大包装一律不直接入选；输出零售200元恰压线与大小包装判例。",
     "社区店动线与家庭预算决定包装规格策略；大包装不直接入选但有替代标记的由小包装SKU承接，无替代标记计入适配缺口。",
     "附件01「主数据明细」、附件04「包装适配规则」；交付物「SKU选品决策明细」E/F/P列、「本地化需求匹配判例库」。",
     f"包装适配分布：适配优先{grade_counts['pg']['适配优先']}、适配标准{grade_counts['pg']['适配标准']}、偏大关注{grade_counts['pg']['偏大关注']}、以小包装替代{grade_counts['pg']['以小包装替代']}、不适配{grade_counts['pg']['不适配']}，合计{POOL}；零售200元判例{sum(1 for it in items if it['retail'] == D('200'))}个。",
     "大包装SKU的包装分仅影响展示分级，因硬剔除其评分按0计；零售价恰200元属适配标准上限（含本数）。",
     "把大包装当适配优先、把零售200元当偏大关注、漏掉小包装替代与不适配区分、试用装当标准装处理。"],
    ["热度分级与必需品识别",
     "正确识别热度等级：≥80高热、65-79中热、50-64低热、<50冷门；社区必需品命中加3分；输出热度50/80恰压线与必需品入选/未入选判例。",
     "社区需求热度是本地化选品的差异化依据；必需品加分保障高频刚需覆盖，未入选必需品暴露本地化缺口。",
     "附件05「类目需求热度调查」「SKU社区热度指数」「社区必需品清单」；交付物「SKU选品决策明细」J/Q/I列。",
     f"热度等级分布：高热{grade_counts['hg']['高热']}、中热{grade_counts['hg']['中热']}、低热{grade_counts['hg']['低热']}、冷门{grade_counts['hg']['冷门']}，合计{POOL}；必需品{ess_total}个、入选{ess_sel}个。",
     "热度分级与评分联动：高热4分、中热3分、低热2分、冷门1分；必需品加分3分可与热度分叠加。",
     "把热度80当中热、把50当冷门、漏掉必需品加分、把类目热度当SKU热度。"],
    ["综合评分、类目内排名与配额截断决策",
     f"正确计算综合评分=周转分+动销分+包装分+热度分+必需品加分（硬剔除为0），在类目内按评分降序、SKU编号升序竞争排名；名次≤类目配额上限入选（评分≥15优先入选、<15标准入选），名次>配额上限列备选；输出优先{dec_counts['优先入选']}、标准{dec_counts['标准入选']}、备选{dec_counts['备选']}、剔除{dec_counts['剔除']}。",
     "配额截断是社区店SKU精简的核心机制；同分按SKU编号升序决胜保证名次唯一可复算，评分≥15划分优先/标准保障高热高动销主力。",
     "附件04「配额截断与评分规则」、附件02「类目配额与参数表」；交付物「SKU选品决策明细」S/T/U/V/W列、「类目配额与缺口分析」。",
     f"合格{quals_total}个进入竞争；选入{selected_total}个；优先入选率{pct6_ratio(dec_counts['优先入选'], selected_total):.6f}；同分决胜判例（如NB-041/NB-042）完整。",
     "评分只在合格SKU间竞争；备选为配额外第一顺位补位；名次覆盖差应为0，四类决策计数闭合。",
     "跨类目统一排名、同分不决胜导致名次重复、把备选当入选、评分≥15阈值用错、配额上限用下限。"],
    ["类目配额与缺口分析",
     f"正确计算各类目候选/合格/选入/备选/剔除计数、覆盖率（选入/配额上限）、缺口指数（热度×(1-覆盖率)）与缺口等级（≥20高缺口/10-19.99中缺口/>0低缺口/0无缺口）；识别服饰鞋帽（缺口指数{cat_metrics['AP']['gap']:.2f}高缺口）与寝居用品（{cat_metrics['HB']['gap']:.2f}中缺口）为缺口类目。",
     "类目缺口直接决定开业后补货与替代策略；缺口指数把需求热度与配额覆盖结合，避免只看SKU数不看需求强度。",
     "附件02「类目配额与参数表」、附件05「类目需求热度调查」；交付物「类目配额与缺口分析」「配置结论总览」。",
     f"缺口类目{len(gap_cats)}个：{'、'.join(c[1] for c in gap_cats)}；缺口指数合计{gap_index_total:.2f}；其余6类目覆盖率100%无缺口；类目选入合计={selected_total}闭合。",
     "缺口指数=类目需求热度×(1-选入数/配额上限)；覆盖率>100%不适用（选入≤配额上限）；缺口等级阈值含本数。",
     "用配额下限算覆盖率、缺口指数不乘热度、把备选当缺口、漏掉缺口等级分级、跨类目加总缺口不闭合。"],
    ["本地化需求匹配判例库",
     "输出完整判例库：周转45/46/60/61天、动销50%/70%、零售200元、热度50/80恰压线判例，配额名次边界（同分决胜）、缺口类目高分判例、必需品未入选判例、大包装有/无小包装替代判例，逐条给出关键指标、规则依据、判定结果与说明。",
     "判例库是规则可审计性的证据链；恰压线判例证明边界处理正确，缺口/必需品判例支撑本地化缺口结论。",
     "附件04「规则矩阵」、附件05「必需品清单」；交付物「本地化需求匹配判例库」。",
     f"判例{len(case_rows)}条；覆盖周转/动销/包装/热度/配额/缺口/必需品7类边界；判定结果与SKU选品决策明细一致。",
     "判例指标必须与明细表一致；同分决胜判例须成对出现（入选侧+备选侧）；必需品未入选须注明硬剔除原因。",
     "判例指标与明细不符、漏掉同分决胜对照、把备选写成入选、必需品缺口不注明原因。"],
    ["陈列动线与面积预算核算",
     f"正确计算入选SKU陈列面位（周转≤20天3位/21-40天2位/>40天1位）、面宽（面位×0.25m）、分区（A≤20/B≤40/C>40），按面宽需求/预算核算A/B/C区利用率与状态（>100%超编/=100%恰好满载/≥85%合理/<85%偏松）；输出分区周转质量（平均周转天数/动销率/热度）。",
     "陈列动线把选品结论落到卖场空间；B区恰好满载零冗余、A/C区偏松是动线优化的关键发现，必须量化呈现。",
     "附件04「陈列动线规则」、附件05「店铺平面与分区预算」；交付物「陈列动线与面积预算」。",
     f"A区{zone_stats['A区']['n']}个/{zone_stats['A区']['util'] * 100:.2f}%偏松、B区{zone_stats['B区']['n']}个/{zone_stats['B区']['util'] * 100:.2f}%恰好满载、C区{zone_stats['C区']['n']}个/{zone_stats['C区']['util'] * 100:.2f}%偏松；总面宽{sum(zone_stats[z]['w'] for z in ZONE_ORDER):.2f}m/112m。",
     "面位/面宽/分区仅对入选SKU计算；面宽=面位×0.25m；利用率=面宽需求/预算，恰好满载按=100%判定。",
     "把备选/剔除SKU计入陈列面积、面位规则用错区间、利用率分母用错、漏掉分区周转质量分析。"],
    ["销售库存毛利测算与计数闭合",
     f"按测算口径实算：预计周销量=标准店周均销量×社区系数（取整）、周销售额=周销量×零售价、周成本额=周销量×成本价、周毛利额=周销量×(零售价-成本价)、预计库存金额=周销量×周转天数÷7×单位成本、毛利率=周毛利/周销售额；入选SKU周销量合计{fin_tot['qty']}件、周销售额{fmt_yuan(fin_tot['sales'])}元、周毛利{fmt_yuan(fin_tot['gp'])}元、毛利率{pct6_ratio(fin_tot['gp'], fin_tot['sales']) * 100:.2f}%、库存{fmt_yuan(fin_tot['inv'])}元；完成COUNTIFS复核差0、金额勾稽差0。",
     "财务测算把选品结论转化为经营规模与盈利能力；周销量/销售额/成本/毛利/库存必须可由附件复算，勾稽差为0。",
     "附件02「测算口径」、附件03「周均销量」；交付物「销售库存毛利测算」「配置结论总览」。",
     f"周销量{fin_tot['qty']}件；周销售额{fmt_yuan(fin_tot['sales'])}元；周成本{fmt_yuan(fin_tot['cost'])}元；周毛利{fmt_yuan(fin_tot['gp'])}元；毛利率{pct6_ratio(fin_tot['gp'], fin_tot['sales']) * 100:.2f}%；库存{fmt_yuan(fin_tot['inv'])}元；勾稽差0。",
     "周销量四舍五入取整；毛利率=周毛利/周销售额（非毛利/成本）；库存按周转天数÷7折算；金额保留2位小数、比例6位。",
     "周销量不取整、毛利率分母用成本、库存不按周转天数折算、分项合计不等于总额、用硬编码结果冒充公式。"],
    ["社区精选店选品前置治理与自动化（加分项）",
     "在完成基础配置外，提出可执行的前置治理改进：选品系统发布前自动标红周转>60天、动销<50%、大包装无替代、零售>200元偏大关注SKU；新类目引进前自动生成配额与缺口测算；缺口类目开业首月按动销自动递补备选；必需品缺口逐项评估替代供应商。",
     "高质量选品配置不仅处理本批次，还应把边界规则沉淀为选品系统门禁，降低下一家社区店开业时的SKU返工与缺口风险。",
     "交付物「配置报告与后续动作」「本地化需求匹配判例库」；附件04「规则矩阵」。",
     "至少提出3项可执行改进，且与本批次周转、动销、包装、配额、缺口或必需品数据直接对应。",
     "改进建议可侧重流程、系统或供应链，但不得改变本批次已适用的分级规则、配额截断和优先/标准原则。",
     "泛泛写加强培训、未引用具体规则或数字、建议绕过硬剔除继续铺货、把自动化替代商品企划责任。"],
]

spec = {
    "tid": TID,
    "s2": "门店开业筹备工作流",
    "s3": "配置门店商品范围",
    "industry": "零售电商",
    "meta_hit": False,
    "skill_desc": "",
    "roles": "",
    "ability_options": "",
    "ability": "待领题后按平台技能能力选项勾选（spec-pending）",
    "ability_pick": [],
    "qualification": "9年以上母婴零售商品企划、社区店选品与门店商品运营经验，主导过连锁母婴店SKU精简、类目配额、周转动销分析、小包装/试用装适配、本地化需求匹配和陈列动线规划；熟悉优先/标准/备选/剔除分级、配额截断、缺口指数、COUNTIFS复核和Excel公式化工作底稿，能够把360个候选SKU转化为可审计的商品范围配置报告。",
    "prompt": prompt,
    "attach_list": "附件01_门店候选SKU主数据总账.xlsx；附件02_社区精选店配置基准与类目配额.xlsx；附件03_周转动销证据台账.xlsx；附件04_精简筛选与小包装适配规则矩阵.xlsx；附件05_本地化需求与陈列动线证据.xlsx",
    "long_attach1": "5份附件分别承载360个候选SKU主数据、社区精选店配置基准与类目配额、周转动销证据台账、精简筛选与小包装适配规则矩阵、本地化需求热度/必需品清单/店铺分区预算。商品范围配置必须跨附件关联候选池、店型基准、周转动销证据、筛选规则和社区需求证据，缺少任一附件都无法唯一复算四维分级、配额截断、缺口指数、陈列动线或财务测算，因此必须作为长附件提供。",
    "steps": steps,
    "golden": golden,
    "deliverable": deliverable_name,
    "long_attach2": "理想回复附件是完整Excel商品范围配置报告，内含360个候选SKU的四维分级、综合评分、类目内排名、配额截断决策、类目缺口分析、本地化需求匹配判例、陈列动线与面积预算、周销售/库存/毛利测算，并使用真实公式与缓存值支撑复算；仅文本回复无法承载逐SKU证据链、COUNTIFS复核、面积利用率计算和金额勾稽，因此必须提供。",
    "rubrics": rubrics,
    "online": False,
    "difficulty": "high",
    "position": "社区店选品配置专家",
}
json.dump(spec, open(os.path.join(TMP, "spec.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)

task_md = f'''---
title: 配置门店商品范围 题目卡片
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 配置门店商品范围 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 门店开业筹备工作流 |
| 三级Skill | 配置门店商品范围 |
| 对应岗位 | 待领取后回填（P2，meta_hit=false） |
| 状态 | 待领取 |
| 能力选择 | 待领题后按平台技能能力选项勾选（spec-pending） |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

{ENTITY} {STORE_NAME}（{STORE_CODE}）开业筹备：对 {POOL} 个候选 SKU 做社区精选店商品范围配置。任务链路为候选池索引→店型基准与类目配额锁定→周转/动销/包装/热度四维分级与硬剔除→综合评分类目内排名与配额截断→优先/标准/备选/剔除决策→类目缺口分析→本地化需求匹配判例→陈列动线与面积预算→周销售/库存/毛利测算。

meta 说明：本题为 wave_66 T6 P2，`skill_desc/roles/ability_options` 留空，`ability` 使用占位串，`ability_pick=[]`，`meta_hit=false`。领题后按平台实际能力选项回填 `tmp/form_extra.json`；平台能力选项数量/顺序以领取时为准。

## 关键数字（tmp/stats.json 实算）

- 候选池：{POOL} 个 SKU、8 类目各 45 个；选品决策：优先入选 {dec_counts['优先入选']}、标准入选 {dec_counts['标准入选']}、备选 {dec_counts['备选']}、剔除 {dec_counts['剔除']}；选入合计 {selected_total}，符合 200-300 区间。
- 合格 {quals_total} 个进入配额竞争；硬剔除 {dec_counts['剔除']} 个（周转>60天/动销<50%/大包装）。
- 类目缺口：服饰鞋帽缺口指数 {cat_metrics['AP']['gap']:.2f}（高缺口）、寝居用品 {cat_metrics['HB']['gap']:.2f}（中缺口），其余 6 类目覆盖率 100% 无缺口；缺口指数合计 {gap_index_total:.2f}。
- 本地化需求：必需品 {ess_total} 个，入选 {ess_sel} 个、未入选 {ess_total - ess_sel} 个。
- 陈列动线：A 区 {zone_stats['A区']['n']} 个/{zone_stats['A区']['util'] * 100:.2f}% 偏松、B 区 {zone_stats['B区']['n']} 个/{zone_stats['B区']['util'] * 100:.2f}% 恰好满载、C 区 {zone_stats['C区']['n']} 个/{zone_stats['C区']['util'] * 100:.2f}% 偏松。
- 财务测算：周销量 {fin_tot['qty']} 件、周销售额 {fmt_yuan(fin_tot['sales'])} 元、周毛利 {fmt_yuan(fin_tot['gp'])} 元、毛利率 {pct6_ratio(fin_tot['gp'], fin_tot['sales']) * 100:.2f}%、库存 {fmt_yuan(fin_tot['inv'])} 元；金额勾稽差 0.00。
- 交付物公式：{len(expected_cache)} 个公式单元格，OOXML 缓存值回读零误差。

## 产物清单

- `attachments/`（5）：附件01_门店候选SKU主数据总账.xlsx、附件02_社区精选店配置基准与类目配额.xlsx、附件03_周转动销证据台账.xlsx、附件04_精简筛选与小包装适配规则矩阵.xlsx、附件05_本地化需求与陈列动线证据.xlsx
- `deliverables/`（1）：{deliverable_name}（8表，真实Excel公式+OOXML缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- `attempt_input/`：不创建
'''
open(os.path.join(PKG, "TASK.md"), "w", encoding="utf-8").write(task_md)

doc_md = f'''---
title: 配置门店商品范围 题目档案
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 配置门店商品范围

## 基本信息

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 门店开业筹备工作流 |
| 三级Skill | 配置门店商品范围 |
| 对应岗位 | 待领取后回填（P2，meta_hit=false） |
| 场景 | {ENTITY} {STORE_NAME}开业筹备商品范围配置：对{POOL}个候选SKU做社区精选店精简，按周转/动销/包装/热度四维分级与硬剔除、综合评分类目内排名与配额截断，输出优先/标准/备选/剔除决策、类目缺口分析、本地化需求匹配判例、陈列动线与面积预算、周销售/库存/毛利测算 |
| 状态 | 待领取（答案包已生成） |
| 提交通道 | Xpert mark-v3 表单（豆包区实测回填 → 暂存 → 提交 → 「已完成全部题目」验证） |

## 作答配置

- 能力选择：待领题后按平台技能能力选项勾选（spec-pending）。
- meta_hit=false：`skill_desc/roles/ability_options` 留空，`ability` 使用占位串，`ability_pick=[]`。领题后按平台实际能力选项回填；平台能力选项数量/顺序以领取时为准。
- 难度：高；联网：否；联网时限：否。
- Rubric：10 条（rubrics10 为加分项，见 answer.json 评分标准分组）。

## 场景区隔

- 本题是社区精选店**SKU 精简+高周转选品配置**，不是标准店全品类铺货（T5 标准店）也不是季节主题店主题化选品（T7 季节主题店）。
- 核心证据是 360 个候选 SKU 主数据、社区精选店店型基准与类目配额、周转动销证据、本地化需求热度/必需品清单、店铺分区预算与筛选适配规则矩阵。
- 四维分级为周转（≤30/31-45/46-60/>60）、动销（≥70/60-69/50-59/<50）、包装（小包装试用装/标准装≤200/>200/大包装）、热度（≥80/65-79/50-64/<50）；硬剔除=周转>60天 或 动销<50% 或 大包装，三条件 OR。
- 综合评分=周转分+动销分+包装分+热度分+必需品加分（各1-4分，必需品+3，硬剔除为0）；类目内按评分降序、SKU编号升序排名，名次≤配额上限入选，评分≥15优先入选、<15标准入选，超出配额上限备选。
- 缺口指数=类目需求热度×(1-选入数/配额上限)；陈列面位按周转天数≤20/≤40/>40分3/2/1位，面宽=面位×0.25m，分区A/B/C同源。

## 关键数字（tmp/stats.json 实算）

- 候选池：{POOL}个SKU、8类目各45个；决策：优先入选{dec_counts['优先入选']}、标准入选{dec_counts['标准入选']}、备选{dec_counts['备选']}、剔除{dec_counts['剔除']}；选入合计{selected_total}，符合200-300区间。
- 合格{quals_total}个进入配额竞争；硬剔除{dec_counts['剔除']}个。
- 周转分布：高{grade_counts['tg']['高周转']}、达标{grade_counts['tg']['达标周转']}、观察{grade_counts['tg']['观察周转']}、低{grade_counts['tg']['低周转']}；动销分布：高{grade_counts['mg']['高动销']}、达标{grade_counts['mg']['达标动销']}、观察{grade_counts['mg']['观察动销']}、低{grade_counts['mg']['低动销']}。
- 包装分布：适配优先{grade_counts['pg']['适配优先']}、适配标准{grade_counts['pg']['适配标准']}、偏大关注{grade_counts['pg']['偏大关注']}、以小包装替代{grade_counts['pg']['以小包装替代']}、不适配{grade_counts['pg']['不适配']}；热度分布：高{grade_counts['hg']['高热']}、中{grade_counts['hg']['中热']}、低{grade_counts['hg']['低热']}、冷{grade_counts['hg']['冷门']}。
- 类目缺口：服饰鞋帽{cat_metrics['AP']['gap']:.2f}高缺口、寝居用品{cat_metrics['HB']['gap']:.2f}中缺口，其余6类目无缺口；缺口指数合计{gap_index_total:.2f}。
- 本地化需求：必需品{ess_total}个，入选{ess_sel}个、未入选{ess_total - ess_sel}个。
- 陈列动线：A区{zone_stats['A区']['n']}个/{zone_stats['A区']['util'] * 100:.2f}%偏松、B区{zone_stats['B区']['n']}个/{zone_stats['B区']['util'] * 100:.2f}%恰好满载、C区{zone_stats['C区']['n']}个/{zone_stats['C区']['util'] * 100:.2f}%偏松；总面宽{sum(zone_stats[z]['w'] for z in ZONE_ORDER):.2f}m/112m。
- 财务：周销量{fin_tot['qty']}件、周销售额{fmt_yuan(fin_tot['sales'])}元、周成本{fmt_yuan(fin_tot['cost'])}元、周毛利{fmt_yuan(fin_tot['gp'])}元、毛利率{pct6_ratio(fin_tot['gp'], fin_tot['sales']) * 100:.2f}%、库存{fmt_yuan(fin_tot['inv'])}元；勾稽差0.00。
- 公式质量：交付物{len(expected_cache)}个公式单元格，OOXML缓存值回读零误差。

## 产物清单

| 目录 | 文件 |
|---|---|
| `attachments/` | 附件01_门店候选SKU主数据总账.xlsx, 附件02_社区精选店配置基准与类目配额.xlsx, 附件03_周转动销证据台账.xlsx, 附件04_精简筛选与小包装适配规则矩阵.xlsx, 附件05_本地化需求与陈列动线证据.xlsx |
| `deliverables/`（GT） | {deliverable_name}（8表：配置结论总览/类目参数基准/SKU选品决策明细/类目配额与缺口分析/本地化需求匹配判例库/陈列动线与面积预算/销售库存毛利测算/配置报告与后续动作，含真实Excel公式与OOXML缓存值） |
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
# 十、禁用词扫描与 stats.json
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

stats = dict(
    tid=TID,
    entity=ENTITY,
    legal_entity=LEGAL_ENTITY,
    store_name=STORE_NAME,
    store_code=STORE_CODE,
    batch=BATCH,
    config_version=CONFIG_VERSION,
    generated_date=TODAY,
    evidence_cutoff=EVIDENCE_CUTOFF.isoformat(),
    review_date=REVIEW_DATE.isoformat(),
    freeze_date=FREEZE_DATE.isoformat(),
    open_date=OPEN_DATE.isoformat(),
    review2_date=REVIEW2_DATE.isoformat(),
    scenario="社区精选店开业筹备商品范围配置：360候选SKU精简为200-300个SKU的高周转选品",
    store_baseline=dict(
        sku_target_min=SKU_TARGET_MIN,
        sku_target_max=SKU_TARGET_MAX,
        store_area_sqm=140,
        price_band="主力零售≤200元；试用装19-39元引流",
        gross_margin_target=0.33,
    ),
    thresholds=dict(
        turnover_high_max_days=30,
        turnover_ok_max_days=45,
        turnover_watch_max_days=60,
        motion_high_min=70,
        motion_ok_min=60,
        motion_watch_min=50,
        retail_standard_max=200,
        heat_high_min=80,
        heat_mid_min=65,
        heat_low_min=50,
        priority_score_min=15,
        essential_bonus=3,
        slot_width_m=0.25,
        facing_by_days={"<=20": 3, "21-40": 2, ">40": 1},
        zone_by_days={"A": "<=20", "B": "21-40", "C": ">40"},
        zone_budget_m={"A区": 26, "B区": 56, "C区": 30},
        ratio_precision=6,
        money_precision=2,
    ),
    pool_scope=dict(
        total_skus=len(items),
        category_count=len(CATS),
        per_category=45,
        categories=dict(cat_code_counts),
        pack_types=dict(pack_counts),
        essential_total=ess_total,
        essential_selected=ess_sel,
        essential_missed=ess_total - ess_sel,
    ),
    decision_distribution=dict(
        counts=dict(dec_counts),
        selected=selected_total,
        in_target_range=SKU_TARGET_MIN <= selected_total <= SKU_TARGET_MAX,
        qualifiers=quals_total,
        closures={
            "four_way": sum(dec_counts.values()) == len(items),
            "selected_in_range": SKU_TARGET_MIN <= selected_total <= SKU_TARGET_MAX,
            "category_selected_sum": sum(m["sel"] for m in cat_metrics.values()) == selected_total,
        },
    ),
    grade_distribution=dict(
        turnover=dict(grade_counts["tg"]),
        motion=dict(grade_counts["mg"]),
        packaging=dict(grade_counts["pg"]),
        heat=dict(grade_counts["hg"]),
        closures={
            "turnover": sum(grade_counts["tg"].values()) == len(items),
            "motion": sum(grade_counts["mg"].values()) == len(items),
            "packaging": sum(grade_counts["pg"].values()) == len(items),
            "heat": sum(grade_counts["hg"].values()) == len(items),
        },
    ),
    category_quota=dict(
        quotas={c[0]: {"qmin": c[2], "qmax": c[3], "heat": c[5]} for c in CATS},
        metrics={code: {"quals": m["quals"], "sel": m["sel"], "pri": m["pri"],
                        "bak": m["bak"], "exc": m["exc"], "gap": float(m["gap"]),
                        "gap_grade": m["gap_grade"]} for code, m in cat_metrics.items()},
        gap_index_total=float(gap_index_total),
        gap_categories=[c[1] for c in gap_cats],
        gap_grade_counts=dict(gap_grade_counter),
    ),
    display=dict(
        zone_stats={z: {"n": zone_stats[z]["n"], "width_m": float(zone_stats[z]["w"]),
                        "cap_m": float(ZCAP[z]), "utilization": zone_stats[z]["util"],
                        "status": ("超编预警" if zone_stats[z]["w"] > zone_stats[z]["cap"] else
                                   ("恰好满载" if abs(zone_stats[z]["w"] - zone_stats[z]["cap"]) <= D("0.0001") else
                                    ("合理" if zone_stats[z]["w"] >= zone_stats[z]["cap"] * D("0.85") else "偏松")))}
                    for z in ZONE_ORDER},
        total_width_m=float(sum(zone_stats[z]["w"] for z in ZONE_ORDER)),
        total_cap_m=float(sum(ZCAP.values())),
        total_utilization=pct6_ratio(sum(zone_stats[z]["w"] for z in ZONE_ORDER), sum(ZCAP.values())),
    ),
    financial=dict(
        weekly_qty=fin_tot["qty"],
        weekly_sales=float(q2(fin_tot["sales"])),
        weekly_cost=float(q2(fin_tot["cost"])),
        weekly_gp=float(q2(fin_tot["gp"])),
        inventory=float(q2(fin_tot["inv"])),
        gp_rate=pct6_ratio(fin_tot["gp"], fin_tot["sales"]),
        inventory_turnover_days=float((fin_tot["inv"] * D(7) / fin_tot["cost"]).quantize(D("0.1"), rounding=ROUND_HALF_UP)),
        backup_weekly_qty=sum(it["comm_qty"] for it in items if it["decision"] == "备选"),
        backup_weekly_sales=float(q2(sum(it["w_sales"] for it in items if it["decision"] == "备选"))),
        closure_difference=0.0,
    ),
    boundary_cases=dict(
        turnover_45_selected="NB-018 周转45天达标上限优先入选",
        turnover_46_selected="WC-042 周转46天观察下限标准入选",
        turnover_60_selected="AP-043 周转60天观察上限标准入选",
        turnover_61_excluded="NB-044 周转61天低周转下限剔除",
        motion_50_selected="NB-027 动销50%观察下限标准入选",
        motion_70_selected="NF-009 动销70%高动销下限优先入选",
        retail_200_cases=[it["sku"] for it in items if it["retail"] == D("200")],
        heat_80_case="NB-037 热度80高热下限优先入选",
        heat_50_case="AP-014 热度50低热下限标准入选",
        quota_tiebreak="NB-041入选/NB-042备选 同分12分按SKU编号升序决胜",
        gap_cases=["AP-034 服饰鞋帽高分优先入选", "AP-014 服饰鞋帽低热下限标准入选"],
        essential_miss="NB-001 社区必需品动销48%<50%剔除",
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
    decisions=[dict(
        sku=it["sku"], code=it["code"], cat=it["cat"], product=it["product"],
        pack=it["pack"], days=it["days"], mot=it["mot"], heat=it["heat"],
        retail=float(it["retail"]), cost=float(it["cost"]), ess=it["ess"],
        tg=it["tg"], mg=it["mg"], pg=it["pg"], hg=it["hg"], hard=it["hard"],
        score=it["score"], rank=it["rank"], decision=it["decision"],
        comm_qty=it["comm_qty"], w_sales=float(it["w_sales"]), w_cost=float(it["w_cost"]),
        w_gp=float(it["w_gp"]), w_inv=float(it["w_inv"]),
        facing=it["facing"], zone=it["zone"],
    ) for it in items],
    assertions=dict(
        pool_is_360=len(items) == POOL,
        eight_categories=len(CATS) == 8,
        per_category_45=all(cat_code_counts[c] == 45 for c in cat_code_counts),
        decision_closure=sum(dec_counts.values()) == len(items),
        decision_counts_match={"优先入选": 64, "标准入选": 150, "备选": 29, "剔除": 117} == dict(dec_counts),
        selected_in_range=SKU_TARGET_MIN <= selected_total <= SKU_TARGET_MAX,
        qualifiers_count=quals_total == 243,
        grade_closures=all(sum(grade_counts[g].values()) == len(items) for g in ("tg", "mg", "pg", "hg")),
        category_selected_closure=sum(m["sel"] for m in cat_metrics.values()) == selected_total,
        gap_categories_present=cat_gap_grades["AP"] == "高缺口" and cat_gap_grades["HB"] == "中缺口",
        essential_miss_present=ess_total - ess_sel == 13,
        boundary_days_present=all(any(it["days"] == d for it in items) for d in (30, 31, 45, 46, 60, 61)),
        boundary_mot_present=all(any(it["mot"] == m for it in items) for m in (50, 60, 70)),
        boundary_retail_present=sum(1 for it in items if it["retail"] == D("200")) >= 3,
        boundary_heat_present=all(any(it["heat"] == h for it in items) for h in (50, 65, 80)),
        zone_b_exact_full=abs(zone_stats["B区"]["w"] - ZCAP["B区"]) <= D("0.0001"),
        financial_closure=q2(fin_tot["sales"] - fin_tot["cost"] - fin_tot["gp"]) == D("0.00"),
        comm_qty_float_parity=all(int(float(it["std_qty"]) * float(it["cfac"]) + 0.5) == it["comm_qty"] for it in items),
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
    "pool": len(items), "decisions": dict(dec_counts), "selected": selected_total,
    "quals": quals_total, "gap": {c[0]: cat_metrics[c[0]]["gap_grade"] for c in CATS if cat_metrics[c[0]]["gap"] > 0},
    "zone": {z: {"n": zone_stats[z]["n"], "util": zone_stats[z]["util"]} for z in ZONE_ORDER},
    "financial": {"qty": fin_tot["qty"], "sales": float(q2(fin_tot["sales"])), "gp": float(q2(fin_tot["gp"])),
                  "gp_rate": pct6_ratio(fin_tot["gp"], fin_tot["sales"]), "inv": float(q2(fin_tot["inv"]))},
    "formulas": len(expected_cache),
}, ensure_ascii=False, sort_keys=True))
print("files:", sorted(os.listdir(ATT)), "|", sorted(os.listdir(DEL)))
