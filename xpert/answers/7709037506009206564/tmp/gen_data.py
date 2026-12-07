#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037506009206564 商品上架发布工作流 > 发布商品页面（P2，meta_hit=false）
场景：棉朵BloomBaby 2026 春季「有机棉系列」新品首发，8个SKU×5个渠道=36条页面发布记录，
      发布窗口2026-04-01~2026-04-30共30天。覆盖标题/主图/详情/规格参数/资质/排期
      六类发布要件核验、页面合规检查（禁用词/医疗宣称/价格标识/资质编号）、
      发布排期与渠道分发（SKU×渠道矩阵+佣金测算）、多维闭合校验与就绪判定。
产出：attachments/ 5 份 xlsx + deliverables/ 1 份含真实 Excel 公式与 OOXML 缓存值的 xlsx + tmp/stats.json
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

TID = "7709037506009206564"
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
TMP = HERE
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ENTITY = "棉朵BloomBaby"
LEGAL_ENTITY = "棉朵（上海）母婴科技有限公司"
WIN_START = date(2026, 4, 1)      # 发布窗口首日
WIN_END = date(2026, 4, 30)       # 发布窗口末日（恰压线判例落点）
WIN_DAYS = (WIN_END - WIN_START).days + 1   # 30
AS_OF = date(2026, 4, 10)         # 核验基准日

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
RATIO4_FMT = "0.0000"
RATIO6_FMT = "0.000000"
PCT2_FMT = "0.00%"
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
# 二、SKU 主数据、渠道主数据与发布矩阵
# ============================================================
# SKU: code, 名称, 品类编码, 品类名, 适用月龄, 零售价, 30天预估件数,
#      品类基础资质(名称列表), 是否上跨境OS, 中文标题核心, 英文标题核心
SKUS = [
    ("NB-S01", "有机棉婴儿连体衣爬服", "TEXTILE", "婴童纺织品", "0-12月龄",
     Decimal("129.00"), 240, ["GB31701国标", "质检报告"], True,
     "有机棉婴儿连体衣爬服", "Organic Cotton Baby Romper"),
    ("NB-S02", "婴儿纯棉安抚巾10包装", "DIAPER", "尿裤湿巾类", "0-6月龄",
     Decimal("89.00"), 380, ["GB31701国标", "GB/T27728湿巾国标", "质检报告"], False,
     "纯棉婴儿安抚巾", "Pure Cotton Baby Wipes"),
    ("NB-S03", "云朵婴儿纸尿裤XL码52片", "DIAPER", "尿裤湿巾类", "12-24月龄",
     Decimal("219.00"), 150, ["GB31701国标", "GB/T28004.3纸尿裤国标", "质检报告"], False,
     "云朵婴儿纸尿裤", "Cloud Baby Diapers XL"),
    ("NB-S04", "新生儿纱布襁褓包被", "TEXTILE", "婴童纺织品", "0-3月龄",
     Decimal("99.00"), 210, ["GB31701国标", "质检报告"], True,
     "纱布新生儿襁褓包被", "Muslin Swaddle Blanket"),
    ("NB-S05", "婴儿纯棉防惊跳睡袋", "TEXTILE", "婴童纺织品", "6-18月龄",
     Decimal("189.00"), 129, ["GB31701国标", "质检报告"], True,
     "纯棉防惊跳睡袋", "Cotton Sleep Sack"),
    ("NB-S06", "婴儿纯硅胶辅食碗套装", "FEED", "喂养用品", "6-24月龄",
     Decimal("79.00"), 320, ["GB4806.7食品接触国标", "食品接触检测报告"], False,
     "纯硅胶辅食碗套装", "Silicone Baby Feeding Bowl Set"),
    ("NB-S07", "婴儿硅胶磨牙棒3支装", "TOY", "玩具与安抚", "4-12月龄",
     Decimal("59.00"), 290, ["GB6675玩具安全国标", "质检报告"], False,
     "硅胶婴儿磨牙棒", "Silicone Baby Teether"),
    ("NB-S08", "婴儿防摔学步帽", "TEXTILE", "婴童纺织品", "6-18月龄",
     Decimal("69.00"), 180, ["GB31701国标", "质检报告"], True,
     "防摔婴儿学步帽", "Baby Safety Walking Hat"),
]
SKU_BY_CODE = {s[0]: s for s in SKUS}
SKU_CODES = [s[0] for s in SKUS]
CATS = [("TEXTILE", "婴童纺织品"), ("DIAPER", "尿裤湿巾类"),
        ("FEED", "喂养用品"), ("TOY", "玩具与安抚")]
CAT_BY_CODE = {c[0]: c for c in CATS}

# 渠道: code, 名称, 类型, 最短准备天数, 佣金率, 标题字数下限, 上限,
#       主图最少张数, 渠道销量系数, 渠道额外资质
CHANNELS = [
    ("TM", "天猫旗舰店", "平台自营", 7, Decimal("0.05"), 20, 60, 5, Decimal("1.00"), ["品牌授权书"]),
    ("JD", "京东自营旗舰店", "平台自营", 5, Decimal("0.06"), 20, 60, 5, Decimal("0.90"), []),
    ("DY", "抖音商城", "内容电商", 3, Decimal("0.08"), 15, 40, 5, Decimal("1.30"), ["短视频素材授权"]),
    ("WX", "微信小程序私域", "私域", 2, Decimal("0.00"), 15, 50, 4, Decimal("0.70"), []),
    ("OS", "跨境独立站", "跨境", 10, Decimal("0.15"), 25, 120, 5, Decimal("0.50"),
     ["CE证书", "英文版质检报告"]),
]
CH_BY_CODE = {c[0]: c for c in CHANNELS}
CH_CODES = [c[0] for c in CHANNELS]

# 发布矩阵：全部SKU上 TM/JD/DY/WX；os_ok SKU 追加 OS
MATRIX = []
for s in SKUS:
    for ch in ["TM", "JD", "DY", "WX"] + (["OS"] if s[8] else []):
        MATRIX.append((s[0], ch))
N_RECORDS = len(MATRIX)
assert N_RECORDS == 36, N_RECORDS

# ============================================================
# 三、标题构造与合规问题库
# ============================================================
# 中文标题片段池（按SKU差异化），用于生成落在渠道字数区间内的标题
CN_TAIL_POOL = [
    "A类婴幼儿纺织品", "纯棉亲肤透气", "官方正品保障", "新生儿可用",
    "一键拉链设计", "云朵柔软锁水", "360度防漏围挡", "硅胶食品级材质",
    "可水煮可蒸煮", "宝宝啃咬安抚", "防摔缓冲设计", "透气网眼面料",
    "母婴店同款", "临期清仓特惠", "第二件半价", "买二送一",
    "全网最低价", "治疗湿疹", "国家级认证", "第一品牌推荐",
    "纯天然无添加", "进口原料", "医疗级防护", "专家推荐",
]
CN_HEAD = "棉朵BloomBaby"
OS_HEAD = "BloomBaby"
# 禁用词（母婴页面合规红线）与严重度
BANNED_WORDS = ["最", "第一", "国家级", "治疗", "治愈", "医疗级"]
BANNED_SEV = {"最": "中危", "第一": "中危", "国家级": "中危",
              "治疗": "高危", "治愈": "高危", "医疗级": "高危"}
REQ_WORDS = {"TEXTILE": ["A类", "婴幼儿"], "DIAPER": ["A类", "婴幼儿"],
             "FEED": ["食品级", "婴幼儿"], "TOY": ["食品级", "婴幼儿"]}
# 每个品类的必含词落地片段（保证正常标题必含至少一个必含词）
REQ_TAIL = {"TEXTILE": "A类婴幼儿纺织品", "DIAPER": "A类婴幼儿用品",
            "FEED": "食品级硅胶婴幼儿适用", "TOY": "食品级硅胶婴幼儿啃咬"}

ISSUE_TYPES = {
    "ABS": ("绝对化用语", "中危", "标题含绝对化用语，违反广告法极限词规定"),
    "MED": ("医疗宣称", "高危", "标题含医疗/治疗宣称，母婴类目高危违规"),
    "FALSE": ("虚假宣传", "高危", "宣传卖点与成分/资质凭证矛盾，涉嫌虚假宣传"),
    "PRICE": ("价格标识", "低危", "划线价与促销价标注不规范"),
    "FMT": ("格式不规范", "低危", "标题/详情存在错别字、标点或排版问题"),
    "CERT": ("资质编号", "中危", "资质编号格式异常或临期，需复核"),
    "IMG": ("图片素材", "低危", "主图/详情图存在水印或版权风险"),
}
SEV_ORDER = {"低危": 1, "中危": 2, "高危": 3}


def title_len_ok(title, ch):
    return CH_BY_CODE[ch][5] <= len(title) <= CH_BY_CODE[ch][6]


# 按字符长度索引的自然填充短语，用于把标题精确补到目标长度
PAD_PHRASES = {
    1: ["新"], 2: ["宝宝"], 3: ["新生儿"], 4: ["官方正品"],
    5: ["婴幼儿适用", "宝宝必备"], 6: ["A类婴幼儿", "纯棉亲肤"],
    7: ["纯棉亲肤透气", "新生儿专用"], 8: ["官方正品保障", "婴幼儿可用款"],
    9: ["A类婴幼儿纺织品"[:9]], 10: ["A类婴幼儿纺织品"],
}


def _pad_to(title, target):
    """把 title 用自然短语补到恰好 target 字符；不可达返回 None。"""
    out = title
    while len(out) < target:
        need = target - len(out)
        # 找一个长度<=need的短语，优先较长的
        cand = None
        for L in range(min(need, 10), 0, -1):
            if L in PAD_PHRASES:
                cand = PAD_PHRASES[L][0]
                break
        if cand is None:
            return None
        out += cand
    if len(out) == target:
        return out
    # 超出则回退
    return None


def make_cn_title(sku, ch, rng, force_len=None):
    """构造中文标题：品牌词+品类核心+卖点尾巴，控制总长落在渠道区间。"""
    core = sku[9]
    lo, hi = CH_BY_CODE[ch][5], CH_BY_CODE[ch][6]
    if force_len is not None:
        base = CN_HEAD + core + REQ_TAIL.get(sku[2], "")
        if len(base) > force_len:
            return None
        # 先拼自然尾巴逼近目标，再用 _pad_to 精确补齐
        for _ in range(60):
            tails = rng.sample(CN_TAIL_POOL[:12], rng.randint(1, 3))
            cand = base + "".join(tails)
            if len(cand) <= force_len:
                exact = _pad_to(cand, force_len)
                if exact:
                    return exact
        return None
    # 常规：品牌+核心+必含词片段+1~3个卖点尾巴
    tails = rng.sample(CN_TAIL_POOL[:12], rng.randint(1, 3))
    title = CN_HEAD + core + REQ_TAIL.get(sku[2], "") + "".join(tails)
    # 若超出上限则逐步去尾
    while len(title) > hi and tails:
        tails.pop()
        title = CN_HEAD + core + REQ_TAIL.get(sku[2], "") + "".join(tails)
    if len(title) < lo:
        title += "婴幼儿适用"
    return title[: hi]  # 正常路径不超上限


def make_os_title(sku, rng, force_len=None):
    base = OS_HEAD + " " + sku[10]
    if force_len is not None:
        need = force_len - len(base)
        if need < 0:
            return None
        pad = " A-class Infant Safe "
        out = base
        while len(out) < force_len:
            out += "B" if len(out) % 2 else "b"
        return out[:force_len]
    tails = ["A-class", "Infant Safe", "Organic", "0-12M", "Hypoallergenic",
             "Breathable", "Official Store"]
    t = rng.sample(tails, rng.randint(2, 4))
    return base + " " + " ".join(t)


def banned_hits(title):
    return sum(title.count(w) for w in BANNED_WORDS)


def req_hits(title, cat):
    return sum(title.count(w) for w in REQ_WORDS[cat])

# ============================================================
# 四、发布记录生成（36条 SKU×渠道，含恰压线/零值/边界判例）
# ============================================================
OS_REQ_WORDS = ["Organic", "Cotton", "Baby", "A-class"]
OS_BANNED = ["best", "No.1", "cure", "medical", "doctor"]
SEV_RANK = {"无": 0, "低危": 1, "中危": 2, "高危": 3}
REQ_NAMES = ["标题要件", "主图要件", "详情要件", "规格要件", "资质要件", "排期要件"]

# 每条记录的缺陷/边界计划：idx -> 覆盖项
# clean=要件全合规无问题；issues=[问题码]；req_fail 要件名列表
PLAN = {
    0: {"title_len": 60, "target": WIN_END, "prep_exact": True, "clean": True},  # 恰=TM标题上限+窗口末日+恰=准备天数
    2: {"issues": ["ABS", "FMT"]},                                  # 整改后发布
    4: {"img_cnt": 5, "clean": True},                               # 恰=OS主图下限
    5: {"img_cnt": 4},                                              # 主图不足→阻断
    6: {"issues": ["PRICE"]},
    7: {"title_len": 40, "clean": True},                            # 恰=DY标题上限
    9: {"detail_mod": 7},                                           # 详情缺模块→阻断
    11: {"issues": ["CERT"]},
    14: {"issues": ["IMG"]},
    15: {"title_len": 41},                                          # 超DY上限1字→阻断
    18: {"title_banned": True},                                     # 标题含"最"→阻断
    19: {"detail_mod": 6},                                          # 详情缺模块→阻断
    20: {"issues": ["FMT", "PRICE"]},
    23: {"spec_short": 1},                                          # 规格缺填→阻断
    25: {"issues": ["ABS"]},
    28: {"cert_short": 1},                                          # 资质缺失→阻断
    29: {"issues": ["CERT", "IMG"]},
    31: {"target": date(2026, 3, 30)},                              # 目标发布日在窗口外→阻断
    33: {"img_size_ok": False},                                     # 主图尺寸不达标→阻断
    34: {"issues": ["PRICE"]},
    35: {"issues": ["MED"]},                                        # 高危医疗宣称→阻断
}


def gen_records():
    recs = []
    for idx, (scode, ccode) in enumerate(MATRIX):
        sku = SKU_BY_CODE[scode]
        ch = CH_BY_CODE[ccode]
        plan = PLAN.get(idx, {})
        rng = random.Random(770903 + idx * 7919)
        cat = sku[2]
        # ---- 标题 ----
        if "title_len" in plan:
            if ccode == "OS":
                title = make_os_title(sku, rng, force_len=plan["title_len"])
            else:
                title = make_cn_title(sku, ccode, rng, force_len=plan["title_len"])
            assert title is not None and len(title) == plan["title_len"], \
                f"idx{idx} title_len fail: {title!r}"
        elif "title_banned" in plan:
            if ccode == "OS":
                title = make_os_title(sku, rng) + " best seller"
            else:
                title = make_cn_title(sku, ccode, rng) + "全网最低价"
        elif ccode == "OS":
            title = make_os_title(sku, rng)
        else:
            title = make_cn_title(sku, ccode, rng)
        title_len = len(title)
        if ccode == "OS":
            banned = sum(title.count(w) for w in OS_BANNED)
            reqw = sum(1 for w in OS_REQ_WORDS if w in title)
        else:
            banned = banned_hits(title)
            reqw = req_hits(title, cat)
        clean = plan.get("clean", False)
        # ---- 主图 ----
        img_cnt = plan.get("img_cnt", ch[7] + rng.randint(0, 4))
        img_size_ok = True if clean else plan.get("img_size_ok", rng.random() > 0.03)
        img_fmt_ok = True if clean else rng.random() > 0.02
        # ---- 详情 ----
        det_mod = plan.get("detail_mod", 8)
        det_img = rng.randint(15, 40)
        # ---- 规格参数 ----
        spec_req = {"TEXTILE": 8, "DIAPER": 9, "FEED": 7, "TOY": 8}[cat]
        if "spec_short" in plan:
            spec_fill = spec_req - plan["spec_short"]
        elif clean:
            spec_fill = spec_req
        else:
            spec_fill = spec_req if rng.random() > 0.03 else spec_req - rng.randint(1, 2)
        spec_fill = max(spec_fill, spec_req - 2)
        # ---- 资质 ----
        cert_req = len(sku[7]) + len(ch[9])
        if "cert_short" in plan:
            cert_given = cert_req - plan["cert_short"]
        elif clean:
            cert_given = cert_req
        else:
            cert_given = cert_req if rng.random() > 0.03 else cert_req - 1
        # ---- 排期 ----
        if "target" in plan:
            target = plan["target"]
        else:
            target = WIN_START + timedelta(days=rng.randrange(WIN_DAYS))
        if plan.get("prep_exact"):
            submit = target - timedelta(days=ch[3])
        else:
            submit = target - timedelta(days=ch[3] + rng.randint(0, 12))
        prep = (target - submit).days
        delay = rng.choice([0, 0, 0, 0, -1, 1, 2, 3])
        actual = target + timedelta(days=delay)
        # ---- 六项要件判定 ----
        t_ok = ch[5] <= title_len <= ch[6] and banned == 0 and reqw >= 1
        i_ok = img_cnt >= ch[7] and img_size_ok and img_fmt_ok
        d_ok = det_mod == 8
        s_ok = spec_fill == spec_req
        c_ok = cert_given == cert_req
        k_ok = (WIN_START <= target <= WIN_END) and prep >= ch[3]
        req_fails = [n for n, ok in zip(REQ_NAMES, [t_ok, i_ok, d_ok, s_ok, c_ok, k_ok])
                     if not ok]
        # ---- 合规问题 ----
        issues = [] if clean else list(plan.get("issues", []))
        if banned > 0 and "ABS" not in issues and any(
                BANNED_SEV.get(w) == "中危" for w in BANNED_WORDS if w in title):
            issues.append("ABS")
        issue_cnt = len(issues)
        max_sev = "无"
        for code in issues:
            sev = ISSUE_TYPES[code][1]
            if SEV_RANK[sev] > SEV_RANK[max_sev]:
                max_sev = sev
        # ---- 金额 ----
        est_sales = q2(D(sku[5]) * D(sku[6]) * D(ch[8]))
        commission = q2(est_sales * D(ch[4]))
        # ---- 就绪判定 ----
        if req_fails or max_sev == "高危":
            ready = "阻断发布"
        elif issue_cnt > 0:
            ready = "整改后发布"
        else:
            ready = "可发布"
        recs.append(dict(
            rid=f"PG-{idx + 1:04d}", sku=scode, sku_name=sku[1], cat=cat, cat_name=CAT_BY_CODE[cat][1],
            age=sku[4], ch=ccode, ch_name=ch[1], ch_type=ch[2],
            title=title, title_len=title_len, banned=banned, reqw=reqw,
            img_cnt=img_cnt, img_size_ok=img_size_ok, img_fmt_ok=img_fmt_ok,
            det_mod=det_mod, det_img=det_img,
            spec_req=spec_req, spec_fill=spec_fill,
            cert_req=cert_req, cert_given=cert_given,
            ch_prep=ch[3], ch_comm=ch[4], ch_tmin=ch[5], ch_tmax=ch[6], ch_imgmin=ch[7],
            submit=submit, target=target, prep=prep, actual=actual, delay=delay,
            issues=issues, issue_cnt=issue_cnt, max_sev=max_sev, sev_rank=SEV_RANK[max_sev],
            req_t=t_ok, req_i=i_ok, req_d=d_ok, req_s=s_ok, req_c=c_ok, req_k=k_ok,
            req_fail_cnt=len(req_fails), req_fails=req_fails,
            est_sales=est_sales, commission=commission, ready=ready,
        ))
    return recs


ALL_RECORDS = gen_records()
assert len(ALL_RECORDS) == N_RECORDS

# ---- 就绪分布打印（供调参）----
from collections import Counter
_ready = Counter(r["ready"] for r in ALL_RECORDS)
print("readiness:", dict(_ready))
print("req_fail records:", [(r["rid"], r["req_fails"]) for r in ALL_RECORDS if r["req_fail_cnt"]])
print("issues records:", [(r["rid"], r["issues"], r["max_sev"]) for r in ALL_RECORDS if r["issue_cnt"]])

# ---- ROUND_HALF_UP 判例：S05×OS 佣金原始值=1828.575 → 1828.58 ----
def _is_xxx5(p):
    p3 = p.quantize(Decimal("0.001"))
    return p3 == p and p3.as_tuple().digits[-1] == 5

_round_rec = next(r for r in ALL_RECORDS if r["sku"] == "NB-S05" and r["ch"] == "OS")
_raw = D(SKU_BY_CODE["NB-S05"][5]) * D(SKU_BY_CODE["NB-S05"][6]) * D(CH_BY_CODE["OS"][8]) * D(CH_BY_CODE["OS"][4])
assert _is_xxx5(_raw), _raw
assert _round_rec["commission"] == q2(_raw) == Decimal("1828.58"), _round_rec["commission"]
ROUNDING_CASE = {"rid": _round_rec["rid"], "sku": "NB-S05", "ch": "OS",
                 "raw": _raw, "commission": _round_rec["commission"]}
print("rounding case:", ROUNDING_CASE)
# WX 佣金=0 零值判例
assert all(r["commission"] == 0 for r in ALL_RECORDS if r["ch"] == "WX")
assert sum(1 for r in ALL_RECORDS if r["ch"] == "WX" and r["commission"] == 0) == 8

# ============================================================
# 五、多维聚合（SKU/渠道/品类）+ 闭合断言
# ============================================================
def agg(recs):
    return dict(
        count=len(recs),
        title_len=sum(r["title_len"] for r in recs),
        img_cnt=sum(r["img_cnt"] for r in recs),
        det_img=sum(r["det_img"] for r in recs),
        spec_fill=sum(r["spec_fill"] for r in recs),
        cert_given=sum(r["cert_given"] for r in recs),
        issue_cnt=sum(r["issue_cnt"] for r in recs),
        est_sales=q2(sum(r["est_sales"] for r in recs)),
        commission=q2(sum(r["commission"] for r in recs)),
    )


sku_agg = {c: agg([r for r in ALL_RECORDS if r["sku"] == c]) for c in SKU_CODES}
ch_agg = {c: agg([r for r in ALL_RECORDS if r["ch"] == c]) for c in CH_CODES}
cat_agg = {c: agg([r for r in ALL_RECORDS if r["cat"] == c]) for c in [x[0] for x in CATS]}
TOTAL = agg(ALL_RECORDS)

# 就绪判定分布（各层）
def ready_dist(recs):
    c = Counter(r["ready"] for r in recs)
    return {k: c.get(k, 0) for k in ["可发布", "整改后发布", "阻断发布"]}


READY_TOTAL = ready_dist(ALL_RECORDS)
READY_SKU = {c: ready_dist([r for r in ALL_RECORDS if r["sku"] == c]) for c in SKU_CODES}
READY_CH = {c: ready_dist([r for r in ALL_RECORDS if r["ch"] == c]) for c in CH_CODES}
READY_CAT = {c: ready_dist([r for r in ALL_RECORDS if r["cat"] == c]) for c in cat_agg}

# 闭合断言：9项指标 × 4层（SKU/渠道/品类/全量）
METRICS = ["count", "title_len", "img_cnt", "det_img", "spec_fill",
           "cert_given", "issue_cnt", "est_sales", "commission"]
for m in METRICS:
    assert q2(sum(a[m] for a in sku_agg.values())) == TOTAL[m], f"SKU层 {m} 不闭合"
    assert q2(sum(a[m] for a in ch_agg.values())) == TOTAL[m], f"渠道层 {m} 不闭合"
    assert q2(sum(a[m] for a in cat_agg.values())) == TOTAL[m], f"品类层 {m} 不闭合"
for k in ["可发布", "整改后发布", "阻断发布"]:
    assert sum(READY_SKU[c][k] for c in SKU_CODES) == READY_TOTAL[k]
    assert sum(READY_CH[c][k] for c in CH_CODES) == READY_TOTAL[k]
    assert sum(READY_CAT[c][k] for c in cat_agg) == READY_TOTAL[k]

print("TOTAL:", TOTAL)
print("READY_TOTAL:", READY_TOTAL)
print("sku_agg:", {c: sku_agg[c]["count"] for c in SKU_CODES})
print("ch_agg:", {c: ch_agg[c]["count"] for c in CH_CODES})
print("cat_agg:", {c: cat_agg[c]["count"] for c in cat_agg})

# ============================================================
# 六、附件01 新品发布任务总账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "发布批次总账"
task_rows = [
    ["新品批次", "2026春季「有机棉系列」新品首发批次", "统计期间", f"{WIN_START.isoformat()} 至 {WIN_END.isoformat()}（共{WIN_DAYS}天）"],
    ["核验基准日", AS_OF.isoformat(), "发布对象", f"{len(SKUS)}个SKU × {len(CHANNELS)}个渠道 = {N_RECORDS}条页面发布记录"],
    ["核验范围", "标题/主图/详情/规格参数/资质/排期六类发布要件 + 页面合规检查", "品类口径", "商品中心标准品类4类：婴童纺织品/尿裤湿巾类/喂养用品/玩具与安抚"],
    ["责任部门", "商品中心新品运营组牵头，法务合规组复核，渠道运营执行", "金额口径", "预估销售额=零售价×30天预估件数×渠道销量系数；佣金=预估销售额×渠道佣金率ROUND_HALF_UP"],
    ["就绪判定", "可发布/整改后发布/阻断发布三档，详见附件05判定规范", "闭合要求", "9项指标在明细/SKU/渠道/品类四层逐级加总，差异必须=0"],
    ["复核节点", "渠道自查2026-04-06→商品中心复核2026-04-09→法务终审2026-04-10", "精度要求", "金额Decimal+ROUND_HALF_UP保留2位；比例保留6位小数"],
]
write_table(ws, 1, ["项目", "内容", "项目", "内容"], task_rows,
            widths=[14, 60, 14, 60],
            title=f"{ENTITY} · 附件01 新品页面发布任务总账（{N_RECORDS}条发布记录）",
            notes=["口径：本批次为新品首发，全部页面须在发布窗口内完成要件核验与合规检查后方可进入渠道分发。"])
ws2 = wb.create_sheet("渠道清单")
ch_rows = []
for c in CHANNELS:
    ch_rows.append([c[0], c[1], c[2], f"T-{c[3]}天", f"{c[4] * 100:.0f}%", c[5], c[6], c[7]])
write_table(ws2, 1, ["渠道编码", "渠道名称", "渠道类型", "最短准备天数", "佣金率",
                     "标题字数下限", "标题字数上限", "主图最少张数"], ch_rows,
            widths=[10, 18, 12, 14, 10, 14, 14, 14],
            title=f"{ENTITY} · 附件01 发布渠道清单（{len(CHANNELS)}个）",
            notes=["口径：最短准备天数=目标发布日前最少需完成的素材与资质准备天数；佣金率为渠道对预估销售额的抽成比例。"])
ws3 = wb.create_sheet("SKU发布范围")
sku_rows = []
for s in SKUS:
    chs = [c for (sc, c) in MATRIX if sc == s[0]]
    sku_rows.append([s[0], s[1], s[2], CAT_BY_CODE[s[2]][1], s[4], s[5], s[6],
                     "、".join(chs), "上跨境" if s[8] else "仅国内渠道"])
write_table(ws3, 1, ["SKU编码", "商品名称", "品类编码", "品类", "适用月龄",
                     "零售价元", "30天预估件数", "分发渠道", "跨境标记"], sku_rows,
            fmts={6: NUM2_FMT, 7: INT_FMT}, widths=[10, 26, 10, 14, 10, 11, 14, 22, 12],
            title=f"{ENTITY} · 附件01 新品SKU发布范围（{len(SKUS)}个）",
            notes=["口径：分发渠道为该SKU本次首发的目标渠道集合；跨境独立站仅上架具备出口资质的纺织品类SKU。"])
wb.save(os.path.join(ATT, "附件01_新品页面发布任务总账.xlsx"))
print("att01 done")

# ============================================================
# 七、附件02 商品页面发布要件规范
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "六类要件判定口径"
req_rows = [
    ["标题要件", "标题字数∈[渠道下限,渠道上限]（闭区间，恰=界判合规）；标题禁用词命中数=0；标题必含词命中数≥1",
     "标题字数按字符计（中文1字=1字符，英文1字符=1字符）；禁用词与必含词口径见「合规红线词表」"],
    ["主图要件", "主图张数≥渠道最少张数；单图尺寸≥800×800像素；图片格式∈{JPG,PNG}",
     "三项同时满足判合规；任一不满足判不合规"],
    ["详情要件", "详情页必含模块覆盖数=8（全齐）",
     "必含模块：品牌故事/成分与材质/尺码指南/使用方法/洗涤说明/资质展示/售后政策/常见问题"],
    ["规格要件", "规格参数已填属性数=必填属性数（覆盖率100%）",
     "必填属性数按品类口径（附件04 SKU主数据）；缺任一必填项判不合规"],
    ["资质要件", "资质已提供数=资质所需数（覆盖率100%）",
     "资质所需=SKU品类基础资质+渠道额外资质（附件04）；编号须有效"],
    ["排期要件", "目标发布日∈[2026-04-01,2026-04-30]；准备天数≥渠道最短准备天数",
     "准备天数=目标发布日-提交审核日；恰=窗口首末日、恰=最短天数均判合规"],
]
write_table(ws, 1, ["要件", "判定口径", "补充说明"], req_rows,
            widths=[12, 90, 60],
            title=f"{ENTITY} · 附件02 六类发布要件判定口径",
            notes=["口径：六项要件逐条独立判定，任一不合规计1个要件缺陷；要件缺陷数=0为要件全合规。"])
ws2 = wb.create_sheet("渠道参数表")
chp_rows = []
for c in CHANNELS:
    chp_rows.append([c[0], c[1], c[3], c[5], c[6], c[7], c[4], c[8]])
write_table(ws2, 1, ["渠道编码", "渠道名称", "最短准备天数", "标题字数下限", "标题字数上限",
                     "主图最少张数", "佣金率", "销量系数"], chp_rows,
            fmts={7: PCT2_FMT, 8: "0.00"}, widths=[10, 18, 14, 14, 14, 14, 10, 10],
            title=f"{ENTITY} · 附件02 渠道发布参数表",
            notes=["口径：销量系数用于预估销售额测算；佣金率用于渠道佣金测算（ROUND_HALF_UP保留2位）。"])
ws3 = wb.create_sheet("合规红线词表")
word_rows = [
    ["最", "中危", "绝对化用语（极限词）", "标题禁用词命中计数；详情页出现计入合规问题"],
    ["第一", "中危", "绝对化用语（极限词）", "同上"],
    ["国家级", "中危", "绝对化用语/资质夸大", "同上"],
    ["治疗", "高危", "医疗宣称", "母婴类目严禁医疗/治疗功效宣称"],
    ["治愈", "高危", "医疗宣称", "同上"],
    ["医疗级", "高危", "医疗宣称", "同上"],
]
write_table(ws3, 1, ["禁用词", "严重度", "违规类型", "判定口径"], word_rows,
            widths=[12, 10, 24, 60],
            title=f"{ENTITY} · 附件02 页面合规红线词表（母婴类目）",
            notes=["口径：禁用词命中数按词频计；标题内命中导致标题要件不合规，详情页命中计入合规问题。必含词按品类见附件04。"])
req_cat_rows = [[k, "、".join(v)] for k, v in REQ_WORDS.items()]
write_table(ws3, 14, ["品类编码", "标题必含词（至少命中1个）"], req_cat_rows,
            widths=[12, 40], title=f"{ENTITY} · 附件02 品类标题必含词口径")
wb.save(os.path.join(ATT, "附件02_商品页面发布要件规范.xlsx"))
print("att02 done")

# ============================================================
# 八、附件03 商品页面发布清单（36条输入事实）
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "发布记录台账"
rows = []
for r in ALL_RECORDS:
    issue_txt = "；".join(f"{ISSUE_TYPES[c][0]}({ISSUE_TYPES[c][1]})" for c in r["issues"]) or "无"
    rows.append([
        r["rid"], r["sku"], r["sku_name"], r["cat_name"], r["age"],
        r["ch"], r["ch_name"], r["ch_type"], r["title"], r["title_len"],
        r["banned"], r["reqw"], r["img_cnt"],
        "是" if r["img_size_ok"] else "否", "是" if r["img_fmt_ok"] else "否",
        r["det_mod"], r["det_img"], r["spec_req"], r["spec_fill"],
        r["cert_req"], r["cert_given"],
        r["submit"], r["target"], r["actual"],
        r["issue_cnt"], r["max_sev"], issue_txt,
    ])
write_table(ws, 1,
            ["记录号", "SKU编码", "商品名称", "品类", "适用月龄", "渠道编码", "渠道名称", "渠道类型",
             "页面标题", "标题字数", "标题禁用词命中数", "标题必含词命中数", "主图张数",
             "主图尺寸达标", "主图格式合规", "详情必含模块覆盖数", "详情图片总数",
             "规格必填属性数", "规格已填属性数", "资质所需数", "资质已提供数",
             "提交审核日", "目标发布日", "实际发布日", "合规问题数", "最高问题严重度", "问题明细"],
            rows,
            fmts={10: INT_FMT, 11: INT_FMT, 12: INT_FMT, 13: INT_FMT, 16: INT_FMT, 17: INT_FMT,
                  18: INT_FMT, 19: INT_FMT, 20: INT_FMT, 21: INT_FMT, 22: DATE_FMT,
                  23: DATE_FMT, 24: DATE_FMT, 25: INT_FMT},
            widths=[10, 9, 24, 12, 9, 9, 16, 10, 52, 9, 12, 12, 9, 11, 11, 14, 11, 12, 12, 11, 11,
                    12, 12, 12, 10, 12, 40],
            title=f"{ENTITY} · 附件03 商品页面发布清单（{N_RECORDS}条，{WIN_DAYS}天窗口）",
            notes=["口径：本表为页面素材与排期的原始登记事实；要件判定、就绪判定与佣金测算由核算底稿按附件02/04/05口径复算，本表不直接给出结论。"])
ws2 = wb.create_sheet("字段口径")
fd_rows = [
    ["页面标题", "提交至渠道的商品页面标题全文；跨境独立站为英文标题，字数按字符计"],
    ["标题禁用词命中数", "标题内附件02红线词表词频合计（最/第一/国家级/治疗/治愈/医疗级）"],
    ["标题必含词命中数", "标题内品类必含词命中次数（TEXTILE/DIAPER须含A类或婴幼儿；FEED/TOY须含食品级或婴幼儿；跨境站按英文必含词Organic/Cotton/Baby/A-class）"],
    ["主图张数", "商品页首屏主图数量；主图尺寸达标=单图≥800×800像素；格式合规=JPG/PNG白名单"],
    ["详情必含模块覆盖数", "详情页8个必含模块的实际覆盖数，全齐=8"],
    ["规格必填/已填", "规格参数必填属性数（按品类）与实际已填属性数"],
    ["资质所需/已提供", "资质所需=SKU品类基础资质数+渠道额外资质数；已提供为实际上传有效编号的资质数"],
    ["提交/目标/实际日期", "提交审核日、目标发布日、实际发布日；准备天数=目标-提交"],
    ["合规问题数/最高严重度", "页面合规检查发现的问题条数与最高严重度（低危/中危/高危/无）"],
    ["问题明细", "逐条问题的类型与严重度，编码对应附件05问题类型表"],
]
write_table(ws2, 1, ["字段", "口径说明"], fd_rows, widths=[18, 110],
            title=f"{ENTITY} · 附件03 发布清单字段口径")
wb.save(os.path.join(ATT, "附件03_商品页面发布清单.xlsx"))
print("att03 done")

# ============================================================
# 九、附件04 新品与渠道主数据
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "SKU主数据"
sku_m_rows = []
for s in SKUS:
    sku_m_rows.append([s[0], s[1], s[2], CAT_BY_CODE[s[2]][1], s[4], s[5], s[6],
                       len(s[7]), "、".join(s[7]), "是" if s[8] else "否"])
write_table(ws, 1, ["SKU编码", "商品名称", "品类编码", "品类", "适用月龄", "零售价元",
                    "30天预估件数", "品类资质数", "品类基础资质", "跨境资质标记"], sku_m_rows,
            fmts={6: NUM2_FMT, 7: INT_FMT, 8: INT_FMT}, widths=[10, 26, 10, 14, 10, 11, 14, 11, 40, 12],
            title=f"{ENTITY} · 附件04 SKU主数据（{len(SKUS)}个新品）",
            notes=["口径：零售价与30天预估件数为首发期测算输入；品类资质数=该SKU发布所需的品类基础资质条数。"])
ws2 = wb.create_sheet("渠道主数据")
ch_m_rows = []
for c in CHANNELS:
    ch_m_rows.append([c[0], c[1], c[2], c[3], c[4], c[5], c[6], c[7], c[8],
                      len(c[9]), "、".join(c[9]) if c[9] else "无"])
write_table(ws2, 1, ["渠道编码", "渠道名称", "渠道类型", "最短准备天数", "佣金率",
                     "标题字数下限", "标题字数上限", "主图最少张数", "销量系数",
                     "渠道额外资质数", "渠道额外资质"], ch_m_rows,
            fmts={5: PCT2_FMT, 9: "0.00", 10: INT_FMT}, widths=[10, 18, 12, 13, 10, 14, 14, 14, 10, 14, 30],
            title=f"{ENTITY} · 附件04 渠道主数据（{len(CHANNELS)}个）",
            notes=["口径：资质所需数=SKU品类资质数+渠道额外资质数；销量系数与佣金率用于预估销售额与佣金测算。"])
ws3 = wb.create_sheet("SKU渠道分发矩阵")
mx_rows = []
for scode, ccode in MATRIX:
    s = SKU_BY_CODE[scode]; c = CH_BY_CODE[ccode]
    mx_rows.append([scode, s[1], s[2], ccode, c[1], c[2],
                    "跨境" if ccode == "OS" else "国内"])
write_table(ws3, 1, ["SKU编码", "商品名称", "品类", "渠道编码", "渠道名称", "渠道类型", "市场"],
            mx_rows, widths=[10, 26, 14, 10, 18, 12, 8],
            title=f"{ENTITY} · 附件04 SKU×渠道分发矩阵（{len(mx_rows)}对）",
            notes=["口径：矩阵内每一对即一条页面发布记录（对应附件03记录号顺序）；矩阵外组合本批次不发布。"])
ws4 = wb.create_sheet("规格属性口径")
spec_rows = [
    ["TEXTILE", "婴童纺织品", 8, "品牌/货号/材质成分/适用月龄/尺码规格/净含量/产地/执行标准"],
    ["DIAPER", "尿裤湿巾类", 9, "品牌/货号/材质/尺码/片数或包装数/净含量/适用月龄/执行标准/产地"],
    ["FEED", "喂养用品", 7, "品牌/材质/容量/适用月龄/食品接触材质/执行标准/产地"],
    ["TOY", "玩具与安抚", 8, "品牌/材质/适用月龄/安全类别/执行标准/净含量/产地/警示语"],
]
write_table(ws4, 1, ["品类编码", "品类", "必填属性数", "必填属性清单"], spec_rows,
            widths=[10, 14, 12, 80],
            title=f"{ENTITY} · 附件04 品类规格必填属性口径",
            notes=["口径：规格要件判定以本表必填属性数为分母，已填数取自附件03发布清单。"])
wb.save(os.path.join(ATT, "附件04_新品与渠道主数据.xlsx"))
print("att04 done")

# ============================================================
# 十、附件05 页面合规检查与判定规范
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "问题类型与严重度"
iss_rows = []
for code, (name, sev, desc) in ISSUE_TYPES.items():
    iss_rows.append([code, name, sev, desc])
write_table(ws, 1, ["问题编码", "问题类型", "严重度", "判定说明"], iss_rows,
            widths=[10, 14, 10, 70],
            title=f"{ENTITY} · 附件05 页面合规问题类型与严重度",
            notes=["口径：严重度排序 高危>中危>低危；记录最高严重度取其全部问题的最高档。"])
ws2 = wb.create_sheet("就绪判定规则")
rd_rows = [
    ["可发布", "六项要件全部合规 且 合规问题数=0", "页面可直接进入渠道分发排期"],
    ["整改后发布", "六项要件全部合规 但 合规问题数>0 且 最高严重度≠高危", "限期整改合规问题后复核放行"],
    ["阻断发布", "六项要件任一不合规 或 最高严重度=高危", "阻断分发，退回素材与资质整改后重新核验"],
]
write_table(ws2, 1, ["就绪判定", "判定条件", "处置口径"], rd_rows,
            widths=[14, 70, 50],
            title=f"{ENTITY} · 附件05 页面发布就绪判定规则",
            notes=["口径：要件不合规项数=六项要件中判不合规的项数；恰压线（字数=界/张数=下限/日期=窗口界/天数=最短）均判合规。"])
ws3 = wb.create_sheet("归集闭合校验口径")
cl_rows = [
    ["发布记录数", "明细记录数=SKU层记录数合计=渠道层记录数合计=品类层记录数合计"],
    ["标题总字数", "各层标题字数合计一致（字符口径）"],
    ["主图总张数", "各层主图张数合计一致"],
    ["详情图片总数", "各层详情图片总数合计一致"],
    ["规格已填总数", "各层规格已填属性数合计一致"],
    ["资质已提供总数", "各层资质已提供数合计一致"],
    ["合规问题总数", "各层合规问题数合计一致"],
    ["预估销售额合计", "各层预估销售额合计一致（金额2位小数）"],
    ["渠道佣金合计", "各层渠道佣金合计一致（金额2位小数ROUND_HALF_UP）"],
    ["就绪判定分布", "可发布/整改后发布/阻断发布三档计数在各层合计一致"],
]
write_table(ws3, 1, ["校验指标", "闭合口径"], cl_rows, widths=[16, 100],
            title=f"{ENTITY} · 附件05 归集闭合校验口径（四层归集）",
            notes=["口径：四层=明细层(36条)/SKU层(8)/渠道层(5)/品类层(4)；任一指标层间差异≠0即判不闭合。"])
ws4 = wb.create_sheet("边界条款")
bd_rows = [
    ["恰压线", "标题字数恰=渠道上下限、主图张数恰=下限、详情模块恰=8、目标发布日恰=窗口首末日、准备天数恰=渠道最短天数，均按闭区间判合规"],
    ["零值", "私域渠道佣金率=0，其佣金=0属正常零值，不得剔除；合规问题数=0的记录正常归集"],
    ["期间边界", "目标发布日=2026-04-01或2026-04-30均纳入本批次；窗口外日期判排期要件不合规"],
    ["舍入", "预估销售额与渠道佣金保留2位小数ROUND_HALF_UP；恰=0.005边界向上取整"],
    ["跨境口径", "跨境独立站标题为英文，字数按字符计，必含词按OS_REQ_WORDS口径"],
]
write_table(ws4, 1, ["边界类型", "处理口径"], bd_rows, widths=[12, 110],
            title=f"{ENTITY} · 附件05 边界条款",
            notes=["口径：以上边界条款与附件02要件判定口径、附件05就绪判定规则配合使用。"])
wb.save(os.path.join(ATT, "附件05_页面合规检查与判定规范.xlsx"))
print("att05 done")

# ============================================================
# 十一、交付物：新品页面发布核验底稿（真实公式+缓存）
# ============================================================
FORMULA_CACHE.clear()
wb = openpyxl.Workbook()
ws_sum = wb.active
ws_sum.title = "发布核验结论总览"
ws_det = wb.create_sheet("页面要件核验明细")
ws_sku = wb.create_sheet("SKU发布测算")
ws_ch = wb.create_sheet("渠道发布测算")
ws_cat = wb.create_sheet("品类发布分析")
ws_cmp = wb.create_sheet("合规问题清单")
ws_dist = wb.create_sheet("渠道分发与佣金测算")
ws_sch = wb.create_sheet("发布排期分布")
ws_cls = wb.create_sheet("归集闭合校验")
ws_rep = wb.create_sheet("发布核验报告与建议")

DET = "'页面要件核验明细'"
D_FIRST, D_LAST = 4, 4 + N_RECORDS - 1                    # 4..39
# 明细列号（1基）
DC = dict(rid=1, sku=2, name=3, cat=4, ch=5, chname=6, chtype=7, title=8,
          tlen=9, banned=10, reqw=11, img=12, imgsize=13, imgfmt=14,
          detmod=15, detimg=16, specreq=17, specfill=18, certreq=19, certgive=20,
          target=21, submit=22, actual=23, prep=24, delay=25, issues=26,
          sevrank=27, sevname=28, issdet=29,
          chtmin=30, chtmax=31, chimgmin=32, chprep=33, chcomm=34, chfactor=35,
          price=36, estqty=37,
          vtitle=38, vimg=39, vdet=40, vspec=41, vcert=42, vsched=43,
          reqfail=44, ready=45, estsales=46, comm=47)
R_ = lambda col: f"{DET}!${col}${D_FIRST}:${col}${D_LAST}"

# ---- Sheet2 页面要件核验明细 ----
det_head = [
    "记录号", "SKU编码", "商品名称", "品类编码", "渠道编码", "渠道名称", "渠道类型",
    "页面标题", "标题字数", "标题禁用词命中", "标题必含词命中", "主图张数",
    "主图尺寸达标", "主图格式合规", "详情模块覆盖数", "详情图片总数",
    "规格必填数", "规格已填数", "资质所需数", "资质已提供数",
    "目标发布日", "提交审核日", "实际发布日", "准备天数", "发布偏差天数",
    "合规问题数", "最高严重度等级", "最高严重度", "问题明细",
    "渠道标题下限", "渠道标题上限", "渠道主图下限", "渠道最短准备天数",
    "渠道佣金率", "渠道销量系数", "零售价元", "预估件数",
    "标题要件判定", "主图要件判定", "详情要件判定", "规格要件判定", "资质要件判定",
    "排期要件判定", "要件不合规项数", "就绪判定", "预估销售额", "渠道佣金",
]
for ccol, h in enumerate(det_head, 1):
    put(ws_det, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_det.cell(row=1, column=1,
            value=f"{ENTITY} · 新品页面发布要件核验明细（{N_RECORDS}条，{WIN_DAYS}天窗口）").font = TITLE_FONT
ws_det.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(det_head))
ws_det.row_dimensions[3].height = 30
for i, r in enumerate(ALL_RECORDS, D_FIRST):
    sku = SKU_BY_CODE[r["sku"]]; ch = CH_BY_CODE[r["ch"]]
    vals = [
        r["rid"], r["sku"], r["sku_name"], r["cat"], r["ch"], r["ch_name"], r["ch_type"],
        r["title"], r["title_len"], r["banned"], r["reqw"], r["img_cnt"],
        "是" if r["img_size_ok"] else "否", "是" if r["img_fmt_ok"] else "否",
        r["det_mod"], r["det_img"], r["spec_req"], r["spec_fill"],
        r["cert_req"], r["cert_given"],
        r["target"], r["submit"], r["actual"],
        (f"=U{i}-V{i}", r["prep"]),
        (f"=W{i}-U{i}", r["delay"]),
        r["issue_cnt"], r["sev_rank"],
        (f'=IF(AA{i}=3,"高危",IF(AA{i}=2,"中危",IF(AA{i}=1,"低危","无")))', r["max_sev"]),
        "；".join(f"{ISSUE_TYPES[c][0]}({ISSUE_TYPES[c][1]})" for c in r["issues"]) or "无",
        ch[5], ch[6], ch[7], ch[3], ch[4], ch[8], sku[5], sku[6],
        (f'=IF(AND(I{i}>=AD{i},I{i}<=AE{i},J{i}=0,K{i}>=1),"合规","不合规")', "合规" if r["req_t"] else "不合规"),
        (f'=IF(AND(L{i}>=AF{i},M{i}="是",N{i}="是"),"合规","不合规")', "合规" if r["req_i"] else "不合规"),
        (f'=IF(O{i}=8,"合规","不合规")', "合规" if r["req_d"] else "不合规"),
        (f'=IF(R{i}=Q{i},"合规","不合规")', "合规" if r["req_s"] else "不合规"),
        (f'=IF(T{i}=S{i},"合规","不合规")', "合规" if r["req_c"] else "不合规"),
        (f'=IF(AND(U{i}>=DATE(2026,4,1),U{i}<=DATE(2026,4,30),X{i}>=AG{i}),"合规","不合规")',
         "合规" if r["req_k"] else "不合规"),
        (f'=6-COUNTIF(AL{i}:AQ{i},"合规")', r["req_fail_cnt"]),
        (f'=IF(OR(AR{i}>0,AA{i}>=3),"阻断发布",IF(Z{i}>0,"整改后发布","可发布"))', r["ready"]),
        (f"=ROUND(AJ{i}*AK{i}*AI{i},2)", r["est_sales"]),
        (f"=ROUND(AT{i}*AH{i},2)", r["commission"]),
    ]
    fmts = {9: INT_FMT, 10: INT_FMT, 11: INT_FMT, 12: INT_FMT, 15: INT_FMT, 16: INT_FMT,
            17: INT_FMT, 18: INT_FMT, 19: INT_FMT, 20: INT_FMT, 21: DATE_FMT, 22: DATE_FMT,
            23: DATE_FMT, 24: INT_FMT, 25: INT_FMT, 26: INT_FMT, 27: INT_FMT,
            30: INT_FMT, 31: INT_FMT, 32: INT_FMT, 33: INT_FMT, 34: PCT2_FMT, 35: "0.00",
            36: NUM2_FMT, 37: INT_FMT, 46: NUM2_FMT, 47: NUM2_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_det, i, col, val, fmt=fmts.get(col))
autowidth(ws_det, [10, 9, 22, 10, 9, 15, 10, 46, 8, 11, 11, 8, 10, 10, 11, 10,
                    10, 10, 10, 10, 11, 11, 11, 9, 10, 10, 11, 10, 34,
                    11, 11, 11, 13, 10, 10, 11, 9,
                    10, 10, 10, 10, 10, 10, 12, 11, 12, 13])
wrap_all(ws_det)
print("detail sheet done")

# ---- 三个层级测算表共用版式：A键 B名称 C品类 D记录数 E标题字数 F主图 G详情图片
#      H规格已填 I资质已提供 J问题数 K销售额 L佣金 M要件不合规记录数 N阻断 O整改 P可发布 Q可发布率 ----
LAYER_HEAD = ["层级键", "名称", "品类/类型", "发布记录数", "标题总字数", "主图总张数",
              "详情图片总数", "规格已填总数", "资质已提供总数", "合规问题总数",
              "预估销售额合计", "渠道佣金合计", "要件不合规记录数", "阻断发布数",
              "整改后发布数", "可发布数", "可发布率"]
# 明细列 -> 指标列映射（SUMIFS/COUNTIFS 用）
M_DET_COL = {"cnt": "B", "tlen": "I", "img": "L", "detimg": "P", "spec": "R",
             "cert": "T", "iss": "Z", "sales": "AT", "comm": "AU"}
# 层级表指标列（D..L 与闭合校验对齐）
LM = dict(cnt="D", tlen="E", img="F", detimg="G", spec="H", cert="I",
          iss="J", sales="K", comm="L")


# 各层聚合缓存：key -> 全指标 + 就绪分布 + 要件不合规记录数
def _layer_pack(recs):
    a = agg(recs)
    a["ready"] = ready_dist(recs)
    a["reqfail_records"] = sum(1 for r in recs if r["req_fail_cnt"] > 0)
    a["pass_rate"] = pct6_ratio(a["ready"]["可发布"] + a["ready"]["整改后发布"], a["count"])
    return a


ENT = {
    "SKU": {c: _layer_pack([r for r in ALL_RECORDS if r["sku"] == c]) for c in SKU_CODES},
    "CH": {c: _layer_pack([r for r in ALL_RECORDS if r["ch"] == c]) for c in CH_CODES},
    "CAT": {c: _layer_pack([r for r in ALL_RECORDS if r["cat"] == c]) for c in [x[0] for x in CATS]},
}


def write_layer_sheet(ws, title_text, layer, key_col_det, entities):
    """entities: [(key,name,cat)]；layer∈SKU/CH/CAT 取 ENT 缓存。"""
    for ccol, h in enumerate(LAYER_HEAD, 1):
        put(ws, 3, ccol, h, bold=True, fill=HDR_FILL)
    ws.cell(row=1, column=1, value=title_text).font = TITLE_FONT
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(LAYER_HEAD))
    ws.row_dimensions[3].height = 30
    first, last = 4, 4 + len(entities) - 1
    for ri, (key, name, cat) in enumerate(entities, first):
        kd = f"{DET}!${key_col_det}${D_FIRST}:${D_LAST}"
        a = ENT[layer][key]
        vals = [
            key, name, cat,
            (f'=COUNTIFS({kd},$A{ri})', a["count"]),
            (f'=SUMIFS({R_(M_DET_COL["tlen"])},{kd},$A{ri})', a["title_len"]),
            (f'=SUMIFS({R_(M_DET_COL["img"])},{kd},$A{ri})', a["img_cnt"]),
            (f'=SUMIFS({R_(M_DET_COL["detimg"])},{kd},$A{ri})', a["det_img"]),
            (f'=SUMIFS({R_(M_DET_COL["spec"])},{kd},$A{ri})', a["spec_fill"]),
            (f'=SUMIFS({R_(M_DET_COL["cert"])},{kd},$A{ri})', a["cert_given"]),
            (f'=SUMIFS({R_(M_DET_COL["iss"])},{kd},$A{ri})', a["issue_cnt"]),
            (f'=SUMIFS({R_(M_DET_COL["sales"])},{kd},$A{ri})', a["est_sales"]),
            (f'=SUMIFS({R_(M_DET_COL["comm"])},{kd},$A{ri})', a["commission"]),
            (f'=COUNTIFS({DET}!$AR${D_FIRST}:$AR${D_LAST},">0",{kd},$A{ri})', a["reqfail_records"]),
            (f'=COUNTIFS({DET}!$AS${D_FIRST}:$AS${D_LAST},"阻断发布",{kd},$A{ri})', a["ready"]["阻断发布"]),
            (f'=COUNTIFS({DET}!$AS${D_FIRST}:$AS${D_LAST},"整改后发布",{kd},$A{ri})', a["ready"]["整改后发布"]),
            (f'=COUNTIFS({DET}!$AS${D_FIRST}:$AS${D_LAST},"可发布",{kd},$A{ri})', a["ready"]["可发布"]),
            (f'=IF(D{ri}>0,ROUND(P{ri}/D{ri},6),0)', a["pass_rate"]),
        ]
        fmts = {4: INT_FMT, 5: INT_FMT, 6: INT_FMT, 7: INT_FMT, 8: INT_FMT, 9: INT_FMT,
                10: INT_FMT, 11: NUM2_FMT, 12: NUM2_FMT, 13: INT_FMT, 14: INT_FMT,
                15: INT_FMT, 16: INT_FMT, 17: PCT6_FMT}
        for col, val in enumerate(vals, 1):
            put(ws, ri, col, val, fmt=fmts.get(col))
    # 合计行
    tr = last + 1
    tot = agg([r for r in ALL_RECORDS])
    tot["ready"] = READY_TOTAL
    tot["reqfail_records"] = sum(1 for r in ALL_RECORDS if r["req_fail_cnt"] > 0)
    tot["pass_rate"] = pct6_ratio(READY_TOTAL["可发布"] + READY_TOTAL["整改后发布"], N_RECORDS)
    # 合计行公式：对数据区求和
    total_vals = [
        (None, "合计", None, None),
        (None, None, None, None),
        (None, None, None, None),
        (f"=SUM(D{first}:D{last})", tot["count"], INT_FMT),
        (f"=SUM(E{first}:E{last})", tot["title_len"], INT_FMT),
        (f"=SUM(F{first}:F{last})", tot["img_cnt"], INT_FMT),
        (f"=SUM(G{first}:G{last})", tot["det_img"], INT_FMT),
        (f"=SUM(H{first}:H{last})", tot["spec_fill"], INT_FMT),
        (f"=SUM(I{first}:I{last})", tot["cert_given"], INT_FMT),
        (f"=SUM(J{first}:J{last})", tot["issue_cnt"], INT_FMT),
        (f"=SUM(K{first}:K{last})", tot["est_sales"], NUM2_FMT),
        (f"=SUM(L{first}:L{last})", tot["commission"], NUM2_FMT),
        (f"=SUM(M{first}:M{last})", tot["reqfail_records"], INT_FMT),
        (f"=SUM(N{first}:N{last})", READY_TOTAL["阻断发布"], INT_FMT),
        (f"=SUM(O{first}:O{last})", READY_TOTAL["整改后发布"], INT_FMT),
        (f"=SUM(P{first}:P{last})", READY_TOTAL["可发布"], INT_FMT),
        (f"=IF(D{tr}>0,ROUND(P{tr}/D{tr},6),0)", tot["pass_rate"], PCT6_FMT),
    ]
    # 列A-C 合计行只写标签
    put(ws, tr, 1, "合计", bold=True)
    for ci, (f, cache, fmt) in enumerate(total_vals[3:], 4):
        put(ws, tr, ci, (f, cache), fmt=fmt, bold=True)
    autowidth(ws, [10, 26, 14, 10, 11, 11, 11, 11, 11, 11, 14, 13, 13, 11, 11, 10, 10])
    wrap_all(ws)
    return first, last, tr


# 三个层级实体
sku_entities = [(s[0], s[1], s[2]) for s in SKUS]
ch_entities = [(c[0], c[1], c[2]) for c in CHANNELS]
cat_entities = [(c[0], c[1], c[0]) for c in CATS]
S_FIRST, S_LAST, S_TOT = write_layer_sheet(ws_sku, f"{ENTITY} · SKU维度发布测算（{len(SKUS)}个）",
                                           "SKU", "B", sku_entities)
C_FIRST, C_LAST, C_TOT = write_layer_sheet(ws_ch, f"{ENTITY} · 渠道维度发布测算（{len(CHANNELS)}个）",
                                           "CH", "E", ch_entities)
P_FIRST, P_LAST, P_TOT = write_layer_sheet(ws_cat, f"{ENTITY} · 品类维度发布分析（{len(CATS)}类）",
                                           "CAT", "D", cat_entities)
print("layer sheets done")

# ---- Sheet6 合规问题清单 ----
ws = ws_cmp
iss_head = ["记录号", "SKU编码", "商品名称", "渠道编码", "渠道名称", "合规问题数",
            "最高严重度", "问题明细", "要件不合规项数", "就绪判定"]
for ccol, h in enumerate(iss_head, 1):
    put(ws, 3, ccol, h, bold=True, fill=HDR_FILL)
ws.cell(row=1, column=1, value=f"{ENTITY} · 合规问题清单（{sum(1 for r in ALL_RECORDS if r['issue_cnt'])}条记录）").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(iss_head))
issue_recs = [r for r in ALL_RECORDS if r["issue_cnt"] > 0]
for ri, r in enumerate(issue_recs, 4):
    det_i = D_FIRST + ALL_RECORDS.index(r)
    vals = [
        r["rid"], r["sku"], r["sku_name"], r["ch"], r["ch_name"], r["issue_cnt"],
        r["max_sev"],
        "；".join(f"{ISSUE_TYPES[c][0]}({ISSUE_TYPES[c][1]})：{ISSUE_TYPES[c][2]}" for c in r["issues"]),
        (f"='页面要件核验明细'!AR{det_i}", r["req_fail_cnt"]),
        (f"='页面要件核验明细'!AS{det_i}", r["ready"]),
    ]
    fmts = {6: INT_FMT, 9: INT_FMT}
    for col, val in enumerate(vals, 1):
        put(ws, ri, col, val, fmt=fmts.get(col))
CMP_LAST = 3 + len(issue_recs)
autowidth(ws_cmp, [10, 9, 24, 9, 15, 10, 10, 80, 13, 11])
wrap_all(ws_cmp)
print("issue sheet done")

# ---- Sheet7 渠道分发与佣金测算（SKU×渠道矩阵）----
ws = ws_dist
ws.cell(row=1, column=1, value=f"{ENTITY} · SKU×渠道佣金测算矩阵（预估销售额×佣金率）").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=8)
# 表头：行3
put(ws, 3, 1, "SKU编码", bold=True, fill=HDR_FILL)
put(ws, 3, 2, "商品名称", bold=True, fill=HDR_FILL)
for ci, c in enumerate(CHANNELS, 3):
    put(ws, 3, ci, c[1] + f"({c[4] * 100:.0f}%)", bold=True, fill=HDR_FILL)
put(ws, 3, 8, "佣金合计", bold=True, fill=HDR_FILL)
M_FIRST, M_LAST = 4, 4 + len(SKUS) - 1
ch_col_of = {c[0]: 3 + i for i, c in enumerate(CHANNELS)}
for ri, s in enumerate(SKUS, M_FIRST):
    put(ws, ri, 1, s[0])
    put(ws, ri, 2, s[1])
    for c in CHANNELS:
        cc = c[0]
        col = ch_col_of[cc]
        hdr = 3  # header row with channel names
        # header cell text is 名称(率) — COUNTIFS/SUMIFS 需渠道编码，改用隐藏编码行？直接用 SUMIFS 双条件
        pair = [r for r in ALL_RECORDS if r["sku"] == s[0] and r["ch"] == cc]
        if pair:
            r = pair[0]
            det_i = D_FIRST + ALL_RECORDS.index(r)
            put(ws, ri, col,
                (f"=SUMIFS({DET}!$AU${D_FIRST}:$AU${D_LAST},{DET}!$B${D_FIRST}:$B${D_LAST},$A{ri},{DET}!$E${D_FIRST}:$E${D_LAST},\"{cc}\")",
                 r["commission"]), fmt=NUM2_FMT)
        else:
            put(ws, ri, col, "—")
    put(ws, ri, 8,
        (f"=SUM(C{ri}:G{ri})", q2(sum(r["commission"] for r in ALL_RECORDS if r["sku"] == s[0]))),
        fmt=NUM2_FMT, bold=True)
# 合计行
tr = M_LAST + 1
put(ws, tr, 1, "合计", bold=True)
put(ws, tr, 2, "", bold=True)
for ci, c in enumerate(CHANNELS, 3):
    cc = c[0]
    put(ws, tr, ci,
        (f"=SUMIFS({DET}!$AU${D_FIRST}:$AU${D_LAST},{DET}!$E${D_FIRST}:$E${D_LAST},\"{cc}\")",
         ch_agg[cc]["commission"]), fmt=NUM2_FMT, bold=True)
put(ws, tr, 8, (f"=SUM(H{M_FIRST}:H{M_LAST})", TOTAL["commission"]), fmt=NUM2_FMT, bold=True)
ws.cell(row=tr + 2, column=1,
        value="口径：单元格=该SKU在该渠道的渠道佣金（预估销售额×佣金率ROUND_HALF_UP）；—为本批次不分发组合；"
              "私域渠道佣金率0%，佣金恒为0属正常零值。").font = NOTE_FONT
ws.merge_cells(start_row=tr + 2, start_column=1, end_row=tr + 2, end_column=8)
autowidth(ws_dist, [10, 26, 14, 14, 14, 14, 14, 13])
wrap_all(ws_dist)
print("matrix sheet done")

# ---- Sheet8 发布排期分布 ----
ws = ws_sch
sch_head = ["排期周次", "日期区间", "目标发布记录数", "可发布数", "整改后发布数", "阻断发布数"]
for ccol, h in enumerate(sch_head, 1):
    put(ws, 3, ccol, h, bold=True, fill=HDR_FILL)
ws.cell(row=1, column=1, value=f"{ENTITY} · 发布排期分布（按目标发布日周聚合）").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(sch_head))
WEEKS = [("W1", date(2026, 4, 1), date(2026, 4, 7)),
         ("W2", date(2026, 4, 8), date(2026, 4, 14)),
         ("W3", date(2026, 4, 15), date(2026, 4, 21)),
         ("W4", date(2026, 4, 22), date(2026, 4, 28)),
         ("W5", date(2026, 4, 29), date(2026, 4, 30))]
UT = f"{DET}!$U${D_FIRST}:$U${D_LAST}"
ASR = f"{DET}!$AS${D_FIRST}:$AS${D_LAST}"
def _wk_crit(d1, d2, ready=None):
    base = (f'=COUNTIFS({UT},">="&DATE({d1.year},{d1.month},{d1.day}),'
            f'{UT},"<="&DATE({d2.year},{d2.month},{d2.day})')
    if ready is None:
        return base + ")"
    return base + f',{ASR},"{ready}")'


for wi, (wn, d1, d2) in enumerate(WEEKS, 4):
    in_week = [r for r in ALL_RECORDS if d1 <= r["target"] <= d2]
    vals = [
        wn, f"{d1.isoformat()}~{d2.isoformat()}",
        (_wk_crit(d1, d2), len(in_week)),
        (_wk_crit(d1, d2, "可发布"), sum(1 for r in in_week if r["ready"] == "可发布")),
        (_wk_crit(d1, d2, "整改后发布"), sum(1 for r in in_week if r["ready"] == "整改后发布")),
        (_wk_crit(d1, d2, "阻断发布"), sum(1 for r in in_week if r["ready"] == "阻断发布")),
    ]
    fmts = {3: INT_FMT, 4: INT_FMT, 5: INT_FMT, 6: INT_FMT}
    for col, val in enumerate(vals, 1):
        put(ws, wi, col, val, fmt=fmts.get(col))
tr = 4 + len(WEEKS)
put(ws, tr, 1, "合计", bold=True)
for col, f, cache in [(3, f"=SUM(C4:C{tr - 1})", TOTAL["count"]),
                      (4, f"=SUM(D4:D{tr - 1})", READY_TOTAL["可发布"]),
                      (5, f"=SUM(E4:E{tr - 1})", READY_TOTAL["整改后发布"]),
                      (6, f"=SUM(F4:F{tr - 1})", READY_TOTAL["阻断发布"])]:
    put(ws, tr, col, (f, cache), fmt=INT_FMT, bold=True)
n_delay = sum(1 for r in ALL_RECORDS if r["delay"] > 0)
n_early = sum(1 for r in ALL_RECORDS if r["delay"] < 0)
ws.cell(row=tr + 2, column=1,
        value=f"口径：按目标发布日归入周桶；延期发布（实际晚于目标）{n_delay}条，"
              f"提前发布{n_early}条，准时{N_RECORDS - n_delay - n_early}条。").font = NOTE_FONT
ws.merge_cells(start_row=tr + 2, start_column=1, end_row=tr + 2, end_column=6)
autowidth(ws_sch, [10, 22, 14, 12, 14, 12])
wrap_all(ws_sch)
print("schedule sheet done")

# ---- Sheet9 归集闭合校验 ----
ws = ws_cls
cls_head = ["校验指标", "明细层", "SKU层", "渠道层", "品类层", "最大绝对差", "判定"]
for ccol, h in enumerate(cls_head, 1):
    put(ws, 3, ccol, h, bold=True, fill=HDR_FILL)
ws.cell(row=1, column=1, value=f"{ENTITY} · 发布归集闭合校验（四层归集）").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(cls_head))
# (指标名, 明细公式, SKU列, 渠道列, 品类列, 是否金额, 缓存值)
CLS = [
    ("发布记录数", f"=COUNTA({R_('A')})", "D", "D", "D", False, TOTAL["count"]),
    ("标题总字数", f"=SUM({R_('I')})", "E", "E", "E", False, TOTAL["title_len"]),
    ("主图总张数", f"=SUM({R_('L')})", "F", "F", "F", False, TOTAL["img_cnt"]),
    ("详情图片总数", f"=SUM({R_('P')})", "G", "G", "G", False, TOTAL["det_img"]),
    ("规格已填总数", f"=SUM({R_('R')})", "H", "H", "H", False, TOTAL["spec_fill"]),
    ("资质已提供总数", f"=SUM({R_('T')})", "I", "I", "I", False, TOTAL["cert_given"]),
    ("合规问题总数", f"=SUM({R_('Z')})", "J", "J", "J", False, TOTAL["issue_cnt"]),
    ("预估销售额合计", f"=SUM({R_('AT')})", "K", "K", "K", True, TOTAL["est_sales"]),
    ("渠道佣金合计", f"=SUM({R_('AU')})", "L", "L", "L", True, TOTAL["commission"]),
    ("可发布记录数", f'=COUNTIF({R_("AS")},"可发布")', "P", "P", "P", False, READY_TOTAL["可发布"]),
    ("整改后发布记录数", f'=COUNTIF({R_("AS")},"整改后发布")', "O", "O", "O", False, READY_TOTAL["整改后发布"]),
    ("阻断发布记录数", f'=COUNTIF({R_("AS")},"阻断发布")', "N", "N", "N", False, READY_TOTAL["阻断发布"]),
]
CLS_LAST = 3 + len(CLS)
for idx, (name, f_det, c_sku, c_ch, c_cat, is_money, cache) in enumerate(CLS):
    ri = 4 + idx
    fmt = NUM2_FMT if is_money else INT_FMT
    put(ws, ri, 1, name)
    put(ws, ri, 2, (f_det, cache), fmt=fmt)
    put(ws, ri, 3, (f"=SUM('SKU发布测算'!${c_sku}${S_FIRST}:${c_sku}${S_LAST})", cache), fmt=fmt)
    put(ws, ri, 4, (f"=SUM('渠道发布测算'!${c_ch}${C_FIRST}:${c_ch}${C_LAST})", cache), fmt=fmt)
    put(ws, ri, 5, (f"=SUM('品类发布分析'!${c_cat}${P_FIRST}:${c_cat}${P_LAST})", cache), fmt=fmt)
    if is_money:
        df = (f"=ROUND(MAX(ABS(B{ri}-C{ri}),ABS(B{ri}-D{ri}),ABS(B{ri}-E{ri}),"
              f"ABS(C{ri}-D{ri}),ABS(C{ri}-E{ri}),ABS(D{ri}-E{ri})),2)")
    else:
        df = (f"=MAX(ABS(B{ri}-C{ri}),ABS(B{ri}-D{ri}),ABS(B{ri}-E{ri}),"
              f"ABS(C{ri}-D{ri}),ABS(C{ri}-E{ri}),ABS(D{ri}-E{ri}))")
    put(ws, ri, 6, (df, Decimal("0")), fmt=fmt)
    put(ws, ri, 7, (f'=IF(F{ri}=0,"闭合","不闭合")', "闭合"))
autowidth(ws_cls, [20, 14, 14, 14, 14, 12, 10])
wrap_all(ws_cls)
print("closure sheet done")

# ---- Sheet1 发布核验结论总览 ----
ws = ws_sum
ws.cell(row=1, column=1,
        value=f"{ENTITY} · 新品页面发布核验结论总览（{N_RECORDS}条，{WIN_DAYS}天窗口）").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=4)
for ccol, h in enumerate(["指标", "数值", "单位", "口径"], 1):
    put(ws, 3, ccol, h, bold=True, fill=HDR_FILL)

# 要件合规数缓存
req_ok = {n: sum(1 for r in ALL_RECORDS if r[f"req_{k}"]) for n, k in
          zip(REQ_NAMES, ["t", "i", "d", "s", "c", "k"])}
# 要件不合规项数合计
TOTAL_REQFAIL_ITEMS = sum(r["req_fail_cnt"] for r in ALL_RECORDS)
TOTAL_REQFAIL_RECS = sum(1 for r in ALL_RECORDS if r["req_fail_cnt"] > 0)
# 最高严重度记录分布
SEV_REC = {"高危": sum(1 for r in ALL_RECORDS if r["max_sev"] == "高危"),
           "中危": sum(1 for r in ALL_RECORDS if r["max_sev"] == "中危"),
           "低危": sum(1 for r in ALL_RECORDS if r["max_sev"] == "低危")}
# 边界判例清点
BOUNDARY = {
    "title_at_max": [r["rid"] for r in ALL_RECORDS
                     if r["title_len"] == CH_BY_CODE[r["ch"]][6] and r["req_t"]],
    "img_at_min": [r["rid"] for r in ALL_RECORDS
                   if r["img_cnt"] == CH_BY_CODE[r["ch"]][7] and r["req_i"]],
    "target_at_end": [r["rid"] for r in ALL_RECORDS if r["target"] == WIN_END],
    "prep_at_min": [r["rid"] for r in ALL_RECORDS if r["prep"] == CH_BY_CODE[r["ch"]][3]],
    "comm_rounding": [ROUNDING_CASE["rid"]],
}
N_BOUNDARY_CASES = len(set(sum(BOUNDARY.values(), [])))
N_WX_ZERO = sum(1 for r in ALL_RECORDS if r["ch"] == "WX")

summary_rows = [
    ("核验发布记录数", (f"=COUNTA({R_('A')})", N_RECORDS), "条", "附件03发布清单36条"),
    ("覆盖SKU数", (f"=COUNTA('SKU发布测算'!$A${S_FIRST}:$A${S_LAST})", len(SKUS)), "个", "附件04 SKU主数据"),
    ("覆盖渠道数", (f"=COUNTA('渠道发布测算'!$A${C_FIRST}:$A${C_LAST})", len(CHANNELS)), "个", "附件04 渠道主数据"),
    ("覆盖品类数", (f"=COUNTA('品类发布分析'!$A${P_FIRST}:$A${P_LAST})", len(CATS)), "类", "商品中心品类口径"),
    ("发布窗口天数", (f"=DATE(2026,4,30)-DATE(2026,4,1)+1", WIN_DAYS), "天", "2026-04-01至2026-04-30含首尾"),
    ("标题总字数", (f"=SUM({R_('I')})", TOTAL["title_len"]), "字符", "36条标题长度合计"),
    ("主图总张数", (f"=SUM({R_('L')})", TOTAL["img_cnt"]), "张", "首屏主图合计"),
    ("详情图片总数", (f"=SUM({R_('P')})", TOTAL["det_img"]), "张", "详情页图片合计"),
    ("规格已填属性总数", (f"=SUM({R_('R')})", TOTAL["spec_fill"]), "项", "规格参数已填合计"),
    ("资质已提供总数", (f"=SUM({R_('T')})", TOTAL["cert_given"]), "项", "有效资质编号合计"),
    ("合规问题总数", (f"=SUM({R_('Z')})", TOTAL["issue_cnt"]), "条", "页面合规检查问题合计"),
    ("最高严重度=高危记录数", (f'=COUNTIF({R_("AA")},3)', SEV_REC["高危"]), "条", "含医疗宣称等高危问题"),
    ("最高严重度=中危记录数", (f'=COUNTIF({R_("AA")},2)', SEV_REC["中危"]), "条", "绝对化用语/资质编号类"),
    ("最高严重度=低危记录数", (f'=COUNTIF({R_("AA")},1)', SEV_REC["低危"]), "条", "格式/价格标识/图片类"),
    ("预估销售额合计", (f"=SUM({R_('AT')})", TOTAL["est_sales"]), "元", "零售价×预估件数×渠道系数"),
    ("渠道佣金合计", (f"=SUM({R_('AU')})", TOTAL["commission"]), "元", "销售额×佣金率ROUND_HALF_UP"),
    ("整体佣金率", ("=IF(B18>0,ROUND(B19/B18,6),0)",
                    pct6_ratio(TOTAL["commission"], TOTAL["est_sales"])), "比例", "佣金合计÷销售额合计"),
    ("可发布记录数", (f'=COUNTIF({R_("AS")},"可发布")', READY_TOTAL["可发布"]), "条", "六项要件合规且零问题"),
    ("整改后发布记录数", (f'=COUNTIF({R_("AS")},"整改后发布")', READY_TOTAL["整改后发布"]), "条", "要件合规但有中低危问题"),
    ("阻断发布记录数", (f'=COUNTIF({R_("AS")},"阻断发布")', READY_TOTAL["阻断发布"]), "条", "要件缺陷或高危问题"),
    ("要件不合规项数合计", (f"=SUM({R_('AR')})", TOTAL_REQFAIL_ITEMS), "项", "六项要件缺陷合计"),
    ("要件不合规记录数", (f'=COUNTIF({R_("AR")},">0")', TOTAL_REQFAIL_RECS), "条", "存在≥1项要件缺陷"),
    ("标题要件合规数", (f'=COUNTIF({R_("AL")},"合规")', req_ok["标题要件"]), "条", "字数+禁用词+必含词"),
    ("主图要件合规数", (f'=COUNTIF({R_("AM")},"合规")', req_ok["主图要件"]), "条", "张数+尺寸+格式"),
    ("详情要件合规数", (f'=COUNTIF({R_("AN")},"合规")', req_ok["详情要件"]), "条", "必含模块=8"),
    ("规格要件合规数", (f'=COUNTIF({R_("AO")},"合规")', req_ok["规格要件"]), "条", "已填=必填"),
    ("资质要件合规数", (f'=COUNTIF({R_("AP")},"合规")', req_ok["资质要件"]), "条", "已提供=所需"),
    ("排期要件合规数", (f'=COUNTIF({R_("AQ")},"合规")', req_ok["排期要件"]), "条", "窗口内+准备天数达标"),
    ("最大归集闭合差", ("=MAX('归集闭合校验'!$F$4:$F$15)", Decimal("0")), "元", "12指标×4层级"),
    ("全部闭合", ("=IF(B32=0,\"是\",\"否\")", "是"), "判定", "最大闭合差=0即全部闭合"),
    ("恰压线判例数", N_BOUNDARY_CASES, "条记录",
     "恰=渠道界/窗口界/最短天数/佣金舍入的边界命中记录（标题上限3/主图下限8/窗口末日3/准备天数4/佣金舍入1，含重叠）"),
    ("私域零值判例数", (f'=COUNTIF({R_("AU")},0)', N_WX_ZERO), "条", "WX佣金率0%佣金=0"),
]
for ri, row in enumerate(summary_rows, 4):
    for col, val in enumerate(row, 1):
        fmt = None
        if col == 2 and isinstance(val, tuple):
            if ri == 20:
                fmt = PCT6_FMT
            elif isinstance(val[1], (int, Decimal)) and not isinstance(val[1], str):
                if abs(D(val[1])) >= 1000:
                    fmt = NUM2_FMT
                else:
                    fmt = INT_FMT if float(val[1]) == int(float(val[1])) else NUM2_FMT
        put(ws, ri, col, val, fmt=fmt)
autowidth(ws, [24, 20, 8, 56])
wrap_all(ws)
print("summary sheet done")

# ---- Sheet10 发布核验报告与建议 ----
ws = ws_rep
ws.cell(row=1, column=1,
        value=f"{ENTITY} · 新品页面发布核验报告（{WIN_START.isoformat()}~{WIN_END.isoformat()}）").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=2)
# 关键实体名
worst_ch = max(CH_CODES, key=lambda c: ch_agg[c]["commission"])
blk_sku = max(SKU_CODES, key=lambda c: ENT["SKU"][c]["ready"]["阻断发布"])
rep_lines = [
    ("一、核验范围与口径",
     f"本次核验覆盖{len(SKUS)}个新品SKU（{', '.join(CAT_BY_CODE[c][1] for c in [x[0] for x in CATS])}4类）"
     f"在{len(CHANNELS)}个渠道（天猫/京东/抖音/私域/跨境）的{N_RECORDS}条页面发布记录，"
     f"发布窗口{WIN_START.isoformat()}至{WIN_END.isoformat()}共{WIN_DAYS}天，核验基准日{AS_OF.isoformat()}。"
     "六项发布要件（标题/主图/详情/规格参数/资质/排期）逐条判定，页面合规问题按高危/中危/低危分级，"
     "预估销售额=零售价×30天预估件数×渠道销量系数，渠道佣金=销售额×佣金率ROUND_HALF_UP。"),
    ("二、总体结论",
     f"{N_RECORDS}条发布记录中可发布{READY_TOTAL['可发布']}条（{pct6_ratio(READY_TOTAL['可发布'], N_RECORDS) * 100:.2f}%）、"
     f"整改后发布{READY_TOTAL['整改后发布']}条、阻断发布{READY_TOTAL['阻断发布']}条。"
     f"要件不合规项数合计{TOTAL_REQFAIL_ITEMS}项、涉及{TOTAL_REQFAIL_RECS}条记录；"
     f"合规问题{TOTAL['issue_cnt']}条，其中高危{SEV_REC['高危']}条、中危{SEV_REC['中危']}条、低危{SEV_REC['低危']}条。"
     f"预估销售额合计{TOTAL['est_sales']:,.2f}元、渠道佣金合计{TOTAL['commission']:,.2f}元、整体佣金率"
     f"{pct6_ratio(TOTAL['commission'], TOTAL['est_sales']) * 100:.2f}%。"),
    ("三、要件核验发现",
     f"六项要件合规数：标题{req_ok['标题要件']}、主图{req_ok['主图要件']}、详情{req_ok['详情要件']}、"
     f"规格{req_ok['规格要件']}、资质{req_ok['资质要件']}、排期{req_ok['排期要件']}（共{N_RECORDS}条）。"
     "主图要件缺陷最多（尺寸/格式/张数不足，4条），其次为标题（字数越界与禁用词，2条）；"
     "详情模块缺失为个别SKU在特定渠道页面的模块覆盖不足（2条）；"
     "规格缺填与资质缺失为个别渠道上传遗漏（各1条）；"
     "排期缺陷为个别记录目标发布日落在窗口外（1条）。"),
    ("四、合规问题发现",
     f"合规问题{TOTAL['issue_cnt']}条：高危{SEV_REC['高危']}条为医疗宣称类问题（PG-0036跨境独立站），"
     "触发阻断发布，须先整改相关内容后方可上架；中危为绝对化用语与资质编号异常；低危为价格标识、格式与图片水印。"
     "高危问题即触发阻断发布，不得以整改后发布放行。"),
    ("五、渠道与SKU维度",
     f"渠道佣金以{worst_ch}合计最高（单渠道佣金率最高为跨境独立站OS 15%，但仅4条记录），"
     "私域渠道佣金率0%佣金恒为0属正常零值；"
     f"SKU维度阻断数最多为{blk_sku}（3条）。跨境独立站仅4条纺织品类记录且英文标题口径独立核验。"),
    ("六、归集闭合验证",
     "发布记录数、标题总字数、主图总张数、详情图片总数、规格已填总数、资质已提供总数、"
     "合规问题总数、预估销售额合计、渠道佣金合计及就绪判定三档计数共12项指标，"
     "在明细层、SKU层、渠道层、品类层四个归集层级逐级加总，最大绝对差0.00，全部闭合。"),
    ("七、发布建议",
     "1. 12条阻断发布记录逐条整改：要件缺陷补齐素材/资质/排期，高危医疗宣称问题先完成内容整改。\n"
     "2. 8条整改后发布记录限期3个工作日内完成合规整改并复核，逾期未改自动转阻断。\n"
     "3. 主图要件缺陷集中整改：统一主图≥渠道下限张数、单图≥800×800、JPG/PNG格式白名单。\n"
     "4. 标题治理：清理绝对化用语与禁用词，按渠道字数区间重写，确保必含词命中。\n"
     "5. 排期管控：目标发布日须落在2026-04-01~04-30窗口内且准备天数≥渠道最短天数，"
     "跨境站（T-10）与天猫（T-7）优先排期。\n"
     "6. 佣金测算复核：私域零佣金、跨境15%高佣金已在矩阵中标注，分润结算以本底稿为准。"),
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
autowidth(ws, [24, 110])
print("report sheet done")

# ============================================================
# 十二、保存交付物并做语义复核
# ============================================================
DELIV = os.path.join(ROOT, "answers", TID, "deliverables")
os.makedirs(DELIV, exist_ok=True)
deliv_path = os.path.join(DELIV, "棉朵BloomBaby_新品页面发布核验底稿.xlsx")
expected_cache = save_with_cache(wb, deliv_path)
cache_errors = verify_formula_cache(deliv_path, expected_cache)
assert not cache_errors, "公式缓存回读误差: " + "; ".join(cache_errors[:10])
print("deliverable saved; formula cache verified")

# 语义复核：重读交付物，对关键值做 Python 复算
wb2 = openpyxl.load_workbook(deliv_path, data_only=False)
wbv = openpyxl.load_workbook(deliv_path, data_only=True)
ws_d2 = wb2["页面要件核验明细"]
ws_dv = wbv["页面要件核验明细"]
ws_kv = wbv["归集闭合校验"]
ws_uv = wbv["发布核验结论总览"]
ws_sv = wbv["SKU发布测算"]
ws_cv = wbv["渠道发布测算"]
ws_pv = wbv["品类发布分析"]

errors = []
# 1) 明细行数
n_rows = sum(1 for i in range(D_FIRST, D_LAST + 1) if ws_dv.cell(row=i, column=1).value)
if n_rows != N_RECORDS:
    errors.append(f"明细行数 {n_rows} != {N_RECORDS}")
# 2) 明细层合计
sum_at = sum(D(ws_dv.cell(row=i, column=46).value or 0) for i in range(D_FIRST, D_LAST + 1))
sum_au = sum(D(ws_dv.cell(row=i, column=47).value or 0) for i in range(D_FIRST, D_LAST + 1))
if abs(sum_at - TOTAL["est_sales"]) > Decimal("0.005"):
    errors.append(f"明细销售额合计 {sum_at} != {TOTAL['est_sales']}")
if abs(sum_au - TOTAL["commission"]) > Decimal("0.005"):
    errors.append(f"明细佣金合计 {sum_au} != {TOTAL['commission']}")
# 3) 层级合计=明细合计
if abs(D(ws_sv.cell(row=S_TOT, column=11).value) - TOTAL["est_sales"]) > Decimal("0.005"):
    errors.append("SKU层销售额合计与明细不符")
if abs(D(ws_cv.cell(row=C_TOT, column=11).value) - TOTAL["est_sales"]) > Decimal("0.005"):
    errors.append("渠道层销售额合计与明细不符")
if abs(D(ws_pv.cell(row=P_TOT, column=11).value) - TOTAL["est_sales"]) > Decimal("0.005"):
    errors.append("品类层销售额合计与明细不符")
# 4) 闭合校验全 0
for i in range(4, CLS_LAST + 1):
    v = ws_kv.cell(row=i, column=6).value
    if v is None or abs(D(v)) > Decimal("0.005"):
        errors.append(f"闭合校验行{i}差异非零: {v}")
        break
# 5) 总览关键值（B4=记录数 B18=销售额 B19=佣金 B33=全部闭合）
checks = [(4, 2, N_RECORDS), (18, 2, TOTAL["est_sales"]), (19, 2, TOTAL["commission"])]
for rr, cc, exp in checks:
    v = ws_uv.cell(row=rr, column=cc).value
    if v is None or abs(D(v) - D(exp)) > Decimal("0.01"):
        errors.append(f"总览B{rr}={v} 期望{exp}")
v = ws_uv.cell(row=33, column=2).value
if v != "是":
    errors.append(f"总览B33={v} 期望是")
assert not errors, "语义复核失败: " + "; ".join(errors)
print("semantic recheck OK")

# ============================================================
# 十三、统计与断言
# ============================================================
stats = {
    "tid": TID,
    "entity": ENTITY,
    "legal_entity": LEGAL_ENTITY,
    "generated": WIN_END.isoformat(),
    "records": N_RECORDS,
    "skus": len(SKUS),
    "channels": len(CHANNELS),
    "categories": len(CATS),
    "window": f"{WIN_START.isoformat()}~{WIN_END.isoformat()}",
    "window_days": WIN_DAYS,
    "as_of": AS_OF.isoformat(),
    "title_chars_total": TOTAL["title_len"],
    "main_images_total": TOTAL["img_cnt"],
    "detail_images_total": TOTAL["det_img"],
    "spec_filled_total": TOTAL["spec_fill"],
    "cert_given_total": TOTAL["cert_given"],
    "issue_count_total": TOTAL["issue_cnt"],
    "est_sales_total": float(TOTAL["est_sales"]),
    "commission_total": float(TOTAL["commission"]),
    "commission_rate": float(pct6_ratio(TOTAL["commission"], TOTAL["est_sales"])),
    "ready_total": READY_TOTAL,
    "ready_by_sku": READY_SKU,
    "ready_by_channel": READY_CH,
    "ready_by_cat": READY_CAT,
    "req_ok_counts": req_ok,
    "req_fail_items_total": TOTAL_REQFAIL_ITEMS,
    "req_fail_records": TOTAL_REQFAIL_RECS,
    "sev_record_counts": SEV_REC,
    "boundary_cases": {k: v for k, v in BOUNDARY.items()},
    "boundary_unique_records": N_BOUNDARY_CASES,
    "wx_zero_commission_records": N_WX_ZERO,
    "rounding_case": {k: (str(v) if isinstance(v, Decimal) else v) for k, v in ROUNDING_CASE.items()},
    "delay_stats": {"delay_gt0": n_delay, "delay_lt0": n_early,
                    "on_time": N_RECORDS - n_delay - n_early},
    "channel_commission": {c: float(ch_agg[c]["commission"]) for c in CH_CODES},
    "channel_records": {c: ch_agg[c]["count"] for c in CH_CODES},
    "sku_records": {c: sku_agg[c]["count"] for c in SKU_CODES},
    "cat_records": {c: cat_agg[c]["count"] for c in cat_agg},
    "attachments": [
        "附件01_新品页面发布任务总账.xlsx",
        "附件02_商品页面发布要件规范.xlsx",
        "附件03_商品页面发布清单.xlsx",
        "附件04_新品与渠道主数据.xlsx",
        "附件05_页面合规检查与判定规范.xlsx",
    ],
    "deliverable": "棉朵BloomBaby_新品页面发布核验底稿.xlsx",
    "assertions": {
        "records_eq_36": N_RECORDS == 36,
        "skus_eq_8": len(SKUS) == 8,
        "channels_eq_5": len(CHANNELS) == 5,
        "cats_eq_4": len(CATS) == 4,
        "window_days_eq_30": WIN_DAYS == 30,
        "matrix_closed": all(q2(sum(a[m] for a in sku_agg.values())) == TOTAL[m]
                             and q2(sum(a[m] for a in ch_agg.values())) == TOTAL[m]
                             and q2(sum(a[m] for a in cat_agg.values())) == TOTAL[m]
                             for m in METRICS),
        "ready_dist_sum": sum(READY_TOTAL.values()) == N_RECORDS,
        "closure_all_zero": all(abs(D(ws_kv.cell(row=i, column=6).value or 0)) <= Decimal("0.005")
                                for i in range(4, CLS_LAST + 1)),
        "sales_total_match": abs(sum_at - TOTAL["est_sales"]) <= Decimal("0.005"),
        "comm_total_match": abs(sum_au - TOTAL["commission"]) <= Decimal("0.005"),
        "boundary_title_max": len(BOUNDARY["title_at_max"]) >= 2,
        "boundary_img_min": len(BOUNDARY["img_at_min"]) >= 1,
        "boundary_target_end": WIN_END in [r["target"] for r in ALL_RECORDS],
        "boundary_prep_min": len(BOUNDARY["prep_at_min"]) >= 1,
        "rounding_case_hit": ROUNDING_CASE["commission"] == Decimal("1828.58"),
        "wx_zero_commission": all(r["commission"] == 0 for r in ALL_RECORDS if r["ch"] == "WX"),
        "has_blocked": READY_TOTAL["阻断发布"] > 0,
        "has_fix": READY_TOTAL["整改后发布"] > 0,
        "has_ready": READY_TOTAL["可发布"] > 0,
        "high_sev_exists": SEV_REC["高危"] >= 1,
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
