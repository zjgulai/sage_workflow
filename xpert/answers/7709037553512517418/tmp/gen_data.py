#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037553512517418 搜索与站内流量运营工作流 > 优化商品搜索标题（P2，meta_hit=false）
场景：棉朵BloomBaby 天猫旗舰店 96 个在售商品 SKU 的搜索标题优化专项，
      覆盖标题字符数/核心词前置区/品牌词规范校验、敏感词与违禁词检查、
      品牌变体识别、流量词搜索量加权覆盖、合规词平衡、P0-P3 分级优化建议、
      优化前后搜索曝光→点击→成交→GMV 测算与勾稽闭合。
产出：attachments/ 5 份 xlsx + deliverables/ 1 份含真实 Excel 公式与 OOXML 缓存值的 xlsx + tmp/stats.json
"""
import itertools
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

TID = "7709037553512517418"
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
TMP = HERE
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ENTITY = "棉朵BloomBaby"
LEGAL_ENTITY = "棉朵（上海）母婴科技有限公司"
STORE_NAME = "棉朵BloomBaby天猫旗舰店"
DATA_DATE = date(2026, 3, 10)      # 搜索标题台账数据基准日
EXEC_START = date(2026, 3, 11)
EXEC_END = date(2026, 3, 20)
REVIEW_DATE = date(2026, 3, 25)
LAUNCH_DATE = date(2026, 4, 1)
REPORT_DATE = date(2026, 3, 12)

TITLE_MAX = 60        # 标题字符上限（LEN口径：中英文/数字/标点/空格均计1）
CORE_POS = 15         # 核心词前置区：核心词首次出现位置≤15判前置
MIN_LEN_P2 = 30       # 标题字符数<30判承载不足（P2）
HIT_P1 = 2            # 目标词命中数≤2判覆盖严重不足（P1）
HIT_P2 = 4            # 目标词命中数≤4判长尾覆盖不足（P2）
COMP_MIN = 2          # 合规词命中数<2判合规-流量失衡（P2）
CTR = 0.08            # 搜索曝光→商品点击率
CVR = 0.05            # 商品点击→成交转化率
BRAND = "棉朵BloomBaby"

# ============================================================
# 一、样式、公式缓存与通用写表工具（与既有答案包同构）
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


def pct6_percent(a, b):
    return f"{q6(D(a) * D(100) / D(b)):.6f}%"


def excel_serial(d):
    return (d - date(1899, 12, 30)).days


def excel_round(x, n):
    """Excel ROUND 语义：四舍五入（远离零），用于公式缓存预计算；归一化 -0.0。"""
    v = float(Decimal(repr(float(x))).quantize(Decimal("1." + "0" * n), rounding=ROUND_HALF_UP))
    return 0.0 if v == 0 else v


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
            continue  # 空串缓存在 OOXML 中回读为 None，视为一致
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
# 二、品类、关键词池、词典与判定常量
# ============================================================
# 品类：code, 名称, 核心词, 属性词×3, 长尾词×4, 品类客单价(元)
CATS = [
    ("DIAPER", "纸尿裤与湿巾", "纸尿裤", ["NB码", "超薄透气", "拉拉裤"],
     ["新生儿纸尿裤", "纸尿裤NB码", "超薄纸尿裤透气", "婴儿拉拉裤"], 128.00),
    ("FEED", "喂养用品", "奶瓶", ["硅胶奶瓶", "防胀气", "新生儿"],
     ["奶瓶消毒", "奶瓶配件", "防胱气奶瓶", "新生儿奶瓶"], 169.00),
    ("CARE", "婴童洗护", "婴儿洗发水", ["温和无硅油", "泡沫绵密", "二合一"],
     ["婴儿洗发水温和", "婴儿沐浴露二合一", "新生儿洗发水", "洗发水无硅油"], 95.00),
    ("SLEEP", "寝居用品", "婴儿床品", ["纯棉亲肤", "可机洗", "大尺寸"],
     ["婴儿床品四件套", "纯棉安抚巾", "婴儿睡袋分腿", "床围防撞"], 218.00),
    ("TRAVEL", "出行用品", "婴儿推车", ["轻便折叠", "高景观", "可坐可躺"],
     ["婴儿推车高景观", "轻便婴儿推车", "汽车安全座椅", "婴儿背带腰凳"], 286.00),
    ("APPAREL", "棉品服饰", "婴儿连体衣", ["全棉A类", "宝宝款", "一键拉链"],
     ["新生儿连体衣", "婴儿连体衣全棉", "宝宝哈衣", "婴儿套装"], 142.00),
    ("TOY", "益智玩具", "婴儿玩具", ["早教", "无电池", "手眼协调"],
     ["早教益智玩具", "婴儿布书", "形状认知玩具", "婴儿摇铃"], 116.00),
    ("MATER", "孕产用品", "孕妇装", ["有机棉", "哺乳", "产后"],
     ["孕妇睡衣", "哺乳内衣", "产后修复带", "孕妇托腹裤"], 178.00),
]
CAT_BY_CODE = {c[0]: c for c in CATS}
CAT_NAMES = [c[1] for c in CATS]
N_CAT = len(CATS)
N_PER_CAT = 12
N_SKU = N_CAT * N_PER_CAT          # 96
assert N_SKU == 96

# 词类型基准搜索量（30日，次）：核心词/属性词/长尾词
VOL_BASE = [90000, 32000, 26000, 20000, 15000, 12000, 10000, 8000]
TERM_TYPES = ["核心词"] + ["属性词"] * 3 + ["长尾词"] * 4


def term_volume(ci, ti):
    """确定性生成词搜索量：基准×品类系数×词位扰动，范围约0.8万-10万。"""
    return int(VOL_BASE[ti] * (1 + ((ci * 3 + ti * 5) % 7) * 0.04))


# 每品类 8 个关键词：index0=核心词，1-3=属性词，4-7=长尾词
KEYWORDS = []   # (term, cat_code, term_type, volume)
for ci, cat in enumerate(CATS):
    pool = [cat[2]] + cat[3] + cat[4]
    assert len(pool) == 8
    for ti, t in enumerate(pool):
        KEYWORDS.append((t, cat[0], TERM_TYPES[ti], term_volume(ci, ti)))
ALL_TERMS = [k[0] for k in KEYWORDS]
assert len(set(ALL_TERMS)) == len(ALL_TERMS) == 64, "关键词文本必须全库唯一"
KW_BY_CAT = {}
for k in KEYWORDS:
    KW_BY_CAT.setdefault(k[1], []).append(k)
assert all(len(v) == 8 for v in KW_BY_CAT.values())

# 合规词库（店铺级，5个）：品牌信任与类目安全属性词
COMP_WORDS = ["官方旗舰", "母婴正品", "无添加", "A类标准", "食品级安全"]
COMP_ORDER = ["官方旗舰", "母婴正品", "无添加", "A类标准", "食品级安全"]

# 敏感词词典（12）：绝对化用语7 + 促销诱导5
SENS_WORDS = ["全网最低", "销量第一", "行业第一", "国家级", "顶级", "独家专利", "100%纯棉",
              "清仓甩卖", "免费领", "秒杀", "限时疯抢", "全网疯抢", "买就送"]
SENS_TYPE = {w: ("敏感-绝对化用语" if i < 7 else "敏感-促销诱导") for i, w in enumerate(SENS_WORDS)}
# 违禁词词典（14）：医疗功效9 + 竞品词5
BAN_WORDS = ["治疗", "根治", "特效", "疗效", "医用级", "治愈", "婴儿湿疹", "无刺激", "防过敏",
             "米乐熊", "可萌宝", "安可贝", "喜眠宝", "贝安可"]
BAN_TYPE = {w: ("违禁-医疗功效" if i < 9 else "违禁-竞品词") for i, w in enumerate(BAN_WORDS)}
MED_WORDS = BAN_WORDS[:9]
RIVAL_WORDS = BAN_WORDS[9:]
# 品牌词规范：正确写法 + 禁用变体4
BRAND_VARIANTS = ["棉多BloomBaby", "棉朵bloom baby", "BB棉朵", "棉朵母婴旗舰"]
DICT_ALL = SENS_WORDS + BAN_WORDS + BRAND_VARIANTS + COMP_WORDS
# 词典内部不得互相包含（避免一次命中被重复计数）
for i, w in enumerate(DICT_ALL):
    for j, u in enumerate(DICT_ALL):
        if i != j:
            assert w not in u or u == w, (w, u)

PRIORITY_NAMES = ["P0-必须修改", "P1-建议优化", "P2-可选优化", "P3-维持现状"]
PRIORITY_RULES = [
    "P0-必须修改：违禁词命中≥1 或 标题超60字符 或 核心词未命中",
    "P1-建议优化：敏感词命中≥1 或 品牌词缺失/变体 或 核心词未前置(位置>15) 或 目标词命中数≤2",
    "P2-可选优化：目标词命中数3-4 或 标题<30字符 或 合规词命中<2",
    "P3-维持现状：命中数=5且无P0/P1/P2触发项",
]

# ============================================================
# 三、SKU 生成：目标词指派 + 当前标题构造 + 指标复算
# ============================================================
def hit(needle, hay):
    """Excel SEARCH 语义：不区分大小写的子串匹配。"""
    return needle.lower() in hay.lower()


def pos(needle, hay):
    """Excel SEARCH 位置语义：1-based，未命中返回 None。"""
    i = hay.lower().find(needle.lower())
    return i + 1 if i >= 0 else None


def title_metrics(title, core, targets):
    """与交付物公式同口径的 Python 复算。"""
    m = {}
    m["len"] = len(title)
    m["over"] = m["len"] > TITLE_MAX
    m["brand"] = hit(BRAND, title)
    m["var"] = [w for w in BRAND_VARIANTS if hit(w, title)]
    m["cpos"] = pos(core, title)
    m["cfront"] = m["cpos"] is not None and m["cpos"] <= CORE_POS
    m["sens"] = [(w, SENS_TYPE[w]) for w in SENS_WORDS if hit(w, title)]
    m["ban"] = [(w, BAN_TYPE[w]) for w in BAN_WORDS if hit(w, title)]
    m["comp"] = [w for w in COMP_WORDS if hit(w, title)]
    m["cov"] = [t for t in targets if hit(t, title)]
    return m


def priority_of(m):
    """与交付物 AF/AG 列嵌套 IF 同口径。"""
    if m["ban"] or m["over"] or m["cpos"] is None:
        return PRIORITY_NAMES[0]
    if m["sens"] or not m["brand"] or m["var"] or not m["cfront"] or len(m["cov"]) <= HIT_P1:
        return PRIORITY_NAMES[1]
    if len(m["cov"]) <= HIT_P2 or m["len"] < MIN_LEN_P2 or len(m["comp"]) < COMP_MIN:
        return PRIORITY_NAMES[2]
    return PRIORITY_NAMES[3]


def overlap_len(a, b):
    m = min(len(a), len(b))
    for k in range(m, 0, -1):
        if a[-k:] == b[:k]:
            return k
    return 0


def superstring_merge(terms):
    """贪心最短公共超串（近似）：覆盖全部词，供优化标题与优质现标题使用。"""
    uniq = [t for t in dict.fromkeys(terms) if t]
    keep = [t for t in uniq if not any(t != u and t in u for u in uniq)]
    s = ""
    pool = keep[:]
    while True:
        pool = [t for t in pool if t not in s]
        if not pool:
            break
        if not s:
            s = max(pool, key=len)
            pool.remove(s)
            continue
        best, bk, bl = None, -1, -1
        for t in pool:
            ov = overlap_len(s, t)
            if ov > bk or (ov == bk and len(t) > bl):
                best, bk, bl = t, ov, len(t)
        s = s + best[bk:]
        pool.remove(best)
    for t in terms:
        assert t in s, (t, s)
    return s


# ---- SKU 主数据与目标词指派 ----
def assign_targets(ci, j):
    """每 SKU 目标词=核心词 + 按确定性轮换从品类剩余7词中取4个。"""
    pool = [CATS[ci][2]] + CATS[ci][3] + CATS[ci][4]     # index0=核心词
    picks = sorted({(j + 2 * k) % 7 + 1 for k in range(4)})
    return [pool[0]] + [pool[i] for i in picks]


# ---- 当前标题构造 ----
PREFIXES4 = ["母婴正品", "宝宝用品", "官方正品", "婴童用品", "母婴店铺"]
FILLER_PHRASES = ["母婴用品", "宝宝日用品", "家用百搭", "实用好物", "送礼佳品",
                  "婴童用品", "母婴店铺", "宝宝必备", "家居百搭", "新生儿用品"]
FILLER_SINGLES = ["款", "装", "礼", "盒", "季", "版"]
FILLER_POOL = FILLER_PHRASES + FILLER_SINGLES


def filler_ok(w, targets):
    """填充词不得引入目标词覆盖、敏感/违禁/品牌变体/合规词命中。"""
    for t in targets:
        if t in w:
            return False
    for d in DICT_ALL:
        if d in w:
            return False
    return True


def metrics_with_title(title, core, targets):
    return title_metrics(title, core, targets)


def assemble(cfg):
    """cfg: dict(brand, prefix, core, embed, injects, comps, filler)"""
    parts = []
    if cfg.get("brand") == "correct":
        parts.append(BRAND)
    elif cfg.get("brand") == "variant":
        parts.append(cfg["variant_word"])
    if cfg.get("core"):
        parts.append(cfg.get("prefix", ""))
        parts.append(cfg["core"])
    parts.append(cfg.get("embed", ""))
    parts.extend(cfg.get("injects", []))
    parts.extend(cfg.get("comps", []))
    parts.append(cfg.get("filler", ""))
    return "".join(p for p in parts if p)


def fit_filler(base, target_len, rng, targets):
    """子集和精确凑长：返回 base+filler 或 None。"""
    need = target_len - len(base)
    if need < 0:
        return None
    pool = [w for w in FILLER_POOL if filler_ok(w, targets)]
    rng.shuffle(pool)
    dp = {0: []}
    for w in pool:
        for ssum, lst in list(dp.items()):
            ns = ssum + len(w)
            if ns <= need and ns not in dp:
                dp[ns] = lst + [w]
    if need not in dp:
        return None
    return base + "".join(dp[need])


BOUNDARY = {(0, 0): "b_len60", (1, 0): "b_len61", (2, 0): "b_pos15", (3, 0): "b_pos16",
            (4, 0): "b_hits2", (5, 0): "b_hits3", (6, 0): "b_comp2", (7, 0): "b_opt60"}
PROFILE_BAG = (["p0_med"] * 5 + ["p0_comp"] * 3 + ["p0_long"] * 2 + ["p0_nocore"] * 1
               + ["p1_sens"] * 9 + ["p1_nobrand"] * 6 + ["p1_variant"] * 4
               + ["p1_notfront"] * 7 + ["p1_lowcov"] * 6
               + ["p2_mid"] * 13 + ["p2_lowcomp"] * 10
               + ["p3_clean"] * 22)
assert len(PROFILE_BAG) == 88


def accept_profile(prof, m):
    p = priority_of(m)
    if prof == "p0_med":
        return p == PRIORITY_NAMES[0] and len(m["ban"]) == 1 and m["ban"][0][1] == "违禁-医疗功效"
    if prof == "p0_comp":
        return p == PRIORITY_NAMES[0] and len(m["ban"]) == 1 and m["ban"][0][1] == "违禁-竞品词"
    if prof == "p0_long":
        return p == PRIORITY_NAMES[0] and m["over"] and not m["ban"]
    if prof == "p0_nocore":
        return p == PRIORITY_NAMES[0] and m["cpos"] is None
    if prof == "p1_sens":
        return p == PRIORITY_NAMES[1] and len(m["sens"]) >= 1
    if prof == "p1_nobrand":
        return p == PRIORITY_NAMES[1] and not m["brand"] and not m["var"]
    if prof == "p1_variant":
        return p == PRIORITY_NAMES[1] and len(m["var"]) >= 1
    if prof == "p1_notfront":
        return p == PRIORITY_NAMES[1] and m["cpos"] is not None and m["cpos"] > CORE_POS
    if prof == "p1_lowcov":
        return p == PRIORITY_NAMES[1] and len(m["cov"]) <= HIT_P1
    if prof == "p2_mid":
        return p == PRIORITY_NAMES[2] and HIT_P1 < len(m["cov"]) <= HIT_P2
    if prof == "p2_lowcomp":
        return p == PRIORITY_NAMES[2] and len(m["cov"]) == 5 and len(m["comp"]) < COMP_MIN
    if prof == "p3_clean":
        return p == PRIORITY_NAMES[3]
    if prof == "b_len60":
        return m["len"] == TITLE_MAX and p == PRIORITY_NAMES[3]
    if prof == "b_len61":
        return m["len"] == TITLE_MAX + 1 and p == PRIORITY_NAMES[0]
    if prof == "b_pos15":
        return m["cpos"] == CORE_POS and p == PRIORITY_NAMES[3]
    if prof == "b_pos16":
        return m["cpos"] == CORE_POS + 1 and p == PRIORITY_NAMES[1]
    if prof == "b_hits2":
        return len(m["cov"]) == HIT_P1 and p == PRIORITY_NAMES[1]
    if prof == "b_hits3":
        return len(m["cov"]) == HIT_P1 + 1 and p == PRIORITY_NAMES[2]
    if prof == "b_comp2":
        return len(m["cov"]) == 5 and len(m["comp"]) == COMP_MIN and p == PRIORITY_NAMES[3]
    if prof == "b_opt60":
        return p == PRIORITY_NAMES[3]
    raise ValueError(prof)


def sample_cfg(rng, sku, prof):
    """按画像采样当前标题构造参数（不含 filler 精确凑长）。"""
    # ---- 品牌词 ----
    if prof == "p1_nobrand":
        brand = None
    elif prof == "p1_variant":
        brand = "variant"
    elif prof in ("p0_med", "p0_comp", "p0_long", "p0_nocore", "p1_sens", "p1_notfront",
                  "p1_lowcov", "p2_mid", "p2_lowcomp", "p3_clean") or prof.startswith("b_"):
        brand = "correct" if rng.random() < 0.9 else ("variant" if rng.random() < 0.6 else None)
    else:
        brand = "correct"
    # ---- 核心词与前缀 ----
    prefix, core = "", sku["core"]
    if prof == "p0_nocore":
        core = None
    elif prof == "p1_notfront" or prof == "b_pos16":
        prefix = rng.choice(PREFIXES4)
    elif prof == "b_pos15":
        prefix = "新生儿"          # 3字符 → 核心词位置=11+3+1=15 恰压线前置
    # ---- 关键词嵌入 ----
    embed = ""
    if prof == "p0_nocore":
        nc = [t for t in sku["targets"] if t != sku["core"] and sku["core"] not in t]
        embed = superstring_merge(nc) if nc else ""
    elif prof in ("p1_lowcov", "b_hits2", "b_hits3", "p2_mid"):
        kmap = {"p1_lowcov": rng.randint(1, 2), "b_hits2": 2, "b_hits3": rng.randint(2, 3),
                "p2_mid": rng.randint(2, 4)}
        k = min(kmap[prof], 5)
        subset = rng.sample(sku["targets"], k)
        embed = "".join(subset)
    else:
        embed = superstring_merge(sku["targets"])
    # ---- 注入词 ----
    injects = []
    if prof == "p0_med":
        injects = [rng.choice(MED_WORDS)]
    elif prof == "p0_comp":
        injects = [rng.choice(RIVAL_WORDS)]
    elif prof == "p1_sens":
        injects = rng.sample(SENS_WORDS, rng.randint(1, 2))
    # ---- 合规词 ----
    if prof == "p2_lowcomp":
        comps = rng.sample(COMP_ORDER, rng.randint(0, 1))
    elif prof in ("p3_clean", "b_len60", "b_pos15", "b_comp2", "b_opt60"):
        comps = rng.sample(COMP_ORDER, 2 if prof != "p3_clean" else rng.choice([2, 3]))
    else:
        comps = rng.sample(COMP_ORDER, rng.randint(0, 2))
    cfg = dict(brand=brand, variant_word=(rng.choice(BRAND_VARIANTS) if brand == "variant" else None),
               prefix=prefix, core=core, embed=embed, injects=injects, comps=comps, filler="")
    return cfg


def gen_current_title(rng, sku, prof):
    """生成当前标题；返回 (title, metrics, cfg)。"""
    for _ in range(600):
        cfg = sample_cfg(rng, sku, prof)
        base = assemble(cfg)
        if prof in ("p0_long", "b_len61"):
            target = rng.randint(62, 72) if prof == "p0_long" else TITLE_MAX + 1
            # 凑长失败则换构造重试
            title = None
            for _try in range(80):
                title = fit_filler(base, target, rng, sku["targets"])
                if title is not None:
                    break
            if title is None:
                continue
        elif prof == "b_len60":
            title = None
            for _try in range(80):
                title = fit_filler(base, TITLE_MAX, rng, sku["targets"])
                if title is not None:
                    break
            if title is None:
                continue
        else:
            # 普通画像：可选追加 0-2 个填充词增加自然度
            cfg2 = dict(cfg)
            if rng.random() < 0.35:
                fw = [w for w in FILLER_POOL if filler_ok(w, sku["targets"])]
                if fw:
                    cfg2["filler"] = "".join(rng.sample(fw, min(len(fw), rng.randint(1, 2))))
            title = assemble(cfg2)
        m = title_metrics(title, sku["core"], sku["targets"])
        if accept_profile(prof, m):
            return title, m, cfg
    raise RuntimeError(f"无法为 {sku['sku_id']} 画像 {prof} 生成标题")


# ---- 优化标题构造 ----
def build_opt_title(sku, want_len60=False):
    """优化标题=品牌词+核心词+目标词最短公共超串+合规词（≤60字符，全约束通过）。"""
    rest = [t for t in sku["targets"] if t != sku["core"]]
    bodies = []
    for order in (rest, sorted(rest, key=len, reverse=True), sorted(rest, key=len), rest[::-1]):
        bodies.append(superstring_merge(order))
    candidates = []
    for body in dict.fromkeys(bodies):
        base = BRAND + sku["core"] + body
        for k in range(COMP_MIN, len(COMP_ORDER) + 1):
            for combo in itertools.combinations(COMP_ORDER, k):
                opt = base + "".join(combo)
                if len(opt) <= TITLE_MAX:
                    candidates.append((opt, combo))
    valid = []
    for opt, combo in candidates:
        m = title_metrics(opt, sku["core"], sku["targets"])
        if (m["len"] <= TITLE_MAX and m["brand"] and not m["var"]
                and m["cpos"] is not None and m["cpos"] <= CORE_POS
                and not m["sens"] and not m["ban"] and len(m["cov"]) == 5 and len(m["comp"]) >= COMP_MIN):
            valid.append((opt, combo, m))
    assert valid, f"{sku['sku_id']} 无可行优化标题"
    if want_len60:
        exact = [v for v in valid if v[0] and len(v[0]) == TITLE_MAX]
        if exact:
            return exact[0][0], exact[0][2]
    # 选择：合规词最多，其次字符最长（信息密度高）
    valid.sort(key=lambda v: (-len(v[1]), -len(v[0])))
    return valid[0][0], valid[0][2]


SPECS_POOL = ["新生儿", "婴儿", "宝宝", "加大码", "超薄", "透气", "夏季", "套装", "NB码", "拉拉裤", "礼盒", "大包装"]
UNITS_POOL = ["装", "盒", "提", "件", "包"]

# ---- 执行生成 ----
rng = random.Random(7709037553512517418)
profile_bag = list(PROFILE_BAG)
random.Random(7709037553512517419).shuffle(profile_bag)
assert len(profile_bag) == 88

skus = []
prof_count = Counter()
for ci, cat in enumerate(CATS):
    code, cname, core = cat[0], cat[1], cat[2]
    for j in range(N_PER_CAT):
        seq = ci * N_PER_CAT + j
        sku_id = f"MD-{code}-{j + 1:03d}"
        sku_ctx = {"sku_id": sku_id, "core": core, "targets": assign_targets(ci, j)}
        kw_map = {k[0]: k for k in KEYWORDS if k[1] == code}
        tgt_detail = [(t, kw_map[t][2], kw_map[t][3]) for t in sku_ctx["targets"]]
        if (ci, j) in BOUNDARY:
            prof = BOUNDARY[(ci, j)]
        else:
            prof = profile_bag.pop()
        prof_count[prof] += 1
        title, m, cfg = gen_current_title(rng, sku_ctx, prof)
        opt_title, om = build_opt_title(sku_ctx, want_len60=(prof == "b_opt60"))
        spec = SPECS_POOL[(seq + ci) % len(SPECS_POOL)]
        unit = UNITS_POOL[(seq * 2 + ci) % len(UNITS_POOL)]
        pname = f"{core}{spec}{unit}"
        skus.append(dict(
            seq=seq, sku_id=sku_id, ci=ci, j=j, cat_code=code, cat_name=cname, core=core,
            cat_price=cat[5],
            targets=sku_ctx["targets"], tgt_detail=tgt_detail, pname=pname,
            brand_tier=["自有品牌", "战略合作品牌", "品牌引进"][(j + ci) % 3],
            price_band=["低价带", "主流带", "高价带"][j % 3],
            status="在售", list_date=date(2025, 9, 1) + timedelta(days=(j * 11 + ci * 37) % 200),
            evidence=f"MDM/{code}/{j + 1:03d}",
            profile=prof, title=title, metrics=m, opt_title=opt_title, opt_metrics=om,
        ))
assert len(skus) == N_SKU == 96
assert not profile_bag

# ============================================================
# 四、曝光测算模型：词搜索量 ÷ 该词目标SKU数 × 覆盖标记，逐级聚合
# ============================================================
# 构建 SKU×目标词 映射明细（480行）
mapping_rows = []   # dict per row
term_target_count = Counter()
for sku in skus:
    for (t, ty, vol) in sku["tgt_detail"]:
        term_target_count[t] += 1
for sku in skus:
    for (t, ty, vol) in sku["tgt_detail"]:
        k = term_target_count[t]
        g = 1 if t in sku["metrics"]["cov"] else 0
        h = 1 if t in sku["opt_metrics"]["cov"] else 0
        mapping_rows.append(dict(
            sku_id=sku["sku_id"], term=t, ttype=ty, vol=vol, k=k,
            g=g, h=h, w_before=vol * g, w_after=vol * h,
            exp_before=vol / k * g, exp_after=vol / k * h,
        ))
N_MAP = len(mapping_rows)
assert N_MAP == N_SKU * 5 == 480
N_KW = len(ALL_TERMS)

# 每SKU 测算指标（镜像交付物公式）
for sku in skus:
    rows = [r for r in mapping_rows if r["sku_id"] == sku["sku_id"]]
    sku["target_vol"] = sum(r["vol"] for r in rows)
    sku["cov_vol_before"] = sum(r["w_before"] for r in rows)
    sku["cov_vol_after"] = sum(r["w_after"] for r in rows)
    sku["cov_cnt_before"] = sum(r["g"] for r in rows)
    sku["cov_cnt_after"] = sum(r["h"] for r in rows)
    sku["rate_before"] = pct6_ratio(sku["cov_vol_before"], sku["target_vol"])
    sku["rate_after"] = pct6_ratio(sku["cov_vol_after"], sku["target_vol"])
    sku["exp_before"] = sum(r["exp_before"] for r in rows)
    sku["exp_after"] = sum(r["exp_after"] for r in rows)
    sku["click_before"] = sku["exp_before"] * CTR
    sku["click_after"] = sku["exp_after"] * CTR
    sku["conv_before"] = sku["click_before"] * CVR
    sku["conv_after"] = sku["click_after"] * CVR
    price = CAT_BY_CODE[sku["cat_code"]][5]
    sku["gmv_before"] = sku["conv_before"] * price
    sku["gmv_after"] = sku["conv_after"] * price
    sku["gmv_uplift"] = sku["gmv_after"] - sku["gmv_before"]

# 优先级（当前标题口径）
for sku in skus:
    sku["priority"] = priority_of(sku["metrics"])
    sku["opt_pass"] = (sku["opt_metrics"]["len"] <= TITLE_MAX and sku["opt_metrics"]["brand"]
                       and not sku["opt_metrics"]["var"] and not sku["opt_metrics"]["sens"]
                       and not sku["opt_metrics"]["ban"] and sku["opt_metrics"]["cfront"]
                       and len(sku["opt_metrics"]["cov"]) == 5 and len(sku["opt_metrics"]["comp"]) >= COMP_MIN)
    # 优化动作文本
    acts = []
    m = sku["metrics"]
    for w, _t in m["ban"]:
        acts.append(f"删除违禁词「{w}」")
    for w, _t in m["sens"]:
        acts.append(f"替换敏感词「{w}」为客观描述")
    if m["over"]:
        acts.append(f"精简至{TITLE_MAX}字符内（当前{m['len']}）")
    if not m["brand"]:
        acts.append("补品牌词「棉朵BloomBaby」前置")
    elif m["var"]:
        acts.append("品牌词统一为「棉朵BloomBaby」规范写法")
    if m["cpos"] is None:
        acts.append(f"补核心词「{sku['core']}」前置")
    elif not m["cfront"]:
        acts.append(f"核心词「{sku['core']}」前置至前{CORE_POS}字符")
    miss = [t for t in sku["targets"] if t not in m["cov"]]
    if miss:
        acts.append("补目标词：" + "、".join(miss[:3]) + ("等" if len(miss) > 3 else ""))
    if len(m["comp"]) < COMP_MIN:
        acts.append("补合规词（官方旗舰/母婴正品等）")
    if not acts:
        acts.append("标准化改写，关键词布局已达标，补合规词密度")
    sku["action"] = "；".join(acts)

# ============================================================
# 五、断言：规模、分布、闭合、优化后全通过
# ============================================================
pri_dist = Counter(s["priority"] for s in skus)
assert pri_dist == {"P0-必须修改": 12, "P1-建议优化": 34, "P2-可选优化": 24, "P3-维持现状": 26}, dict(pri_dist)
assert all(s["opt_pass"] for s in skus), [s["sku_id"] for s in skus if not s["opt_pass"]]
assert all(s["opt_metrics"]["cov"] == s["targets"] or set(s["targets"]) <= set(s["opt_metrics"]["cov"]) for s in skus)
assert all(len(s["opt_metrics"]["cov"]) == 5 for s in skus)
assert all(s["opt_metrics"]["cpos"] is not None and s["opt_metrics"]["cpos"] <= CORE_POS for s in skus)
# 恰压线判例存在性
lens = [s["metrics"]["len"] for s in skus]
assert TITLE_MAX in lens and TITLE_MAX + 1 in lens
cposes = [s["metrics"]["cpos"] for s in skus if s["metrics"]["cpos"] is not None]
assert CORE_POS in cposes and CORE_POS + 1 in cposes
cov_counts = Counter(len(s["metrics"]["cov"]) for s in skus)
assert 2 in cov_counts and 3 in cov_counts
comp_counts = Counter(len(s["metrics"]["comp"]) for s in skus)
assert COMP_MIN in comp_counts
# 测算闭合（Python 侧先验）：曝光→点击→成交→GMV 逐级勾稽差≈0
TOT = lambda k: sum(s[k] for s in skus)  # noqa: E731
tot_exp_b, tot_exp_a = TOT("exp_before"), TOT("exp_after")
tot_clk_b, tot_clk_a = TOT("click_before"), TOT("click_after")
tot_cnv_b, tot_cnv_a = TOT("conv_before"), TOT("conv_after")
tot_gmv_b, tot_gmv_a = TOT("gmv_before"), TOT("gmv_after")
tot_gmv_up = TOT("gmv_uplift")
assert abs(tot_clk_b - tot_exp_b * CTR) < 1e-6
assert abs(tot_clk_a - tot_exp_a * CTR) < 1e-6
assert abs(tot_cnv_b - tot_clk_b * CVR) < 1e-6
assert abs(tot_cnv_a - tot_clk_a * CVR) < 1e-6
for cat in CATS:
    rows = [s for s in skus if s["cat_code"] == cat[0]]
    p = cat[5]
    gb = sum(s["gmv_before"] for s in rows)
    cb = sum(s["conv_before"] for s in rows)
    assert abs(gb - cb * p) < 1e-4, cat[0]
    ga = sum(s["gmv_after"] for s in rows)
    ca = sum(s["conv_after"] for s in rows)
    assert abs(ga - ca * p) < 1e-4, cat[0]
# 全店加权覆盖率
all_wb = sum(r["w_before"] for r in mapping_rows)
all_wa = sum(r["w_after"] for r in mapping_rows)
all_vol = sum(r["vol"] for r in mapping_rows)
assert all_wa == all_vol                      # 优化后覆盖率=100%
RATE_BEFORE = pct6_ratio(all_wb, all_vol)
RATE_AFTER = 1.0
# 边界判例清单（供报告引用）
boundary_cases = [
    ("标题字符恰=60判达标", next(s["sku_id"] for s in skus if s["profile"] == "b_len60")),
    ("标题字符恰=61判超限", next(s["sku_id"] for s in skus if s["profile"] == "b_len61")),
    ("核心词位置恰=15判前置", next(s["sku_id"] for s in skus if s["profile"] == "b_pos15")),
    ("核心词位置恰=16判未前置", next(s["sku_id"] for s in skus if s["profile"] == "b_pos16")),
    ("目标词命中恰=2判P1", next(s["sku_id"] for s in skus if s["profile"] == "b_hits2")),
    ("目标词命中恰=3判P2", next(s["sku_id"] for s in skus if s["profile"] == "b_hits3")),
    ("合规词命中恰=2判P3下限", next(s["sku_id"] for s in skus if s["profile"] == "b_comp2")),
]
opt60_sku = next((s for s in skus if s["profile"] == "b_opt60"), None)
if opt60_sku and len(opt60_sku["opt_title"]) == TITLE_MAX:
    boundary_cases.append(("优化标题字符恰=60", opt60_sku["sku_id"]))
print("SKU generation done:", dict(pri_dist))
print("boundary:", boundary_cases)
print("totals: exp_b=%.2f exp_a=%.2f clk_b=%.2f clk_a=%.2f cnv_b=%.2f cnv_a=%.2f gmv_b=%.2f gmv_a=%.2f up=%.2f"
      % (tot_exp_b, tot_exp_a, tot_clk_b, tot_clk_a, tot_cnv_b, tot_cnv_a, tot_gmv_b, tot_gmv_a, tot_gmv_up))

# ============================================================
# 六、附件01 搜索标题优化任务总账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "店铺与任务概况"
store_rows = [
    ["店铺名称", STORE_NAME, "所属公司", LEGAL_ENTITY],
    ["品牌", ENTITY, "平台", "天猫旗舰店"],
    ["数据基准日", DATA_DATE, "方案编制基准日", REPORT_DATE],
    ["优化执行期", f"{EXEC_START.isoformat()}至{EXEC_END.isoformat()}", "复查日", REVIEW_DATE],
    ["全量上线日", LAUNCH_DATE, "在售商品池规模", f"{N_SKU}个SKU（8品类）"],
    ["任务范围", "在售商品搜索标题合规检查、关键词布局核验、流量词覆盖测算与分级优化", "负责人", "搜索与站内流量运营组"],
]
write_table(ws, 1, ["项目", "内容", "项目", "内容"], store_rows,
            fmts={2: DATE_FMT, 4: DATE_FMT}, widths=[18, 46, 18, 46],
            title=f"{ENTITY} · 附件01 搜索标题优化任务总账（店铺与任务概况）",
            notes=["口径：本附件只提供店铺基本面、任务范围与批次节点；标题判定规则见附件02，商品台账见附件03，关键词词典见附件04/05。"])
ws2 = wb.create_sheet("筹备批次节点")
node_rows = [
    ["立项", date(2026, 2, 20), "搜索运营组", "标题优化专项立项，圈定在售商品池"],
    ["台账归集", date(2026, 2, 26), "商品运营组", "96个SKU当前搜索标题台账冻结"],
    ["词典培训", date(2026, 3, 2), "合规组", "敏感词/违禁词词典与判定口径培训"],
    ["首批优化", date(2026, 3, 13), "搜索运营组", "P0/P1优先SKU标题改写上线"],
    ["复查验收", REVIEW_DATE, "合规组", "首批标题合规复查与词典命中复核"],
    ["全量上线", LAUNCH_DATE, "搜索运营组", "P2/P3 SKU标准化改写全量上线"],
]
write_table(ws2, 1, ["节点", "日期", "责任角色", "说明"], node_rows,
            fmts={2: DATE_FMT}, widths=[16, 12, 16, 60],
            title=f"{ENTITY} · 附件01 筹备批次节点")
ws3 = wb.create_sheet("商品池概览")
pool_rows = []
for c in CATS:
    sub = [s for s in skus if s["cat_code"] == c[0]]
    pool_rows.append([c[1], len(sub), c[2], c[5],
                      min(s["metrics"]["len"] for s in sub), max(s["metrics"]["len"] for s in sub)])
write_table(ws3, 1, ["品类", "SKU数", "品类核心词", "品类客单价(元)", "标题字符最小值", "标题字符最大值"],
            pool_rows, fmts={2: INT_FMT, 4: NUM2_FMT, 5: INT_FMT, 6: INT_FMT},
            widths=[16, 10, 14, 14, 14, 14],
            title=f"{ENTITY} · 附件01 在售商品池品类概览（{N_SKU}个SKU，8个品类）",
            notes=["口径：以上为SKU池属性计数（输入事实）；字符数为当前标题LEN口径实测值，不代表优化结论；合规判定按附件02规则执行。"],
            bold_last=True)
wb.save(os.path.join(ATT, "附件01_搜索标题优化任务总账.xlsx"))
print("att01 done")

# ============================================================
# 七、附件02 搜索标题规范与判定口径
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "标题字符与布局规则"
rule_rows = [
    ["C1", "字符上限", f"标题总字符数≤{TITLE_MAX}（Excel LEN口径：中英文/数字/标点/空格均计1字符）；恰={TITLE_MAX}判达标，>上限判超限", "超限→P0"],
    ["C2", "核心词前置", f"品类核心词首次出现位置≤{CORE_POS}判前置；>15或未命中判未前置/未命中", "未前置→P1；未命中→P0"],
    ["C3", "品牌词规范", f"品牌词须为「{BRAND}」规范写法；缺失判品牌缺失，错写/变体判品牌变体", "缺失/变体→P1"],
    ["C4", "低字符下限", f"标题字符数<{MIN_LEN_P2}判承载不足（卖点与关键词承载不充分）", "→P2"],
    ["C5", "匹配口径", "关键词命中=不区分大小写的子串匹配（Excel SEARCH语义）；品牌词大小写不敏感、空格敏感", "—"],
]
write_table(ws, 1, ["编号", "规则项", "规则内容", "判定影响"], rule_rows,
            widths=[8, 16, 90, 22],
            title=f"{ENTITY} · 附件02 标题字符与布局规则",
            notes=[f"恰压线口径：字符恰={TITLE_MAX}达标、恰={TITLE_MAX + 1}超限；核心词位置恰={CORE_POS}前置、恰={CORE_POS + 1}未前置。"])
ws2 = wb.create_sheet("关键词布局规则")
kw_rows = [
    ["K1", "目标词构成", "每SKU目标词=品类核心词1个+按轮换规则从品类剩余7词中取4个（属性词/长尾词），固定5词", "覆盖率分母=5词搜索量合计"],
    ["K2", "轮换规则", "品类内SKU按序号j=0..11，取非核心词池下标{(j+2k)%7+1 | k=0..3}对应4词；核心词必含", "见附件04指派规则"],
    ["K3", "流量词加权", "覆盖率=命中目标词30日搜索量合计÷全部目标词搜索量合计，保留6位小数", "加权口径"],
    ["K4", "长尾布局", "长尾词建议置于标题中后段，核心词前置；属性词穿插覆盖", "布局建议"],
    ["K5", "词库规模", f"{len(KEYWORDS)}个关键词（8品类×8词：核心1+属性3+长尾4），文本全库唯一", "—"],
]
write_table(ws2, 1, ["编号", "规则项", "规则内容", "说明"], kw_rows,
            widths=[8, 16, 90, 26],
            title=f"{ENTITY} · 附件02 关键词布局规则")
ws3 = wb.create_sheet("合规词与流量词")
cw_rows = [[w, "合规词", "品牌信任/类目安全属性词，建议每标题覆盖≥2个"] for w in COMP_WORDS]
write_table(ws3, 1, ["词", "词类", "说明"], cw_rows,
            widths=[16, 10, 60],
            title=f"{ENTITY} · 附件02 合规词库（{len(COMP_WORDS)}个店铺级合规词）",
            notes=["合规词为店铺级统一词库，不属于品类关键词池；命中数<2判合规-流量失衡（P2）。"])
ws4 = wb.create_sheet("敏感词违禁词处置")
sd_rows = [
    ["敏感-绝对化用语", "、".join(SENS_WORDS[:7]), "极限词/绝对化宣称，须删除或替换为客观描述", "命中→P1"],
    ["敏感-促销诱导", "、".join(SENS_WORDS[7:]), "活动诱导用语，非活动期禁用、活动期需资质", "命中→P1"],
    ["违禁-医疗功效", "、".join(BAN_WORDS[:9]), "医疗功效/疾病暗示宣称，绝对禁止", "命中→P0"],
    ["违禁-竞品词", "、".join(BAN_WORDS[9:]), "竞品品牌词，绝对禁止", "命中→P0"],
    ["品牌词变体", "、".join(BRAND_VARIANTS), "品牌词错误写法，须统一为规范写法", "命中→P1"],
]
write_table(ws4, 1, ["词典类别", "词表", "处置要求", "优先级影响"], sd_rows,
            widths=[18, 60, 40, 14],
            title=f"{ENTITY} · 附件02 敏感词/违禁词/品牌变体处置口径")
ws5 = wb.create_sheet("优化优先级判定")
pri_rows = [[n, r] for n, r in zip(PRIORITY_NAMES, PRIORITY_RULES)]
write_table(ws5, 1, ["优先级", "判定规则（自上而下首个命中生效）"], pri_rows,
            widths=[18, 110],
            title=f"{ENTITY} · 附件02 优化优先级判定规则（P0>P1>P2>P3）",
            notes=["判定基于当前标题：违禁词/超限/核心未命中→P0；敏感/品牌缺失变体/未前置/命中≤2→P1；命中3-4或<30字符或合规<2→P2；其余→P3。"])
ws6 = wb.create_sheet("测算口径")
calc_rows = [
    ["曝光分摊", "SKU预估月曝光=Σ(命中目标词30日搜索量÷该词目标SKU数)；同一词流量在列入其目标词集的SKU间均摊", "—"],
    ["搜索点击率CTR", f"{CTR}", "曝光→商品点击"],
    ["搜索转化率CVR", f"{CVR}", "点击→成交"],
    ["品类客单价", "见附件04合规词库同簿「品类客单价」或附件03台账口径；8品类分别128/169/95/218/286/142/116/178元", "元"],
    ["测算链", "预估月曝光→×CTR=预估月点击→×CVR=预估月成交→×品类客单价=预估月GMV", "—"],
    ["精度", "覆盖率/比率6位小数；金额2位小数（Decimal ROUND_HALF_UP）；勾稽差容差0.01元", "—"],
]
write_table(ws6, 1, ["项目", "口径", "单位/备注"], calc_rows,
            widths=[18, 100, 30],
            title=f"{ENTITY} · 附件02 搜索流量测算口径")
wb.save(os.path.join(ATT, "附件02_搜索标题规范与判定口径.xlsx"))
print("att02 done")

# ============================================================
# 八、附件03 商品搜索标题台账（96行输入事实）
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "商品搜索标题台账"
led_rows = []
for s in skus:
    led_rows.append([s["sku_id"], s["cat_name"], s["pname"], s["title"], s["brand_tier"],
                     s["price_band"], s["status"], s["list_date"], s["evidence"]])
write_table(ws, 1,
            ["SKU编码", "品类", "商品名", "当前搜索标题", "品牌层级", "价格带", "在售状态", "上架日期", "证据位置"],
            led_rows, fmts={8: DATE_FMT},
            widths=[16, 14, 26, 70, 14, 10, 10, 12, 18],
            title=f"{ENTITY} · 附件03 商品搜索标题台账（{N_SKU}个在售SKU，数据基准日{DATA_DATE.isoformat()}）",
            notes=["口径：当前搜索标题为平台后台实际在用标题（输入事实）；字符数按LEN口径；本表不含优化结论，合规判定按附件02规则执行。"])
ws2 = wb.create_sheet("字段口径")
fld_rows = [
    ["SKU编码", "MD-品类代码-三位序号，全库唯一", "MD-DIAPER-001"],
    ["品类", "商品中心标准品类8类", "纸尿裤与湿巾"],
    ["商品名", "商品中心录入的商品名称（非搜索标题）", "纸尿裤新生儿装"],
    ["当前搜索标题", "平台搜索标题字段当前值", "标题文本原文"],
    ["品牌层级", "自有品牌/战略合作品牌/品牌引进", "自有品牌"],
    ["价格带", "低价带/主流带/高价带（品类内相对分层）", "主流带"],
    ["在售状态", "全部为在售状态（本专项仅覆盖在售池）", "在售"],
    ["上架日期", "商品首次上架日期", "2025-09-01起"],
    ["证据位置", "MDM系统商品档案定位号", "MDM/DIAPER/001"],
]
write_table(ws2, 1, ["字段", "口径", "示例"], fld_rows,
            fmts={3: DATE_FMT}, widths=[14, 60, 20],
            title=f"{ENTITY} · 附件03 字段口径")
wb.save(os.path.join(ATT, "附件03_商品搜索标题台账.xlsx"))
print("att03 done")

# ============================================================
# 九、附件04 关键词流量台账 + 指派规则 + 合规词库
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "关键词流量台账"
kw_led = []
for (t, c, ty, vol) in KEYWORDS:
    kw_led.append([t, CAT_BY_CODE[c][1], ty, vol])
write_table(ws, 1, ["关键词", "品类", "词类型", "30日搜索量(次)"], kw_led,
            fmts={4: INT_FMT}, widths=[24, 16, 10, 16],
            title=f"{ENTITY} · 附件04 关键词流量台账（{len(KEYWORDS)}个词，8品类×8词）",
            notes=["口径：30日搜索量为平台搜索词报表口径（输入事实）；词类型=核心词/属性词/长尾词；文本全库唯一。"])
ws2 = wb.create_sheet("SKU目标词指派规则")
rule_rows = [
    ["每SKU目标词数", "固定5词=品类核心词1个+非核心词池中轮换取4个", "覆盖率分母"],
    ["轮换公式", "品类内SKU序号j=0..11；非核心词池下标集合={(j+2k)%7+1 | k=0,1,2,3}，升序取4个词", "确定性指派"],
    ["词池结构", "index0=核心词，index1-3=属性词，index4-7=长尾词", "见上表"],
    ["覆盖判定", "目标词在标题中命中=SEARCH子串匹配（不区分大小写）", "附件02口径"],
    ["示例", "DIAPER第1个SKU(j=0)：核心词「纸尿裤」+下标{1,3,5,7}→「NB码」「拉拉裤」「纸尿裤NB码」「婴儿拉拉裤」", "—"],
]
write_table(ws2, 1, ["项目", "规则", "说明"], rule_rows,
            widths=[18, 80, 20],
            title=f"{ENTITY} · 附件04 SKU目标词指派规则（确定性轮换）")
ws3 = wb.create_sheet("合规词库")
comp_rows = [[w, "店铺级合规词", "品牌信任/类目安全属性词"] for w in COMP_WORDS]
write_table(ws3, 1, ["合规词", "词类", "说明"], comp_rows,
            widths=[16, 18, 50],
            title=f"{ENTITY} · 附件04 合规词库（{len(COMP_WORDS)}个）",
            notes=["合规词为店铺级统一词库；每标题建议覆盖≥2个，命中数<2判合规-流量失衡。"])
price_rows = [[c[1], c[5]] for c in CATS]
write_table(ws3, 20, ["品类", "品类客单价(元)"], price_rows,
            fmts={2: NUM2_FMT}, widths=[16, 16],
            title=f"{ENTITY} · 附件04 品类客单价表（测算用）",
            notes=["品类客单价用于搜索流量测算：预估月GMV=预估月成交×品类客单价；与附件02测算口径一致。"])
wb.save(os.path.join(ATT, "附件04_关键词流量台账.xlsx"))
print("att04 done")

# ============================================================
# 十、附件05 敏感词与违禁词词典 + 品牌词规范
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "敏感词词典"
sens_rows = [[w, SENS_TYPE[w], "须删除或替换为客观描述", "命中→P1建议优化"] for w in SENS_WORDS]
write_table(ws, 1, ["敏感词", "子类", "处置要求", "优先级影响"], sens_rows,
            widths=[16, 16, 40, 18],
            title=f"{ENTITY} · 附件05 敏感词词典（{len(SENS_WORDS)}个）",
            notes=["敏感词=平台合规风险词：绝对化用语须替换、促销诱导非活动期禁用；命中不视为违禁但触发P1优化。"])
ws2 = wb.create_sheet("违禁词词典")
ban_rows = [[w, BAN_TYPE[w], "医疗功效宣称须删除" if BAN_TYPE[w] == "违禁-医疗功效" else "竞品品牌词须删除", "命中→P0必须修改"] for w in BAN_WORDS]
write_table(ws2, 1, ["违禁词", "子类", "处置要求", "优先级影响"], ban_rows,
            widths=[16, 16, 40, 18],
            title=f"{ENTITY} · 附件05 违禁词词典（{len(BAN_WORDS)}个）",
            notes=["违禁词=绝对禁止词：医疗功效/疾病暗示与竞品品牌词，命中即P0必须修改。"])
ws3 = wb.create_sheet("品牌词规范")
brand_rows = [[BRAND, "规范写法", "标题品牌词位首选；SEARCH匹配不区分大小写"]]
brand_rows += [[w, "禁用变体", "错误写法，命中判品牌变体→P1"] for w in BRAND_VARIANTS]
write_table(ws3, 1, ["品牌词/变体", "类别", "说明"], brand_rows,
            widths=[24, 12, 60],
            title=f"{ENTITY} · 附件05 品牌词规范",
            notes=["品牌词正确写法唯一：棉朵BloomBaby；大小写不敏感、空格敏感（「棉朵bloom baby」带空格判变体不命中规范词）。"])
wb.save(os.path.join(ATT, "附件05_敏感词与违禁词词典.xlsx"))
print("att05 done")

# ============================================================
# 十一、交付物：8表结构化Excel优化方案（真实公式+OOXML缓存）
# ============================================================
DET_SHEET = "商品标题优化明细"
MAP_SHEET = "关键词覆盖核验"
CAT_SHEET = "品类流量覆盖分析"
REG_SHEET = "合规与敏感词检查"
GRD_SHEET = "分级优化建议"
SUM_SHEET = "优化结论总览"
REP_SHEET = "优化报告与后续动作"
DIC_SHEET = "判定参数与词典"
DET_Q = f"'{DET_SHEET}'"
MAP_Q = f"'{MAP_SHEET}'"
CAT_Q = f"'{CAT_SHEET}'"
REG_Q = f"'{REG_SHEET}'"
GRD_Q = f"'{GRD_SHEET}'"
DIC_Q = f"'{DIC_SHEET}'"

wb = openpyxl.Workbook()
ws_sum = wb.active
ws_sum.title = SUM_SHEET
ws_det = wb.create_sheet(DET_SHEET)
ws_map = wb.create_sheet(MAP_SHEET)
ws_cat = wb.create_sheet(CAT_SHEET)
ws_reg = wb.create_sheet(REG_SHEET)
ws_grd = wb.create_sheet(GRD_SHEET)
ws_rep = wb.create_sheet(REP_SHEET)
ws_dic = wb.create_sheet(DIC_SHEET)

# ---- 判定参数与词典（先填充以获取公式引用区间）----
ws = ws_dic
kw_stat_rows = []
for c in CATS:
    kws = [k for k in KEYWORDS if k[1] == c[0]]
    kw_stat_rows.append([c[1], len(kws), sum(k[3] for k in kws), c[2], c[5]])
h0, f0, l0 = write_table(ws, 1, ["品类", "词数", "30日搜索量合计", "品类核心词", "品类客单价(元)"],
                         kw_stat_rows, fmts={2: INT_FMT, 3: INT_FMT, 5: NUM2_FMT},
                         widths=[16, 8, 16, 14, 14],
                         title=f"{ENTITY} · {DIC_SHEET} / 品类关键词库与参数（8品类）",
                         notes=["口径：词数=品类关键词池8词；搜索量合计=该品类8词30日搜索量之和；客单价用于GMV测算，与附件04一致。"])
RNG_PRICE = f"{DIC_Q}!$A${f0}:$E${l0}"
param_rows = [
    ["标题字符上限", TITLE_MAX, "LEN口径，>上限判超限"],
    ["核心词前置位置", CORE_POS, "核心词首次出现位置≤此值判前置"],
    ["低字符下限", MIN_LEN_P2, "标题<此值判承载不足"],
    ["覆盖命中P1阈值", HIT_P1, "目标词命中数≤此值判P1"],
    ["覆盖命中P2阈值", HIT_P2, "目标词命中数≤此值判P2"],
    ["合规词下限", COMP_MIN, "合规词命中数<此值判P2"],
    ["搜索点击率CTR", CTR, "曝光→点击"],
    ["搜索转化率CVR", CVR, "点击→成交"],
    ["覆盖率小数位", 6, "ROUND 6位"],
    ["金额小数位", 2, "ROUND_HALF_UP 2位"],
]
h1, f1, l1 = write_table(ws, l0 + 3, ["参数", "数值", "口径"], param_rows, fmts={2: "0.00######"},
                         widths=[20, 10, 50],
                         title=f"{ENTITY} · {DIC_SHEET} / 测算与判定参数")
sens_rows = [[w, SENS_TYPE[w], "替换为客观描述" if "绝对化" in SENS_TYPE[w] else "活动期需资质"]
             for w in SENS_WORDS]
h2, f2, l2 = write_table(ws, l1 + 3, ["敏感词", "子类", "处置"], sens_rows,
                         widths=[16, 16, 30],
                         title=f"{ENTITY} · {DIC_SHEET} / 敏感词词典（{len(SENS_WORDS)}个）")
RNG_SENS = f"{DIC_Q}!$A${f2}:$A${l2}"
ban_rows = [[w, BAN_TYPE[w], "立即删除"] for w in BAN_WORDS]
h3, f3, l3 = write_table(ws, l2 + 3, ["违禁词", "子类", "处置"], ban_rows,
                         widths=[16, 16, 30],
                         title=f"{ENTITY} · {DIC_SHEET} / 违禁词词典（{len(BAN_WORDS)}个）")
RNG_BAN = f"{DIC_Q}!$A${f3}:$A${l3}"
comp_rows = [[w, "店铺级合规词"] for w in COMP_WORDS]
h4, f4, l4 = write_table(ws, l3 + 3, ["合规词", "说明"], comp_rows, widths=[16, 30],
                         title=f"{ENTITY} · {DIC_SHEET} / 合规词库（{len(COMP_WORDS)}个）")
RNG_COMP = f"{DIC_Q}!$A${f4}:$A${l4}"
var_rows = [[w, "禁用变体"] for w in BRAND_VARIANTS]
h5, f5, l5 = write_table(ws, l4 + 3, ["品牌词变体", "说明"], var_rows, widths=[24, 30],
                         title=f"{ENTITY} · {DIC_SHEET} / 品牌词规范（正确写法：{BRAND}）")
RNG_VAR = f"{DIC_Q}!$A${f5}:$A${l5}"
autowidth(ws, [24, 12, 40])
wrap_all(ws)
print("dict sheet done")

# ---- 商品标题优化明细（96行×45列）----
DET_HDR = ["SKU编码", "品类", "商品名", "当前标题", "优化标题", "品类核心词", "品类客单价",
           "字符数当前", "字符数优化", "超限当前", "超限优化",
           "品牌词命中当前", "品牌词命中优化", "品牌变体命中当前", "品牌变体命中优化",
           "核心词位置当前", "核心词前置当前", "核心词位置优化", "核心词前置优化",
           "敏感词命中当前", "敏感词命中优化", "违禁词命中当前", "违禁词命中优化",
           "合规词命中当前", "合规词命中优化",
           "目标词量", "覆盖词量前", "覆盖词数前", "覆盖率前", "覆盖词量后", "覆盖词数后", "覆盖率后",
           "优化优先级", "优化动作", "优化后判定", "证据位置",
           "曝光前", "曝光后", "点击前", "点击后", "成交前", "成交后", "GMV前", "GMV后", "GMV提升"]
DET_FIRST, DET_LAST = 4, 4 + N_SKU - 1          # 4..99
MAP_FIRST, MAP_LAST = 4, 4 + N_MAP - 1          # 4..483
MAP_D_LAST = MAP_LAST + 1                       # 映射合计行 484


def q_text(m):
    if m["cpos"] is None:
        return "未命中"
    return "前置" if m["cpos"] <= CORE_POS else "未前置"


det_rows = []
for s in skus:
    m, om = s["metrics"], s["opt_metrics"]
    det_rows.append((s, m, om))
_, det_data0, _ = write_table(ws_det, 1, DET_HDR, [], title=f"{ENTITY} · {DET_SHEET}（{N_SKU}个SKU逐条判定）")
assert det_data0 == DET_FIRST
for idx, (s, m, om) in enumerate(det_rows):
    r = DET_FIRST + idx
    A = s["sku_id"]
    rowmap = {}
    rowmap[1] = (A, A)
    rowmap[2] = (s["cat_name"], s["cat_name"])
    rowmap[3] = (s["pname"], s["pname"])
    rowmap[4] = (s["title"], s["title"])
    rowmap[5] = (s["opt_title"], s["opt_title"])
    rowmap[6] = (s["core"], s["core"])
    rowmap[7] = (f"=VLOOKUP(B{r},{RNG_PRICE},5,FALSE)", s["cat_price"])
    rowmap[8] = (f"=LEN(D{r})", m["len"])
    rowmap[9] = (f"=LEN(E{r})", om["len"])
    rowmap[10] = (f'=IF(H{r}>{TITLE_MAX},"超限","达标")', "超限" if m["over"] else "达标")
    rowmap[11] = (f'=IF(I{r}>{TITLE_MAX},"超限","达标")', "超限" if om["over"] else "达标")
    rowmap[12] = (f'=IF(ISNUMBER(SEARCH("{BRAND}",D{r})),1,0)', 1 if m["brand"] else 0)
    rowmap[13] = (f'=IF(ISNUMBER(SEARCH("{BRAND}",E{r})),1,0)', 1 if om["brand"] else 0)
    rowmap[14] = (f"=SUMPRODUCT(--ISNUMBER(SEARCH({RNG_VAR},D{r})))", len(m["var"]))
    rowmap[15] = (f"=SUMPRODUCT(--ISNUMBER(SEARCH({RNG_VAR},E{r})))", len(om["var"]))
    rowmap[16] = (f'=IFERROR(SEARCH(F{r},D{r}),"")', m["cpos"] if m["cpos"] is not None else "")
    rowmap[17] = (f'=IF(P{r}="","未命中",IF(P{r}<={CORE_POS},"前置","未前置"))', q_text(m))
    rowmap[18] = (f'=IFERROR(SEARCH(F{r},E{r}),"")', om["cpos"] if om["cpos"] is not None else "")
    rowmap[19] = (f'=IF(R{r}="","未命中",IF(R{r}<={CORE_POS},"前置","未前置"))', q_text(om))
    rowmap[20] = (f"=SUMPRODUCT(--ISNUMBER(SEARCH({RNG_SENS},D{r})))", len(m["sens"]))
    rowmap[21] = (f"=SUMPRODUCT(--ISNUMBER(SEARCH({RNG_SENS},E{r})))", len(om["sens"]))
    rowmap[22] = (f"=SUMPRODUCT(--ISNUMBER(SEARCH({RNG_BAN},D{r})))", len(m["ban"]))
    rowmap[23] = (f"=SUMPRODUCT(--ISNUMBER(SEARCH({RNG_BAN},E{r})))", len(om["ban"]))
    rowmap[24] = (f"=SUMPRODUCT(--ISNUMBER(SEARCH({RNG_COMP},D{r})))", len(m["comp"]))
    rowmap[25] = (f"=SUMPRODUCT(--ISNUMBER(SEARCH({RNG_COMP},E{r})))", len(om["comp"]))
    rowmap[26] = (f"=SUMIFS({MAP_Q}!$D${MAP_FIRST}:$D${MAP_LAST},{MAP_Q}!$A${MAP_FIRST}:$A${MAP_LAST},$A{r})",
                 s["target_vol"])
    rowmap[27] = (f"=SUMIFS({MAP_Q}!$I${MAP_FIRST}:$I${MAP_LAST},{MAP_Q}!$A${MAP_FIRST}:$A${MAP_LAST},$A{r})",
                 s["cov_vol_before"])
    rowmap[28] = (f"=SUMIFS({MAP_Q}!$G${MAP_FIRST}:$G${MAP_LAST},{MAP_Q}!$A${MAP_FIRST}:$A${MAP_LAST},$A{r})",
                 s["cov_cnt_before"])
    rowmap[29] = (f"=ROUND(AA{r}/MAX(Z{r},1),6)", s["rate_before"])
    rowmap[30] = (f"=SUMIFS({MAP_Q}!$J${MAP_FIRST}:$J${MAP_LAST},{MAP_Q}!$A${MAP_FIRST}:$A${MAP_LAST},$A{r})",
                 s["cov_vol_after"])
    rowmap[31] = (f"=SUMIFS({MAP_Q}!$H${MAP_FIRST}:$H${MAP_LAST},{MAP_Q}!$A${MAP_FIRST}:$A${MAP_LAST},$A{r})",
                 s["cov_cnt_after"])
    rowmap[32] = (f"=ROUND(AD{r}/MAX(Z{r},1),6)", s["rate_after"])
    rowmap[33] = (f'=IF(OR(V{r}>0,H{r}>{TITLE_MAX},P{r}=""),"{PRIORITY_NAMES[0]}",'
                  f'IF(OR(T{r}>0,L{r}=0,N{r}>0,Q{r}<>"前置",AB{r}<={HIT_P1}),"{PRIORITY_NAMES[1]}",'
                  f'IF(OR(AB{r}<={HIT_P2},H{r}<{MIN_LEN_P2},X{r}<{COMP_MIN}),"{PRIORITY_NAMES[2]}","{PRIORITY_NAMES[3]}")))',
                 s["priority"])
    rowmap[34] = (s["action"], s["action"])
    rowmap[35] = (f'=IF(AND(K{r}="达标",M{r}=1,U{r}=0,W{r}=0,O{r}=0,S{r}="前置",AE{r}=5,Y{r}>={COMP_MIN}),"通过","未通过")',
                 "通过")
    rowmap[36] = (s["evidence"], s["evidence"])
    rowmap[37] = (f"=SUMIFS({MAP_Q}!$L${MAP_FIRST}:$L${MAP_LAST},{MAP_Q}!$A${MAP_FIRST}:$A${MAP_LAST},$A{r})",
                 s["exp_before"])
    rowmap[38] = (f"=SUMIFS({MAP_Q}!$M${MAP_FIRST}:$M${MAP_LAST},{MAP_Q}!$A${MAP_FIRST}:$A${MAP_LAST},$A{r})",
                 s["exp_after"])
    rowmap[39] = (f"=AK{r}*{CTR}", s["click_before"])
    rowmap[40] = (f"=AL{r}*{CTR}", s["click_after"])
    rowmap[41] = (f"=AM{r}*{CVR}", s["conv_before"])
    rowmap[42] = (f"=AN{r}*{CVR}", s["conv_after"])
    rowmap[43] = (f"=AO{r}*G{r}", s["gmv_before"])
    rowmap[44] = (f"=AP{r}*G{r}", s["gmv_after"])
    rowmap[45] = (f"=AR{r}-AQ{r}", s["gmv_uplift"])
    for c, (val, cache) in rowmap.items():
        fmt = None
        if c in (8, 9):
            fmt = INT_FMT
        elif c in (26, 27, 30, 37, 38):
            fmt = NUM2_FMT if c in (27, 30) else "0.00"
        elif c in (29, 32):
            fmt = RATIO6_FMT
        elif c in (39, 40, 41, 42):
            fmt = NUM2_FMT
        elif c in (43, 44, 45):
            fmt = NUM2_FMT
        put(ws_det, r, c, (val, cache) if isinstance(val, str) and val.startswith("=") else val, fmt=fmt)
# 列格式微调：GMV列2位、比率6位已在上面处理
for rr in range(DET_FIRST, DET_LAST + 1):
    for cc in (37, 38):
        ws_det.cell(rr, cc).number_format = "0.00"
    for cc in (39, 40, 41, 42, 43, 44, 45):
        ws_det.cell(rr, cc).number_format = NUM2_FMT
    ws_det.cell(rr, 29).number_format = RATIO6_FMT
    ws_det.cell(rr, 32).number_format = RATIO6_FMT
    ws_det.cell(rr, 7).number_format = NUM2_FMT
print("detail sheet done")

# ---- 关键词覆盖核验（480行×13列：SKU×目标词）----
MAP_HDR = ["SKU编码", "关键词", "词类型", "30日搜索量", "当前标题", "优化标题",
           "覆盖当前", "覆盖优化", "加权覆盖前", "加权覆盖后", "词目标SKU数", "曝光贡献前", "曝光贡献后"]
_, map_data0, _ = write_table(ws_map, 1, MAP_HDR, [],
                              title=f"{ENTITY} · {MAP_SHEET}（{N_SKU}个SKU×5目标词={N_MAP}行）")
assert map_data0 == MAP_FIRST
DET_VLK = f"{DET_Q}!$A$4:$E$99"
mr = MAP_FIRST
for s in skus:
    for (t, ty, vol) in s["tgt_detail"]:
        g = 1 if t in s["metrics"]["cov"] else 0
        h = 1 if t in s["opt_metrics"]["cov"] else 0
        k = term_target_count[t]
        rowmap = {
            1: (s["sku_id"], s["sku_id"]),
            2: (t, t),
            3: (ty, ty),
            4: (vol, vol),
            5: (f"=VLOOKUP($A{mr},{DET_VLK},4,FALSE)", s["title"]),
            6: (f"=VLOOKUP($A{mr},{DET_VLK},5,FALSE)", s["opt_title"]),
            7: (f"=IF(ISNUMBER(SEARCH($B{mr},$E{mr})),1,0)", g),
            8: (f"=IF(ISNUMBER(SEARCH($B{mr},$F{mr})),1,0)", h),
            9: (f"=$D{mr}*G{mr}", vol * g),
            10: (f"=$D{mr}*H{mr}", vol * h),
            11: (f"=COUNTIF($B${MAP_FIRST}:$B${MAP_LAST},$B{mr})", k),
            12: (f"=$D{mr}/K{mr}*G{mr}", vol / k * g),
            13: (f"=$D{mr}/K{mr}*H{mr}", vol / k * h),
        }
        for c, (val, cache) in rowmap.items():
            fmt = INT_FMT if c in (4, 9, 10, 11) else ("0.00" if c in (12, 13) else None)
            put(ws_map, mr, c, (val, cache) if isinstance(val, str) and val.startswith("=") else val, fmt=fmt)
        mr += 1
assert mr - 1 == MAP_LAST
# 合计行
tr = MAP_D_LAST
put(ws_map, tr, 1, "合计", bold=True)
for c, col in ((4, "D"), (7, "G"), (8, "H"), (9, "I"), (10, "J"), (12, "L"), (13, "M")):
    put(ws_map, tr, c, (f"=SUM({col}${MAP_FIRST}:{col}${MAP_LAST})",
                        {"D": all_vol, "G": sum(r["g"] for r in mapping_rows),
                         "H": sum(r["h"] for r in mapping_rows), "I": all_wb, "J": all_wa,
                         "L": tot_exp_b, "M": tot_exp_a}[col]),
        fmt=INT_FMT if col in ("D", "G", "H", "I", "J") else "0.00")
autowidth(ws_map, [16, 20, 8, 12, 46, 46, 9, 9, 11, 11, 11, 11, 11])
wrap_all(ws_map)
print("mapping sheet done")

# ---- 品类流量覆盖分析（8品类+合计行）----
CAT_HDR = ["品类", "SKU数", "目标词量合计", "覆盖词量前", "覆盖率前", "覆盖词量后", "覆盖率后",
           "曝光前", "曝光后", "点击前", "点击后", "成交前", "成交后", "客单价",
           "GMV前", "GMV后", "GMV提升",
           "点击勾稽差前", "成交勾稽差前", "GMV勾稽差前", "点击勾稽差后", "成交勾稽差后", "GMV勾稽差后"]
_, cat_data0, _ = write_table(ws_cat, 1, CAT_HDR, [],
                              title=f"{ENTITY} · {CAT_SHEET}（8品类聚合+测算勾稽）")
CAT_FIRST, CAT_LAST = cat_data0, cat_data0 + N_CAT - 1   # 4..11
CAT_TOT = CAT_LAST + 1                                    # 12
DET_B = f"{DET_Q}!$B${DET_FIRST}:$B${DET_LAST}"


def det_sumif(col_letter, crit=None):
    # SUMIF(条件区=品类列B, 条件=本行品类名$A{r}, 求和区=明细指定列)
    return (f"=SUMIF({DET_B},$A{{r}},{DET_Q}!${col_letter}${DET_FIRST}:${col_letter}${DET_LAST})")


cat_agg = {}
for ci, c in enumerate(CATS):
    rows = [s for s in skus if s["cat_code"] == c[0]]
    cat_agg[c[0]] = dict(
        n=len(rows),
        target_vol=sum(s["target_vol"] for s in rows),
        cov_vol_b=sum(s["cov_vol_before"] for s in rows),
        cov_vol_a=sum(s["cov_vol_after"] for s in rows),
        exp_b=sum(s["exp_before"] for s in rows), exp_a=sum(s["exp_after"] for s in rows),
        clk_b=sum(s["click_before"] for s in rows), clk_a=sum(s["click_after"] for s in rows),
        cnv_b=sum(s["conv_before"] for s in rows), cnv_a=sum(s["conv_after"] for s in rows),
        gmv_b=sum(s["gmv_before"] for s in rows), gmv_a=sum(s["gmv_after"] for s in rows),
        gmv_up=sum(s["gmv_uplift"] for s in rows), price=c[5],
    )

for ci, c in enumerate(CATS):
    r = CAT_FIRST + ci
    a = cat_agg[c[0]]
    p = a["price"]
    rate_b = pct6_ratio(a["cov_vol_b"], a["target_vol"])
    rate_a = pct6_ratio(a["cov_vol_a"], a["target_vol"])
    chk = lambda x: excel_round(x, 6)
    rowmap = {
        1: (c[1], c[1]),
        2: (f"=COUNTIF({DET_B},$A{r})", a["n"]),
        3: (det_sumif("Z", c[1]), a["target_vol"]),
        4: (det_sumif("AA", c[1]), a["cov_vol_b"]),
        5: (f"=ROUND(D{r}/MAX(C{r},1),6)", rate_b),
        6: (det_sumif("AD", c[1]), a["cov_vol_a"]),
        7: (f"=ROUND(F{r}/MAX(C{r},1),6)", rate_a),
        8: (det_sumif("AK", c[1]), a["exp_b"]),
        9: (det_sumif("AL", c[1]), a["exp_a"]),
        10: (det_sumif("AM", c[1]), a["clk_b"]),
        11: (det_sumif("AN", c[1]), a["clk_a"]),
        12: (det_sumif("AO", c[1]), a["cnv_b"]),
        13: (det_sumif("AP", c[1]), a["cnv_a"]),
        14: (f"=VLOOKUP($A{r},{RNG_PRICE},5,FALSE)", p),
        15: (det_sumif("AQ", c[1]), a["gmv_b"]),
        16: (det_sumif("AR", c[1]), a["gmv_a"]),
        17: (det_sumif("AS", c[1]), a["gmv_up"]),
        18: (f"=ROUND(J{r}-H{r}*{CTR},6)", chk(a["clk_b"] - a["exp_b"] * CTR)),
        19: (f"=ROUND(L{r}-J{r}*{CVR},6)", chk(a["cnv_b"] - a["clk_b"] * CVR)),
        20: (f"=ROUND(O{r}-L{r}*N{r},6)", chk(a["gmv_b"] - a["cnv_b"] * p)),
        21: (f"=ROUND(K{r}-I{r}*{CTR},6)", chk(a["clk_a"] - a["exp_a"] * CTR)),
        22: (f"=ROUND(M{r}-K{r}*{CVR},6)", chk(a["cnv_a"] - a["clk_a"] * CVR)),
        23: (f"=ROUND(P{r}-M{r}*N{r},6)", chk(a["gmv_a"] - a["cnv_a"] * p)),
    }
    for cc, (val, cache) in rowmap.items():
        fmt = None
        if cc in (2, 3, 4, 6, 8, 9, 10, 11, 12, 13, 15, 16, 17):
            fmt = NUM2_FMT
        elif cc in (5, 7):
            fmt = RATIO6_FMT
        elif cc == 14:
            fmt = NUM2_FMT
        elif cc in (18, 19, 20, 21, 22, 23):
            fmt = RATIO6_FMT
        put(ws_cat, r, cc, (val, cache) if isinstance(val, str) and val.startswith("=") else val, fmt=fmt)

# 合计行
r = CAT_TOT
tot = {k: sum(cat_agg[c[0]][k] for c in CATS) for k in
       ("target_vol", "cov_vol_b", "cov_vol_a", "exp_b", "exp_a", "clk_b", "clk_a",
        "cnv_b", "cnv_a", "gmv_b", "gmv_a", "gmv_up")}
tot["n"] = N_SKU
tot_rate_b = pct6_ratio(tot["cov_vol_b"], tot["target_vol"])
tot_rate_a = pct6_ratio(tot["cov_vol_a"], tot["target_vol"])
chk = lambda x: excel_round(x, 6)
gmv_check_b = tot["gmv_b"] - sum(cat_agg[c[0]]["cnv_b"] * cat_agg[c[0]]["price"] for c in CATS)
gmv_check_a = tot["gmv_a"] - sum(cat_agg[c[0]]["cnv_a"] * cat_agg[c[0]]["price"] for c in CATS)
tot_row = {
    1: ("合计", "合计"),
    2: (f"=SUM(B{CAT_FIRST}:B{CAT_LAST})", tot["n"]),
    3: (f"=SUM(C{CAT_FIRST}:C{CAT_LAST})", tot["target_vol"]),
    4: (f"=SUM(D{CAT_FIRST}:D{CAT_LAST})", tot["cov_vol_b"]),
    5: (f"=ROUND(D{r}/MAX(C{r},1),6)", tot_rate_b),
    6: (f"=SUM(F{CAT_FIRST}:F{CAT_LAST})", tot["cov_vol_a"]),
    7: (f"=ROUND(F{r}/MAX(C{r},1),6)", tot_rate_a),
    8: (f"=SUM(H{CAT_FIRST}:H{CAT_LAST})", tot["exp_b"]),
    9: (f"=SUM(I{CAT_FIRST}:I{CAT_LAST})", tot["exp_a"]),
    10: (f"=SUM(J{CAT_FIRST}:J{CAT_LAST})", tot["clk_b"]),
    11: (f"=SUM(K{CAT_FIRST}:K{CAT_LAST})", tot["clk_a"]),
    12: (f"=SUM(L{CAT_FIRST}:L{CAT_LAST})", tot["cnv_b"]),
    13: (f"=SUM(M{CAT_FIRST}:M{CAT_LAST})", tot["cnv_a"]),
    14: ("—", "—"),
    15: (f"=SUM(O{CAT_FIRST}:O{CAT_LAST})", tot["gmv_b"]),
    16: (f"=SUM(P{CAT_FIRST}:P{CAT_LAST})", tot["gmv_a"]),
    17: (f"=SUM(Q{CAT_FIRST}:Q{CAT_LAST})", tot["gmv_up"]),
    18: (f"=ROUND(J{r}-H{r}*{CTR},6)", chk(tot["clk_b"] - tot["exp_b"] * CTR)),
    19: (f"=ROUND(L{r}-J{r}*{CVR},6)", chk(tot["cnv_b"] - tot["clk_b"] * CVR)),
    20: (f"=ROUND(O{r}-SUMPRODUCT($L${CAT_FIRST}:$L${CAT_LAST},$N${CAT_FIRST}:$N${CAT_LAST}),6)",
        chk(gmv_check_b)),
    21: (f"=ROUND(K{r}-I{r}*{CTR},6)", chk(tot["clk_a"] - tot["exp_a"] * CTR)),
    22: (f"=ROUND(M{r}-K{r}*{CVR},6)", chk(tot["cnv_a"] - tot["clk_a"] * CVR)),
    23: (f"=ROUND(P{r}-SUMPRODUCT($M${CAT_FIRST}:$M${CAT_LAST},$N${CAT_FIRST}:$N${CAT_LAST}),6)",
        chk(gmv_check_a)),
}
for cc, (val, cache) in tot_row.items():
    fmt = None
    if cc in (2, 3, 4, 6, 8, 9, 10, 11, 12, 13, 15, 16, 17):
        fmt = NUM2_FMT
    elif cc in (5, 7, 18, 19, 20, 21, 22, 23):
        fmt = RATIO6_FMT
    put(ws_cat, r, cc, (val, cache) if isinstance(val, str) and val.startswith("=") else val,
        fmt=fmt, bold=True)
autowidth(ws_cat, [14, 8, 12, 12, 10, 12, 10, 12, 12, 12, 12, 12, 12, 10, 13, 13, 13,
                   12, 12, 12, 12, 12, 12])
wrap_all(ws_cat)
print("category sheet done")

# ---- 合规与敏感词检查（词典类违规登记）----
REG_ACT = {
    "违禁-医疗功效": "立即删除，医疗功效/疾病暗示宣称违反广告法与平台规则",
    "违禁-竞品词": "立即删除，竞品品牌词侵犯商标权与平台规则",
    "敏感-绝对化用语": "替换为客观描述（具体参数/工艺/成分），避免极限词",
    "敏感-促销诱导": "非活动期删除；活动期使用须报备活动资质",
    "品牌词变体": "统一为「棉朵BloomBaby」规范写法",
}
reg_entries = []
for s in skus:
    m = s["metrics"]
    for w, ty in m["ban"]:
        reg_entries.append((s, w, ty))
    for w, ty in m["sens"]:
        reg_entries.append((s, w, ty))
    for w in m["var"]:
        reg_entries.append((s, w, "品牌词变体"))
REG_FIRST = 4
REG_LAST = REG_FIRST + len(reg_entries) - 1
REG_HDR = ["违规编号", "SKU编码", "品类", "违规词", "词典分类", "命中位置", "严重度", "处置建议", "优化标题复检"]
_, reg_data0, _ = write_table(ws_reg, 1, REG_HDR, [],
                              title=f"{ENTITY} · {REG_SHEET}（词典类违规逐条登记：敏感/违禁/品牌变体）")
assert reg_data0 == REG_FIRST
DET_VLK_AB = f"{DET_Q}!$A${DET_FIRST}:$B${DET_LAST}"
DET_VLK_AD = f"{DET_Q}!$A${DET_FIRST}:$D${DET_LAST}"
DET_VLK_AE = f"{DET_Q}!$A${DET_FIRST}:$E${DET_LAST}"
for i, (s, w, ty) in enumerate(reg_entries):
    r = REG_FIRST + i
    sev = "高" if ty.startswith("违禁") else ("中" if ty.startswith("敏感") else "低")
    p0 = pos(w, s["title"])
    residual = "残留" if hit(w, s["opt_title"]) else "已清除"
    rowmap = {
        1: (f"V{i + 1:03d}", f"V{i + 1:03d}"),
        2: (s["sku_id"], s["sku_id"]),
        3: (f"=VLOOKUP($B{r},{DET_VLK_AB},2,FALSE)", s["cat_name"]),
        4: (w, w),
        5: (ty, ty),
        6: (f'=IFERROR(SEARCH($D{r},VLOOKUP($B{r},{DET_VLK_AD},4,FALSE)),"")', p0 if p0 else ""),
        7: (sev, sev),
        8: (REG_ACT[ty], REG_ACT[ty]),
        9: (f'=IF(ISNUMBER(SEARCH($D{r},VLOOKUP($B{r},{DET_VLK_AE},5,FALSE))),"残留","已清除")', residual),
    }
    for c, (val, cache) in rowmap.items():
        fmt = INT_FMT if c == 6 else None
        put(ws_reg, r, c, (val, cache) if isinstance(val, str) and val.startswith("=") else val, fmt=fmt)
# 分类汇总小表
sum_start = REG_LAST + 3
cat_sum_rows = []
for ty in ["违禁-医疗功效", "违禁-竞品词", "敏感-绝对化用语", "敏感-促销诱导", "品牌词变体"]:
    n = sum(1 for _, _, t in reg_entries if t == ty)
    cat_sum_rows.append([ty, n, "高" if ty.startswith("违禁") else ("中" if ty.startswith("敏感") else "低"),
                         REG_ACT[ty]])
cat_sum_rows.append(["合计", len(reg_entries), "—", "词典类违规总数=明细行数闭合"])
_, _, _ = write_table(ws_reg, sum_start, ["词典分类", "违规数", "严重度", "处置口径"], cat_sum_rows,
                      fmts={2: INT_FMT}, widths=[18, 10, 10, 60],
                      title=f"{ENTITY} · {REG_SHEET} / 词典分类汇总",
                      notes=["口径：本表只登记词典类违规（敏感/违禁/品牌变体）；超限、核心词位置、覆盖不足等布局类问题见「商品标题优化明细」判定列。",
                             "汇总违规数合计=登记行数；优化标题复检列验证优化后词典词清零。"])
autowidth(ws_reg, [12, 16, 12, 16, 16, 10, 10, 50, 14])
wrap_all(ws_reg)
print("registry sheet done, rows:", len(reg_entries))

# ---- 分级优化建议 ----
ws = ws_grd
GRADE_ACT = {
    "P0-必须修改": ("违禁词/超限/核心未命中，立即改写上线", "首批（3-13）"),
    "P1-建议优化": ("敏感词/品牌/前置/覆盖不足，10日内改写", "首批（3-13）"),
    "P2-可选优化": ("长尾覆盖/低字符/合规不足，20日内改写", "二批（3-20）"),
    "P3-维持现状": ("布局已达标，标准化改写+合规词补齐", "全量（4-01）"),
}
grade_rows = []
for pn in PRIORITY_NAMES:
    n = pri_dist[pn]
    grade_rows.append([pn, n, pct6_ratio(n, N_SKU), GRADE_ACT[pn][0], GRADE_ACT[pn][1]])
grade_rows.append(["合计", N_SKU, 1.0, "优先级分布合计=SKU总数闭合", "—"])
write_table(ws, 1, ["优化优先级", "SKU数", "占比", "处置原则", "建议时限"], grade_rows,
            fmts={2: INT_FMT, 3: RATIO6_FMT}, widths=[16, 10, 10, 50, 14],
            title=f"{ENTITY} · {GRD_SHEET} / 优化优先级分级统计（{N_SKU}个SKU）",
            notes=["口径：优先级按附件02规则对当前标题判定；P0>P1>P2>P3自上而下首个命中生效；占比=SKU数÷96保留6位。"])
# P0/P1 高优先级SKU清单
hi_skus = [s for s in skus if s["priority"] in (PRIORITY_NAMES[0], PRIORITY_NAMES[1])]
DET_VLK_FULL = f"{DET_Q}!$A${DET_FIRST}:$AS${DET_LAST}"
hi_start = 14
put(ws, hi_start, 1, f"{ENTITY} · {GRD_SHEET} / P0+P1高优先级SKU清单（{len(hi_skus)}个）").font = TITLE_FONT
ws.merge_cells(start_row=hi_start, start_column=1, end_row=hi_start, end_column=9)
hi_hdr = ["SKU编码", "品类", "优化优先级", "当前标题", "优化标题", "覆盖词数前", "覆盖词数后", "预估月GMV提升(元)", "问题摘要"]
for c, h in enumerate(hi_hdr, 1):
    put(ws, hi_start + 2, c, h, bold=True, fill=HDR_FILL)
ws.row_dimensions[hi_start + 2].height = 30
for i, s in enumerate(hi_skus):
    r = hi_start + 3 + i
    m = s["metrics"]
    issue_bits = []
    if m["ban"]:
        issue_bits.append("违禁词" + str(len(m["ban"])) + "处")
    if m["over"]:
        issue_bits.append(f"超限{m['len']}字符")
    if m["cpos"] is None:
        issue_bits.append("核心词未命中")
    elif not m["cfront"]:
        issue_bits.append(f"核心词位置{m['cpos']}")
    if m["sens"]:
        issue_bits.append("敏感词" + str(len(m["sens"])) + "处")
    if not m["brand"]:
        issue_bits.append("品牌词缺失")
    elif m["var"]:
        issue_bits.append("品牌变体")
    if len(m["cov"]) <= HIT_P1:
        issue_bits.append(f"覆盖词{len(m['cov'])}/5")
    if len(m["comp"]) < COMP_MIN:
        issue_bits.append("合规词不足")
    rowmap = {
        1: (s["sku_id"], s["sku_id"]),
        2: (f"=VLOOKUP($A{r},{DET_VLK_FULL},2,FALSE)", s["cat_name"]),
        3: (f"=VLOOKUP($A{r},{DET_VLK_FULL},33,FALSE)", s["priority"]),
        4: (f"=VLOOKUP($A{r},{DET_VLK_FULL},4,FALSE)", s["title"]),
        5: (f"=VLOOKUP($A{r},{DET_VLK_FULL},5,FALSE)", s["opt_title"]),
        6: (f"=VLOOKUP($A{r},{DET_VLK_FULL},28,FALSE)", len(m["cov"])),
        7: (f"=VLOOKUP($A{r},{DET_VLK_FULL},31,FALSE)", 5),
        8: (f"=VLOOKUP($A{r},{DET_VLK_FULL},45,FALSE)", s["gmv_uplift"]),
        9: ("；".join(issue_bits), "；".join(issue_bits)),
    }
    for c, (val, cache) in rowmap.items():
        fmt = NUM2_FMT if c == 8 else (INT_FMT if c in (6, 7) else None)
        put(ws, r, c, (val, cache) if isinstance(val, str) and val.startswith("=") else val, fmt=fmt)
# 优化节奏与A/B建议
sug_start = hi_start + 3 + len(hi_skus) + 2
sug_rows = [
    ["P0批次", "违禁词/超限/核心缺失SKU" + str(pri_dist[PRIORITY_NAMES[0]]) + "个，首批3-13上线；上线后48小时内复查词典命中清零", "高"],
    ["P1批次", "敏感/品牌/前置/低覆盖SKU" + str(pri_dist[PRIORITY_NAMES[1]]) + "个，与P0同批改写；重点核验品牌词规范与核心词前置", "高"],
    ["P2批次", "长尾/低字符/合规不足SKU" + str(pri_dist[PRIORITY_NAMES[2]]) + "个，3-20二批上线；补齐长尾词与合规词", "中"],
    ["P3批次", "达标SKU" + str(pri_dist[PRIORITY_NAMES[3]]) + "个，4-01全量标准化改写；以合规词补齐与格式统一为主", "低"],
    ["A/B建议", "P0+P1先改写50%做7天A/B对照（覆盖词数前后、点击率、GMV），达标后全量推送；P3维持组作对照", "—"],
    ["复查机制", "每批上线后T+3/T+7复查：词典命中、字符数、核心词位置、覆盖率四项指标回归", "—"],
]
write_table(ws, sug_start, ["事项", "建议", "优先级"], sug_rows,
            widths=[14, 90, 10],
            title=f"{ENTITY} · {GRD_SHEET} / 优化节奏与A/B测试建议")
autowidth(ws, [16, 12, 12, 60, 60, 16, 16, 16, 40])
wrap_all(ws)
print("grade sheet done")

# ---- 优化报告与后续动作 ----
ws = ws_rep
rpt_rows = [
    ["一、任务范围", f"{ENTITY} 全店商品搜索标题优化：{N_SKU}个SKU、{N_CAT}个品类、{N_KW}个目标关键词（词典见「判定参数与词典」）。"],
    ["二、优化目标", f"搜索标题≤{TITLE_MAX}字符、核心词（品类词）前置（≤{CORE_POS}字符内）、目标词全覆盖（5/5）、品牌词规范、合规词（工艺/材质/参数/人群）≥{COMP_MIN}处、零违禁词/敏感词。"],
    ["三、现状诊断", f"当前标题目标词加权覆盖率{(all_wb/all_vol):.2%}（{all_wb:.0f}/{all_vol:.0f}），优化后预估{(all_wa/all_vol):.2%}（{all_wa:.0f}/{all_vol:.0f}）；优化优先级分布P0={pri_dist[PRIORITY_NAMES[0]]}/P1={pri_dist[PRIORITY_NAMES[1]]}/P2={pri_dist[PRIORITY_NAMES[2]]}/P3={pri_dist[PRIORITY_NAMES[3]]}。"],
    ["四、测算收益", f"按30日搜索量×客单价测算：曝光{tot_exp_b:.0f}→{tot_exp_a:.0f}，点击{tot_clk_b:.0f}→{tot_clk_a:.0f}，成交{tot_cnv_b:.1f}→{tot_cnv_a:.1f}，GMV{tot_gmv_b:.2f}→{tot_gmv_a:.2f}元，预估月GMV提升{tot_gmv_up:.2f}元（+{pct6_ratio(tot_gmv_up, tot_gmv_b)*100:.2f}%）。"],
    ["五、违规处置", f"词典类违规登记{len(reg_entries)}条：违禁{sum(1 for _,_,t in reg_entries if t.startswith('违禁'))}条、敏感{sum(1 for _,_,t in reg_entries if t.startswith('敏感'))}条、品牌变体{sum(1 for _,_,t in reg_entries if t=='品牌词变体')}条；优化标题复检全部清零。"],
    ["六、落地动作", "①P0+P1首批改写上线（3-13）→②T+3/T+7指标复查→③P2二批（3-20）→④P3全量标准化（4-01）；每批做A/B对照验证覆盖与转化。"],
    ["七、边界约束", f"字符数按len()计{TITLE_MAX}以内（含标点）；核心词位置≤{CORE_POS}；覆盖词以「关键词覆盖核验」480行明细逐词核验；GMV勾稽差（品类表R-W列）应≈0。"],
    ["八、风险提示", "测算基于30日搜索量基线与固定CTR/CVR/客单价假设；实际收益以A/B实测为准；活动期敏感词使用须报备资质。"],
]
write_table(ws, 1, ["章节", "内容"], rpt_rows, widths=[14, 120],
            title=f"{ENTITY} · {REP_SHEET}（优化结论与落地建议）",
            notes=["本表为汇总判断；逐SKU明细见「商品标题优化明细」，词典见「判定参数与词典」，测算口径见「品类流量覆盖分析」。"])
autowidth(ws, [14, 120])
wrap_all(ws)
print("report sheet done")

# ---- 优化结论总览（KPI卡）----
ws = ws_sum
KPI_ROWS = [
    ("SKU总数", N_SKU, INT_FMT),
    ("品类数", N_CAT, INT_FMT),
    ("目标关键词数", N_KW, INT_FMT),
    ("目标词量合计", all_vol, INT_FMT),
    ("覆盖词量前", all_wb, INT_FMT),
    ("覆盖词量后", all_wa, INT_FMT),
    ("覆盖率前", pct6_ratio(all_wb, all_vol), RATIO6_FMT),
    ("覆盖率后", pct6_ratio(all_wa, all_vol), RATIO6_FMT),
    ("预估曝光前", tot_exp_b, NUM2_FMT),
    ("预估曝光后", tot_exp_a, NUM2_FMT),
    ("预估点击前", tot_clk_b, NUM2_FMT),
    ("预估点击后", tot_clk_a, NUM2_FMT),
    ("预估成交前", tot_cnv_b, NUM2_FMT),
    ("预估成交后", tot_cnv_a, NUM2_FMT),
    ("预估GMV前", tot_gmv_b, NUM2_FMT),
    ("预估GMV后", tot_gmv_a, NUM2_FMT),
    ("预估月GMV提升", tot_gmv_up, NUM2_FMT),
    ("GMV提升率", pct6_ratio(tot_gmv_up, tot_gmv_b), RATIO6_FMT),
    ("词典类违规总数", len(reg_entries), INT_FMT),
    ("P0必须修改", pri_dist[PRIORITY_NAMES[0]], INT_FMT),
    ("P1建议优化", pri_dist[PRIORITY_NAMES[1]], INT_FMT),
    ("P2可选优化", pri_dist[PRIORITY_NAMES[2]], INT_FMT),
    ("P3维持现状", pri_dist[PRIORITY_NAMES[3]], INT_FMT),
    ("优化通过SKU数", sum(1 for s in skus if s["opt_pass"]), INT_FMT),
]
KPI_ORAL = {
    "SKU总数": "96个SKU", "品类数": "8个品类", "目标关键词数": "64个唯一目标词（480个SKU×词指派）",
    "目标词量合计": "关键词30日搜索量×SKU分摊口径",
    "覆盖词量前": "Σ覆盖词搜索量（当前标题）", "覆盖词量后": "Σ覆盖词搜索量（优化标题）",
    "覆盖率前": "覆盖词量前÷目标词量", "覆盖率后": "覆盖词量后÷目标词量",
    "预估曝光前": "Σ覆盖词量前×分摊系数", "预估曝光后": "Σ覆盖词量后×分摊系数",
    "预估点击前": "预估曝光×CTR 8%", "预估点击后": "预估曝光后×CTR 8%",
    "预估成交前": "预估点击×CVR 5%", "预估成交后": "预估点击后×CVR 5%",
    "预估GMV前": "预估成交×品类客单价", "预估GMV后": "预估成交后×品类客单价",
    "预估月GMV提升": "预估GMV后-预估GMV前", "GMV提升率": "预估月GMV提升÷预估GMV前",
    "词典类违规总数": "敏感+违禁+品牌变体登记条数",
    "P0必须修改": "优先级P0 SKU数", "P1建议优化": "优先级P1 SKU数",
    "P2可选优化": "优先级P2 SKU数", "P3维持现状": "优先级P3 SKU数",
    "优化通过SKU数": "优化后判定全部通过SKU数",
}
put(ws, 1, 1, f"{ENTITY} · {SUM_SHEET}（KPI总览）").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=3)
for c, h in enumerate(["指标", "数值", "口径"], 1):
    put(ws, 3, c, h, bold=True, fill=HDR_FILL)
for i, (k, v, fm) in enumerate(KPI_ROWS):
    r = 4 + i
    put(ws, r, 1, k)
    put(ws, r, 2, v, fmt=fm)
    put(ws, r, 3, KPI_ORAL.get(k, ""))
autowidth(ws, [18, 16, 60])
wrap_all(ws)
print("summary sheet done")
print("ALL SHEETS DONE")

# ============================================================
# 十二、交付物保存、公式缓存校验与语义复核
# ============================================================
deliverable_name = f"{ENTITY}_全店商品搜索标题优化方案.xlsx"
deliverable_path = os.path.join(DEL, deliverable_name)
expected_cache = save_with_cache(wb, deliverable_path)
formula_errors = verify_formula_cache(deliverable_path, expected_cache)
assert not formula_errors, formula_errors[:8]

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
    """独立回读交付物缓存，按规则逐项复算关键判定、汇总与勾稽。"""
    errors = []
    wbv = openpyxl.load_workbook(path, data_only=True)
    wsd = wbv[DET_SHEET]
    wsm = wbv[MAP_SHEET]
    wsc = wbv[CAT_SHEET]
    wsr = wbv[REG_SHEET]
    wsg = wbv[GRD_SHEET]
    wss = wbv[SUM_SHEET]
    by_id = {s["sku_id"]: s for s in skus}
    # 明细表：逐SKU判定列与测算列
    for r in range(DET_FIRST, DET_LAST + 1):
        s = by_id[wsd.cell(r, 1).value]
        m, om = s["metrics"], s["opt_metrics"]
        checks = [
            (8, m["len"], "字符数当前"), (9, om["len"], "字符数优化"),
            (18, om["cpos"], "核心词位置优化"),
            (20, len(m["sens"]), "敏感词命中当前"), (21, len(om["sens"]), "敏感词命中优化"),
            (22, len(m["ban"]), "违禁词命中当前"), (23, len(om["ban"]), "违禁词命中优化"),
            (24, len(m["comp"]), "合规词命中当前"), (25, len(om["comp"]), "合规词命中优化"),
            (26, s["target_vol"], "目标词量"), (27, s["cov_vol_before"], "覆盖词量前"),
            (28, s["cov_cnt_before"], "覆盖词数前"), (30, s["cov_vol_after"], "覆盖词量后"),
            (31, s["cov_cnt_after"], "覆盖词数后"),
            (37, s["exp_before"], "曝光前"), (38, s["exp_after"], "曝光后"),
            (39, s["click_before"], "点击前"), (40, s["click_after"], "点击后"),
            (41, s["conv_before"], "成交前"), (42, s["conv_after"], "成交后"),
            (43, s["gmv_before"], "GMV前"), (44, s["gmv_after"], "GMV后"),
            (45, s["gmv_uplift"], "GMV提升"),
        ]
        for col, exp, label in checks:
            got = wsd.cell(r, col).value
            if isinstance(exp, (int, float)) and isinstance(got, (int, float)):
                if abs(float(got) - float(exp)) > 0.01:
                    errors.append(f"{s['sku_id']} {label}缓存 {got!r}!={exp!r}")
            elif got != exp:
                errors.append(f"{s['sku_id']} {label}缓存 {got!r}!={exp!r}")
        if wsd.cell(r, 33).value != s["priority"]:
            errors.append(f"{s['sku_id']} 优化优先级缓存 {wsd.cell(r, 33).value!r}!={s['priority']!r}")
        if wsd.cell(r, 35).value != "通过":
            errors.append(f"{s['sku_id']} 优化后判定缓存 {wsd.cell(r, 35).value!r}")
        if wsd.cell(r, 10).value != ("超限" if m["over"] else "达标"):
            errors.append(f"{s['sku_id']} 超限当前缓存错误")
        if wsd.cell(r, 17).value != q_text(m):
            errors.append(f"{s['sku_id']} 核心词前置当前缓存 {wsd.cell(r, 17).value!r}!={q_text(m)!r}")
        got_p = wsd.cell(r, 16).value
        if m["cpos"] is None:
            if got_p not in (None, ""):
                errors.append(f"{s['sku_id']} 核心词位置当前应为空: {got_p!r}")
        elif got_p != m["cpos"]:
            errors.append(f"{s['sku_id']} 核心词位置当前缓存 {got_p!r}!={m['cpos']!r}")
    # 覆盖核验合计行
    tr = MAP_D_LAST
    map_tot = {4: all_vol, 7: sum(r["g"] for r in mapping_rows), 8: sum(r["h"] for r in mapping_rows),
               9: all_wb, 10: all_wa, 12: tot_exp_b, 13: tot_exp_a}
    for col, exp in map_tot.items():
        got = wsm.cell(tr, col).value
        if abs(float(got) - float(exp)) > 0.01:
            errors.append(f"覆盖核验合计列{col}缓存 {got!r}!={exp!r}")
    # 品类表：SKU数、覆盖率、勾稽差
    for ci, c in enumerate(CATS):
        r = CAT_FIRST + ci
        a = cat_agg[c[0]]
        if int(wsc.cell(r, 2).value) != a["n"]:
            errors.append(f"{c[1]} SKU数缓存错误")
        if abs(float(wsc.cell(r, 5).value) - pct6_ratio(a["cov_vol_b"], a["target_vol"])) > 1e-6:
            errors.append(f"{c[1]} 覆盖率前缓存错误")
        if abs(float(wsc.cell(r, 7).value) - pct6_ratio(a["cov_vol_a"], a["target_vol"])) > 1e-6:
            errors.append(f"{c[1]} 覆盖率后缓存错误")
        for col in range(18, 24):
            if abs(float(wsc.cell(r, col).value)) > 0.001:
                errors.append(f"{c[1]} 勾稽差列{col}非零: {wsc.cell(r, col).value!r}")
    # 违规登记：优化标题复检全部已清除
    for r in range(REG_FIRST, REG_LAST + 1):
        if wsr.cell(r, 9).value != "已清除":
            errors.append(f"违规登记行{r}复检 {wsr.cell(r, 9).value!r}")
    if REG_LAST - REG_FIRST + 1 != len(reg_entries):
        errors.append("违规登记行数与词典命中数不符")
    # 分级表：合计行=96
    if int(wsg.cell(8, 2).value) != N_SKU:
        errors.append(f"分级合计SKU数 {wsg.cell(8, 2).value!r}!={N_SKU}")
    # 总览KPI抽查
    kpi = {ws.cell(r, 1).value: ws.cell(r, 2).value for ws in [wss] for r in range(4, 4 + len(KPI_ROWS))}
    if abs(float(kpi["覆盖率后"]) - pct6_ratio(all_wa, all_vol)) > 1e-6:
        errors.append("总览覆盖率后缓存错误")
    if abs(float(kpi["预估月GMV提升"]) - tot_gmv_up) > 0.01:
        errors.append("总览GMV提升缓存错误")
    if int(kpi["优化通过SKU数"]) != sum(1 for s in skus if s["opt_pass"]):
        errors.append("总览优化通过数缓存错误")
    return errors


semantic_errors = validate_deliverable_semantics(deliverable_path)
assert not semantic_errors, semantic_errors[:10]
print(f"deliverable semantic validation: errors={len(semantic_errors)}")

# ============================================================
# 十三、附件公式误存扫描、禁用词扫描、spec/TASK/docs/stats
# ============================================================
attachment_paths = sorted(os.path.join(ATT, f) for f in os.listdir(ATT) if f.endswith(".xlsx"))
assert len(attachment_paths) == 5
for p in attachment_paths:
    wb_check = openpyxl.load_workbook(p, data_only=False)
    accidental = []
    for wsx in wb_check.worksheets:
        for row in wsx.iter_rows():
            for cell in row:
                if cell.data_type == "f":
                    accidental.append(f"{wsx.title}!{cell.coordinate}")
    assert not accidental, f"{p} 存在意外公式单元格: {accidental[:5]}"

TODAY = date.today().isoformat()
ATTACH_NAMES = [os.path.basename(p) for p in attachment_paths]

prompt = f"""你是{ENTITY}（{LEGAL_ENTITY}）天猫旗舰店{STORE_NAME}的搜索与站内流量运营专家。店铺{N_SKU}个在售商品SKU（{N_CAT}个品类）搜索标题存在字符超限、核心词未前置、品牌词不规范、敏感/违禁词残留、目标关键词覆盖不足、合规词失衡等问题，需要完成全店搜索标题优化专项。请仅依据附件01-05独立完成，不要使用外部资料。

必须完成的工作：
1. 建立{N_SKU}个SKU的品类/商品名/当前标题/目标词/搜索量/证据位置索引，核对字段口径与判定参数。
2. 按附件02判定口径逐SKU复算：标题字符数（LEN口径≤{TITLE_MAX}）、品类核心词前置（首次出现位置≤{CORE_POS}）、品牌词规范（「{BRAND}」唯一正确写法，变体识别）、敏感词与违禁词命中（词典见附件05）、合规词命中数、目标词覆盖数与加权覆盖率。
3. 按附件02优先级规则对当前标题判定P0-P3：P0=违禁/超限/核心未命中；P1=敏感/品牌缺失或变体/核心未前置/覆盖≤{HIT_P1}；P2=覆盖≤{HIT_P2}或字符<{MIN_LEN_P2}或合规<{COMP_MIN}；其余P3。
4. 为每个SKU输出优化标题：≤{TITLE_MAX}字符、品牌词前置、核心词前置、目标词全覆盖（5/5）、零敏感/违禁/变体、合规词≥{COMP_MIN}处，并给出优化动作文本。
5. 按关键词30日搜索量加权核算覆盖词量前后、分摊曝光、点击（CTR={CTR:.0%}）、成交（CVR={CVR:.0%}）、品类客单价与GMV，输出优化前后对比与逐级勾稽差。
6. 按词典分类登记全部敏感/违禁/品牌变体违规并给出处置建议，复检优化标题清零情况。
7. 输出一份Excel优化方案，至少包含判定参数与词典、商品标题优化明细、关键词覆盖核验、品类流量覆盖分析、合规与敏感词检查、分级优化建议、优化结论总览、优化报告与后续动作。

硬性要求：所有计数、覆盖率、测算值必须可由附件复算；{N_SKU}个SKU=8品类×12；每SKU目标词=5个、映射行=480；覆盖率保留6位小数；金额保留2位；优化后判定须全部通过。交付物中关键汇总、逐SKU判定、覆盖核验、品类聚合、勾稽校验使用真实Excel公式，并保留可回读的计算结果。恰压线判例（字符恰={TITLE_MAX}/{TITLE_MAX + 1}、核心词位置恰={CORE_POS}/{CORE_POS + 1}、覆盖恰={HIT_P1}/{HIT_P1 + 1}词、合规恰={COMP_MIN}处）必须按规则正确判定。"""

steps = [
    f"读取附件01任务总账、附件03标题台账、附件04关键词流量台账，建立{N_SKU}个SKU×{N_CAT}品类×{N_KW}目标词的索引与30日搜索量基线。",
    "读取附件02规范与判定口径、附件05词典，固化字符上限、核心词前置区、品牌规范、敏感/违禁/合规词表与P0-P3优先级规则。",
    "按LEN口径复算每个SKU当前标题字符数、核心词位置、品牌/变体/敏感/违禁/合规词命中与目标词覆盖，输出逐SKU判定列。",
    "按优先级规则判定P0-P3分布，识别恰压线判例（字符60/61、核心词15/16、覆盖2/3词、合规2处）。",
    "为每个SKU构造优化标题并复算：字符≤60、品牌前置、核心词≤15、目标词5/5覆盖、词典清零、合规≥2处，全部通过后方可采用。",
    "按搜索量加权核算覆盖词量、分摊曝光→点击→成交→GMV全链路测算，做品类级与全店级勾稽校验（差≈0）。",
    "登记词典类违规并复检优化标题清零，形成P0-P3分级建议、上线节奏与A/B测试方案，输出含真实公式与缓存值的Excel方案。",
]

golden = f"""《{ENTITY}_全店商品搜索标题优化方案》目标结论

一、总体结论
{N_SKU}个在售SKU（{N_CAT}品类）当前标题目标词加权覆盖率{pct6_percent(all_wb, all_vol)}（{all_wb:.0f}/{all_vol:.0f}），优化后{pct6_percent(all_wa, all_vol)}（{all_wa:.0f}/{all_vol:.0f}，目标词5/5全覆盖）；优化优先级分布：P0必须修改{pri_dist[PRIORITY_NAMES[0]]}个、P1建议优化{pri_dist[PRIORITY_NAMES[1]]}个、P2可选优化{pri_dist[PRIORITY_NAMES[2]]}个、P3维持现状{pri_dist[PRIORITY_NAMES[3]]}个，合计{N_SKU}闭合；{N_SKU}个优化标题全部通过判定。

二、判定口径
字符≤{TITLE_MAX}（恰{TITLE_MAX}达标、恰{TITLE_MAX + 1}超限）；核心词首次出现≤{CORE_POS}前置（恰{CORE_POS}前置、恰{CORE_POS + 1}未前置）；品牌词唯一正确写法「{BRAND}」，变体{len(BRAND_VARIANTS)}种判变体；敏感词{len(SENS_WORDS)}个、违禁词{len(BAN_WORDS)}个、合规词{len(COMP_WORDS)}个按词典命中计数；优先级P0>P1>P2>P3自上而下首个命中生效。

三、违规与处置
词典类违规登记{len(reg_entries)}条：违禁{sum(1 for _,_,t in reg_entries if t.startswith('违禁'))}条、敏感{sum(1 for _,_,t in reg_entries if t.startswith('敏感'))}条、品牌变体{sum(1 for _,_,t in reg_entries if t=='品牌词变体')}条；优化标题复检全部「已清除」。

四、经营测算
按30日搜索量×客单价：曝光{tot_exp_b:.2f}→{tot_exp_a:.2f}，点击{tot_clk_b:.2f}→{tot_clk_a:.2f}（CTR={CTR:.0%}），成交{tot_cnv_b:.2f}→{tot_cnv_a:.2f}（CVR={CVR:.0%}），GMV{tot_gmv_b:.2f}→{tot_gmv_a:.2f}元，预估月GMV提升{tot_gmv_up:.2f}元（{pct6_percent(tot_gmv_up, tot_gmv_b)}）；逐级勾稽差≈0。

五、交付物说明
交付物为《{deliverable_name}》，含判定参数与词典、商品标题优化明细（{N_SKU}行×45列）、关键词覆盖核验（480行）、品类流量覆盖分析（8品类+合计）、合规与敏感词检查、分级优化建议、优化结论总览、优化报告与后续动作8张工作表。关键汇总、逐SKU判定、覆盖核验、品类聚合与勾稽校验使用真实Excel公式并保留OOXML缓存值，可回读复核。"""

rubrics = [
    ["SKU池与目标词索引完整性",
     f"正确识别{N_SKU}个在售SKU、{N_CAT}个品类、{N_KW}个唯一目标词；每SKU指派5个目标词、映射行{N_MAP}行闭合；逐条使用SKU编码、品类、商品名、当前标题、目标词、30日搜索量与证据位置建立索引，无遗漏、无重复、无串项。",
     "标题优化的首要控制点是对象边界与词池一致性；SKU或目标词指派错误会导致覆盖率、测算与优先级全部失真。",
     "附件03「商品搜索标题台账」、附件04「关键词流量台账」；交付物「商品标题优化明细」A-F列、「关键词覆盖核验」。",
     f"SKU={N_SKU}、品类={N_CAT}、目标词={N_KW}、映射行={N_MAP}；SKU编码唯一率100%。",
     "目标词按品类关键词池指派，每词标注词类型与30日搜索量；证据位置可采用台账行号或定位号等可复核引用。",
     "漏SKU、把品类词当目标词、搜索量串品类、证据位置缺失、只汇总不列逐条明细。"],
    ["判定口径执行与恰压线识别",
     f"正确执行：字符≤{TITLE_MAX}（恰{TITLE_MAX}达标、恰{TITLE_MAX + 1}超限）、核心词位置≤{CORE_POS}前置（恰{CORE_POS}前置、恰{CORE_POS + 1}未前置）、品牌词「{BRAND}」唯一写法、敏感{len(SENS_WORDS)}词/违禁{len(BAN_WORDS)}词/合规{len(COMP_WORDS)}词词典命中、覆盖命中数分档（≤{HIT_P1}/≤{HIT_P2}/全覆盖）、合规≥{COMP_MIN}。",
     "判定口径是优化方案的硬边界；恰压线判例检验边界取值方向，字符与位置的「恰等于」必须按规则正确分档。",
     "附件02「搜索标题规范与判定口径」、附件05「敏感词与违禁词词典」；交付物「判定参数与词典」「商品标题优化明细」H-AI列。",
     f"恰压线判例存在：字符={TITLE_MAX}/{TITLE_MAX + 1}、核心词位置={CORE_POS}/{CORE_POS + 1}、覆盖={HIT_P1}/{HIT_P1 + 1}词、合规={COMP_MIN}处；判定误差为0。",
     "LEN口径中英文/数字/标点/空格均计1字符；SEARCH不区分大小写、品牌空格敏感；恰等于阈值按达标侧处理。",
     "把恰60字符当超限、把核心词位置16当前置、大小写不敏感误判品牌变体、词典词漏检或误检、合规词与流量词混淆。"],
    ["P0-P3优先级分级判定",
     f"正确按P0（违禁/超限/核心未命中）>P1（敏感/品牌缺失或变体/核心未前置/覆盖≤{HIT_P1}）>P2（覆盖≤{HIT_P2}或字符<{MIN_LEN_P2}或合规<{COMP_MIN}）>P3顺序判定，分布P0={pri_dist[PRIORITY_NAMES[0]]}、P1={pri_dist[PRIORITY_NAMES[1]]}、P2={pri_dist[PRIORITY_NAMES[2]]}、P3={pri_dist[PRIORITY_NAMES[3]]}，合计{N_SKU}。",
     "分级决定整改批次与资源投入；优先级必须自上而下首个命中生效，多命中只记最高级，不能重复计数或降级。",
     "附件02「优化优先级判定」；交付物「商品标题优化明细」AG列、「分级优化建议」。",
     f"P0={pri_dist[PRIORITY_NAMES[0]]}、P1={pri_dist[PRIORITY_NAMES[1]]}、P2={pri_dist[PRIORITY_NAMES[2]]}、P3={pri_dist[PRIORITY_NAMES[3]]}；合计={N_SKU}。",
     "判定基于当前标题而非优化标题；P0>P1>P2>P3嵌套IF自上而下；每SKU只归属一个优先级。",
     "按优化后标题判优先级、把多命中SKU重复计入多级、阈值方向写反（≤与<混用）、分布合计不等于{N_SKU}。"],
    ["优化标题构造与全通过复核",
     f"为{N_SKU}个SKU输出优化标题：字符≤{TITLE_MAX}、品牌词前置、核心词位置≤{CORE_POS}、5个目标词全覆盖、敏感/违禁/变体清零、合规词≥{COMP_MIN}处；{N_SKU}个优化标题判定全部「通过」。",
     "优化标题是交付核心；只改不判或判不全等于未交付，任何一项不达标都会让该SKU流量测算失真。",
     "附件02判定口径、附件04关键词流量、附件05词典；交付物「商品标题优化明细」E列与AI列。",
     f"优化通过SKU数={sum(1 for s in skus if s['opt_pass'])}/{N_SKU}；优化后覆盖词数=5/5；词典命中=0。",
     "优化标题可重组词序与补充合规词，但目标词必须原样命中（SEARCH口径）；品牌词用规范写法「{BRAND}」。",
     "优化标题仍含违禁/敏感词、目标词改写导致SEARCH不命中、字符超限、品牌变体未清除、只给建议不给成品标题。"],
    ["关键词覆盖核验与加权覆盖率",
     f"按{N_MAP}行SKU×目标词明细核验覆盖：当前标题命中g、优化标题命中h、词类型、30日搜索量、加权覆盖（词量×命中）、词目标SKU数分摊；全店加权覆盖词量{all_wb:.0f}→{all_wa:.0f}，覆盖率{pct6_percent(all_wb, all_vol)}→{pct6_percent(all_wa, all_vol)}。",
     "覆盖率必须按搜索量加权而非按词数平均；高搜索量词未覆盖的损失远大于长尾词，测算口径决定结论可信度。",
     "附件04「关键词流量台账」；交付物「关键词覆盖核验」480行+合计行、「商品标题优化明细」Z-AF列。",
     f"映射行={N_MAP}；覆盖词量前={all_wb:.0f}、后={all_wa:.0f}；目标词量合计={all_vol:.0f}；覆盖率6位小数。",
     "加权覆盖=Σ(词30日搜索量×是否命中)；词目标SKU数k用于曝光分摊=词量/k×命中；覆盖率=覆盖词量÷目标词量。",
     "按词数算覆盖率、忽略搜索量权重、分摊系数用错（未除以目标SKU数）、合计行与明细加总不符。"],
    ["流量测算链路与勾稽闭合",
     f"按曝光→点击（CTR={CTR:.0%}）→成交（CVR={CVR:.0%}）→GMV（品类客单价）逐级测算：曝光{tot_exp_b:.2f}→{tot_exp_a:.2f}、点击{tot_clk_b:.2f}→{tot_clk_a:.2f}、成交{tot_cnv_b:.2f}→{tot_cnv_a:.2f}、GMV{tot_gmv_b:.2f}→{tot_gmv_a:.2f}元、提升{tot_gmv_up:.2f}元；品类级与全店级勾稽差≈0。",
     "测算链路必须逐级可勾稽；点击=曝光×CTR、成交=点击×CVR、GMV=成交×客单价，任何一级断链都会让收益结论不可复核。",
     "附件02「测算口径」、附件04搜索量；交付物「品类流量覆盖分析」H-W列、「商品标题优化明细」AK-AS列。",
     f"CTR={CTR}、CVR={CVR}；全店GMV提升={tot_gmv_up:.2f}元（{pct6_percent(tot_gmv_up, tot_gmv_b)}）；勾稽差容差0.01元。",
     "曝光=Σ分摊词量（词量÷目标SKU数×命中）；客单价按品类取值；金额ROUND_HALF_UP保留2位；占比/率6位小数。",
     "漏乘CTR/CVR任一级、客单价用错品类、GMV=点击×客单价跳级、勾稽差非0未识别、金额小数位不符。"],
    ["违规登记与处置建议",
     f"按词典分类逐条登记{len(reg_entries)}条违规（违禁/敏感/品牌变体），含SKU编码、违规词、词典分类、命中位置（SEARCH口径）、严重度、处置建议与优化标题复检；复检全部「已清除」。",
     "违规处置是合规底线；登记必须可回查到SKU与词典分类，复检列验证优化后清零，不能只写「已处理」。",
     "附件05「敏感词与违禁词词典」；交付物「合规与敏感词检查」。",
     f"违规总数={len(reg_entries)}；复检清零率=100%；分类汇总合计=登记行数。",
     "命中位置为SEARCH 1-based位置；严重度：违禁=高、敏感=中、品牌变体=低；复检针对优化标题E列。",
     "违规词不写原文、命中位置用行号不用字符位置、复检列缺失或未清零、汇总数与明细行数不符。"],
    ["分级建议与落地动作",
     f"输出P0-P3分级统计与处置原则，P0+P1高优先级SKU清单（{sum(1 for s in skus if s['priority'] in (PRIORITY_NAMES[0], PRIORITY_NAMES[1]))}个）含当前/优化标题对照与问题摘要，给出分批上线节奏（首批/二批/全量）与A/B对照建议。",
     "分级建议把判定结果转化为可执行计划；批次安排与A/B验证直接影响整改效果与风险控制。",
     "交付物「分级优化建议」；附件02优先级规则。",
     f"P0+P1清单={sum(1 for s in skus if s['priority'] in (PRIORITY_NAMES[0], PRIORITY_NAMES[1]))}个；批次=首批P0+P1、二批P2、全量P3。",
     "首批覆盖违禁/敏感/品牌/前置/低覆盖等高风险项；每批上线后T+3/T+7复查词典命中、字符数、核心词位置、覆盖率四项。",
     "清单漏列P0/P1、问题摘要与判定列不一致、上线节奏无批次划分、缺A/B对照或复查机制。"],
    ["公式、缓存与汇总闭合",
     f"交付物8表使用真实Excel公式：{N_SKU}行明细判定、{N_MAP}行覆盖核验、8品类SUMIF聚合、优先级嵌套IF、测算链AK-AS列、违规复检SEARCH；公式单元格{len(expected_cache)}个，OOXML缓存回读零误差；SKU/品类/映射行/违规行计数闭合。",
     "方案必须可复算可审计；公式与缓存保证底稿可读、可算、可审，计数与勾稽闭合是硬约束。",
     "附件01-05全部、交付物「判定参数与词典」参数区、「商品标题优化明细」、各汇总表。",
     f"公式单元格={len(expected_cache)}；缓存回读误差=0；SKU={N_SKU}、映射行={N_MAP}、品类=8、违规行={len(reg_entries)}。",
     "公式可采用等效Excel写法，但结果、口径和缓存值不得偏离；覆盖率6dp舍入残差≤0.00001属正常；勾稽差≈0。",
     "只写定性结论不列逐SKU判定、硬编码结果冒充公式、缺缓存值、分项合计不等于总额、勾稽差非0。"],
    ["证据链与词典一致性（加分项）",
     "在完成基础优化外，给出可执行的搜索流量治理建议：高优先级SKU改写后7天A/B对照验证、长尾词按搜索量分层补充、敏感词活动期报备机制、品牌词规范纳入上新质检清单、覆盖率与GMV提升按品类复盘并沉淀词典更新。",
     "高质量方案不仅交付本次标题，还应把词典、判定口径与分级规则沉淀为可复用的搜索治理机制，降低后续标题漂移风险。",
     "交付物「优化报告与后续动作」「分级优化建议」「品类流量覆盖分析」。",
     "至少提出3项可执行建议，且与本次P0-P3分布、品类覆盖差距、违规分布直接对应。",
     "建议可侧重流程、系统或词典治理，但不得改变本次已适用的判定口径、优先级阈值和测算假设。",
     "泛泛写加强培训、未引用具体品类/SKU/数字、建议绕过词典或优先级规则、把建议当成已执行结论。"],
]

spec = {
    "tid": TID,
    "s2": "搜索与站内流量运营工作流",
    "s3": "优化商品搜索标题",
    "industry": "零售电商",
    "meta_hit": False,
    "skill_desc": "",
    "roles": "",
    "ability_options": "",
    "ability": "待领题后按平台技能能力选项勾选（spec-pending）",
    "ability_pick": [],
    "qualification": "8年以上母婴零售搜索流量运营经验，主导过天猫/淘系旗舰店商品搜索标题优化专项；熟悉标题字符与核心词前置判定、品牌词规范与变体识别、敏感/违禁词词典处置、目标关键词搜索量加权覆盖核算、曝光-点击-成交-GMV测算链路与P0-P3分级整改机制，能够把标题优化转化为可审计的Excel工作底稿。",
    "prompt": prompt,
    "attach_list": "；".join(ATTACH_NAMES),
    "long_attach1": "5份附件分别承载优化任务总账与筹备节点、搜索标题规范与判定口径（含字符/核心词/品牌/词典/优先级/测算参数）、96个SKU搜索标题台账、64个目标关键词30日搜索量流量台账、敏感词与违禁词词典及品牌词规范。标题优化必须跨附件关联SKU台账、关键词搜索量、判定口径与词典，缺少任一附件都无法唯一复算覆盖率、优先级分布或GMV测算，因此必须作为长附件提供。",
    "steps": steps,
    "golden": golden,
    "deliverable": deliverable_name,
    "long_attach2": "理想回复附件是完整Excel全店商品搜索标题优化方案，内含96个SKU的字符/核心词/品牌/词典/覆盖判定、P0-P3优先级分布、480行关键词覆盖核验、8品类流量覆盖聚合、违规登记与复检、分级建议与A/B节奏、曝光-点击-成交-GMV测算与勾稽校验，并使用真实公式与缓存值支撑复算；仅文本回复无法承载逐SKU证据链、COUNTIFS/SUMIFS复核和勾稽闭合，因此必须提供。",
    "rubrics": rubrics,
    "online": False,
    "difficulty": "high",
    "position": "搜索与站内流量运营专家",
}
json.dump(spec, open(os.path.join(TMP, "spec.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)

task_md = f'''---
title: 优化商品搜索标题 题目卡片
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 优化商品搜索标题 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 搜索与站内流量运营工作流 |
| 三级Skill | 优化商品搜索标题 |
| 对应岗位 | 待领取后回填（P2，meta_hit=false） |
| 状态 | 待领取 |
| 能力选择 | 待领题后按平台技能能力选项勾选（spec-pending） |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

{ENTITY} {STORE_NAME}（{LEGAL_ENTITY}）全店{N_SKU}个在售商品SKU（{N_CAT}个品类）的搜索标题优化专项：字符上限{TITLE_MAX}、核心词前置≤{CORE_POS}、品牌词「{BRAND}」规范、敏感/违禁词词典处置、品牌变体识别、{N_KW}个目标关键词30日搜索量加权覆盖、合规词平衡、P0-P3分级建议、优化前后曝光→点击→成交→GMV测算与勾稽闭合。任务链路为台账索引→判定口径固化→逐SKU复算→优先级分级→优化标题构造→覆盖核验→流量测算→违规登记→分级建议→公式闭合。

meta 说明：本题为 wave_72 P2，`skill_desc/roles/ability_options` 留空，`ability` 使用占位串，`ability_pick=[]`，`meta_hit=false`。领题后按平台实际能力选项回填 `tmp/form_extra.json`；平台能力选项数量/顺序以领取时为准。

## 关键数字（tmp/stats.json 实算）

- SKU 池：{N_SKU} 个（{N_CAT} 品类×12）；目标词 {N_KW} 个唯一词、{N_MAP} 行 SKU×词映射。
- 优先级分布：P0={pri_dist[PRIORITY_NAMES[0]]}、P1={pri_dist[PRIORITY_NAMES[1]]}、P2={pri_dist[PRIORITY_NAMES[2]]}、P3={pri_dist[PRIORITY_NAMES[3]]}；优化通过 {sum(1 for s in skus if s['opt_pass'])}/{N_SKU}。
- 覆盖率：加权覆盖词量 {all_wb:.0f}→{all_wa:.0f}，覆盖率 {pct6_percent(all_wb, all_vol)}→{pct6_percent(all_wa, all_vol)}。
- 违规：词典类登记 {len(reg_entries)} 条，优化标题复检全部清零。
- 测算：曝光 {tot_exp_b:.2f}→{tot_exp_a:.2f}，GMV {tot_gmv_b:.2f}→{tot_gmv_a:.2f} 元，月提升 {tot_gmv_up:.2f} 元；勾稽差≈0。
- 交付物公式：{len(expected_cache)} 个公式单元格，OOXML 缓存值回读零误差。

## 产物清单

- `attachments/`（5）：{ATTACH_NAMES[0]}、{ATTACH_NAMES[1]}、{ATTACH_NAMES[2]}、{ATTACH_NAMES[3]}、{ATTACH_NAMES[4]}
- `deliverables/`（1）：{deliverable_name}（8 表，真实 Excel 公式+OOXML 缓存）
- `tmp/`：spec.json、gen_data.py、stats.json 及 build 产物
- 顶层：TASK.md、answer.json
- `attempt_input/`：不创建
'''
open(os.path.join(PKG, "TASK.md"), "w", encoding="utf-8").write(task_md)

doc_md = f'''---
title: 优化商品搜索标题 题目档案
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 优化商品搜索标题

## 基本信息

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 搜索与站内流量运营工作流 |
| 三级Skill | 优化商品搜索标题 |
| 对应岗位 | 待领取后回填（P2，meta_hit=false） |
| 场景 | {ENTITY} {STORE_NAME} 全店{N_SKU}个在售SKU搜索标题优化：{N_CAT}品类、{N_KW}目标词、字符/核心词/品牌/词典/覆盖/合规六维判定、P0-P3分级、曝光→点击→成交→GMV测算，输出可审计Excel方案 |
| 状态 | 待领取（答案包已生成） |
| 提交通道 | Xpert mark-v3 表单（豆包区实测回填 → 暂存 → 提交 → 「已完成全部题目」验证） |

## 作答配置

- 能力选择：待领题后按平台技能能力选项勾选（spec-pending）；平台能力选项数量/顺序以领取时为准。
- meta_hit=false：`skill_desc/roles/ability_options` 留空，`ability` 使用占位串，`ability_pick=[]`。领题后按平台实际能力选项回填。
- 难度：高；联网：否；联网时限：否。
- Rubric：10 条（rubrics10 为加分项，见 answer.json 评分标准分组）。

## 场景区隔

- 本题是**全店在售SKU搜索标题优化**（96 SKU、8 品类、64 目标词、词典处置+分级整改+流量测算），与同 s3 可能的标题创作/关键词调研/评价管理题型不同：本题强调逐SKU判定口径、恰压线边界、搜索量加权覆盖与曝光-GMV勾稽，不做链接设计或推广投放。
- 判定口径全部来自附件02/05：字符恰={TITLE_MAX}达标、恰={TITLE_MAX + 1}超限；核心词恰={CORE_POS}前置、恰={CORE_POS + 1}未前置；覆盖恰={HIT_P1}/{HIT_P1 + 1}词分档；合规恰={COMP_MIN}处达标。
- 优化标题必须5/5目标词全覆盖且词典清零；测算链曝光→点击→成交→GMV逐级勾稽差≈0。

## 关键数字（tmp/stats.json 实算）

- SKU 池：{N_SKU} 个（{N_CAT} 品类×12）；唯一目标词 {N_KW} 个、映射行 {N_MAP} 行。
- 优先级：P0={pri_dist[PRIORITY_NAMES[0]]}、P1={pri_dist[PRIORITY_NAMES[1]]}、P2={pri_dist[PRIORITY_NAMES[2]]}、P3={pri_dist[PRIORITY_NAMES[3]]}；优化通过 {sum(1 for s in skus if s['opt_pass'])}/{N_SKU}。
- 覆盖：加权覆盖词量 {all_wb:.0f}→{all_wa:.0f}；覆盖率 {pct6_percent(all_wb, all_vol)}→{pct6_percent(all_wa, all_vol)}。
- 违规：词典类 {len(reg_entries)} 条（违禁{sum(1 for _,_,t in reg_entries if t.startswith('违禁'))}/敏感{sum(1 for _,_,t in reg_entries if t.startswith('敏感'))}/变体{sum(1 for _,_,t in reg_entries if t=='品牌词变体')}），复检清零。
- 测算：曝光 {tot_exp_b:.2f}→{tot_exp_a:.2f}；点击 {tot_clk_b:.2f}→{tot_clk_a:.2f}；成交 {tot_cnv_b:.2f}→{tot_cnv_a:.2f}；GMV {tot_gmv_b:.2f}→{tot_gmv_a:.2f} 元；月提升 {tot_gmv_up:.2f} 元。
- 公式质量：交付物 {len(expected_cache)} 个公式单元格，OOXML 缓存值回读零误差。

## 产物清单

| 目录 | 文件 |
|---|---|
| `attachments/` | {ATTACH_NAMES[0]}, {ATTACH_NAMES[1]}, {ATTACH_NAMES[2]}, {ATTACH_NAMES[3]}, {ATTACH_NAMES[4]} |
| `deliverables/`（GT） | {deliverable_name}（8 表：判定参数与词典/商品标题优化明细/关键词覆盖核验/品类流量覆盖分析/合规与敏感词检查/分级优化建议/优化结论总览/优化报告与后续动作，含真实 Excel 公式与 OOXML 缓存值） |
| `tmp/` | spec.json / gen_data.py / stats.json / build 产物 |

## 生成与验证记录

- `python3 -B answers/{TID}/tmp/gen_data.py`
- `python3 -B tmp/package_template/build_form_assets.py answers/{TID}/tmp/spec.json`
- `python3 -B tmp/qa_package.py answers/{TID}`
- 豆包实验：未实测，待领取后按 SUBMISSION_SOP 执行。
'''
doc_dir = os.path.join(ROOT, "docs", "tasks")
os.makedirs(doc_dir, exist_ok=True)
open(os.path.join(doc_dir, f"{TID}.md"), "w", encoding="utf-8").write(doc_md)

# ============================================================
# 十四、禁用词扫描与 stats.json
# ============================================================
BANNED = ["朵" + "芽", "Do" + "oya", "do" + "oya", "乐" + "购" + "优" + "品"]

def scan_forbidden():
    hits = []
    paths = []
    for base, dirs, files in os.walk(PKG):
        dirs[:] = [d for d in dirs if d != "__pycache__"]
        for fn in files:
            paths.append(os.path.join(base, fn))
    doc_path = os.path.join(doc_dir, f"{TID}.md")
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
            if word.lower() in lower:
                hits.append((os.path.relpath(p, PKG), word))
    return hits

brand_hits = scan_forbidden()
assert not brand_hits, brand_hits[:5]

stats = dict(
    tid=TID, entity=ENTITY, legal_entity=LEGAL_ENTITY,
    store_name=STORE_NAME, generated_date=TODAY,
    data_date=DATA_DATE.isoformat(), exec_start=EXEC_START.isoformat(),
    exec_end=EXEC_END.isoformat(), review_date=REVIEW_DATE.isoformat(),
    launch_date=LAUNCH_DATE.isoformat(), report_date=REPORT_DATE.isoformat(),
    scenario="全店在售SKU搜索标题优化：判定口径+优先级分级+词典处置+覆盖核验+流量测算",
    rules=dict(
        title_max=TITLE_MAX, core_pos=CORE_POS, min_len_p2=MIN_LEN_P2,
        hit_p1=HIT_P1, hit_p2=HIT_P2, comp_min=COMP_MIN,
        ctr=CTR, cvr=CVR, cover_decimals=6, money_decimals=2,
    ),
    pool=dict(
        sku_total=N_SKU, categories=N_CAT, per_category=N_PER_CAT,
        unique_keywords=N_KW, mapping_rows=N_MAP,
    ),
    priority=dict(
        distribution={k: pri_dist[k] for k in PRIORITY_NAMES},
        p0=pri_dist[PRIORITY_NAMES[0]], p1=pri_dist[PRIORITY_NAMES[1]],
        p2=pri_dist[PRIORITY_NAMES[2]], p3=pri_dist[PRIORITY_NAMES[3]],
        opt_pass=sum(1 for s in skus if s["opt_pass"]),
    ),
    coverage=dict(
        target_vol_all=all_vol, cov_vol_before=all_wb, cov_vol_after=all_wa,
        rate_before=pct6_ratio(all_wb, all_vol), rate_after=pct6_ratio(all_wa, all_vol),
        per_category={c[0]: dict(
            target_vol=cat_agg[c[0]]["target_vol"],
            cov_vol_before=cat_agg[c[0]]["cov_vol_b"],
            cov_vol_after=cat_agg[c[0]]["cov_vol_a"],
            rate_before=pct6_ratio(cat_agg[c[0]]["cov_vol_b"], cat_agg[c[0]]["target_vol"]),
            rate_after=pct6_ratio(cat_agg[c[0]]["cov_vol_a"], cat_agg[c[0]]["target_vol"]),
        ) for c in CATS},
    ),
    estimation=dict(
        exp_before=tot_exp_b, exp_after=tot_exp_a,
        click_before=tot_clk_b, click_after=tot_clk_a,
        conv_before=tot_cnv_b, conv_after=tot_cnv_a,
        gmv_before=tot_gmv_b, gmv_after=tot_gmv_a, gmv_uplift=tot_gmv_up,
        uplift_rate=pct6_ratio(tot_gmv_up, tot_gmv_b),
    ),
    violations=dict(
        total=len(reg_entries),
        banned=sum(1 for _, _, t in reg_entries if t.startswith("违禁")),
        sensitive=sum(1 for _, _, t in reg_entries if t.startswith("敏感")),
        brand_variant=sum(1 for _, _, t in reg_entries if t == "品牌词变体"),
        opt_recheck_all_cleared=True,
    ),
    boundary_cases=dict(
        len_equals_max="字符恰=60判达标", len_over="字符恰=61判超限",
        cpos_equals="核心词位置恰=15判前置", cpos_over="核心词位置恰=16判未前置",
        cov_equals_p1="目标词命中恰=2判P1", cov_equals_p2="目标词命中恰=3判P2",
        comp_equals_min="合规词恰=2处达标下限",
    ),
    formula_verification=dict(
        formula_cells=len(expected_cache), cached_formula_nodes=cached_formula_nodes,
        cache_errors=len(formula_errors), semantic_errors=len(semantic_errors),
        zero_error=len(formula_errors) == 0, semantic_zero_error=len(semantic_errors) == 0,
    ),
    files=dict(
        attachments=ATTACH_NAMES, deliverable=deliverable_name,
        attachment_count=len(attachment_paths), deliverable_count=1,
    ),
    items=[dict(
        seq=s["seq"], sku_id=s["sku_id"], cat_code=s["cat_code"], cat_name=s["cat_name"],
        core=s["core"], pname=s["pname"], brand_tier=s["brand_tier"],
        price_band=s["price_band"], status=s["status"],
        list_date=s["list_date"].isoformat() if isinstance(s["list_date"], date) else s["list_date"],
        evidence=s["evidence"], title=s["title"], opt_title=s["opt_title"],
        len_cur=s["metrics"]["len"], len_opt=s["opt_metrics"]["len"],
        cpos_cur=s["metrics"]["cpos"], cpos_opt=s["opt_metrics"]["cpos"],
        cov_cur=len(s["metrics"]["cov"]), cov_opt=len(s["opt_metrics"]["cov"]),
        comp_cur=len(s["metrics"]["comp"]), comp_opt=len(s["opt_metrics"]["comp"]),
        sens_cur=len(s["metrics"]["sens"]), ban_cur=len(s["metrics"]["ban"]),
        var_cur=len(s["metrics"]["var"]),
        priority=s["priority"], opt_pass=s["opt_pass"], action=s["action"],
        target_vol=s["target_vol"], rate_before=s["rate_before"], rate_after=s["rate_after"],
        exp_before=s["exp_before"], exp_after=s["exp_after"],
        gmv_before=s["gmv_before"], gmv_after=s["gmv_after"], gmv_uplift=s["gmv_uplift"],
    ) for s in skus],
    assertions=dict(
        sku_count_is_96=len(skus) == N_SKU,
        cat_count_is_8=N_CAT == 8,
        mapping_rows_is_480=N_MAP == N_SKU * 5,
        unique_keywords_64=N_KW == 64,
        priority_sum_is_96=sum(pri_dist.values()) == N_SKU,
        opt_all_pass=all(s["opt_pass"] for s in skus),
        opt_cov_full=all(len(s["opt_metrics"]["cov"]) == 5 for s in skus),
        opt_cpos_front=all(s["opt_metrics"]["cpos"] is not None and s["opt_metrics"]["cpos"] <= CORE_POS for s in skus),
        boundary_len=len(set(s["metrics"]["len"] for s in skus)) >= 2 and TITLE_MAX in lens and TITLE_MAX + 1 in lens,
        boundary_cpos=CORE_POS in cposes and CORE_POS + 1 in cposes,
        boundary_cov=2 in cov_counts and 3 in cov_counts,
        boundary_comp=COMP_MIN in comp_counts,
        est_click_closure=abs(tot_clk_b - tot_exp_b * CTR) < 1e-6 and abs(tot_clk_a - tot_exp_a * CTR) < 1e-6,
        est_conv_closure=abs(tot_cnv_b - tot_clk_b * CVR) < 1e-6 and abs(tot_cnv_a - tot_clk_a * CVR) < 1e-6,
        cat_gmv_closure=all(abs(sum(s["gmv_before"] for s in skus if s["cat_code"] == c[0]) - sum(s["conv_before"] for s in skus if s["cat_code"] == c[0]) * c[5]) < 1e-4 for c in CATS),
        coverage_after_full=all_wa == all_vol,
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
    "sku": N_SKU, "cats": N_CAT, "keywords": N_KW, "mapping_rows": N_MAP,
    "priority": {k: pri_dist[k] for k in PRIORITY_NAMES},
    "opt_pass": sum(1 for s in skus if s["opt_pass"]),
    "coverage": {"before": all_wb, "after": all_wa, "vol": all_vol},
    "violations": len(reg_entries),
    "gmv": {"before": tot_gmv_b, "after": tot_gmv_a, "uplift": tot_gmv_up},
    "formulas": len(expected_cache),
}, ensure_ascii=False, sort_keys=True))
print("files:", sorted(os.listdir(ATT)), "|", sorted(os.listdir(DEL)))
