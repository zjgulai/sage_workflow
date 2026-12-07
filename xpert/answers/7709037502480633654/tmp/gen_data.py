#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037502480633654 内容种草达人历史表现与品牌安全核验。
棉朵BloomBaby 18个小红书/抖音内容型达人 × 近90天笔记/短视频表现核验。
主线=内容质量/品牌安全/受众可信度复核评分 + 风险识别 + 分层结论 + 种草预算建议；
不以成交GMV为主证据（与同波T2带货成交核验题区隔）。
"""
import json, os, re, sys, zipfile, xml.etree.ElementTree as ET
from collections import Counter
from datetime import date, datetime
from decimal import Decimal, ROUND_HALF_UP
import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.utils.datetime import to_excel

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))
from xlsx_common import autowidth, wrap_all

TID = "7709037502480633654"
ENTITY, COMPANY = "棉朵BloomBaby", "棉朵（上海）母婴科技有限公司"
BASE_DATE = "2026-11-30"                    # 核验基准日：90天窗口已全部关闭
WIN_START, WIN_END = "2026-09-01", "2026-11-29"   # 近90天内容窗口（含首尾）
HIST_START = "2025-12-01"                   # 历史广告密度窗口=近12个月
# ---- 判定阈值（附件01/05给定规则，本脚本只做实算） ----
ENG_BRUSH, LIKE_BRUSH, HQR_BRUSH = 0.12, 0.85, 0.40   # 互赞刷量：互动率>12%且点赞占比>85%且评论质量率<40%
GR_BUY, ENG_BUY = 0.12, 0.04                          # 买粉突增：粉丝增长率>12%且阅读互动率<4%
BR_BOT, CMIN_BOT = 0.30, 50                            # 评论水军：水军评论率>30%且评论总数≥50
LOW_ENG = 0.02                                        # 受众可信度：互动率<2%扣分
GR_HIGH = 0.25                                        # 受众可信度：粉丝增长率>25%扣分
MIN_NOTES, MIN_EXPO = 8, 50000                        # 样本充足：笔记≥8且曝光≥50000
# ---- 评分口径 ----
CQ_W = (0.35, 0.25, 0.20, 0.20)          # 内容质量=互动率/收藏率/评论质量/适配度
CQ_ENG_CAP, CQ_SAVE_CAP = 0.15, 0.08     # 互动率、收藏率得分封顶线
AC_FLAG_PEN = {"brush": 40, "buy": 35, "bot": 25}      # 受众可信度扣分
SCORE_W = (0.40, 0.35, 0.25)             # 综合=内容质量/品牌安全/受众可信度
TIER_BOUNDS = (80.0, 65.0, 50.0)         # 优选/可合作/观察/不建议
POSTS_BY_TIER = {"优选合作": 3, "可合作": 2, "观察合作": 1}   # 建议篇数
TIER_ORDER = ["优选合作", "可合作", "观察合作", "不建议合作", "一票否决", "数据不足"]
# ---- 达人原始数据 ----
# (id, 昵称, 平台, 赛道, 报价元/篇, 样品元/批, 笔记数, 曝光, 阅读, 点赞, 评论, 收藏, 分享,
#  高质量评论数, 独立评论数, 粉丝期初, 粉丝期末, 报备笔记数, 历史广告笔记, 历史总笔记,
#  竞品合作数, 负面舆情数, 功效宣称次数, 母婴适配度0-100)
CREATOR_ROWS = [
 ("K-01","桃桃育儿记","小红书","母婴好物分享",12000,800,12,860000,320000,18000,3200,15000,4100,2600,2900,250000,265000,11,15,140,0,0,0,88),
 ("K-02","米粒妈咪说","抖音","孕产育儿",18000,1000,10,1200000,410000,26000,5100,19000,6800,4300,4600,420000,452000,9,22,160,0,0,0,90),
 ("K-03","小满麻麻","小红书","萌娃日常",9000,600,11,540000,205000,12000,2400,9800,2900,2000,2100,185000,198000,10,12,120,0,0,0,85),
 ("K-04","一颗年糕","小红书","生活方式",15000,900,9,480000,175000,9800,2100,7600,2300,1400,1600,330000,345000,6,28,150,1,0,0,52),
 ("K-05","居家好物研究所","抖音","家居收纳",11000,700,10,620000,225000,13500,2800,11200,3300,1680,2100,275000,290000,6,45,130,2,0,0,58),
 ("K-06","糖糖的幼儿园","小红书","亲子早教",8000,500,8,380000,140000,8200,1700,6800,1900,1200,1250,150000,161000,7,14,110,1,1,0,58),
 ("K-07","美美子日记","抖音","美妆个护",20000,1200,9,950000,330000,17000,3600,14000,4200,2500,2800,510000,528000,6,38,170,1,0,0,60),
 ("K-08","慢生活研究所","小红书","生活方式",10000,600,9,420000,155000,8600,1900,7200,2100,1100,1400,220000,233000,5,36,110,1,0,0,50),
 ("K-09","豆豆麻麻","小红书","萌娃日常",6500,400,9,600000,300000,5200,1200,3000,1200,700,750,125000,145000,6,20,105,0,0,0,40),
 ("K-10","南城小生活","小红书","生活方式",3800,250,5,38000,15000,900,260,700,180,180,210,95000,101000,4,8,60,0,0,0,55),
 ("K-11","毛线与奶瓶","小红书","生活方式",4200,300,6,42000,16000,850,220,650,150,150,170,62000,66500,5,6,55,0,0,0,52),
 ("K-12","奶粉研究员Vivi","小红书","母婴好物分享",14000,900,10,700000,255000,14000,2900,11500,3200,2200,2400,298000,315000,9,16,135,0,0,2,80),
 ("K-13","安安孕产记","抖音","孕产育儿",17000,1100,11,880000,250000,38000,900,1200,400,280,700,452000,475000,10,20,150,0,3,0,78),
 ("K-14","宝宝辅食日记","小红书","母婴好物分享",9500,600,13,980000,290000,48000,1400,4000,1000,400,1100,195000,212000,8,25,115,1,1,1,70),
 ("K-15","都市好物喇叭","抖音","生活方式",5500,350,8,700000,330000,5600,1300,4100,900,700,800,143000,165000,5,40,120,2,1,0,32),
 ("K-16","小鹿妈妈","小红书","母婴好物分享",16000,1000,12,920000,345000,19500,3600,16800,4600,2900,3300,352000,372000,11,14,145,0,0,0,86),
 ("K-17","团团麻麻","抖音","萌娃日常",13000,800,10,1050000,365000,22000,4100,17500,5200,3300,3700,290000,308000,9,18,140,0,0,0,84),
 ("K-18","家有二宝","小红书","家居收纳",7800,450,9,350000,140000,6800,1500,4000,1600,750,1000,174000,185000,6,36,110,1,1,0,35),
]
FIELDS = ["id","name","platform","niche","quote","sample","notes","expo","reads","likes",
          "comments","favs","shares","hqc","ic","fans0","fans1","reported","ad_hist",
          "hist_total","comp","neg","claim","fit"]
D = lambda x: Decimal(str(x))
def money(x): return D(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
def round2(x): return float(D(str(x)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))
def pct6(x): return f"{float(x)*100:.6f}%"

# ---------- 派生指标 / 风险标记 / 评分 / 分层 / 预算 ----------
def grade_cq(eng, save, hqr, fit):
    return round2(CQ_W[0]*min(100.0, eng/CQ_ENG_CAP*100)
                  + CQ_W[1]*min(100.0, save/CQ_SAVE_CAP*100)
                  + CQ_W[2]*hqr*100 + CQ_W[3]*fit)

def grade_bs(rr, ad, cp, neg, claim):
    d_rr = 20 if rr < 0.5 else (10 if rr < 0.7 else 0)
    d_ad = 15 if ad > 0.5 else (8 if ad > 0.3 else 0)
    d_cp = 30 if cp >= 2 else (15 if cp >= 1 else 0)
    d_neg = 15 * neg
    d_claim = min(60, 30 * claim)
    return round2(max(0.0, 100.0 - (d_rr + d_ad + d_cp + d_neg + d_claim)))

def grade_ac(f_brush, f_buy, f_bot, eng, gr):
    pen = (AC_FLAG_PEN["brush"] if f_brush else 0) + (AC_FLAG_PEN["buy"] if f_buy else 0) \
        + (AC_FLAG_PEN["bot"] if f_bot else 0) + (15 if eng < LOW_ENG else 0) \
        + (10 if gr > GR_HIGH else 0)
    return round2(max(0.0, 100.0 - pen))

def tier_of(veto, insuff, score):
    if veto: return "一票否决"
    if insuff: return "数据不足"
    if score >= TIER_BOUNDS[0]: return "优选合作"
    if score >= TIER_BOUNDS[1]: return "可合作"
    if score >= TIER_BOUNDS[2]: return "观察合作"
    return "不建议合作"

CREATORS = []
for i, row in enumerate(CREATOR_ROWS):
    r = dict(zip(FIELDS, row))
    r["idx"] = i
    r["fans_wan"] = r["fans0"] / 10000.0
    # 派生指标（与交付物公式同序同口径）
    r["inter"] = r["likes"] + r["comments"] + r["favs"] + r["shares"]
    r["eng"] = r["inter"] / r["reads"]
    r["save_r"] = r["favs"] / r["reads"]
    r["like_r"] = r["likes"] / r["inter"]
    r["hqr"] = r["hqc"] / r["comments"]
    r["bot_r"] = (r["comments"] - r["ic"]) / r["comments"]
    r["gr"] = (r["fans1"] - r["fans0"]) / r["fans0"]
    r["rr"] = r["reported"] / r["notes"]
    r["ad"] = r["ad_hist"] / r["hist_total"]
    r["suf"] = 1 if (r["notes"] >= MIN_NOTES and r["expo"] >= MIN_EXPO) else 0
    # 风险标记
    r["f_brush"] = int(r["eng"] > ENG_BRUSH and r["like_r"] > LIKE_BRUSH and r["hqr"] < HQR_BRUSH)
    r["f_buy"] = int(r["gr"] > GR_BUY and r["eng"] < ENG_BUY)
    r["f_bot"] = int(r["bot_r"] > BR_BOT and r["comments"] >= CMIN_BOT)
    r["f_claim"] = int(r["claim"] >= 1)
    r["f_insuf"] = 1 - r["suf"]
    r["veto"] = int(r["claim"] >= 1 or r["neg"] >= 2)
    r["insuff"] = int((not r["veto"]) and r["f_insuf"] == 1)
    # 评分
    r["cq"] = grade_cq(r["eng"], r["save_r"], r["hqr"], r["fit"])
    r["bs"] = grade_bs(r["rr"], r["ad"], r["comp"], r["neg"], r["claim"])
    r["ac"] = grade_ac(r["f_brush"], r["f_buy"], r["f_bot"], r["eng"], r["gr"])
    r["score"] = round2(SCORE_W[0]*r["cq"] + SCORE_W[1]*r["bs"] + SCORE_W[2]*r["ac"])
    r["tier"] = tier_of(r["veto"], r["insuff"], r["score"])
    r["posts"] = POSTS_BY_TIER.get(r["tier"], 0)
    r["cost"] = r["quote"] + r["sample"]
    r["budget"] = r["cost"] * r["posts"]
    CREATORS.append(r)

# ---------- 汇总与断言 ----------
CNT_TIER = Counter(c["tier"] for c in CREATORS)
CNT_FLAG = {k: sum(c[k] for c in CREATORS) for k in
            ["f_brush", "f_buy", "f_bot", "f_claim", "f_insuf", "veto", "insuff"]}
BUDGET_TOTAL = sum(c["budget"] for c in CREATORS)
NEG_TOTAL = sum(c["neg"] for c in CREATORS)
COMP_TOTAL = sum(c["comp"] for c in CREATORS)
CLAIM_TOTAL = sum(c["claim"] for c in CREATORS)
REPORTED_TOTAL = sum(c["reported"] for c in CREATORS)
NOTES_TOTAL = sum(c["notes"] for c in CREATORS)
EXPO_TOTAL = sum(c["expo"] for c in CREATORS)
READS_TOTAL = sum(c["reads"] for c in CREATORS)
INTER_TOTAL = sum(c["inter"] for c in CREATORS)
assert len(CREATORS) == 18
assert sum(CNT_TIER.values()) == 18
assert CNT_TIER == {"优选合作": 5, "可合作": 5, "观察合作": 2,
                    "不建议合作": 1, "一票否决": 3, "数据不足": 2}, CNT_TIER
assert CNT_FLAG == {"f_brush": 2, "f_buy": 2, "f_bot": 3, "f_claim": 2,
                    "f_insuf": 2, "veto": 3, "insuff": 2}, CNT_FLAG
assert CLAIM_TOTAL == 3 and NEG_TOTAL == 7 and COMP_TOTAL == 10
assert BUDGET_TOTAL == 367550.0, BUDGET_TOTAL
# 边界安全断言：所有浮点判定量距阈值≥0.002（率）/0.01（占比）/0.3（评分）
EPS_R, EPS_P, EPS_S = 0.002, 0.01, 0.3
for c in CREATORS:
    for v, b in [(c["eng"], ENG_BRUSH), (c["eng"], ENG_BUY), (c["eng"], LOW_ENG),
                 (c["eng"], CQ_ENG_CAP), (c["eng"], 0.15)]:
        assert abs(c["eng"] - b) > EPS_R, (c["id"], "eng", c["eng"], b)
    assert abs(c["like_r"] - LIKE_BRUSH) > EPS_R, (c["id"], "like_r")
    assert abs(c["hqr"] - HQR_BRUSH) > EPS_R, (c["id"], "hqr")
    assert abs(c["gr"] - GR_BUY) > EPS_R and abs(c["gr"] - GR_HIGH) > EPS_R, (c["id"], "gr")
    assert abs(c["bot_r"] - BR_BOT) > EPS_R, (c["id"], "bot_r")
    assert abs(c["save_r"] - CQ_SAVE_CAP) > EPS_R, (c["id"], "save_r")
    assert abs(c["rr"] - 0.5) > EPS_P and abs(c["rr"] - 0.7) > EPS_P, (c["id"], "rr", c["rr"])
    assert abs(c["ad"] - 0.3) > EPS_P and abs(c["ad"] - 0.5) > EPS_P, (c["id"], "ad", c["ad"])
    for b in TIER_BOUNDS:
        assert abs(c["score"] - b) > EPS_S, (c["id"], "score", c["score"], b)
    for s in (c["cq"], c["bs"], c["ac"]):
        assert 0.0 <= s <= 100.0
print("creators=18 tiers:", dict(CNT_TIER))
print("flags:", CNT_FLAG, "neg_total:", NEG_TOTAL, "comp_total:", COMP_TOTAL,
      "claim_total:", CLAIM_TOTAL)
print("budget_total:", BUDGET_TOTAL)
for c in CREATORS:
    print(c["id"], c["tier"], "score=", c["score"], "cq/bs/ac=", c["cq"], c["bs"], c["ac"],
          "flags=", c["f_brush"], c["f_buy"], c["f_bot"], c["f_claim"], c["f_insuf"],
          "veto/insuff=", c["veto"], c["insuff"], "budget=", c["budget"])
# ---------- workbook helpers ----------
HDR = PatternFill("solid", fgColor="1F4E78")
HF = Font(color="FFFFFF", bold=True, size=10)
TF = Font(bold=True, size=12, color="1F4E78")
NF = Font(italic=True, size=9, color="595959")
CACHE, EXPECT = {}, {}
NUM2, PCT6, INT, INTG = '0.00', '0.000000%', '#,##0', '0.000000'
ATT, DEL = os.path.join(PKG, "attachments"), os.path.join(PKG, "deliverables")
for d in (ATT, DEL):
    os.makedirs(d, exist_ok=True)

def put(ws,row,col,val,fmt=None,bold=False,fill=None):
    c = ws.cell(row,col)
    if isinstance(val,tuple) and isinstance(val[0],str) and val[0].startswith("="):
        c.value = val[0]
        key = (ws.title,f"{get_column_letter(col)}{row}")
        CACHE[key] = val[1]
        EXPECT[key] = val[1]
    else:
        c.value = val
    if fmt: c.number_format = fmt
    if bold: c.font = HF if fill else Font(bold=True)
    if fill: c.fill = fill
    c.alignment = Alignment(wrap_text=True,vertical="center",horizontal="right" if fmt else "left")
    return c

def sheet_table(wb,name,title,headers,rows,widths=None,fmts=None,notes=None,start=4):
    ws = wb.create_sheet(name) if wb.sheetnames != ["Sheet"] or wb.active is None or wb.active.title != "Sheet" else wb.active
    if ws.title == "Sheet": ws.title = name
    ws.cell(1,1,title).font = TF
    ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(headers))
    for j,h in enumerate(headers,1): put(ws,3,j,h,bold=True,fill=HDR)
    ws.row_dimensions[3].height = 32
    for i,row in enumerate(rows,start):
        for j,v in enumerate(row,1): put(ws,i,j,v,fmt=(fmts or {}).get(j))
    if widths: autowidth(ws,widths)
    if notes:
        for k,n in enumerate(notes,start+len(rows)):
            ws.cell(k,1,n).font = NF
            ws.merge_cells(start_row=k,start_column=1,end_row=k,end_column=len(headers))
    wrap_all(ws,1)
    ws.freeze_panes = "A4"
    return ws

def save_cached(wb,path):
    wb.save(path)
    if not CACHE: return
    ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    rn = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    ET.register_namespace("",ns)
    with zipfile.ZipFile(path) as z:
        files = {n:z.read(n) for n in z.namelist()}
    wr = ET.fromstring(files["xl/workbook.xml"])
    rel = ET.fromstring(files["xl/_rels/workbook.xml.rels"])
    targets = {}
    for e in rel:
        raw = e.attrib["Target"].lstrip("/")
        targets[e.attrib["Id"]] = raw if raw.startswith("xl/") else "xl/"+raw
    sm = {e.attrib["name"]:targets[e.attrib[f"{{{rn}}}id"]] for e in wr.iter(f"{{{ns}}}sheet")}
    byfile = {}
    for (s,coord),v in CACHE.items(): byfile.setdefault(sm[s],{})[coord] = v
    for fn,vals in byfile.items():
        root = ET.fromstring(files[fn])
        for c in root.iter(f"{{{ns}}}c"):
            if c.attrib.get("r") not in vals: continue
            v = vals[c.attrib["r"]]
            if isinstance(v,str): c.attrib["t"] = "str"
            else: c.attrib.pop("t",None)
            ve = c.find(f"{{{ns}}}v")
            if ve is None: ve = ET.SubElement(c,f"{{{ns}}}v")
            ve.text = str(v) if isinstance(v,str) else repr(float(v))
        files[fn] = ET.tostring(root,encoding="utf-8",xml_declaration=True)
    with zipfile.ZipFile(path,"w",zipfile.ZIP_DEFLATED) as z:
        for n,v in files.items(): z.writestr(n,v)
    CACHE.clear()

# ---------- independent formula semantics validator ----------
class XRange:
    def __init__(self,rows): self.rows=rows; self.flat=[v for row in rows for v in row]
def flatten(value):
    if isinstance(value,XRange): return list(value.flat)
    if isinstance(value,(list,tuple)):
        out=[]
        for item in value: out.extend(flatten(item))
        return out
    return [value]
def xl_round(value,ndigits):
    quantum = Decimal(1).scaleb(-int(ndigits))
    return float(Decimal(str(value)).quantize(quantum,rounding=ROUND_HALF_UP))
def xcountif(rng,criteria): return sum(1 for value in flatten(rng) if value == criteria)
def xcountifs(*args):
    ranges=[flatten(x) for x in args[0::2]]; criteria=args[1::2]
    return sum(1 for i in range(len(ranges[0])) if all(values[i] == criterion for values,criterion in zip(ranges,criteria)))
def xsumif(rng,criteria,sumrng):
    values=flatten(rng); sums=flatten(sumrng)
    return sum((s for value,s in zip(values,sums) if value == criteria),0)
def xsumifs(*args):
    sumrng=flatten(args[0]); ranges=[flatten(x) for x in args[1::2]]; criteria=args[2::2]
    return sum((sumrng[i] for i in range(len(sumrng)) if all(values[i] == criterion for values,criterion in zip(ranges,criteria))),0)
def xvlookup(key,table,col_index,exact=False):
    for row in table.rows:
        if row and row[0] == key: return row[int(col_index)-1]
    raise ValueError(f"VLOOKUP missing key: {key!r}")
def excel_text(value):
    if value is None: return ""
    if isinstance(value,bool): return "TRUE" if value else "FALSE"
    if isinstance(value,(int,float)) and float(value).is_integer(): return str(int(value))
    return str(value)
def split_concat(expr):
    parts=[]; depth=0; in_string=False; start=0; i=0
    while i < len(expr):
        ch=expr[i]
        if ch == '"':
            if in_string and i+1 < len(expr) and expr[i+1] == '"': i += 2; continue
            in_string = not in_string
        elif not in_string:
            if ch == '(': depth += 1
            elif ch == ')': depth -= 1
            elif ch == '&' and depth == 0: parts.append(expr[start:i]); start=i+1
        i += 1
    parts.append(expr[start:])
    return parts
def eval_excel_formula(formula,wb,cache,stack=(),current_sheet=None):
    expr=formula[1:].strip(); parts=split_concat(expr)
    if len(parts)>1: return ''.join(excel_text(eval_excel_expr(part,wb,cache,stack,current_sheet)) for part in parts)
    return eval_excel_expr(expr,wb,cache,stack,current_sheet)
def eval_excel_expr(expr,wb,cache,stack=(),current_sheet=None):
    literals=[]
    def hold(match): literals.append(match.group(0)); return f'__L{len(literals)-1}__'
    expr=re.sub(r'"(?:[^"]|"")*"',hold,expr)
    expr=expr.replace('_xlfn.STDEV.S','STDEV_S')
    pattern=r"'([^']+)'!\$?([A-Z]+\$?\d+)(?::\$?([A-Z]+\$?\d+))?|(?<![A-Z0-9_])\$?([A-Z]+\$?\d+)(?::\$?([A-Z]+\$?\d+))?"
    def ref(match):
        sheet=match.group(1); first=(match.group(2) or match.group(4)).replace('$',''); last=match.group(3) or match.group(5)
        if last: return f'CELL({sheet!r},{first!r},{last.replace("$","")!r})'
        return f'CELL({sheet!r},{first!r})'
    expr=re.sub(pattern,ref,expr)
    expr=expr.replace('<>','!=')
    expr=re.sub(r'(?<![<>!])=(?!=)','==',expr)
    expr=re.sub(r'\bFALSE\b','False',expr); expr=re.sub(r'\bTRUE\b','True',expr)
    for i,literal in enumerate(literals): expr=expr.replace(f'__L{i}__',literal)
    def cell_value(sheet,address):
        sheet=sheet or current_sheet or wb.active.title; key=(sheet,address)
        if key in cache: return cache[key]
        raw=wb[sheet][address].value
        if isinstance(raw,str) and raw.startswith('='):
            if key in stack: raise ValueError('circular formula '+repr(key))
            value=eval_excel_formula(raw,wb,cache,stack+(key,),sheet); cache[key]=value; return value
        if isinstance(raw,(date,datetime)): return float(to_excel(raw))
        return raw
    def cell(sheet,address,end=None):
        sheet=sheet or current_sheet or wb.active.title
        if end:
            return XRange([[cell_value(sheet,c.coordinate) for c in row] for row in wb[sheet][f'{address}:{end}']])
        return cell_value(sheet,address)
    def stdev_s(*args):
        values=[float(v) for v in flatten(args)]; mean=sum(values)/len(values)
        return (sum((v-mean)**2 for v in values)/(len(values)-1))**0.5
    env={'CELL':cell,'IF':lambda condition,yes,no: yes if condition else no,'IFERROR':lambda value,fallback:value,
         'AND':lambda *args: all(flatten(args)),'OR':lambda *args: any(flatten(args)),'ROUND':xl_round,
         'SUM':lambda *args: sum((float(v) for v in flatten(args)),0.0),'COUNTIF':xcountif,'COUNTIFS':xcountifs,
         'SUMIF':xsumif,'SUMIFS':xsumifs,'COUNTA':lambda *args: sum(1 for v in flatten(args) if v not in (None,'')),
         'AVERAGE':lambda *args: sum(float(v) for v in flatten(args))/len(flatten(args)),
         'MIN':lambda *args: min(flatten(args)),'MAX':lambda *args: max(flatten(args)),'STDEV_S':stdev_s,
         'ABS':abs,'VLOOKUP':xvlookup,'LEN':lambda value: len(excel_text(value))}
    return eval(expr,{'__builtins__':{}},env)
def validate_formula_semantics(wb):
    formulas=[(ws.title,c.coordinate,c.value) for ws in wb for row in ws for c in row if c.data_type=='f']
    expected_keys={(s,coord) for (s,coord) in EXPECT}; actual_keys={(s,coord) for s,coord,_ in formulas}
    assert actual_keys == expected_keys,(sorted(actual_keys-expected_keys)[:5],sorted(expected_keys-actual_keys)[:5])
    cache={}; errors=[]; max_error=0.0
    for sheet,coord,formula in formulas:
        got=eval_excel_formula(formula,wb,cache,current_sheet=sheet); expected=EXPECT[(sheet,coord)]
        if isinstance(got,str) or isinstance(expected,str):
            if got != expected: errors.append((sheet,coord,expected,got,formula))
            continue
        diff=abs(float(got)-float(expected)); max_error=max(max_error,diff)
        if diff > 1e-7: errors.append((sheet,coord,expected,got,formula))
    assert not errors,errors[:10]
    return max_error

# ---------- 判定说明文本（交付物用，全部由实算值生成） ----------
def flag_text(c):
    parts = []
    if c["f_brush"]:
        parts.append(f'互赞刷量嫌疑：阅读互动率{c["eng"]*100:.2f}%>{ENG_BRUSH*100:.0f}%、'
                     f'点赞占互动比{c["like_r"]*100:.2f}%>{LIKE_BRUSH*100:.0f}%、'
                     f'评论质量率{c["hqr"]*100:.2f}%<{HQR_BRUSH*100:.0f}%')
    if c["f_buy"]:
        parts.append(f'买粉突增嫌疑：粉丝增长率{c["gr"]*100:.2f}%>{GR_BUY*100:.0f}%且'
                     f'阅读互动率{c["eng"]*100:.2f}%<{ENG_BUY*100:.0f}%')
    if c["f_bot"]:
        parts.append(f'评论区水军嫌疑：水军评论率{c["bot_r"]*100:.2f}%>{BR_BOT*100:.0f}%'
                     f'（评论{c["comments"]}条≥{CMIN_BOT}）')
    if c["f_claim"]:
        parts.append(f'违规功效宣称{c["claim"]}次')
    if c["f_insuf"]:
        parts.append(f'数据样本不足：笔记{c["notes"]}篇<{MIN_NOTES}或曝光{c["expo"]:,}<{MIN_EXPO:,}')
    if c["neg"]:
        parts.append(f'负面舆情{c["neg"]}起')
    if c["comp"]:
        parts.append(f'近90天竞品合作{c["comp"]}次')
    return "；".join(parts) if parts else "未触发风险标记"

def note_text(c):
    return (f'{c["tier"]}：综合评分{c["score"]:.2f}（内容质量{c["cq"]:.2f}/'
            f'品牌安全{c["bs"]:.2f}/受众可信度{c["ac"]:.2f}），'
            f'{flag_text(c)}；建议{c["posts"]}篇/季度，预算{c["budget"]:,.2f}元。')

# ---------- attachments ----------
# 附件01：核验任务书与口径规则
wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"核验任务书",f"{ENTITY} · 内容种草达人历史表现与品牌安全核验任务书",
 ["项目","内容"],[
 ["核验主体",f"{COMPANY}（品牌：{ENTITY}）内容营销团队"],
 ["核验对象","18个小红书/抖音内容型达人（母婴及相邻赛道），核验近90天笔记/短视频表现"],
 ["核验窗口","2026-09-01至2026-11-29（90天，含首尾）；历史广告密度窗口=近12个月（2025-12-01至2026-11-30）"],
 ["核验基准日",BASE_DATE],
 ["核验性质","历史内容表现与品牌安全核验：内容质量/品牌安全/受众可信度三维复核；不以成交GMV为主证据"],
 ["风险识别范围","互赞刷量、买粉突增、评论区水军、违规功效宣称、数据样本不足五类"],
 ["输出要求","分层结论（六档互斥）+种草预算建议，全部数字可由附件独立复算"],
 ["平台能力选项数量/顺序以领取时为准","领题后按form_extra.json索引核对"]],[30,110])
sheet_table(wb,"窗口与指标口径",f"{ENTITY} · 核验窗口与指标口径",["口径项","规则","说明"],[
 ["内容窗口",f"{WIN_START}至{WIN_END}共90天，首尾日均计入","各达人同一窗口，不用自然月拆分"],
 ["历史密度窗口","2025-12-01至2026-11-30共12个月","仅广告密度使用，表现指标仍用90天窗口"],
 ["互动量","点赞+评论+收藏+分享","四类互动合计"],
 ["阅读互动率","互动量÷阅读量","分母为90天阅读合计"],
 ["收藏率","收藏量÷阅读量","衡量内容种草沉淀价值"],
 ["点赞占互动比","点赞÷互动量","互赞刷量识别要件之一"],
 ["评论质量率","高质量评论数÷评论总数","高质量=具体体验/提问/对比类评论"],
 ["水军评论率","（评论总数-独立评论数）÷评论总数","独立评论数为去重后有效评论"],
 ["粉丝增长率","（期末粉丝-期初粉丝）÷期初粉丝","90天窗口口径"],
 ["报备比例","报备笔记数÷近90天笔记数","平台报备/商业合作标记笔记"],
 ["广告密度","历史广告笔记数÷历史总笔记数","近12个月口径"],
 ["样本充足","笔记数≥8且曝光≥50,000","不满足则判定数据样本不足"],
 ["金额精度","Decimal+ROUND_HALF_UP保留2位","比率保留6位小数","评分保留2位小数"],
 ["勾稽要求","分项合计=合计；档位计数合计=18；预算合计=分档预算之和","所有勾稽差必须为0"]],
 [16,52,72])
sheet_table(wb,"统计闭合口径",f"{ENTITY} · 统计闭合口径",["项目","口径","闭合要求"],[
 ["达人覆盖","18个达人全覆盖","逐项判定=18行"],
 ["分层闭合","六档互斥","优选/可合作/观察/不建议/一票否决/数据不足合计=18"],
 ["风险标记","互赞/买粉/水军/宣称/样本不足五类","逐类计数与判定条件一一对应"],
 ["预算闭合","预算合计=Σ（单次成本×建议篇数）","分档小计加总=总计"],
 ["证据闭合","附件04违规/舆情/竞品记录数=附件03对应计数","功效宣称3次、负面舆情7起、竞品合作10次"],
 ["评分闭合","内容质量/品牌安全/受众可信度∈[0,100]","综合评分=加权和，容差±0.01"]],
 [18,52,52])
wb.save(os.path.join(ATT,"附件01_核验任务书与口径规则.xlsx"))

# 附件02：达人基础信息台账
wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"达人基础信息",f"{ENTITY} · 18个内容型达人基础信息台账",
 ["达人ID","昵称","平台","内容赛道","粉丝量（万）","90天合作报价（元/篇）","样品成本（元/批）","建联备注"],
 [[c["id"],c["name"],c["platform"],c["niche"],round(c["fans_wan"],1),c["quote"],c["sample"],
   ["MCN推荐","私信建联","展会直约","老客户转介绍","MCN推荐","私信建联","展会直约","私信建联",
    "MCN推荐","私信建联","老客户转介绍","MCN推荐","私信建联","展会直约","MCN推荐","私信建联",
    "展会直约","老客户转介绍"][c["idx"]]] for c in CREATORS],
 [10,20,10,14,12,18,16,16],{5:"0.0",6:NUM2,7:NUM2},
 ["粉丝量为2026-09-01期初口径（万）；报价为单篇合作底价，不含佣金；样品成本为单批种草样品成本。"])
sheet_table(wb,"口径说明",f"{ENTITY} · 达人基础信息口径",["字段","说明"],[
 ["达人ID","K-01至K-18，核验对象唯一标识"],
 ["平台","小红书/抖音，笔记与短视频合并核验"],
 ["内容赛道","达人主攻内容方向；母婴适配度为90天内母婴相关内容占比评分"],
 ["粉丝量","期初粉丝数（万），与附件03粉丝期初一致"],
 ["合作报价","单篇图文/视频合作底价（元），不含佣金与投流"],
 ["样品成本","单批种草样品成本（元），按一次合作核算"],
 ["建联备注","合作来源渠道，不参与核验判定"]],
 [16,110])
wb.save(os.path.join(ATT,"附件02_达人基础信息台账.xlsx"))

# 附件03：内容表现数据台账
PERF_HEADERS = ["达人ID","昵称","平台","近90天笔记数","近90天曝光","近90天阅读","近90天点赞",
 "近90天评论","近90天收藏","近90天分享","高质量评论数","独立评论数","粉丝期初","粉丝期末",
 "报备笔记数","历史广告笔记数（近12个月）","历史总笔记数（近12个月）","竞品合作笔数（近90天）",
 "负面舆情事件数","功效宣称违规次数","母婴内容适配度评分"]
wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"90天内容表现",f"{ENTITY} · 18达人近90天内容表现台账（2026-09-01至2026-11-29）",
 PERF_HEADERS,
 [[c["id"],c["name"],c["platform"],c["notes"],c["expo"],c["reads"],c["likes"],c["comments"],
   c["favs"],c["shares"],c["hqc"],c["ic"],c["fans0"],c["fans1"],c["reported"],
   c["ad_hist"],c["hist_total"],c["comp"],c["neg"],c["claim"],c["fit"]] for c in CREATORS],
 [10,20,10,13,13,13,12,12,12,11,12,12,12,12,11,17,16,14,12,13,14],
 {j:INT for j in range(4,22)},
 ["曝光/阅读/互动/粉丝为90天窗口合计；高质量评论数与独立评论数由平台评论抽样+人工复核得出；"
  "历史广告笔记与历史总笔记为近12个月口径；功效宣称违规次数为已确认违规条数。"])
sheet_table(wb,"指标口径",f"{ENTITY} · 内容表现指标口径",["字段","口径","说明"],[
 ["近90天笔记数","窗口内发布的图文笔记与短视频合计","含已删除已恢复计入"],
 ["曝光","窗口内内容总曝光量（平台后台口径）","小红书=阅读前曝光，抖音=播放页曝光"],
 ["阅读","窗口内进入正文/完成播放的次数","抖音=2秒以上播放"],
 ["点赞/评论/收藏/分享","窗口内四类互动合计","互动量=四者之和"],
 ["高质量评论数","具体体验、使用反馈、提问对比类评论","抽样+关键词+人工复核"],
 ["独立评论数","去重后有效评论数","剔除重复文案、表情包刷屏、明显水军"],
 ["粉丝期初/期末","2026-09-01与2026-11-29粉丝数","用于粉丝增长率"],
 ["报备笔记数","带平台报备标记或#广告#的笔记数","90天窗口口径"],
 ["历史广告笔记/总笔记","近12个月广告标记笔记÷总笔记","广告密度分子分母"],
 ["竞品合作笔数","近90天与非棉朵系母婴品牌的合作记录数","详见附件04竞品合作记录"],
 ["负面舆情事件数","近90天负面舆情事件条数","详见附件04负面舆情事件"],
 ["功效宣称违规次数","已确认的医疗/功效违规宣称条数","详见附件04功效宣称违规明细"],
 ["母婴内容适配度","0-100评分，90天内容中母婴相关内容占比与质量","评分由内容运营团队给出"]],
 [16,44,72])
wb.save(os.path.join(ATT,"附件03_内容表现数据台账.xlsx"))
# 附件04：风险核查记录（输入证据，不下结论）
wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"功效宣称违规明细",f"{ENTITY} · 违规功效宣称核查明细（近90天）",
 ["记录ID","达人ID","发现日期","平台","笔记/视频标题","宣称原文摘录","违规类型","核查来源"],[
 ["CF-01","K-12","2026-10-08","小红书","新手奶粉选择避坑指南","连续喂养7天，宝宝湿疹明显好转","医疗功效暗示","平台巡查+人工复核"],
 ["CF-02","K-12","2026-11-02","小红书","进口奶粉值不值得买","添加益生元和核苷酸，增强宝宝抵抗力少生病","医疗功效宣称","用户举报+人工复核"],
 ["CF-03","K-14","2026-10-19","小红书","辅食添加第30天记录","坚持喝这款奶粉，宝宝晚上不再半夜哭闹睡整觉","绝对化功效暗示","平台巡查"]],
 [10,10,14,10,26,44,16,20],{3:"yyyy-mm-dd"},
 ["违规类型按《广告法》与平台母婴类目规范判定；宣称原文为截图摘录。"])
sheet_table(wb,"负面舆情事件",f"{ENTITY} · 负面舆情事件记录（近90天）",
 ["记录ID","达人ID","事件日期","平台","事件类型","事件摘要","来源渠道","处置状态"],[
 ["YW-01","K-06","2026-09-15","小红书","质量投诉","家长投诉合作内容与实际园所不符，评论区出现集中差评","微博+小红书评论区","已回复"],
 ["YW-02","K-13","2026-09-28","抖音","粉丝脱粉争议","孕晚期内容被指过度焦虑营销，单日脱粉超5000","抖音热榜+媒体转载","观察中"],
 ["YW-03","K-13","2026-10-11","抖音","合规举报","直播切片被举报涉嫌夸大孕产功效","用户举报","已回复"],
 ["YW-04","K-13","2026-11-05","抖音","质量投诉","推荐的孕妇枕出现批量质量投诉关联讨论","电商平台评价区","观察中"],
 ["YW-05","K-14","2026-10-02","小红书","差评发酵","辅食内容被指抄袭同类账号，评论区质疑声起","小红书评论区","已回复"],
 ["YW-06","K-15","2026-10-25","抖音","合规举报","带货视频被举报价格误导","用户举报","已回复"],
 ["YW-07","K-18","2026-11-12","小红书","粉丝争议","二宝家庭内容被指摆拍，评论区出现脱粉讨论","小红书评论区","观察中"]],
 [10,10,14,10,14,52,24,12],{3:"yyyy-mm-dd"},
 ["事件按首次出现日期归集；同一事件多平台发酵合并为一条。"])
sheet_table(wb,"竞品合作记录",f"{ENTITY} · 竞品合作记录（近90天）",
 ["记录ID","达人ID","竞品品牌","合作形式","内容标题","发布时间","是否报备","备注"],[
 ["JP-01","K-04","康贝优选","报备笔记","秋冬囤货清单","2026-09-20","是","母婴好物赛道"],
 ["JP-02","K-05","安悠宝","报备视频","收纳好物合集","2026-10-08","是","家居赛道"],
 ["JP-03","K-05","初棉社","非报备视频","婴儿床品测评","2026-10-30","否","未标注广告"],
 ["JP-04","K-06","萌孕集","报备笔记","早教玩具分享","2026-09-12","是","亲子早教赛道"],
 ["JP-05","K-07","优护宝","报备视频","敏感肌护肤","2026-10-15","是","美妆个护赛道"],
 ["JP-06","K-08","小淘圈","报备笔记","收纳神器","2026-11-01","是","家居收纳赛道"],
 ["JP-07","K-14","安悠宝","报备笔记","辅食工具推荐","2026-10-22","是","母婴好物赛道"],
 ["JP-08","K-15","康贝优选","报备视频","奶粉调罐测评","2026-10-18","是","母婴好物赛道"],
 ["JP-09","K-15","萌孕集","非报备直播切片","孕产好物","2026-11-08","否","直播切片未报备"],
 ["JP-10","K-18","初棉社","报备笔记","家居收纳","2026-09-28","是","家居赛道"]],
 [10,10,12,14,22,14,10,20],{6:"yyyy-mm-dd"},
 ["竞品品牌均为棉朵BloomBaby同赛道竞品；非报备记录单独提示合规风险。"])
# 评论质量抽样：抽样数=50，按实算 hqr/bot_r 等比缩放生成样本数（四舍五入、钳位）
sheet_table(wb,"评论质量抽样记录",f"{ENTITY} · 评论质量抽样记录（每达人抽样50条）",
 ["达人ID","抽样日期","抽样评论数","高质量评论数","疑似水军/重复评论数","抽样说明"],
 [[c["id"],"2026-11-20",50,
   max(0,min(50,int(round(c["hqr"]*50)))),
   max(0,min(50,int(round(c["bot_r"]*50)))),
   ("高质量评论占比高，互动真实" if c["bot_r"] <= BR_BOT else "疑似重复/水军评论占比偏高")]
  for c in CREATORS],
 [10,14,12,14,18,44],{3:INT,4:INT,5:INT},
 ["抽样为窗口期末最近50条评论的复核样本；高质量与疑似水军数为人工复核口径。"])
sheet_table(wb,"涨粉与互动观测",f"{ENTITY} · 粉丝增长与互动量观测记录",
 ["记录ID","达人ID","观测周期","粉丝净增","前一周期粉丝净增","互动量环比","备注"],[
 ["FP-01","K-09","2026-10-20至2026-11-02",9800,3200,-18,"单周净增占90天增长约49%，同期互动量环比下降"],
 ["FP-02","K-15","2026-10-13至2026-10-26",10500,4100,-22,"单周净增占90天增长约48%，同期互动量环比下降"],
 ["FP-03","K-13","2026-10-06至2026-10-19",5200,2800,-9,"互动结构点赞占比偏高，评论质量偏低"],
 ["FP-04","K-14","2026-10-27至2026-11-09",6100,2600,-14,"点赞占互动比偏高，评论区重复文案较多"],
 ["FP-05","K-10","2026-10-01至2026-10-14",1400,900,-6,"90天笔记仅5篇，曝光样本偏少"],
 ["FP-06","K-11","2026-10-01至2026-10-14",1100,800,-4,"90天笔记仅6篇，曝光样本偏少"]],
 [10,10,20,12,16,12,52],{4:INT,5:INT,6:INT},
 ["观测周期为窗口内粉丝增长最集中的7天；互动量环比为该周相对前一周变化百分比。"])
wb.save(os.path.join(ATT,"附件04_风险核查记录.xlsx"))

# 附件05：评分与分层规则矩阵
wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"风险识别阈值",f"{ENTITY} · 风险识别判定阈值",["风险类型","判定条件（同时满足）","阈值","说明"],[
 ["互赞刷量","阅读互动率>12% 且 点赞占互动比>85% 且 评论质量率<40%","三条件与","点赞注水但评论/收藏真实度低"],
 ["买粉突增","粉丝增长率>12% 且 阅读互动率<4%","两条件与","涨粉快但互动不涨，粉丝质量存疑"],
 ["评论区水军","水军评论率>30% 且 评论总数≥50","两条件与","重复/水军评论占比过高"],
 ["违规功效宣称","功效宣称违规次数≥1","单条件","母婴品类医疗功效宣称红线"],
 ["数据样本不足","笔记数<8 或 曝光<50,000","或条件","样本不足以支撑高置信结论"],
 ["一票否决","功效宣称违规≥1 或 负面舆情事件≥2","或条件","命中即否决，不再进入分档"],
 ["数据不足判定","未否决且样本不足标记=1","与条件","数据不足优先于评分分档"],
 ["受众可信度扣分","互赞-40/买粉-35/水军-25/互动率<2%-15/增长率>25%-10","累计扣分","下限0分"]],
 [16,64,12,64])
sheet_table(wb,"评分规则",f"{ENTITY} · 三维复核评分规则",["评分项","构成","权重/公式","说明"],[
 ["内容质量分","0.35×min(100,互动率÷15%) + 0.25×min(100,收藏率÷8%) + 0.20×评论质量率×100 + 0.20×母婴适配度","权重0.35/0.25/0.20/0.20","互动与收藏衡量内容力，评论质量与适配度衡量种草价值"],
 ["品牌安全分","100-扣分项：报备比例<50%扣20/<70%扣10；广告密度>50%扣15/>30%扣8；竞品合作≥2扣30/=1扣15；负面舆情每起扣15；功效宣称每次扣30（封顶60）","下限0分","合规与舆情风险折算"],
 ["受众可信度分","100-扣分项：互赞40/买粉35/水军25/互动率<2%扣15/增长率>25%扣10","下限0分","粉丝真实性与互动可信度"],
 ["综合评分","0.40×内容质量 + 0.35×品牌安全 + 0.25×受众可信度","保留2位小数","母婴品牌安全权重高于纯内容分"],
 ["分数区间","全部评分∈[0,100]","—","越界按边界截断"]],
 [16,80,24,60])
sheet_table(wb,"分层判定矩阵",f"{ENTITY} · 分层结论判定矩阵（互斥，按优先级）",["档位","适用条件","含义"],[
 ["一票否决","功效宣称违规≥1 或 负面舆情≥2","合规红线，不安排合作"],
 ["数据不足","未否决且（笔记<8 或 曝光<50,000）","样本不足，补充数据后复核"],
 ["优选合作","综合评分≥80","首选种草对象"],
 ["可合作","综合评分≥65且<80","可安排合作"],
 ["观察合作","综合评分≥50且<65","暂缓放量，先试投观察"],
 ["不建议合作","综合评分<50","本轮不建议合作"]],
 [14,64,60])
sheet_table(wb,"预算建议规则",f"{ENTITY} · 种草预算建议规则",["档位","建议篇数","单次成本","建议预算","说明"],[
 ["优选合作","3篇/季度","单篇报价+样品成本","成本×3","优先投放"],
 ["可合作","2篇/季度","单篇报价+样品成本","成本×2","正常合作"],
 ["观察合作","1篇试投","单篇报价+样品成本","成本×1","小预算验证"],
 ["不建议合作","0","—","0","不安排预算"],
 ["一票否决","0","—","0","不安排预算"],
 ["数据不足","0","—","0","复核后再议"],
 ["合计","—","—","Σ各档预算","分档小计加总=总计，差=0"]],
 [14,14,26,14,60])
wb.save(os.path.join(ATT,"附件05_评分与分层规则矩阵.xlsx"))
# ---------- deliverable ----------
SCORE_MEAN = sum(c["score"] for c in CREATORS) / len(CREATORS)
SCORE_MIN = min(c["score"] for c in CREATORS)
SCORE_MAX = max(c["score"] for c in CREATORS)
ENG_MEAN = sum(c["eng"] for c in CREATORS) / len(CREATORS)
GRAND_FANS0 = sum(c["fans0"] for c in CREATORS)
GRAND_FANS1 = sum(c["fans1"] for c in CREATORS)
GRAND_FANS_GROWTH = (GRAND_FANS1 - GRAND_FANS0) / GRAND_FANS0

# 处置建议文本（按档位）
TIER_ADVICE = {
 "优选合作":"优先安排种草合作：按季度3篇节奏投放，优先排期近30天内容位",
 "可合作":"可安排合作：按季度2篇投放，持续观察扣分项是否改善",
 "观察合作":"暂缓放量：先1篇试投观察互动与舆情，达标后再加量",
 "不建议合作":"本轮不建议合作：综合评分低于50，待内容与合规改善后复核",
 "一票否决":"一票否决：合规红线，不安排任何合作预算",
 "数据不足":"数据不足：补充90天内容数据后重新核验再议",
}

# ---- 1. 核验结论总览 ----
wb=openpyxl.Workbook(); ws=wb.active; ws.title="核验结论总览"
ws.cell(1,1,f"{ENTITY} · 内容种草达人历史表现与品牌安全核验报告").font=TF
ws.merge_cells("A1:C1")
params=[
 (3,"核验基准日",BASE_DATE,None),(4,"内容窗口","2026-09-01至2026-11-29（90天）",None),(5,"历史密度窗口","2025-12-01至2026-11-30（12个月）",None),
 (6,"达人总数",18,INT),(7,"互赞刷量线-阅读互动率",ENG_BRUSH,PCT6),(8,"互赞刷量线-点赞占比",LIKE_BRUSH,PCT6),(9,"互赞刷量线-评论质量率",HQR_BRUSH,PCT6),
 (10,"买粉线-粉丝增长率",GR_BUY,PCT6),(11,"买粉线-阅读互动率",ENG_BUY,PCT6),(12,"水军线-水军评论率",BR_BOT,PCT6),(13,"水军线-评论数下限",CMIN_BOT,INT),
 (14,"样本充足线-笔记数",MIN_NOTES,INT),(15,"样本充足线-曝光",MIN_EXPO,INTG),
 (16,"优选合作评分线",TIER_BOUNDS[0],'0.00'),(17,"可合作评分线",TIER_BOUNDS[1],'0.00'),(18,"观察合作评分线",TIER_BOUNDS[2],'0.00'),
]
for row,label,val,fmt in params:
    put(ws,row,1,label,bold=True); put(ws,row,2,val,fmt=fmt)
for j,h in enumerate(["模块","结果","依据"],1): put(ws,21,j,h,bold=True,fill=HDR)
J="'达人逐项核验'"
overview=[
 ["核验达人数",(f"=COUNTA({J}!A4:A21)",len(CREATORS)),"18个达人全覆盖"],
 ["样本充足达人数",(f"=SUM({J}!AI4:AI21)",sum(c["suf"] for c in CREATORS)),"笔记≥8且曝光≥50000"],
 ["样本不足达人数",(f"=SUM({J}!AN4:AN21)",CNT_FLAG["f_insuf"]),"判定数据不足前提"],
 ["优选合作",(f'=COUNTIF({J}!AU4:AU21,"优选合作")',CNT_TIER["优选合作"]),"综合评分≥80"],
 ["可合作",(f'=COUNTIF({J}!AU4:AU21,"可合作")',CNT_TIER["可合作"]),"综合评分65~80"],
 ["观察合作",(f'=COUNTIF({J}!AU4:AU21,"观察合作")',CNT_TIER["观察合作"]),"综合评分50~65"],
 ["不建议合作",(f'=COUNTIF({J}!AU4:AU21,"不建议合作")',CNT_TIER["不建议合作"]),"综合评分<50"],
 ["一票否决",(f'=COUNTIF({J}!AU4:AU21,"一票否决")',CNT_TIER["一票否决"]),"功效宣称或负面舆情≥2"],
 ["数据不足",(f'=COUNTIF({J}!AU4:AU21,"数据不足")',CNT_TIER["数据不足"]),"未否决且样本不足"],
 ["档位合计",("=SUM(B25:B30)",len(CREATORS)),"六档互斥合计=18"],
 ["互赞刷量标记数",(f"=SUM({J}!AJ4:AJ21)",CNT_FLAG["f_brush"]),"三条件同时满足"],
 ["买粉突增标记数",(f"=SUM({J}!AK4:AK21)",CNT_FLAG["f_buy"]),"两条件同时满足"],
 ["评论水军标记数",(f"=SUM({J}!AL4:AL21)",CNT_FLAG["f_bot"]),"两条件同时满足"],
 ["功效宣称标记数",(f"=SUM({J}!AM4:AM21)",sum(1 for c in CREATORS if c["claim"]>=1)),"违规次数≥1的达人数"],
 ["样本不足标记数",(f"=SUM({J}!AN4:AN21)",CNT_FLAG["f_insuf"]),"笔记<8或曝光<50000"],
 ["一票否决标记数",(f"=SUM({J}!AO4:AO21)",CNT_FLAG["veto"]),"硬性合规红线"],
 ["数据不足判定数",(f"=SUM({J}!AP4:AP21)",CNT_FLAG["insuff"]),"未否决且样本不足"],
 ["负面舆情事件合计",(f"=SUM({J}!W4:W21)",NEG_TOTAL),"附件04记录数=7"],
 ["竞品合作记录合计",(f"=SUM({J}!V4:V21)",COMP_TOTAL),"附件04记录数=10"],
 ["功效宣称违规次数合计",(f"=SUM({J}!X4:X21)",CLAIM_TOTAL),"附件04明细数=3"],
 ["综合评分均值",(f"=AVERAGE({J}!AT4:AT21)",SCORE_MEAN),"三维加权综合评分"],
 ["综合评分最高",(f"=MAX({J}!AT4:AT21)",SCORE_MAX),"三维加权综合评分"],
 ["综合评分最低",(f"=MIN({J}!AT4:AT21)",SCORE_MIN),"三维加权综合评分"],
 ["种草预算合计",(f"=SUM({J}!AX4:AX21)",BUDGET_TOTAL),NUM2],
 ["优选合作预算小计",(f'=SUMIF({J}!AU4:AU21,"优选合作",{J}!AX4:AX21)',sum(c["budget"] for c in CREATORS if c["tier"]=="优选合作")),NUM2],
 ["可合作预算小计",(f'=SUMIF({J}!AU4:AU21,"可合作",{J}!AX4:AX21)',sum(c["budget"] for c in CREATORS if c["tier"]=="可合作")),NUM2],
 ["观察合作预算小计",(f'=SUMIF({J}!AU4:AU21,"观察合作",{J}!AX4:AX21)',sum(c["budget"] for c in CREATORS if c["tier"]=="观察合作")),NUM2],
 ["90天互动量合计",(f"=SUM({J}!Z4:Z21)",INTER_TOTAL),INT],
 ["90天曝光合计",(f"=SUM({J}!I4:I21)",EXPO_TOTAL),INT],
 ["90天阅读合计",(f"=SUM({J}!J4:J21)",READS_TOTAL),INT],
 ["90天笔记合计",(f"=SUM({J}!H4:H21)",NOTES_TOTAL),INT],
 ["报备笔记合计",(f"=SUM({J}!S4:S21)",REPORTED_TOTAL),INT],
]
for i,row in enumerate(overview,22):
    for j,v in enumerate(row,1):
        fmt=None
        if j==2:
            fmt = '0.00' if i in (42,43,44) else (NUM2 if i in (45,46,47,48) else INT)
        put(ws,i,j,v,fmt=fmt)
autowidth(ws,[26,20,60]); wrap_all(ws,1)

# ---- 2. 达人逐项核验 ----
ws=wb.create_sheet("达人逐项核验")
dh=["达人ID","昵称","平台","内容赛道","粉丝量（万）","合作报价（元/篇）","样品成本（元/批）",
 "笔记数","曝光","阅读","点赞","评论","收藏","分享","高质量评论数","独立评论数","粉丝期初","粉丝期末",
 "报备笔记数","历史广告笔记数","历史总笔记数","竞品合作数","负面舆情数","功效宣称数","母婴适配度",
 "互动量","阅读互动率","收藏率","点赞占互动比","评论质量率","水军评论率","粉丝增长率","报备比例","广告密度",
 "样本充足","互赞刷量","买粉突增","评论水军","功效宣称标记","样本不足","一票否决","数据不足判定",
 "内容质量分","品牌安全分","受众可信度分","综合评分","最终档位","建议篇数","单次合作成本","建议预算","判定说明"]
ws.cell(1,1,f"{ENTITY} · 18达人逐项核验（指标/标记/评分/档位/预算）").font=TF
ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(dh))
for j,h in enumerate(dh,1): put(ws,3,j,h,bold=True,fill=HDR)
ws.row_dimensions[3].height=44
B="'核验底稿'"
for i,c in enumerate(CREATORS):
    r=4+i; br=4+i
    vals=[]
    # A..Y 输入引用（列位与底稿一致）
    src=[c["id"],c["name"],c["platform"],c["niche"],c["fans_wan"],c["quote"],c["sample"],
         c["notes"],c["expo"],c["reads"],c["likes"],c["comments"],c["favs"],c["shares"],
         c["hqc"],c["ic"],c["fans0"],c["fans1"],c["reported"],c["ad_hist"],c["hist_total"],
         c["comp"],c["neg"],c["claim"],c["fit"]]
    for j,v in enumerate(src,1):
        col=get_column_letter(j)
        vals.append((f"={B}!{col}{br}",v))
    q=f"{r}"
    vals += [
      (f"=K{q}+L{q}+M{q}+N{q}",c["inter"]),
      (f"=Z{q}/J{q}",c["eng"]),
      (f"=M{q}/J{q}",c["save_r"]),
      (f"=K{q}/Z{q}",c["like_r"]),
      (f"=O{q}/L{q}",c["hqr"]),
      (f"=(L{q}-P{q})/MAX(L{q},1)",c["bot_r"]),
      (f"=(R{q}-Q{q})/MAX(Q{q},1)",c["gr"]),
      (f"=S{q}/MAX(H{q},1)",c["rr"]),
      (f"=T{q}/MAX(U{q},1)",c["ad"]),
      (f"=IF(AND(H{q}>=8,I{q}>=50000),1,0)",c["suf"]),
      (f"=IF(AND(AA{q}>0.12,AC{q}>0.85,AD{q}<0.4),1,0)",c["f_brush"]),
      (f"=IF(AND(AF{q}>0.12,AA{q}<0.04),1,0)",c["f_buy"]),
      (f"=IF(AND(AE{q}>0.3,L{q}>=50),1,0)",c["f_bot"]),
      (f"=IF(X{q}>=1,1,0)",c["f_claim"]),
      (f"=IF(AI{q}=0,1,0)",c["f_insuf"]),
      (f"=IF(OR(X{q}>=1,W{q}>=2),1,0)",c["veto"]),
      (f"=IF(AND(AO{q}=0,AN{q}=1),1,0)",c["insuff"]),
      (f"=ROUND(0.35*MIN(100,AA{q}/0.15*100)+0.25*MIN(100,AB{q}/0.08*100)+0.2*AD{q}*100+0.2*Y{q},2)",c["cq"]),
      (f"=ROUND(MAX(0,100-(IF(AG{q}<0.5,20,IF(AG{q}<0.7,10,0))+IF(AH{q}>0.5,15,IF(AH{q}>0.3,8,0))+IF(V{q}>=2,30,IF(V{q}>=1,15,0))+W{q}*15+MIN(60,X{q}*30))),2)",c["bs"]),
      (f"=ROUND(MAX(0,100-(AJ{q}*40+AK{q}*35+AL{q}*25+IF(AA{q}<0.02,15,0)+IF(AF{q}>0.25,10,0))),2)",c["ac"]),
      (f"=ROUND(0.4*AQ{q}+0.35*AR{q}+0.25*AS{q},2)",c["score"]),
      (f"=IF(AO{q}=1,\"一票否决\",IF(AP{q}=1,\"数据不足\",IF(AT{q}>=80,\"优选合作\",IF(AT{q}>=65,\"可合作\",IF(AT{q}>=50,\"观察合作\",\"不建议合作\")))))",c["tier"]),
      (f"=IF(AU{q}=\"优选合作\",3,IF(AU{q}=\"可合作\",2,IF(AU{q}=\"观察合作\",1,0)))",c["posts"]),
      (f"=F{q}+G{q}",c["cost"]),
      (f"=AW{q}*AV{q}",c["budget"]),
      note_text(c),
    ]
    fmts={5:'0.0',6:NUM2,7:NUM2,8:INT,9:INT,10:INT,11:INT,12:INT,13:INT,14:INT,15:INT,16:INT,17:INT,18:INT,
          19:INT,20:INT,21:INT,22:INT,23:INT,24:INT,25:INT,26:INT,27:'0.00',28:PCT6,29:PCT6,30:PCT6,31:PCT6,
          32:PCT6,33:PCT6,34:PCT6,35:PCT6,36:PCT6,37:INT,38:INT,39:INT,40:INT,41:INT,42:INT,43:INT,44:INT,
          45:'0.00',46:'0.00',47:'0.00',48:'0.00',49:INT,50:NUM2,51:NUM2}
    for j,v in enumerate(vals,1):
        put(ws,r,j,v,fmt=fmts.get(j))
put(ws,23,1,"档位分布",bold=True); ws.merge_cells("A23:F23")
for j,h in enumerate(["档位","人数","建议篇数合计","预算合计","说明",""],1): put(ws,24,j,h,bold=True,fill=HDR)
for k,t in enumerate(TIER_ORDER,25):
    put(ws,k,1,t)
    put(ws,k,2,(f'=COUNTIF(AU4:AU21,"{t}")',CNT_TIER[t]),fmt=INT)
    put(ws,k,3,(f'=SUMIF(AU4:AU21,"{t}",AV4:AV21)',sum(c["posts"] for c in CREATORS if c["tier"]==t)),fmt=INT)
    put(ws,k,4,(f'=SUMIF(AU4:AU21,"{t}",AX4:AX21)',sum(c["budget"] for c in CREATORS if c["tier"]==t)),fmt=NUM2)
    put(ws,k,5,TIER_ADVICE[t])
put(ws,31,1,"合计",bold=True)
put(ws,31,2,("=SUM(B25:B30)",18),fmt=INT,bold=True)
put(ws,31,3,("=SUM(C25:C30)",sum(c["posts"] for c in CREATORS)),fmt=INT,bold=True)
put(ws,31,4,("=SUM(D25:D30)",BUDGET_TOTAL),fmt=NUM2,bold=True)
autowidth(ws,[10,20,10,14,11,14,14,9,11,10,9,9,9,9,12,11,11,11,10,13,12,10,10,10,11,9,10,10,10,10,10,10,10,10,10,9,9,9,9,9,9,10,10,10,10,9,13,13,13,60]); wrap_all(ws,1); ws.freeze_panes="A4"

# ---- 3. 风险识别明细 ----
ws=wb.create_sheet("风险识别明细")
rh=["达人ID","互赞刷量","买粉突增","评论水军","功效宣称","样本不足","一票否决","数据不足判定","触发证据与说明","处置建议"]
ws.cell(1,1,f"{ENTITY} · 风险识别明细（五类标记+否决/不足判定）").font=TF
ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(rh))
for j,h in enumerate(rh,1): put(ws,3,j,h,bold=True,fill=HDR)
ws.row_dimensions[3].height=30
for i,c in enumerate(CREATORS):
    r=4+i
    refs=[(f"='达人逐项核验'!A{r}",c["id"]),
          (f"='达人逐项核验'!AJ{r}",c["f_brush"]),(f"='达人逐项核验'!AK{r}",c["f_buy"]),
          (f"='达人逐项核验'!AL{r}",c["f_bot"]),(f"='达人逐项核验'!AM{r}",c["f_claim"]),
          (f"='达人逐项核验'!AN{r}",c["f_insuf"]),(f"='达人逐项核验'!AO{r}",c["veto"]),
          (f"='达人逐项核验'!AP{r}",c["insuff"])]
    vals=refs+[flag_text(c),TIER_ADVICE[c["tier"]]]
    for j,v in enumerate(vals,1): put(ws,r,j,v,fmt=INT if 2<=j<=8 else None)
put(ws,23,1,"标记合计",bold=True); ws.merge_cells("A23:H23")
for j,h in enumerate(["风险类型","标记数","占比","说明","","","",""],1): put(ws,24,j,h,bold=True,fill=HDR)
for k,(name,col) in enumerate([("互赞刷量","AJ"),("买粉突增","AK"),("评论水军","AL"),("功效宣称","AM"),("样本不足","AN")],25):
    put(ws,k,1,name)
    put(ws,k,2,(f"=SUM('达人逐项核验'!{col}4:{col}21)",CNT_FLAG[{"互赞刷量":"f_brush","买粉突增":"f_buy","评论水军":"f_bot","功效宣称":"f_claim","样本不足":"f_insuf"}[name]]),fmt=INT)
    put(ws,k,3,(f"=B{k}/18",CNT_FLAG[{"互赞刷量":"f_brush","买粉突增":"f_buy","评论水军":"f_bot","功效宣称":"f_claim","样本不足":"f_insuf"}[name]]/18),fmt=PCT6)
    put(ws,k,4,"判定条件见附件05风险识别阈值")
autowidth(ws,[10,10,10,10,10,10,10,12,72,44]); wrap_all(ws,1); ws.freeze_panes="A4"

# ---- 4. 预算建议 ----
ws=wb.create_sheet("预算建议")
bh=["达人ID","昵称","平台","最终档位","单次合作成本","建议篇数","建议预算","预算说明"]
ws.cell(1,1,f"{ENTITY} · 种草预算建议（档位×篇数×成本）").font=TF
ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(bh))
for j,h in enumerate(bh,1): put(ws,3,j,h,bold=True,fill=HDR)
for i,c in enumerate(CREATORS):
    r=4+i
    vals=[(f"='达人逐项核验'!A{r}",c["id"]),(f"='达人逐项核验'!B{r}",c["name"]),
          (f"='达人逐项核验'!C{r}",c["platform"]),(f"='达人逐项核验'!AU{r}",c["tier"]),
          (f"='达人逐项核验'!AW{r}",c["cost"]),(f"='达人逐项核验'!AV{r}",c["posts"]),
          (f"='达人逐项核验'!AX{r}",c["budget"]),TIER_ADVICE[c["tier"]]]
    for j,v in enumerate(vals,1): put(ws,r,j,v,fmt=NUM2 if j in (5,7) else INT if j==6 else None)
put(ws,23,1,"档位预算汇总",bold=True); ws.merge_cells("A23:E23")
for j,h in enumerate(["档位","达人数","建议篇数合计","预算合计","说明"],1): put(ws,24,j,h,bold=True,fill=HDR)
for k,t in enumerate(TIER_ORDER,25):
    put(ws,k,1,t)
    put(ws,k,2,(f'=COUNTIF(D4:D21,"{t}")',CNT_TIER[t]),fmt=INT)
    put(ws,k,3,(f'=SUMIF(D4:D21,"{t}",F4:F21)',sum(c["posts"] for c in CREATORS if c["tier"]==t)),fmt=INT)
    put(ws,k,4,(f'=SUMIF(D4:D21,"{t}",G4:G21)',sum(c["budget"] for c in CREATORS if c["tier"]==t)),fmt=NUM2)
    put(ws,k,5,TIER_ADVICE[t])
put(ws,31,1,"合计",bold=True)
put(ws,31,2,("=SUM(B25:B30)",18),fmt=INT,bold=True)
put(ws,31,3,("=SUM(C25:C30)",sum(c["posts"] for c in CREATORS)),fmt=INT,bold=True)
put(ws,31,4,("=SUM(D25:D30)",BUDGET_TOTAL),fmt=NUM2,bold=True)
put(ws,33,1,"预算口径",bold=True)
put(ws,34,1,"单次合作成本=单篇报价+样品成本；建议预算=成本×建议篇数；否决/不足/不建议档预算=0；"
           "预算为种草合作建议额，不含佣金与投流费用。")
ws.merge_cells("A34:H34")
autowidth(ws,[10,20,10,12,16,10,14,56]); wrap_all(ws,1); ws.freeze_panes="A4"

# ---- 5. 核验底稿（公式唯一数据源，全字面量） ----
ws=wb.create_sheet("核验底稿")
ws.cell(1,1,f"{ENTITY} · 核验计算底稿（达人原始数据快照）").font=TF
ws.merge_cells("A1:Y1")
ws.cell(2,1,f"窗口：{WIN_START}至{WIN_END}（90天）；历史密度窗口{HIST_START}至{BASE_DATE}（12个月）；"
              f"粉丝期初=2026-09-01，粉丝期末=2026-11-29。所有表现指标为窗口合计。窗口说明与判定阈值见附件01/05。").font=NF
ws.merge_cells("A2:Y2"); ws.row_dimensions[2].height=30
bh=["达人ID","昵称","平台","内容赛道","粉丝量（万）","合作报价（元/篇）","样品成本（元/批）",
 "笔记数","曝光","阅读","点赞","评论","收藏","分享","高质量评论数","独立评论数","粉丝期初","粉丝期末",
 "报备笔记数","历史广告笔记数","历史总笔记数","竞品合作数","负面舆情数","功效宣称数","母婴适配度"]
for j,h in enumerate(bh,1): put(ws,3,j,h,bold=True,fill=HDR)
ws.row_dimensions[3].height=30
for i,c in enumerate(CREATORS):
    r=4+i
    vals=[c["id"],c["name"],c["platform"],c["niche"],c["fans_wan"],c["quote"],c["sample"],
          c["notes"],c["expo"],c["reads"],c["likes"],c["comments"],c["favs"],c["shares"],
          c["hqc"],c["ic"],c["fans0"],c["fans1"],c["reported"],c["ad_hist"],c["hist_total"],
          c["comp"],c["neg"],c["claim"],c["fit"]]
    fmts={5:'0.0',6:NUM2,7:NUM2,8:INT,9:INT,10:INT,11:INT,12:INT,13:INT,14:INT,15:INT,16:INT,17:INT,
          18:INT,19:INT,20:INT,21:INT,22:INT,23:INT,24:INT,25:INT}
    for j,v in enumerate(vals,1): put(ws,r,j,v,fmt=fmts.get(j))
ws.cell(23,1,"口径：粉丝量（万）=粉丝期初/10000；互动量=点赞+评论+收藏+分享；"
              "高质量评论数与独立评论数为人工复核口径；广告密度分子分母为近12个月。").font=NF
ws.merge_cells("A23:Y23")
autowidth(ws,[10,20,10,14,11,14,14,9,11,10,9,9,9,9,12,11,11,11,10,13,12,10,10,10,11]); wrap_all(ws,1); ws.freeze_panes="A4"

# ---- 6. 统计与核验 ----
ws=wb.create_sheet("统计与核验")
ws.cell(1,1,f"{ENTITY} · 统计闭合与核验说明").font=TF
ws.merge_cells("A1:D1")
for j,h in enumerate(["核验项","公式结果","期望值","说明"],1): put(ws,3,j,h,bold=True,fill=HDR)
SN="'核验底稿'"; JX="'达人逐项核验'"
checks=[
 ("达人覆盖数",(f"=COUNTA({SN}!A4:A21)",18),"18个达人全覆盖"),
 ("档位合计",(f"=COUNTA({JX}!A4:A21)",18),"六档互斥合计=18"),
 ("优选合作数",(f'=COUNTIF({JX}!AU4:AU21,"优选合作")',5),"综合≥80"),
 ("可合作数",(f'=COUNTIF({JX}!AU4:AU21,"可合作")',5),"65≤综合<80"),
 ("观察合作数",(f'=COUNTIF({JX}!AU4:AU21,"观察合作")',2),"50≤综合<65"),
 ("不建议合作数",(f'=COUNTIF({JX}!AU4:AU21,"不建议合作")',1),"综合<50"),
 ("一票否决数",(f'=COUNTIF({JX}!AU4:AU21,"一票否决")',3),"合规红线"),
 ("数据不足数",(f'=COUNTIF({JX}!AU4:AU21,"数据不足")',2),"样本不足"),
 ("互赞刷量数",(f"=SUM({JX}!AJ4:AJ21)",2),"三条件与"),
 ("买粉突增数",(f"=SUM({JX}!AK4:AK21)",2),"两条件与"),
 ("评论水军数",(f"=SUM({JX}!AL4:AL21)",3),"两条件与"),
 ("功效宣称标记数",(f"=SUM({JX}!AM4:AM21)",2),"次数≥1"),
 ("种草预算合计",(f"=SUM({JX}!AX4:AX21)",BUDGET_TOTAL),"分档小计加总=总计"),
 ("评分区间违规数",(f"=COUNTIF({JX}!AQ4:AQ21,\">100\")+COUNTIF({JX}!AR4:AR21,\">100\")+COUNTIF({JX}!AS4:AS21,\">100\")+COUNTIF({JX}!AQ4:AQ21,\"<0\")+COUNTIF({JX}!AR4:AR21,\"<0\")+COUNTIF({JX}!AS4:AS21,\"<0\")",0),"评分∈[0,100]"),
 ("底稿↔核验曝光勾稽",(f"=ROUND(SUM({SN}!I4:I21)-SUM({JX}!I4:I21),0)",0),"底稿=核验引用，差=0"),
]
for i,(name,(fml,exp),note) in enumerate(checks,4):
    put(ws,i,1,name); put(ws,i,2,(fml,exp)); put(ws,i,3,exp); put(ws,i,4,note)
notes=["勾稽要求：档位六档合计=18；风险标记计数与判定条件一一对应；预算合计=分档小计加总。",
 "底稿为公式唯一数据源：达人逐项核验A-Y列全部为底稿引用，Z列起为派生公式。",
 "评分复核：内容质量/品牌安全/受众可信度∈[0,100]，综合评分=0.40/0.35/0.25加权和。",
 "本报告基准日2026-11-30，18个达人90天窗口已全部关闭；预算为种草合作建议额，不含佣金与投流。"]
for k,n in enumerate(notes,22):
    ws.cell(k,1,n).font=NF; ws.merge_cells(start_row=k,start_column=1,end_row=k,end_column=4)
autowidth(ws,[22,16,14,60]); wrap_all(ws,1); ws.freeze_panes="A4"
err=validate_formula_semantics(wb)
print("formula_semantics_max_error=",err)
out=os.path.join(DEL,"达人历史表现核验与种草预算建议.xlsx")
save_cached(wb,out)
print("saved",out)

# ---------- 品牌禁词扫描（全部产出xlsx的XML层） ----------
BAD_WORDS=["朵"+"芽","Do"+"oya","do"+"oya","DO"+"OYA","乐"+"购"+"优"+"品"]
produced=sorted(__import__("glob").glob(os.path.join(ATT,"*.xlsx")))+[out]
for p in produced:
    with zipfile.ZipFile(p) as z:
        blob=b"".join(z.read(n) for n in z.namelist() if n.endswith(".xml") or n.endswith(".rels"))
    for w in BAD_WORDS:
        assert w.encode("utf-8") not in blob, (os.path.basename(p),w)
print("brand scan ok:",len(produced),"files")

# ---------- stats.json ----------
stats={
 "tid":TID,"entity":ENTITY,"company":COMPANY,"base_date":BASE_DATE,
 "window":{"start":WIN_START,"end":WIN_END,"days":90,"hist_start":HIST_START},
 "creators":len(CREATORS),
 "tiers":{k:CNT_TIER[k] for k in TIER_ORDER},
 "flags":{"互赞刷量":CNT_FLAG["f_brush"],"买粉突增":CNT_FLAG["f_buy"],"评论水军":CNT_FLAG["f_bot"],
          "功效宣称":CNT_FLAG["f_claim"],"样本不足":CNT_FLAG["f_insuf"],
          "一票否决":CNT_FLAG["veto"],"数据不足判定":CNT_FLAG["insuff"]},
 "totals":{"neg_events":NEG_TOTAL,"comp_records":COMP_TOTAL,"claim_violations":CLAIM_TOTAL,
           "reported_notes":REPORTED_TOTAL,"notes":NOTES_TOTAL,"expo":EXPO_TOTAL,
           "reads":READS_TOTAL,"interactions":INTER_TOTAL,
           "fans0":GRAND_FANS0,"fans1":GRAND_FANS1,"fans_growth":float(GRAND_FANS_GROWTH)},
 "budget_total":BUDGET_TOTAL,
 "budget_by_tier":{t:sum(c["budget"] for c in CREATORS if c["tier"]==t) for t in TIER_ORDER},
 "posts_total":sum(c["posts"] for c in CREATORS),
 "score":{"mean":SCORE_MEAN,"min":SCORE_MIN,"max":SCORE_MAX},
 "eng_mean":ENG_MEAN,
 "thresholds":{"eng_brush":ENG_BRUSH,"like_brush":LIKE_BRUSH,"hqr_brush":HQR_BRUSH,
   "gr_buy":GR_BUY,"eng_buy":ENG_BUY,"br_bot":BR_BOT,"cmin_bot":CMIN_BOT,
   "low_eng":LOW_ENG,"gr_high":GR_HIGH,"min_notes":MIN_NOTES,"min_expo":MIN_EXPO,
   "cq_caps":{"eng":CQ_ENG_CAP,"save":CQ_SAVE_CAP},"score_w":SCORE_W,"tier_bounds":TIER_BOUNDS,
   "posts_by_tier":POSTS_BY_TIER},
 "per_creator":[{"id":c["id"],"name":c["name"],"platform":c["platform"],"niche":c["niche"],
   "fans_wan":c["fans_wan"],"quote":c["quote"],"sample":c["sample"],
   "notes":c["notes"],"expo":c["expo"],"reads":c["reads"],"inter":c["inter"],
   "eng":c["eng"],"save_r":c["save_r"],"like_r":c["like_r"],"hqr":c["hqr"],"bot_r":c["bot_r"],
   "gr":c["gr"],"rr":c["rr"],"ad":c["ad"],"suf":c["suf"],
   "f_brush":c["f_brush"],"f_buy":c["f_buy"],"f_bot":c["f_bot"],"f_claim":c["f_claim"],
   "veto":c["veto"],"insuff":c["insuff"],"cq":c["cq"],"bs":c["bs"],"ac":c["ac"],
   "score":c["score"],"tier":c["tier"],"posts":c["posts"],"cost":c["cost"],
   "budget":c["budget"]} for c in CREATORS],
 "attachments":["附件01_核验任务书与口径规则.xlsx","附件02_达人基础信息台账.xlsx",
   "附件03_内容表现数据台账.xlsx","附件04_风险核查记录.xlsx","附件05_评分与分层规则矩阵.xlsx"],
 "deliverable":"达人历史表现核验与种草预算建议.xlsx",
 "formula_semantics_max_error":err,
}
with open(os.path.join(HERE,"stats.json"),"w",encoding="utf-8") as fo:
    json.dump(stats,fo,ensure_ascii=False,indent=1)
print("stats.json written")
