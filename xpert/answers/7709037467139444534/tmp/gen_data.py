#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037467139444534 月度商品需求异常识别（P1 组三：识别商品需求异常）。

棉朵BloomBaby 月度例行扫描：20个SKU×12个月销量序列（2025-11~2026-10），
评估窗=近6个完整月（2026-05~2026-10），识别突增/突降/断货错位三类异常，
分级（确认异常/疑似异常/误报）并输出处置建议。本题只做识别分级，不做调整值计算（与T4区隔）。
"""
import json, os, re, sys, zipfile, xml.etree.ElementTree as ET
from collections import Counter
from datetime import date, datetime
from statistics import mean, stdev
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

TID = "7709037467139444534"
ENTITY, COMPANY = "棉朵BloomBaby", "棉朵（上海）母婴科技有限公司"
ATT, DEL = os.path.join(PKG, "attachments"), os.path.join(PKG, "deliverables")
for d in (ATT, DEL):
    os.makedirs(d, exist_ok=True)
D = lambda x: Decimal(str(x))
def money(x): return D(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
def pct6(x): return f"{float(x)*100:.6f}%"

MONTHS = ["2025-11","2025-12","2026-01","2026-02","2026-03","2026-04",
          "2026-05","2026-06","2026-07","2026-08","2026-09","2026-10"]
EVAL_IDXS = list(range(6, 12))          # 评估窗 2026-05 ~ 2026-10
PRIOR = 6                                # 基线窗=评估月前连续6个自然月
MIN_BASE = 3                             # 有效基线最少月份数
FULL_BASE = 6                            # 完整基线月份数
SURGE_HI, SURGE_LO = 1.5, 0.5            # 突增/突降原始阈值（对基线均值）
Z_GATE = 3.0                             # 3σ 门槛
STOCK_MIN_DAYS = 7                       # 断货错位最少断货天数
STOCK_SALES_CAP = 0.5                    # 断货错位销量上限（对基线均值）
BAND_UP_C, BAND_UP_S = 1.3, 1.1          # 突增分级带 D>1.3确认 / >1.1疑似
BAND_DN_C, BAND_DN_S = 0.7, 0.9          # 突降分级带 D<0.7确认 / <0.9疑似
PROXY_C, PROXY_S = 0.8, 0.5              # 断货错位需求代理比带
SCAN_LABEL = "2026-10月度例行扫描"

# SKU: id, name, category, 上架日期, first_idx(首个有数据月份idx), base(月均销量), alt(高波动)
SKUS = [
 ("SKU-01","新生儿纯棉连体衣","服饰","2026-08-20",9,420,False),
 ("SKU-02","云朵A类纸尿裤XL码","纸尿裤","2025-08-15",0,680,False),
 ("SKU-03","优萃幼儿配方奶粉3段","奶粉","2025-09-01",0,520,False),
 ("SKU-04","柔棉巾80抽×6包","棉柔巾","2025-10-12",0,300,False),
 ("SKU-05","优萃幼儿配方奶粉2段","奶粉","2025-07-20",0,610,False),
 ("SKU-06","秋冬加厚连体睡衣","秋冬服饰","2025-09-25",0,240,False),
 ("SKU-07","防胀气宽口径奶瓶240ml","喂养瓶","2025-08-30",0,350,False),
 ("SKU-08","初生宝宝包被","包被","2026-09-05",10,180,False),
 ("SKU-09","婴儿护脊床围120cm","寝具","2025-11-08",0,260,False),
 ("SKU-10","早教布书摇铃","玩具","2025-10-18",0,190,False),
 ("SKU-11","夜用纸尿裤L码","纸尿裤","2025-09-10",0,540,True),
 ("SKU-12","纯水柔湿巾80抽","湿巾","2025-08-22",0,280,False),
 ("SKU-13","加厚湿巾便携装","湿巾","2025-10-05",0,320,False),
 ("SKU-14","儿童物理防晒霜SPF30","防晒","2025-07-15",0,150,False),
 ("SKU-15","超柔棉柔巾大包装","棉柔巾","2026-05-08",6,260,False),
 ("SKU-16","宝宝学饮杯套装","儿童餐具","2025-09-28",0,210,False),
 ("SKU-17","婴儿磨牙硅胶棒","磨牙玩具","2026-07-15",8,170,False),
 ("SKU-18","小学生书包减负款","文具书包","2025-10-22",0,230,False),
 ("SKU-19","婴儿防晒乳SPF50","防晒","2025-08-08",0,140,False),
 ("SKU-20","优萃幼儿配方奶粉1段","奶粉","2025-09-18",0,590,False),
]
NSKU = len(SKUS)
CATS = sorted({s[2] for s in SKUS})

PAT12 = [1.00,1.05,0.96,1.03,0.98,1.06,0.97,1.02,1.00,0.95,1.04,0.99]
SEARCH_PAT = [1.02,0.98,1.03,0.97,1.01,0.99,1.04,0.96,1.00,1.02,0.98,1.01]

# 断货事件（历史3起 + 评估窗内3起）；(sku_idx, month_idx) -> 当月断货天数
STOCK_EVENTS = [
 ("ST-01","SKU-03","2026-01-01","2026-01-31",31,"奶粉3段供应商到货延迟，整月断货"),
 ("ST-02","SKU-10","2026-03-01","2026-03-31",31,"摇铃主推款春节后补货延迟，整月断货"),
 ("ST-03","SKU-12","2026-04-01","2026-04-30",30,"湿巾渠道库存归集，整月断货"),
 ("ST-04","SKU-16","2026-08-10","2026-08-21",12,"学饮杯套装8月中旬断货12天，月内部分断货"),
 ("ST-05","SKU-20","2026-09-01","2026-09-30",30,"奶粉1段9月断货整月，需求代理同步观察"),
 ("ST-06","SKU-09","2026-10-01","2026-10-31",31,"床围10月整月断货，搜索需求未同步下跌"),
]
STOCK_DAYS = {}
# 断货天数矩阵按事件覆盖月份写入（事件均为整月或单月内，直接落到对应月份）
EVENT_MONTH = {"ST-01":2,"ST-02":4,"ST-03":5,"ST-04":9,"ST-05":10,"ST-06":11}
for eid,sid,start,end,days,note in STOCK_EVENTS:
    i = next(i for i,s in enumerate(SKUS) if s[0]==sid)
    m = EVENT_MONTH[eid]
    STOCK_DAYS[(i,m)] = days
assert len(STOCK_DAYS)==6

# 促销活动：品类范围 + 月份区间 + 预期拉动系数
PROMO_EVENTS = [
 ("ACT-01","618年中囤货节",{"棉柔巾","湿巾"},[6,7],1.35,"年中大促，棉柔巾/湿巾品类拉动"),
 ("ACT-02","暑期防晒狂欢节",{"防晒"},[8,9],1.40,"盛夏防晒旺季活动"),
 ("ACT-03","开学季文具节",{"文具书包"},[10,10],1.45,"开学季书包集中采购"),
 ("ACT-04","秋季换季囤货节",{"秋冬服饰","寝具","包被"},[11,11],1.30,"换季保暖品类囤货"),
]
# 季节指数：品类 × 12个月（默认1.00，仅季节性品类有波动）
SEASON_TABLE = {
 "纸尿裤":[1.00]*12,"奶粉":[1.00]*12,"棉柔巾":[1.00]*12,"湿巾":[1.00]*12,
 "喂养瓶":[1.00]*12,"玩具":[1.00]*12,"儿童餐具":[1.00]*12,"磨牙玩具":[1.00]*12,
 "文具书包":[1.00]*12,"服饰":[1.00]*12,
 "秋冬服饰":[1.50,1.60,1.55,1.40,1.20,1.05,0.95,0.90,0.85,0.90,1.20,1.60],
 "包被":[1.10,1.15,1.10,1.00,0.95,0.90,0.85,0.85,0.90,1.00,1.15,1.30],
 "寝具":[1.00,1.00,0.95,0.95,1.00,1.05,1.05,1.05,1.05,1.10,1.15,1.15],
 "防晒":[0.50,0.50,0.60,0.70,0.85,1.20,1.60,1.80,1.70,1.20,0.60,0.50],
}
assert set(SEASON_TABLE) == set(CATS), (set(SEASON_TABLE)^set(CATS))

# ---------- 生成销量序列（输入数据） ----------
sales = {}
for i,s in enumerate(SKUS):
    _,_,_,_,first,base,alt = s
    for m in range(12):
        if m < first:
            sales[(i,m)] = None
        elif alt:
            sales[(i,m)] = int(round(base * (0.75 if m % 2 == 0 else 1.25)))
        else:
            sales[(i,m)] = int(round(base * PAT12[(m + i) % 12]))

# 断货月销量：整月断货=0，部分断货按基线比例
for (i,m),days in STOCK_DAYS.items():
    if (i,m)==(15,9):
        pv=[sales[(i,k)] for k in range(m-6,m) if sales[(i,k)] is not None]
        sales[(i,m)] = int(round(mean(pv)*0.40))
    else:
        sales[(i,m)] = 0

# 促销/季节/搜索指数矩阵
PROMO = {}; SEASON = {}; SEARCH = {}
for i,s in enumerate(SKUS):
    _,_,cat,_,first,base,_ = s
    for m in range(12):
        lifts=[ev[4] for ev in PROMO_EVENTS if cat in ev[2] and ev[3][0]<=m<=ev[3][1]]
        assert len(lifts)<=1, (i,m,lifts)
        PROMO[(i,m)] = lifts[0] if lifts else 1.0
        SEASON[(i,m)] = SEASON_TABLE[cat][m]
        if m < first:
            SEARCH[(i,m)] = None
        else:
            SEARCH[(i,m)] = int(round(base*10*SEARCH_PAT[(m + i*3) % 12]))

# ---------- 评估月异常覆写（按SKU×月序应用，保证级联可复算） ----------
# (sku_idx, eval_month_idx, 目标比率)；stockout 销量已在上面处理
ANOMALY_PLAN = [
 (1,9,1.75),    # SKU-02 纸尿裤XL 2026-08 突增→确认
 (3,7,1.58),    # SKU-04 棉柔巾 2026-06 突增→疑似（618部分解释）
 (4,10,0.32),   # SKU-05 奶粉2段 2026-09 突降→确认
 (5,11,1.90),   # SKU-06 秋冬服饰 2026-10 突增→误报（季节+促销）
 (6,10,0.30),   # SKU-07 喂养瓶 2026-09 突降→确认
 (9,11,1.66),   # SKU-10 玩具 2026-10 突增→确认
 (10,11,1.55),  # SKU-11 高波动基线 2026-10 比率过线但z门槛不过→不触发
 (12,7,0.30),   # SKU-13 湿巾 2026-06 促销期突降→确认
 (13,11,0.42),  # SKU-14 防晒 2026-10 淡季突降→疑似
 (14,10,2.00),  # SKU-15 棉柔巾大包装 2026-09 部分基线突增→疑似(封顶)
 (16,11,2.20),  # SKU-17 磨牙玩具 2026-10 基线不足突增→疑似(封顶)
 (17,10,1.53),  # SKU-18 文具书包 2026-09 促销压线突增→误报
 (18,8,2.40),   # SKU-19 防晒 2026-07 旺季峰值突增→误报
]
def prior_sales(i,e):
    return [sales[(i,m)] for m in range(e-PRIOR,e) if sales[(i,m)] is not None]
for i,e,ratio in ANOMALY_PLAN:
    mu = mean(prior_sales(i,e))
    sales[(i,e)] = int(round(mu*ratio))
# 新品无基线SKU强销量（不进入评估，仅观察清单）
for i,e in [(0,11),(7,11)]:
    first = SKUS[i][4]
    pv=[sales[(i,m)] for m in range(first,e) if sales[(i,m)] is not None]
    sales[(i,e)] = int(round(mean(pv)*2.2))

# 断货错位需求代理覆写：搜索指数=基线均值×目标比率
for (i,e),proxy in [((8,11),0.90),((15,9),0.65),((19,10),0.40)]:
    sv=[SEARCH[(i,m)] for m in range(e-PRIOR,e) if SEARCH[(i,m)] is not None]
    SEARCH[(i,e)] = int(round(mean(sv)*proxy))

# ---------- Python 引擎（与交付物公式同口径） ----------
CELL=[]
for i in range(NSKU):
    for e in EVAL_IDXS:
        pv = prior_sales(i,e); n=len(pv)
        mu = mean(pv) if n else 0.0
        sigma = stdev(pv) if n>=2 else 0.0
        xv = sales[(i,e)]
        x = xv if xv is not None else 0
        days = STOCK_DAYS.get((i,e),0)
        pr, se = PROMO[(i,e)], SEASON[(i,e)]
        E = pr*se
        mu_eff = mu if n>=MIN_BASE else 0.0   # 与公式 IF(H>=3,AVERAGE,0) 一致
        expected = mu_eff*E
        Dv = (x/expected) if (n>=MIN_BASE and expected) else 0.0
        if n < MIN_BASE:
            raw = "无基线"
        elif days >= STOCK_MIN_DAYS and x <= STOCK_SALES_CAP*mu:
            raw = "断货错位"
        elif x >= SURGE_HI*mu and (x-mu) >= Z_GATE*sigma:
            raw = "突增"
        elif x <= SURGE_LO*mu and (mu-x) >= Z_GATE*sigma:
            raw = "突降"
        else:
            raw = "正常"
        sv=[SEARCH[(i,m)] for m in range(e-PRIOR,e) if SEARCH[(i,m)] is not None]
        se_now = SEARCH[(i,e)]
        proxy = (se_now/mean(sv)) if (n>=MIN_BASE and sv and se_now is not None) else 0.0
        if raw in ("无基线","正常"):
            grade = "—"
        elif raw == "断货错位":
            if proxy >= PROXY_C and n >= FULL_BASE: grade = "确认异常"
            elif proxy >= PROXY_S: grade = "疑似异常"
            else: grade = "误报"
        elif raw == "突增":
            if Dv > BAND_UP_C and n >= FULL_BASE: grade = "确认异常"
            elif Dv > BAND_UP_S: grade = "疑似异常"
            else: grade = "误报"
        else:  # 突降
            if Dv < BAND_DN_C and n >= FULL_BASE: grade = "确认异常"
            elif Dv < BAND_DN_S: grade = "疑似异常"
            else: grade = "误报"
        CELL.append(dict(i=i,e=e,row=4+i*len(EVAL_IDXS)+(e-EVAL_IDXS[0]),n=n,mu=mu,sigma=sigma,
                         x=xv,days=days,promo=pr,season=se,E=E,expected=expected,D=Dv,
                         raw=raw,proxy=proxy,grade=grade,
                         base_state=("完整" if n>=FULL_BASE else ("部分" if n>=MIN_BASE else "无基线"))))

EXPECTED = {
 (1,9):("突增","确认异常"),(3,7):("突增","疑似异常"),(4,10):("突降","确认异常"),
 (5,11):("突增","误报"),(6,10):("突降","确认异常"),(8,11):("断货错位","确认异常"),
 (9,11):("突增","确认异常"),(12,7):("突降","确认异常"),(13,11):("突降","疑似异常"),
 (14,10):("突增","疑似异常"),(15,9):("断货错位","疑似异常"),(16,11):("突增","疑似异常"),
 (17,10):("突增","误报"),(18,8):("突增","误报"),(19,10):("断货错位","误报"),
}
got = {(c["i"],c["e"]):(c["raw"],c["grade"]) for c in CELL if c["raw"] not in ("正常","无基线")}
assert got == EXPECTED, {k:(got.get(k),EXPECTED.get(k)) for k in set(got)|set(EXPECTED) if got.get(k)!=EXPECTED.get(k)}
CAND = [c for c in CELL if c["raw"] not in ("正常","无基线")]
assert len(CELL)==NSKU*len(EVAL_IDXS)==120
EVAL_N = sum(1 for c in CELL if c["n"]>=MIN_BASE)
NOBL = len(CELL)-EVAL_N
G_CNT = Counter(c["grade"] for c in CAND)
T_CNT = Counter(c["raw"] for c in CAND)
NORM = sum(1 for c in CELL if c["raw"]=="正常")
assert (len(CAND),EVAL_N,NOBL,NORM)==(15,100,20,85)
assert (G_CNT["确认异常"],G_CNT["疑似异常"],G_CNT["误报"])==(6,5,4)
assert (T_CNT["突增"],T_CNT["突降"],T_CNT["断货错位"])==(8,4,3)
NEW_SKU = [i for i,s in enumerate(SKUS) if s[4]>=9]           # 上架不足3个基线月
PART_SKU = [i for i,s in enumerate(SKUS) if 6<=s[4]<=8]       # 部分基线SKU
assert NEW_SKU==[0,7] and PART_SKU==[14,16]
BOUNDARY_TAG = {
 (5,11):"季节性波动判例",(17,10):"促销期峰值压线判例",(3,7):"促销部分解释判例",
 (12,7):"促销期暴跌判例",(13,11):"淡季基线判例",(14,10):"部分基线上限判例",
 (16,11):"基线不足判例",(8,11):"断货优先判例",(19,10):"断货需求下滑判例",
 (10,11):"波动基线σ门槛判例",
}
for c in CELL:
    c["tag"] = BOUNDARY_TAG.get((c["i"],c["e"]),"—")
DISPO = {
 ("突增","确认异常"):("核查订单来源与渠道结构，评估补货排产与价格核查","需求计划师",2),
 ("突增","疑似异常"):("纳入下期观察清单，复核促销/季节/基线解释","需求预测分析师",5),
 ("突增","误报"):("判定为已解释波动，归档判例无需处置","供应链风控专员",1),
 ("突降","确认异常"):("核查退货率、商品下架与价格变动，启动需求回访","商品计划师",2),
 ("突降","疑似异常"):("观察次月走势，复核淡旺季与促销解释","需求预测分析师",5),
 ("突降","误报"):("判定为已解释波动，归档判例无需处置","供应链风控专员",1),
 ("断货错位","确认异常"):("紧急补货测算，评估断货期需求回补与缺货损失","库存计划师",1),
 ("断货错位","疑似异常"):("核查断货台账与需求代理数据，补齐后复核","库存计划师",3),
 ("断货错位","误报"):("需求同步下滑属真实回落，转常规需求分析","供应链风控专员",3),
}
for c in CELL:
    c["disp"] = DISPO.get((c["raw"],c["grade"]),("—","—","—")) if c["raw"] not in ("正常","无基线") else ("—","—","—")
CLOSURE = {
 "cells_total":len(CELL),"evaluated":EVAL_N,"no_baseline":NOBL,
 "candidates":len(CAND),"normal":NORM,
 "grade_counts":dict(G_CNT),"type_counts":dict(T_CNT),
 "closure_eval":EVAL_N+NOBL-len(CELL),
 "closure_grade":sum(G_CNT.values())-len(CAND),
 "closure_type":sum(T_CNT.values())-len(CAND),
 "closure_all":len(CAND)+NORM+NOBL-len(CELL),
}
assert CLOSURE["closure_eval"]==0 and CLOSURE["closure_grade"]==0 and CLOSURE["closure_type"]==0 and CLOSURE["closure_all"]==0

# ---------- workbook helpers ----------
HDR = PatternFill("solid", fgColor="1F4E78")
HF = Font(color="FFFFFF", bold=True, size=10)
TF = Font(bold=True, size=12, color="1F4E78")
NF = Font(italic=True, size=9, color="595959")
CACHE, EXPECT = {}, {}
NUM2, PCT6, INT = '0.00','0.000000%','#,##0'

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

def sheet_table(wb,name,title,headers,rows,widths=None,fmts=None,notes=None,start_row=4):
    if fmts is not None and not isinstance(fmts,dict):
        notes, fmts = fmts, None
    ws = wb.create_sheet(name) if wb.sheetnames != ["Sheet"] or wb.active is None or wb.active.title != "Sheet" else wb.active
    if ws.title == "Sheet": ws.title = name
    ws.cell(1,1,title).font = TF
    ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(headers))
    for j,h in enumerate(headers,1): put(ws,3,j,h,bold=True,fill=HDR)
    ws.row_dimensions[3].height = 32
    for i,row in enumerate(rows,start_row):
        for j,v in enumerate(row,1): put(ws,i,j,v,fmt=(fmts or {}).get(j))
    if widths: autowidth(ws,widths)
    if notes:
        for k,n in enumerate(notes,start_row+len(rows)):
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

def _split_call_args(s):
    parts=[]; depth=0; in_string=False; start=0; i=0
    while i < len(s):
        ch=s[i]
        if ch=='"':
            if in_string and i+1<len(s) and s[i+1]=='"': i+=2; continue
            in_string = not in_string
        elif not in_string:
            if ch=='(': depth+=1
            elif ch==')': depth-=1
            elif ch==',' and depth==0: parts.append(s[start:i]); start=i+1
        i+=1
    parts.append(s[start:])
    return [p.strip() for p in parts]

def transform_lazy(expr):
    """把 IF(...)/IFERROR(...) 改写成惰性 lambda 调用，模拟 Excel 短路语义。"""
    out=[]; i=0
    while True:
        m = re.search(r'\b(IFERROR|IF)\s*\(', expr[i:])
        if not m:
            out.append(expr[i:]); break
        start = i + m.start(); name = m.group(1)
        p = expr.index('(', start)
        out.append(expr[i:start])
        depth=0; j=p; in_string=False
        while j < len(expr):
            ch=expr[j]
            if ch=='"':
                if in_string and j+1<len(expr) and expr[j+1]=='"': j+=2; continue
                in_string = not in_string
            elif not in_string:
                if ch=='(': depth+=1
                elif ch==')':
                    depth-=1
                    if depth==0: break
            j+=1
        inner = expr[p+1:j]
        args = [transform_lazy(a) for a in _split_call_args(inner)]
        if name=='IF' and len(args)==3:
            out.append(f'__IF__(lambda:({args[0]}),lambda:({args[1]}),lambda:({args[2]}))')
        elif name=='IFERROR' and len(args)==2:
            out.append(f'__IFERROR__(lambda:({args[0]}),lambda:({args[1]}))')
        else:
            out.append(expr[start:j+1])
        i = j+1
    return ''.join(out)

def eval_excel_formula(formula,wb,cache,stack=(),current_sheet=None):
    expr=formula[1:].strip(); parts=split_concat(expr)
    if len(parts)>1: return ''.join(excel_text(eval_excel_expr(part,wb,cache,stack,current_sheet)) for part in parts)
    return eval_excel_expr(expr,wb,cache,stack,current_sheet)
def eval_excel_expr(expr,wb,cache,stack=(),current_sheet=None):
    expr = transform_lazy(expr.strip())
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
        if isinstance(raw,(type(None),)) : return None
        return raw
    def cell(sheet,address,end=None):
        sheet=sheet or current_sheet or wb.active.title
        if end:
            return XRange([[cell_value(sheet,c.coordinate) for c in row] for row in wb[sheet][f'{address}:{end}']])
        return cell_value(sheet,address)
    def _nums(args):
        out=[]
        for v in flatten(args):
            if v is None or isinstance(v,str): continue
            out.append(float(v))
        return out
    def xaverage(*args):
        vals=_nums(args)
        return sum(vals)/len(vals) if vals else 0.0
    def xstdev_s(*args):
        vals=_nums(args)
        if len(vals)<2: return 0.0
        mean_v=sum(vals)/len(vals)
        return (sum((v-mean_v)**2 for v in vals)/(len(vals)-1))**0.5
    def __IF__(c,y,n): return y() if c() else n()
    def __IFERROR__(v,f):
        try: return v()
        except Exception: return f()
    env={'CELL':cell,'IF':__IF__,'IFERROR':__IFERROR__,'__IF__':__IF__,'__IFERROR__':__IFERROR__,
         'AND':lambda *args: all(flatten(args)),'OR':lambda *args: any(flatten(args)),'ROUND':xl_round,
         'SUM':lambda *args: sum((float(v) for v in flatten(args) if v is not None and not isinstance(v,str)),0.0),
         'COUNTIF':xcountif,'COUNTIFS':xcountifs,'SUMIF':xsumif,'SUMIFS':xsumifs,
         'COUNTA':lambda *args: sum(1 for v in flatten(args) if v is not None and v!=''),
         'AVERAGE':xaverage,'STDEV_S':xstdev_s,
         'MIN':lambda *args: min(flatten(args)),'MAX':lambda *args: max(flatten(args)),
         'ABS':abs,'VLOOKUP':xvlookup,'LEN':lambda value: len(excel_text(value)),
         'N':lambda v: 0 if v is None else v}
    # env 必须作为 globals 传入：transform_lazy 生成的 lambda 只解析 globals 命名空间
    return eval(expr,{'__builtins__':{},**env})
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

# ================= attachments =================
# 附件01 扫描任务书与判定规则
wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"扫描任务书",f"{ENTITY} · 月度商品需求异常识别任务书",["项目","内容"],[
 ["扫描主体",f"{COMPANY}（平台品牌：{ENTITY}）"],
 ["扫描类型","月度例行异常扫描；{SCAN_LABEL}"],
 ["评估窗口","2026-05 ~ 2026-10（近6个完整月，逐月评估）"],
 ["序列回溯","2025-11 ~ 2026-10 共12个月销量序列，用于基线与断货复核"],
 ["SKU范围","20个在售SKU；上架不足3个基线月的新品单独观察"],
 ["异常类型","突增 / 突降 / 断货错位 三类"],
 ["分级口径","确认异常 / 疑似异常 / 误报"],
 ["输出","月度商品需求异常识别报告.xlsx"],
 ["边界判例","季节性波动、促销期峰值、新品无基线、断货优先、部分基线"],
 ["平台能力选项数量/顺序以领取时为准","领题后按form_extra.json索引核对"],
],[26,112])
sheet_table(wb,"判定规则",f"{ENTITY} · 异常判定规则",["规则项","口径","数值/条件"],[
 ["基线定义","评估月前连续6个自然月销量；有效月份≥3方可评估","≥3个月"],
 ["完整基线","基线窗6个月全部有数据","6个月"],
 ["突增触发","当月销量≥基线均值×1.5 且 超出基线均值≥3倍样本标准差","×1.5 且 ≥3σ"],
 ["突降触发","当月销量≤基线均值×0.5 且 低于基线均值≥3倍样本标准差","×0.5 且 ≥3σ"],
 ["断货错位触发","当月断货天数≥7 且 当月销量≤基线均值×0.5；优先于突增/突降","≥7天 且 ≤×0.5"],
 ["期望系数E","E=当月促销系数×当月季节指数；无覆盖取1.0","相乘"],
 ["偏离度D","D=当月销量÷(基线均值×E)；E已含促销与季节解释","D=x/(μ×E)"],
 ["需求代理比","断货错位专用：当月搜索指数÷基线窗搜索指数均值","搜索指数比"],
 ["分级带-突增","D>1.3确认；1.1<D≤1.3疑似；D≤1.1误报","见附件05矩阵"],
 ["分级带-突降","D<0.7确认；0.7≤D<0.9疑似；D≥0.9误报","见附件05矩阵"],
 ["分级带-断货","需求代理比≥0.8确认；0.5~0.8疑似；<0.5误报","见附件05矩阵"],
 ["基线不足封顶","部分基线（3~5个月）候选异常最高判疑似，不得确认","封顶疑似"],
 ["无基线","基线有效月<3，不产出异常判定，列入新品观察","不判定"],
],[30,86,26],
 ["所有阈值与分级带以本表为准；评估月固定为2026-10月度例行扫描的近6个月滚动窗。"])
sheet_table(wb,"字段口径",f"{ENTITY} · 字段口径",["字段","说明"],[
 ["月度销量","SKU当月成交销量（件），退货冲正后口径；断货月可为0"],
 ["基线均值μ","评估月前连续6个自然月销量均值，忽略空白（上架前）月份"],
 ["基线σ","同一基线窗样本标准差（STDEV.S）"],
 ["断货天数","当月处于断货状态的自然日数；≥7天且销量受压才进入断货错位判定"],
 ["搜索指数","平台搜索埋点指数，用于断货期需求代理；断货错位分级唯一需求证据"],
 ["促销系数","当月覆盖该SKU品类的促销活动预期拉动系数；多活动不叠加（本数据无重叠）"],
 ["季节指数","品类×月份季节系数，反映天然旺淡季，不含促销"],
],[24,116])
wb.save(os.path.join(ATT,"附件01_异常扫描任务书与判定规则.xlsx"))

# 附件02 SKU主数据与销量序列
wb=openpyxl.Workbook(); wb.remove(wb.active)
sku_state = {0:"无基线SKU",7:"无基线SKU",14:"部分基线SKU",16:"部分基线SKU"}
sheet_table(wb,"SKU主数据",f"{ENTITY} · 20个SKU主数据",["SKU","商品名称","品类","上架日期","首个数据月","数据状态"],
 [[s[0],s[1],s[2],s[3],MONTHS[s[4]] if s[4]<12 else "—",sku_state.get(i,"全量历史")] for i,s in enumerate(SKUS)],
 [12,26,12,14,14,14],{4:"@",5:"@"},
 ["数据状态：全量历史=序列覆盖全部12个月；部分基线=上架3~5个月；无基线SKU=上架不足3个月。"])
sheet_table(wb,"月度销量序列",f"{ENTITY} · 20SKU×12个月销量序列（件）",
 ["SKU"]+MONTHS,
 [[SKUS[i][0]]+[ (sales[(i,m)] if sales[(i,m)] is not None else None) for m in range(12)] for i in range(NSKU)],
 [12]+[10]*12,{j:INT for j in range(2,14)},
 ["上架前月份留空（非0）；断货月销量为0属真实数据；2026-05~2026-10为本次评估窗。"])
wb.save(os.path.join(ATT,"附件02_SKU主数据与销量序列.xlsx"))

# 附件03 断货与需求代理台账
wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"断货事件台账",f"{ENTITY} · 断货事件台账",["事件ID","SKU","断货开始","断货结束","断货天数","覆盖说明","备注"],
 [[e[0],e[1],e[2],e[3],e[4],f"{MONTHS[EVENT_MONTH[e[0]]]}当月断货{e[4]}天",e[5]] for e in STOCK_EVENTS],
 [10,10,14,14,12,22,72],{2:"@",3:"@",4:INT},
 ["断货天数按自然日计；ST-04为月内部分断货（8月10-21日），其余为整月断货。"])
def grid_sheet(ws,name,title,grid,fmt):
    ws.cell(1,1,title).font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=14)
    for j,h in enumerate(["SKU"]+MONTHS,1): put(ws,3,j,h,bold=True,fill=HDR)
    ws.row_dimensions[3].height=32
    for i in range(NSKU):
        put(ws,4+i,1,SKUS[i][0])
        for m in range(12):
            v=grid[(i,m)]
            put(ws,4+i,2+m,v,fmt=fmt if v is not None else None)
    autowidth(ws,[12]+[10]*12); wrap_all(ws,1); ws.freeze_panes="A4"
ws=wb.create_sheet("断货天数矩阵")
grid_sheet(ws,"断货天数矩阵",f"{ENTITY} · SKU×月断货天数底表（0=当月无断货）",
           {(i,m):STOCK_DAYS.get((i,m),0) for i in range(NSKU) for m in range(12)},INT)
ws=wb.create_sheet("搜索指数矩阵")
grid_sheet(ws,"搜索指数矩阵",f"{ENTITY} · SKU×月搜索指数底表（上架前留空）",
           {(i,m):SEARCH[(i,m)] for i in range(NSKU) for m in range(12)},INT)
sheet_table(wb,"口径说明",f"{ENTITY} · 断货与需求代理口径",["项目","口径"],[
 ["断货天数","当月断货自然日数；断货错位触发需≥7天且销量≤基线均值×0.5"],
 ["搜索指数","平台搜索埋点，单位为指数点；断货期需求未同步下跌是错位成立的关键证据"],
 ["需求代理比","当月搜索指数÷基线窗（前6个月）搜索指数均值；≥0.8视为需求仍在"],
 ["优先级","断货检查先于突增/突降：断货月销量归零不得误判为突降"],
],[26,110])
wb.save(os.path.join(ATT,"附件03_断货与需求代理台账.xlsx"))

# 附件04 促销与季节因子台账
wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"促销活动日历",f"{ENTITY} · 促销活动日历",["活动ID","活动名称","覆盖品类","开始月","结束月","预期拉动系数","备注"],
 [[ev[0],ev[1],"、".join(sorted(ev[2])),MONTHS[ev[3][0]],MONTHS[ev[3][1]],ev[4],ev[5]] for ev in PROMO_EVENTS],
 [10,18,22,12,12,14,56],{6:'0.00'},
 ["同一SKU×月最多被一个活动覆盖（本数据已校验无重叠）；系数为预期拉动，实际偏离由分级判定。"])
season_rows=[[cat]+SEASON_TABLE[cat] for cat in CATS]
sheet_table(wb,"季节因子表",f"{ENTITY} · 品类×月份季节指数",["品类"]+MONTHS,season_rows,
 [16]+[10]*12,{j:'0.00' for j in range(2,14)},
 ["季节指数为品类天然旺淡季系数；1.00=无季节波动；防晒夏季高冬季低，秋冬服饰10月起换季上行。"])
sheet_table(wb,"因子解析口径",f"{ENTITY} · 因子解析口径",["项目","口径"],[
 ["期望系数E","E=当月促销系数×当月季节指数；SKU继承其品类季节指数"],
 ["促销系数","SKU品类命中活动覆盖范围且月份在活动区间内时取活动拉动系数，否则1.0"],
 ["季节指数","按SKU品类×当月取季节因子表数值"],
 ["偏离度D","D=当月销量÷(基线均值×E)；突增/突降分级均以D为准"],
 ["断货错位","不使用D分级，改用需求代理比（搜索指数口径）"],
],[24,110])
wb.save(os.path.join(ATT,"附件04_促销与季节因子台账.xlsx"))

# 附件05 分级矩阵与误报判例库
wb=openpyxl.Workbook(); wb.remove(wb.active)
dispo_rows=[]
for (t,g),(advice,owner,sla) in DISPO.items():
    cond = {"突增":("D>1.3","1.1<D≤1.3","D≤1.1"),"突降":("D<0.7","0.7≤D<0.9","D≥0.9"),"断货错位":("代理比≥0.8","0.5≤代理比<0.8","代理比<0.5")}[t][{"确认异常":0,"疑似异常":1,"误报":2}[g]]
    dispo_rows.append([f"{t}|{g}",t,g,cond,advice,owner,sla])
sheet_table(wb,"分级判定矩阵",f"{ENTITY} · 异常分级判定矩阵",["判定键","异常类型","分级","判定条件","处置建议","主责岗位","SLA天数"],
 dispo_rows+[ ["—","正常","—","未触发任何异常规则","无需处置","—",0],["—","无基线","—","基线有效月<3不判定","列入新品基线积累观察","需求预测分析师",5] ],
 [16,12,10,18,56,16,10],{7:INT},
 ["部分基线（3~5个月）候选异常封顶疑似；判定键=异常类型|分级。"])
sheet_table(wb,"误报判例库",f"{ENTITY} · 历史误报判例库",["判例ID","场景类型","误判风险","正确口径","判例结论"],[
 ["FP-01","季节性波动","换季/旺季天然峰值被当突增","用季节指数还原预期后再看D","D≤1.1判误报"],
 ["FP-02","促销期峰值","大促拉动被当异常突增","用促销系数还原预期后再看D","压线峰值判误报"],
 ["FP-03","淡季回落","淡季正常低谷被当突降","用季节指数<1的E放大预期差","相对预期不异常判误报"],
 ["FP-04","断货需求下滑","断货期销量归零被当突降","断货优先归入断货错位，再看需求代理","需求同步下滑判误报"],
 ["FP-05","新品爬坡","上架初期高增长被当突增","基线有效月<3不判定，列观察","无基线不产出判定"],
 ["FP-06","基线不足","3~5个月基线上的大偏离被当确认","部分基线封顶疑似","不得确认异常"],
],[10,14,26,44,26])
sheet_table(wb,"统计闭合口径",f"{ENTITY} · 统计闭合口径",["项目","口径","闭合要求"],[
 ["评估单元格","20SKU×6评估月","合计120"],
 ["有效评估","基线有效月≥3","有效+无基线=120"],
 ["候选异常","原始判定∈{突增,突降,断货错位}","三类合计=候选总数"],
 ["分级分布","确认/疑似/误报互斥","三类合计=候选总数"],
 ["正常单元格","未触发异常规则","候选+正常+无基线=120"],
 ["百分比","分级数/候选数或/120","保留6位小数"],
],[20,50,50])
wb.save(os.path.join(ATT,"附件05_分级矩阵与误报判例库.xlsx"))

# ================= deliverable =================
name="月度商品需求异常识别报告.xlsx"; path=os.path.join(DEL,name)
wb=openpyxl.Workbook(); ws=wb.active; ws.title="扫描总览"
ws.cell(1,1,f"{ENTITY} · {SCAN_LABEL}商品需求异常识别报告").font=TF; ws.merge_cells("A1:F1")
for row,label,val,fmt in [
 (3,"扫描主体",COMPANY,None),(4,"评估窗口","2026-05 ~ 2026-10",None),(5,"序列回溯","2025-11 ~ 2026-10（12个月）",None),
 (6,"SKU总数",("=COUNTA('月度销量序列'!A4:A23)",NSKU),INT),(7,"评估单元格",("=COUNTA('序列评估矩阵'!A4:A123)",len(CELL)),INT),
 (8,"有效评估",("=COUNTIF('序列评估矩阵'!I4:I123,\"完整\")+COUNTIF('序列评估矩阵'!I4:I123,\"部分\")",EVAL_N),INT),
 (9,"无基线单元格",("=COUNTIF('序列评估矩阵'!I4:I123,\"无基线\")",NOBL),INT),
 (10,"突增阈值","当月≥基线均值×1.5 且 ≥3σ",None),(11,"突降阈值","当月≤基线均值×0.5 且 ≥3σ",None),
 (12,"断货错位阈值","断货≥7天 且 销量≤基线均值×0.5（优先）",None),(13,"分级带","突增D>1.3/>1.1；突降D<0.7/<0.9；断货代理比≥0.8/≥0.5",None)]:
    put(ws,row,1,label,bold=True); put(ws,row,2,val,fmt=fmt)
for j,h in enumerate(["指标","数值","说明"],1): put(ws,15,j,h,bold=True,fill=HDR)
overview=[
 ["候选异常数",("=COUNTIF('序列评估矩阵'!P4:P123,\"突增\")+COUNTIF('序列评估矩阵'!P4:P123,\"突降\")+COUNTIF('序列评估矩阵'!P4:P123,\"断货错位\")",len(CAND)),"三类异常合计"],
 ["确认异常",('=COUNTIF(\'序列评估矩阵\'!R4:R123,"确认异常")',G_CNT["确认异常"]),"需立即处置"],
 ["疑似异常",('=COUNTIF(\'序列评估矩阵\'!R4:R123,"疑似异常")',G_CNT["疑似异常"]),"下期复核"],
 ["误报",('=COUNTIF(\'序列评估矩阵\'!R4:R123,"误报")',G_CNT["误报"]),"已解释波动"],
 ["突增候选",('=COUNTIF(\'序列评估矩阵\'!P4:P123,"突增")',T_CNT["突增"]),"三类之一"],
 ["突降候选",('=COUNTIF(\'序列评估矩阵\'!P4:P123,"突降")',T_CNT["突降"]),"三类之一"],
 ["断货错位候选",('=COUNTIF(\'序列评估矩阵\'!P4:P123,"断货错位")',T_CNT["断货错位"]),"三类之一"],
 ["正常单元格",('=COUNTIF(\'序列评估矩阵\'!P4:P123,"正常")',NORM),"未触发规则"],
 ["候选占比",("=B16/B7",len(CAND)/len(CELL)),"候选/评估单元格"],
 ["确认占比",("=B17/B16",G_CNT["确认异常"]/len(CAND)),"确认/候选"],
 ["闭合校验",("=B16-(B17+B18+B19)",0),"候选-分级合计=0"],
]
for i,row in enumerate(overview,16):
    for j,v in enumerate(row,1): put(ws,i,j,v,fmt=PCT6 if i in (25,26) and j==2 else INT if j==2 else None)
autowidth(ws,[22,40,60]); wrap_all(ws,1)

# 底表1：月度销量序列
ws=wb.create_sheet("月度销量序列")
ws.cell(1,1,f"{ENTITY} · 月度销量序列底表（附件02镜像，只读）").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=14)
for j,h in enumerate(["SKU"]+MONTHS,1): put(ws,3,j,h,bold=True,fill=HDR)
ws.row_dimensions[3].height=32
for i in range(NSKU):
    put(ws,4+i,1,SKUS[i][0])
    for m in range(12):
        v=sales[(i,m)]
        put(ws,4+i,2+m,v,fmt=INT if v is not None else None)
autowidth(ws,[12]+[10]*12); wrap_all(ws,1); ws.freeze_panes="A4"

# 底表2：断货与需求
ws=wb.create_sheet("断货与需求底表")
ws.cell(1,1,f"{ENTITY} · 断货天数与搜索指数底表（附件03镜像，只读）").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=14)
for j,h in enumerate(["SKU"]+MONTHS,1): put(ws,3,j,h,bold=True,fill=HDR)
ws.row_dimensions[3].height=32
put(ws,26,1,"搜索指数底表（上架前留空）").font=TF; ws.merge_cells(start_row=26,start_column=1,end_row=26,end_column=14)
for j,h in enumerate(["SKU"]+MONTHS,1): put(ws,27,j,h,bold=True,fill=HDR)
ws.row_dimensions[27].height=32
for i in range(NSKU):
    put(ws,4+i,1,SKUS[i][0])
    for m in range(12): put(ws,4+i,2+m,STOCK_DAYS.get((i,m),0),fmt=INT)
    put(ws,28+i,1,SKUS[i][0])
    for m in range(12):
        v=SEARCH[(i,m)]
        put(ws,28+i,2+m,v,fmt=INT if v is not None else None)
autowidth(ws,[12]+[10]*12); wrap_all(ws,1); ws.freeze_panes="A4"

# 底表3：因子
ws=wb.create_sheet("因子底表")
ws.cell(1,1,f"{ENTITY} · 促销系数与季节指数底表（附件04镜像，只读）").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=14)
for j,h in enumerate(["SKU"]+MONTHS,1): put(ws,3,j,h,bold=True,fill=HDR)
ws.row_dimensions[3].height=32
put(ws,26,1,"季节指数底表（品类继承）").font=TF; ws.merge_cells(start_row=26,start_column=1,end_row=26,end_column=14)
for j,h in enumerate(["SKU"]+MONTHS,1): put(ws,27,j,h,bold=True,fill=HDR)
ws.row_dimensions[27].height=32
for i in range(NSKU):
    put(ws,4+i,1,SKUS[i][0])
    for m in range(12): put(ws,4+i,2+m,PROMO[(i,m)],fmt='0.00')
    put(ws,28+i,1,SKUS[i][0])
    for m in range(12): put(ws,28+i,2+m,SEASON[(i,m)],fmt='0.00')
autowidth(ws,[12]+[10]*12); wrap_all(ws,1); ws.freeze_panes="A4"

# 序列评估矩阵
ws=wb.create_sheet("序列评估矩阵")
eh=["SKU","品类","上架日期","评估月","当月销量","基线均值μ","基线σ","基线月数","基线状态","断货天数","促销系数","季节指数","期望系数E","期望销量","偏离度D","原始判定","需求代理比","分级","处置建议","主责岗位","SLA天数","判例标记","判定键"]
ws.cell(1,1,f"{ENTITY} · 20SKU×6评估月 序列评估矩阵（120单元格）").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(eh))
for j,h in enumerate(eh,1): put(ws,3,j,h,bold=True,fill=HDR)
ws.row_dimensions[3].height=32
for c in CELL:
    i,e,r = c["i"],c["e"],c["row"]; sr=4+i; sr2=sr+24
    mc=get_column_letter(2+e); p1=get_column_letter(2+e-PRIOR); p2=get_column_letter(2+e-1)
    n,mu,sigma,xv = c["n"],c["mu"],c["sigma"],c["x"]
    vals=[
     SKUS[i][0],SKUS[i][2],SKUS[i][3],MONTHS[e],
     (f"=N('月度销量序列'!{mc}{sr})",xv if xv is not None else 0),
     (f"=IF(H{r}>={MIN_BASE},AVERAGE('月度销量序列'!{p1}{sr}:{p2}{sr}),0)",mu if n>=MIN_BASE else 0),
     (f"=IF(H{r}>={MIN_BASE},_xlfn.STDEV.S('月度销量序列'!{p1}{sr}:{p2}{sr}),0)",sigma if n>=MIN_BASE else 0),
     (f"=COUNTA('月度销量序列'!{p1}{sr}:{p2}{sr})",n),
     (f'=IF(H{r}>={FULL_BASE},"完整",IF(H{r}>={MIN_BASE},"部分","无基线"))',c["base_state"]),
     (f"='断货与需求底表'!{mc}{sr}",c["days"]),
     (f"='因子底表'!{mc}{sr}",c["promo"]),
     (f"='因子底表'!{mc}{sr+24}",c["season"]),
     (f"=K{r}*L{r}",c["E"]),
     (f"=F{r}*M{r}",c["expected"]),
     (f"=IF(AND(H{r}>={MIN_BASE},N{r}<>0),E{r}/N{r},0)",c["D"]),
     (f'=IF(H{r}<{MIN_BASE},"无基线",IF(AND(J{r}>={STOCK_MIN_DAYS},E{r}<={STOCK_SALES_CAP}*F{r}),"断货错位",IF(AND(E{r}>={SURGE_HI}*F{r},E{r}-F{r}>={Z_GATE}*G{r}),"突增",IF(AND(E{r}<={SURGE_LO}*F{r},F{r}-E{r}>={Z_GATE}*G{r}),"突降","正常"))))',c["raw"]),
     (f"=IF(H{r}>={MIN_BASE},'断货与需求底表'!{mc}{sr2}/AVERAGE('断货与需求底表'!{p1}{sr2}:{p2}{sr2}),0)",c["proxy"]),
     (f'=IF(P{r}="无基线","—",IF(P{r}="正常","—",IF(P{r}="断货错位",IF(Q{r}>={PROXY_S},IF(AND(Q{r}>={PROXY_C},H{r}>={FULL_BASE}),"确认异常","疑似异常"),"误报"),IF(P{r}="突增",IF(O{r}>{BAND_UP_S},IF(AND(O{r}>{BAND_UP_C},H{r}>={FULL_BASE}),"确认异常","疑似异常"),"误报"),IF(O{r}<{BAND_DN_S},IF(AND(O{r}<{BAND_DN_C},H{r}>={FULL_BASE}),"确认异常","疑似异常"),"误报")))))',c["grade"]),
     (f'=IFERROR(VLOOKUP(W{r},\'处置建议矩阵\'!$A$4:$D$12,2,FALSE),"—")',c["disp"][0]),
     (f'=IFERROR(VLOOKUP(W{r},\'处置建议矩阵\'!$A$4:$D$12,3,FALSE),"—")',c["disp"][1]),
     (f'=IFERROR(VLOOKUP(W{r},\'处置建议矩阵\'!$A$4:$D$12,4,FALSE),"—")',c["disp"][2]),
     c["tag"],
     (f'=P{r}&"|"&R{r}',f'{c["raw"]}|{c["grade"]}'),
    ]
    fmts={5:INT,6:'#,##0.00',7:'#,##0.00',8:INT,10:INT,11:'0.00',12:'0.00',13:'0.00',14:'#,##0.00',15:'0.000000',17:'0.000000',21:INT}
    # C列上架日期为文本，D列评估月为文本；E~U公式列
    for j,v in enumerate(vals,1):
        put(ws,r,j,v,fmt=fmts.get(j))
autowidth(ws,[10,12,14,12,10,12,10,10,10,10,10,10,10,12,12,12,12,10,52,16,10,16,18]); wrap_all(ws,1); ws.freeze_panes="A4"

# 处置建议矩阵
ws=wb.create_sheet("处置建议矩阵")
ws.cell(1,1,f"{ENTITY} · 异常分级处置建议矩阵").font=TF; ws.merge_cells("A1:D1")
for j,h in enumerate(["判定键","处置建议","主责岗位","SLA天数"],1): put(ws,3,j,h,bold=True,fill=HDR)
ws.row_dimensions[3].height=32
dispo_sheet_rows=[]
for key in ["突增|确认异常","突增|疑似异常","突增|误报","突降|确认异常","突降|疑似异常","突降|误报","断货错位|确认异常","断货错位|疑似异常","断货错位|误报"]:
    t,g = key.split("|"); advice,owner,sla = DISPO[(t,g)]
    dispo_sheet_rows.append([key,advice,owner,sla])
for i,row in enumerate(dispo_sheet_rows,4):
    for j,v in enumerate(row,1): put(ws,i,j,v,fmt=INT if j==4 else None)
put(ws,13,1,"正常|—"); put(ws,13,2,"未触发异常规则，无需处置"); put(ws,13,3,"—"); put(ws,13,4,0,fmt=INT)
put(ws,14,1,"无基线|—"); put(ws,14,2,"基线有效月<3，列入新品基线积累观察"); put(ws,14,3,"需求预测分析师"); put(ws,14,4,5,fmt=INT)
put(ws,16,1,"注：部分基线（3~5个月）候选异常封顶疑似；判定键=异常类型|分级。",bold=False).font=NF
autowidth(ws,[18,64,18,10]); wrap_all(ws,1)

# 异常分级与处置
ws=wb.create_sheet("异常分级与处置")
ah=["序号","SKU","商品名称","品类","评估月","异常类型","当月销量","基线均值μ","基线σ","基线月数","期望系数E","偏离度D","断货天数","需求代理比","分级","处置建议","主责岗位","SLA天数","判例标记","原始判定","需求代理比原值"]
ws.cell(1,1,f"{ENTITY} · {SCAN_LABEL}异常分级与处置清单（{len(CAND)}项）").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(ah))
for j,h in enumerate(ah,1): put(ws,3,j,h,bold=True,fill=HDR)
ws.row_dimensions[3].height=32
for idx,c in enumerate(CAND,1):
    er=c["row"]; r=idx+3
    vals=[idx,
     (f"='序列评估矩阵'!A{er}",SKUS[c["i"]][0]),SKUS[c["i"]][1],
     (f"='序列评估矩阵'!B{er}",SKUS[c["i"]][2]),(f"='序列评估矩阵'!D{er}",MONTHS[c["e"]]),
     (f"='序列评估矩阵'!P{er}",c["raw"]),(f"='序列评估矩阵'!E{er}",c["x"] if c["x"] is not None else 0),
     (f"='序列评估矩阵'!F{er}",c["mu"]),(f"='序列评估矩阵'!G{er}",c["sigma"]),
     (f"='序列评估矩阵'!H{er}",c["n"]),(f"='序列评估矩阵'!M{er}",c["E"]),
     (f"='序列评估矩阵'!O{er}",c["D"]),(f"='序列评估矩阵'!J{er}",c["days"]),
     (f"='序列评估矩阵'!Q{er}",c["proxy"]),(f"='序列评估矩阵'!R{er}",c["grade"]),
     (f"='序列评估矩阵'!S{er}",c["disp"][0]),(f"='序列评估矩阵'!T{er}",c["disp"][1]),
     (f"='序列评估矩阵'!U{er}",c["disp"][2]),(f"='序列评估矩阵'!V{er}",c["tag"]),
     (f"='序列评估矩阵'!P{er}",c["raw"]),(f"='序列评估矩阵'!Q{er}",c["proxy"])]
    fmts={7:'#,##0',8:'#,##0.00',9:'#,##0.00',10:INT,11:'0.00',12:'0.000000',13:INT,14:'0.000000',18:INT}
    for j,v in enumerate(vals,1): put(ws,r,j,v,fmt=fmts.get(j))
put(ws,20,1,"注：本清单只做异常识别与分级，不计算预测调整值（与T4调整执行题区隔）。",bold=False).font=NF
autowidth(ws,[8,10,24,10,12,12,10,12,10,10,10,12,10,12,10,56,16,10,18,12,14]); wrap_all(ws,1)

# 边界判例复核
ws=wb.create_sheet("边界判例复核")
bh=["判例ID","SKU","商品名称","评估月","判例类型","关键证据","偏离度D","需求代理比","分级结果","处置","复核结论"]
ws.cell(1,1,f"{ENTITY} · 边界判例复核（{len(BOUNDARY_TAG)}项判例）").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(bh))
for j,h in enumerate(bh,1): put(ws,3,j,h,bold=True,fill=HDR)
ws.row_dimensions[3].height=32
BND = [
 ("PJ-01",(5,11),"当月销量约为基线1.9倍；季节指数1.60×促销系数1.30=2.08，D≈0.91","偏离被季节与促销完整解释，判误报，不列入异常处置"),
 ("PJ-02",(17,10),"原始比率1.53贴近1.50阈值；开学季促销系数1.45，D≈1.05","促销预期内峰值压线，判误报"),
 ("PJ-03",(3,7),"618促销系数1.35；D≈1.17超出促销预期约17%","超出预期但未达确认线，判疑似，复核次月走势"),
 ("PJ-04",(12,7),"618期内销量降至基线0.30倍；D≈0.22","促销期需求不降反升背景下暴跌，确认异常"),
 ("PJ-05",(13,11),"淡季季节指数0.50；D≈0.84","相对淡季预期仍偏低，判疑似"),
 ("PJ-06",(14,10),"仅4个月有效基线；D≈2.00","部分基线封顶疑似，不得确认"),
 ("PJ-07",(16,11),"仅3个月有效基线；D≈2.20","基线不足封顶疑似，待基线积累"),
 ("PJ-08",None,"SKU-01/SKU-08上架不足3个月，无有效基线","不判定异常，列入新品基线积累观察清单"),
 ("PJ-09",(8,11),"断货31天销量0；不判突降归断货错位，需求代理比≈0.90","确认异常，紧急补货测算"),
 ("PJ-10",(19,10),"断货30天但搜索指数同步降至≈0.40","错位不成立，判误报，转常规需求分析"),
 ("PJ-11",(10,11),"比率1.55过1.50线，但偏离0.55倍基线<3σ","未触发候选，判正常（波动基线σ门槛）"),
]
BND_TYPE={"PJ-01":"季节性波动判例","PJ-02":"促销期峰值压线判例","PJ-03":"促销部分解释判例",
 "PJ-04":"促销期暴跌判例","PJ-05":"淡季基线判例","PJ-06":"部分基线上限判例","PJ-07":"基线不足判例",
 "PJ-08":"新品无基线判例","PJ-09":"断货优先判例","PJ-10":"断货需求下滑判例","PJ-11":"波动基线σ门槛判例"}
for idx,(pid,key,ev,concl) in enumerate(BND,1):
    r=idx+3
    if key is None:
        vals=[pid,"SKU-01/SKU-08","新生儿纯棉连体衣/初生宝宝包被","2026-10","新品无基线判例",ev,"—","—","—","列入观察",concl]
    else:
        i,e=key
        cell = next(c for c in CELL if c["i"]==i and c["e"]==e)
        er=cell["row"]
        # PJ-11未触发候选，展示原始判定（正常）；其余判例展示分级
        res_col,res_val = ("P",cell["raw"]) if pid=="PJ-11" else ("R",cell["grade"])
        vals=[pid,(f"='序列评估矩阵'!A{er}",SKUS[i][0]),SKUS[i][1],(f"='序列评估矩阵'!D{er}",MONTHS[e]),BND_TYPE[pid],ev,
              (f"='序列评估矩阵'!O{er}",cell["D"]),(f"='序列评估矩阵'!Q{er}",cell["proxy"]),
              (f"='序列评估矩阵'!{res_col}{er}",res_val),(f"='序列评估矩阵'!S{er}",cell["disp"][0]),concl]
    fmts={7:'0.000000',8:'0.000000'}
    for j,v in enumerate(vals,1): put(ws,r,j,v,fmt=fmts.get(j))
autowidth(ws,[10,10,22,12,16,64,12,12,10,52,52]); wrap_all(ws,1)

# 统计勾稽
ws=wb.create_sheet("统计勾稽")
sh=["校验项","左侧值","右侧值","差异","结果","口径说明"]
ws.cell(1,1,f"{ENTITY} · 统计闭合校验").font=TF; ws.merge_cells("A1:F1")
for j,h in enumerate(sh,1): put(ws,3,j,h,bold=True,fill=HDR)
checks=[
 ("评估单元格总数","=COUNTA('序列评估矩阵'!A4:A123)",len(CELL),"=120",len(CELL),"20SKU×6评估月"),
 ("有效评估（基线≥3)","=COUNTIF('序列评估矩阵'!I4:I123,\"完整\")+COUNTIF('序列评估矩阵'!I4:I123,\"部分\")",EVAL_N,"=B4-B6",EVAL_N,"基线有效月≥3"),
 ("无基线单元格","=COUNTIF('序列评估矩阵'!I4:I123,\"无基线\")",NOBL,"=B4-B5",NOBL,"有效+无基线=120"),
 ("候选异常数","=COUNTIF('序列评估矩阵'!P4:P123,\"突增\")+COUNTIF('序列评估矩阵'!P4:P123,\"突降\")+COUNTIF('序列评估矩阵'!P4:P123,\"断货错位\")",len(CAND),"=15",len(CAND),"三类异常合计"),
 ("确认异常","=COUNTIF('序列评估矩阵'!R4:R123,\"确认异常\")",G_CNT["确认异常"],"=6",G_CNT["确认异常"],"需立即处置"),
 ("疑似异常","=COUNTIF('序列评估矩阵'!R4:R123,\"疑似异常\")",G_CNT["疑似异常"],"=5",G_CNT["疑似异常"],"下期复核"),
 ("误报","=COUNTIF('序列评估矩阵'!R4:R123,\"误报\")",G_CNT["误报"],"=4",G_CNT["误报"],"已解释波动"),
 ("分级合计=候选","=B8+B9+B10",len(CAND),"=B7",len(CAND),"确认+疑似+误报=候选"),
 ("正常单元格","=COUNTIF('序列评估矩阵'!P4:P123,\"正常\")",NORM,"=85",NORM,"未触发规则"),
 ("无基线判定","=COUNTIF('序列评估矩阵'!P4:P123,\"无基线\")",NOBL,"=20",NOBL,"不产出判定"),
 ("全部闭合","=B7+B12+B13",len(CELL),"=B4",len(CELL),"候选+正常+无基线=120"),
 ("突增候选","=COUNTIF('序列评估矩阵'!P4:P123,\"突增\")",T_CNT["突增"],"=8",T_CNT["突增"],"三类之一"),
 ("突降候选","=COUNTIF('序列评估矩阵'!P4:P123,\"突降\")",T_CNT["突降"],"=4",T_CNT["突降"],"三类之一"),
 ("断货错位候选","=COUNTIF('序列评估矩阵'!P4:P123,\"断货错位\")",T_CNT["断货错位"],"=3",T_CNT["断货错位"],"三类之一"),
 ("类型合计=候选","=B15+B16+B17",len(CAND),"=B7",len(CAND),"突增+突降+断货=候选"),
 ("处置建议覆盖","=COUNTA('序列评估矩阵'!S4:S123)-COUNTIF('序列评估矩阵'!S4:S123,\"—\")",len(CAND),"=15",len(CAND),"候选均有处置建议"),
 ("SKU总数","=COUNTA('月度销量序列'!A4:A23)",NSKU,"=20",NSKU,"底表SKU行"),
 ("断货事件数","=COUNTA('识别说明'!A41:A46)",len(STOCK_EVENTS),"=6",len(STOCK_EVENTS),"附件03台账镜像"),
]
for idx,(name_,lf,lv,rf,rv,note) in enumerate(checks,4):
    put(ws,idx,1,name_); put(ws,idx,2,(lf,lv),fmt=INT); put(ws,idx,3,(rf,rv),fmt=INT)
    put(ws,idx,4,(f"=ROUND(B{idx}-C{idx},2)",0),fmt=INT); put(ws,idx,5,(f'=IF(ABS(D{idx})<0.005,"通过","失败")',"通过")); put(ws,idx,6,note)
autowidth(ws,[22,14,14,10,8,56]); wrap_all(ws,1)

# 识别说明
ws=wb.create_sheet("识别说明")
ws.cell(1,1,f"{ENTITY} · 识别说明与源数据快照").font=TF; ws.merge_cells("A1:V1")
for j,h in enumerate(["规则","说明"],1): put(ws,3,j,h,bold=True,fill=HDR)
notes=[
 ("优先级","断货检查→基线有效性→突增/突降触发→D/代理比分级→处置建议"),
 ("评估窗",f"{MONTHS[6]}~{MONTHS[11]}共6个月；基线=评估月前连续{PRIOR}个自然月"),
 ("有效基线",f"基线有效月≥{MIN_BASE}方可评估；={FULL_BASE}为完整基线，3~5为部分基线（封顶疑似）"),
 ("触发阈值",f"突增≥×{SURGE_HI}且≥{Z_GATE}σ；突降≤×{SURGE_LO}且≥{Z_GATE}σ；断货≥{STOCK_MIN_DAYS}天且销量≤×{STOCK_SALES_CAP}"),
 ("分级带","突增D>{BAND_UP_C}确认/{BAND_UP_S}<D≤{BAND_UP_C}疑似/D≤{BAND_UP_S}误报；突降D<{BAND_DN_C}确认/{BAND_DN_S}≤D<{BAND_DN_C}疑似/D≥{BAND_DN_S}误报；断货代理比≥{PROXY_C}确认/≥{PROXY_S}疑似/<{PROXY_S}误报"),
 ("期望系数","E=促销系数×季节指数；断货错位不用E，用需求代理比（搜索指数）"),
 ("边界判例","季节性波动、促销期峰值、新品无基线、断货优先、部分基线、波动基线σ门槛"),
 ("区隔说明","本题只做异常识别与分级，不计算预测调整值、不生成补货/调价建议值（与T4调整执行题区隔）"),
 ("统计","百分比保留6位小数；所有计数与分级勾稽差为0"),
 ("平台能力选项数量/顺序以领取时为准","按form_extra.json索引核对"),
]
for row,(a,b) in enumerate(notes,4): put(ws,row,1,a); put(ws,row,2,b)
ws.cell(16,1,"SKU主数据快照（附件02镜像）").font=TF; ws.merge_cells("A16:E16")
for j,h in enumerate(["SKU","商品名称","品类","上架日期","数据状态"],1): put(ws,17,j,h,bold=True,fill=HDR)
for row,s in enumerate(SKUS,18):
    st = "无基线SKU" if s[4]>=9 else ("部分基线SKU" if s[4]>=6 else "全量历史")
    for j,v in enumerate([s[0],s[1],s[2],s[3],st],1): put(ws,row,j,v)
ws.cell(39,1,"断货事件快照（附件03镜像）").font=TF; ws.merge_cells("A39:G39")
for j,h in enumerate(["事件ID","SKU","断货开始","断货结束","断货天数","覆盖月份","备注"],1): put(ws,40,j,h,bold=True,fill=HDR)
for row,e in enumerate(STOCK_EVENTS,41):
    for j,v in enumerate([e[0],e[1],e[2],e[3],e[4],MONTHS[EVENT_MONTH[e[0]]],e[5]],1):
        put(ws,row,j,v,fmt=INT if j==5 else None)
autowidth(ws,[24,30,16,14,14,60]); wrap_all(ws,1)

formula_count=len(EXPECT)
formula_semantics_max_error=validate_formula_semantics(wb)
save_cached(wb,path)
wv=openpyxl.load_workbook(path,data_only=True); wf=openpyxl.load_workbook(path,data_only=False)
actual_formulas=sum(1 for s in wf for row in s for c in row if c.data_type=="f")
assert actual_formulas == formula_count,(actual_formulas,formula_count)
errors=[]
for (s,coord),exp in EXPECT.items():
    got=wv[s][coord].value
    if isinstance(got,datetime): got=float(to_excel(got.date()))
    elif isinstance(got,date): got=float(to_excel(got))
    ok=(got == exp) if isinstance(exp,str) else (got is not None and abs(float(got)-float(exp)) < 1e-8)
    if not ok: errors.append((s,coord,exp,got))
assert not errors,errors[:10]
# Recompute grades from read-back evidence fields.
detail=wv["序列评估矩阵"]
for c in CELL:
    row=c["row"]
    n=detail.cell(row,8).value; days=detail.cell(row,10).value; x=detail.cell(row,5).value
    mu=detail.cell(row,6).value; sigma=detail.cell(row,7).value; Dv=detail.cell(row,15).value
    raw=detail.cell(row,16).value; proxy=detail.cell(row,17).value; grade=detail.cell(row,18).value
    if n<MIN_BASE: exp_raw="无基线"
    elif days>=STOCK_MIN_DAYS and x<=STOCK_SALES_CAP*mu: exp_raw="断货错位"
    elif x>=SURGE_HI*mu and (x-mu)>=Z_GATE*sigma: exp_raw="突增"
    elif x<=SURGE_LO*mu and (mu-x)>=Z_GATE*sigma: exp_raw="突降"
    else: exp_raw="正常"
    assert exp_raw==raw,(row,exp_raw,raw)
    if raw=="断货错位":
        exp_g = "确认异常" if (proxy>=PROXY_C and n>=FULL_BASE) else ("疑似异常" if proxy>=PROXY_S else "误报")
    elif raw=="突增":
        exp_g = "确认异常" if (Dv>BAND_UP_C and n>=FULL_BASE) else ("疑似异常" if Dv>BAND_UP_S else "误报")
    elif raw=="突降":
        exp_g = "确认异常" if (Dv<BAND_DN_C and n>=FULL_BASE) else ("疑似异常" if Dv<BAND_DN_S else "误报")
    else: exp_g="—"
    assert exp_g==grade,(row,exp_g,grade)
ns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"; cached=0
with zipfile.ZipFile(path) as z:
    for fn in z.namelist():
        if fn.startswith("xl/worksheets/sheet") and fn.endswith(".xml"):
            root=ET.fromstring(z.read(fn))
            for cc in root.iter(f"{{{ns}}}c"):
                if cc.find(f"{{{ns}}}f") is not None:
                    assert cc.find(f"{{{ns}}}v") is not None,(fn,cc.attrib)
                    cached += 1
assert cached == formula_count,(cached,formula_count)

# ---------- stats, spec, docs and forbidden-brand scan ----------
ids_by_grade={g:"、".join(SKUS[c["i"]][0]+f"({MONTHS[c['e']]})" for c in CAND if c["grade"]==g) for g in ["确认异常","疑似异常","误报"]}
ids_by_type={t:"、".join(SKUS[c["i"]][0]+f"({MONTHS[c['e']]})" for c in CAND if c["raw"]==t) for t in ["突增","突降","断货错位"]}
CAND_PCT={g:pct6(D(len([c for c in CAND if c["grade"]==g]))/D(len(CAND))) for g in ["确认异常","疑似异常","误报"]}
TYPE_PCT={t:pct6(D(len([c for c in CAND if c["raw"]==t]))/D(len(CELL))) for t in ["突增","突降","断货错位"]}
CELL_PCT=pct6(D(len(CAND))/D(len(CELL)))
TODAY=__import__("datetime").date.today().isoformat()

stats_core={
 "sku_total":NSKU,"eval_months":len(EVAL_IDXS),"series_months":12,
 "eval_cells":len(CELL),"evaluated_cells":EVAL_N,"no_baseline_cells":NOBL,
 "candidate_anomalies":len(CAND),"normal_cells":NORM,
 "grade_counts":{g:G_CNT[g] for g in ["确认异常","疑似异常","误报"]},
 "grade_ids":ids_by_grade,"grade_pct_of_candidates":CAND_PCT,
 "type_counts":{t:T_CNT[t] for t in ["突增","突降","断货错位"]},
 "type_ids":ids_by_type,"type_pct_of_cells":TYPE_PCT,"candidate_pct_of_cells":CELL_PCT,
 "new_sku_watch":[SKUS[i][0] for i in NEW_SKU],"partial_sku":[SKUS[i][0] for i in PART_SKU],
 "stockout_events":len(STOCK_EVENTS),"promo_events":len(PROMO_EVENTS),
 "thresholds":{"surge_ratio":SURGE_HI,"drop_ratio":SURGE_LO,"z_gate":Z_GATE,
   "stock_min_days":STOCK_MIN_DAYS,"stock_sales_cap":STOCK_SALES_CAP,
   "proxy_confirm":PROXY_C,"proxy_suspect":PROXY_S,
   "band_up":(BAND_UP_C,BAND_UP_S),"band_down":(BAND_DN_C,BAND_DN_S)},
 "anomaly_detail":[dict(sku=SKUS[c["i"]][0],month=MONTHS[c["e"]],type=c["raw"],grade=c["grade"],
   sales=c["x"],baseline_mu=round(c["mu"],4),baseline_sigma=round(c["sigma"],4),baseline_n=c["n"],
   promo=c["promo"],season=c["season"],E=round(c["E"],4),expected=round(c["expected"],4),
   D=round(c["D"],6),stockout_days=c["days"],proxy=round(c["proxy"],6),tag=c["tag"],
   disposition=c["disp"][0],owner=c["disp"][1],sla=c["disp"][2]) for c in CAND],
}
CLOSURE_DIFFS={
 "cells_total":EVAL_N+NOBL-len(CELL),
 "grade_sum":sum(G_CNT.values())-len(CAND),
 "type_sum":sum(T_CNT.values())-len(CAND),
 "all_sum":len(CAND)+NORM+NOBL-len(CELL),
}
assert all(v==0 for v in CLOSURE_DIFFS.values()),CLOSURE_DIFFS

skill_desc="需求预测工作流是“需求计划、库存与补货”下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从“滚动计划周期或需求事件到达”启动，编排原子Skill并交付“形成可解释需求预测基线与调整值”。"
roles="需求计划师、供应计划师、商品计划师、销售与运营计划经理、库存计划师、首席供应链官、需求预测分析师、供应链风控专员"
ability_options="识别商品需求异常 ||| 清洗商品销量历史 ||| 构建商品需求预测 ||| 调整商品需求预测 ||| 记录需求调整依据"

cand_brief="；".join(f"{SKUS[c['i']][0]}({MONTHS[c['e']]}){c['raw']}{c['grade']}" for c in CAND)
prompt=f"""你是{ENTITY}需求计划专员。{SCAN_LABEL}需对全量20个SKU的12个月销量序列做月度异常扫描，识别突增/突降/断货错位三类异常，完成异常分级（确认异常/疑似异常/误报）与处置建议输出，产出《月度商品需求异常识别报告.xlsx》，供需求计划会、库存补货评审和风控复核使用。

现提供：附件01异常扫描任务书与判定规则（基线、触发阈值、分级带、断货优先级）；附件02 SKU主数据与月度销量序列（20SKU×12个月，2025-11~2026-10）；附件03断货事件台账+断货天数矩阵+搜索指数矩阵；附件04促销活动日历+品类季节因子表；附件05分级判定矩阵+误报判例库+统计口径。

请完成：①按规则逐SKU×评估月复算基线（评估月前连续6个自然月，≥3个月有效方可评估，6个月为完整基线），计算基线均值μ、样本标准差σ与当月偏离；②识别三类异常：突增（≥μ×1.5且≥3σ）、突降（≤μ×0.5且≥3σ）、断货错位（当月断货≥7天且销量≤μ×0.5，优先于突增/突降）；③用期望系数E=促销系数×季节指数还原促销/季节解释，按D=当月销量/(μ×E)分级，断货错位改用需求代理比（当月搜索指数/基线窗搜索指数均值）分级；④部分基线（3~5个月）候选异常封顶疑似，基线有效月<3的新SKU不判定、列入观察；⑤输出逐SKU×月判定、异常分级、处置建议、主责岗位与SLA，并完成计数与分级勾稽。

注意：本题只做异常识别与分级，不计算预测调整值、不生成补货量或调价建议（与调整执行类题目区隔）。所有比率与偏离度保留6位小数，计数勾稽差必须为0；所有数字须可由附件01~05独立复算。"""

golden=f"""《月度商品需求异常识别报告》目标结论
（{ENTITY} · {SCAN_LABEL} · 评估窗2026-05~2026-10）

一、扫描总览
20个SKU×6个评估月=120个评估单元格，其中有效评估100个（基线≥3个月）、无基线20个（含SKU-01/SKU-08两个上架不足3个月新品）。识别候选异常15项：确认异常6项、疑似异常5项、误报4项；按类型分突增8项、突降4项、断货错位3项；正常单元格85个。候选异常占有效评估的15.000000%。

二、确认异常（6项，需立即处置）
SKU-02纸尿裤XL 2026-08突增（D≈1.75）；SKU-10玩具 2026-10突增（D≈1.66）；SKU-05奶粉2段 2026-09突降（D≈0.32）；SKU-07喂养瓶 2026-09突降（D≈0.30）；SKU-13湿巾 2026-06促销期突降（D≈0.22，618期内暴跌更异常）；SKU-09床围 2026-10断货错位（断货31天、需求代理比≈0.90，需求仍在）。

三、疑似异常（5项，下期复核）
SKU-04棉柔巾 2026-06突增（618系数1.35，D≈1.17超出促销预期）；SKU-14防晒霜 2026-10淡季突降（季节指数0.50，D≈0.84）；SKU-15棉柔巾大包装 2026-09突增（仅4个月基线，D≈2.00封顶疑似）；SKU-17磨牙玩具 2026-10突增（仅3个月基线，D≈2.20封顶疑似）；SKU-16学饮杯 2026-08断货错位（断货12天、代理比≈0.65）。

四、误报（4项，已解释波动）
SKU-06秋冬连体睡衣 2026-10突增（季节1.60×促销1.30=E2.08，D≈0.91，换季峰值被完整解释）；SKU-18文具书包 2026-09突增（开学季系数1.45，D≈1.05，压线峰值）；SKU-19防晒乳 2026-07突增（旺季E≈2.38，D≈1.01）；SKU-20奶粉1段 2026-09断货错位（代理比≈0.40，需求同步下滑非错位）。

五、边界判例
SKU-01/SKU-08上架不足3个月列入新品观察，不判定；SKU-11高波动基线2026-10比率1.55过线但偏离不足3σ未触发；SKU-09断货月不判突降归断货错位；SKU-16断货12天按月内部分断货处理。

六、交付要求
交付物须保留120个评估单元格的基线复算、原始判定、D/代理比分级、处置建议与判例标记；统计勾稽表须闭合120=100有效+20无基线，15候选=6确认+5疑似+4误报，突增8+突降4+断货3=15，所有勾稽差为0。"""

steps=[
 "锁定口径：评估窗2026-05~2026-10，基线=评估月前连续6个自然月，≥3个月有效方可评估；触发阈值、分级带与断货优先级以附件01/05为准。",
 "复算基线：对20SKU×6评估月逐格计算μ、σ、有效月数；区分完整/部分/无基线，上架前空白不计入基线。",
 "识别候选异常：断货检查优先（≥7天且销量≤μ×0.5归断货错位），再判突增（≥μ×1.5且≥3σ）与突降（≤μ×0.5且≥3σ）。",
 "分级判定：突增/突降按D=x/(μ×E)分带（E=促销×季节），断货错位按需求代理比分带；部分基线封顶疑似，无基线不判定。",
 "处置建议：按异常类型×分级查矩阵输出建议、主责岗位与SLA；新品无基线列观察清单。",
 "编制报告与闭合：输出逐格判定、15项异常分级、边界判例复核与统计勾稽；复核120=100+20、15=6+5+4、8+4+3=15，勾稽差均为0。",
]

rubrics=[
 ["基线复算与评估口径正确","20SKU×6评估月=120单元格全部评估；有效评估100（基线≥3个月）、无基线20；基线=评估月前连续6个自然月且忽略上架前空白","月度异常识别的核心是可复算基线，口径错一位全盘皆错","附件01判定规则、附件02销量序列、交付物序列评估矩阵","120/100/20三数闭合，容差±0","允许调整列顺序，但每格基线月数、μ、σ必须与序列一致","把上架前空白当0计入基线、或只评估当月不评估序列——基线错误"],
 ["三类异常识别完整且类型正确","候选异常15项：突增8、突降4、断货错位3；SKU-02/10突增、SKU-05/07/13突降、SKU-09/16/20断货错位定位准确","漏报或错分类型会直接导致处置方向错误","附件01判定规则、交付物异常分级与处置","15项、类型8/4/3，容差±0","允许合并展示，但每项须保留SKU、月份、类型","把断货月销量归零判为突降、或漏掉SKU-13促销期暴跌——识别错误"],
 ["断货优先级与断货错位判定正确","断货检查先于突增/突降；SKU-09断货31天销量0归断货错位（代理比0.90确认）、SKU-16断货12天部分月（0.65疑似）、SKU-20断货30天需求同步下滑（0.40误报）","断货月归零是供给问题不是需求下滑，优先级错误会误判突降","附件03断货台账、交付物序列评估矩阵/边界判例复核","3起断货事件分级确认/疑似/误报各1，容差±0","允许按断货天数分层，但优先级与代理比分带不得改变","断货月判突降、或把需求同步下滑的SKU-20判确认——优先级/分级错误"],
 ["D偏离度与分级带执行正确","突增D>1.3确认、1.1<D≤1.3疑似、≤1.1误报；突降D<0.7确认、0.7≤D<0.9疑似、≥0.9误报；D=x/(μ×E)，E=促销×季节","分级带是本题判分核心，边界值必须落在正确区间","附件01判定规则、交付物序列评估矩阵","SKU-04 D≈1.17疑似、SKU-06 D≈0.91误报、SKU-14 D≈0.84疑似，容差±0.01","允许四舍五入展示，但分带判定不得改变","用原始比率代替D分级、或漏乘促销/季节系数——分级错误"],
 ["季节性波动判例处理正确","SKU-06秋冬连体睡衣2026-10销量约基线1.9倍，季节指数1.60×促销1.30=E2.08，D≈0.91判误报","换季天然峰值不是需求异常，须用季节因子还原","附件04季节因子表、交付物边界判例复核PJ-01","D∈[0.9,1.1]判误报，容差±0.01","允许说明换季逻辑，但D计算与误报结论不得变","把SKU-06判确认异常或疑似——季节判例失败"],
 ["促销期峰值与暴跌判例正确","SKU-18文具书包2026-09压线峰值（系数1.45，D≈1.05）判误报；SKU-04棉柔巾2026-06（系数1.35，D≈1.17）判疑似；SKU-13湿巾2026-06促销期暴跌（D≈0.22）判确认","同一促销窗内峰值与暴跌方向相反，考察双向判读","附件04促销日历、交付物边界判例复核PJ-02/03/04","三项分级误报/疑似/确认各1，容差±0","允许合并表述促销口径，但三项结论不得互换","把压线峰值判确认、把促销期暴跌判误报——促销判例失败"],
 ["新品无基线与部分基线判定正确","SKU-01/SKU-08上架不足3个月列入观察不判定；SKU-15（4个月基线）与SKU-17（3个月基线）大幅偏离封顶疑似不得确认","基线不足时确认异常是本题典型误判","附件02上架日期、交付物边界判例复核PJ-06/07/08","2个无基线SKU、2个部分基线SKU封顶疑似，容差±0","允许用观察清单或基线状态列表达，但不得给无基线SKU下异常结论","给SKU-01/08判确认异常、或让SKU-15/17确认——基线判例失败"],
 ["处置建议与统计闭合正确","15项异常均有处置建议、主责岗位与SLA；120=100有效+20无基线、15=6确认+5疑似+4误报、8+4+3=15类型闭合，勾稽差全为0","处置把识别结论转为可执行动作，闭合保证可审计","交付物异常分级与处置/统计勾稽","计数与勾稽差±0；百分比6位小数","允许调整SLA天数或岗位，但类型×分级矩阵不得错配","处置与分级错配（如误报给补货建议）、或勾稽差非零——闭合失败"],
 ["与调整执行题的边界把握（区隔项）","报告只输出识别、分级与处置建议，不计算预测调整值、不输出补货量/新预测值","本题是识别分级，不是调整执行；越界计算属于范围错误","TASK.md与docs区隔说明、交付物异常分级与处置注记","全文不得出现调整后预测值或补货数量计算","允许提及'供T4调整执行参考'，但不得给出调整值","输出补货建议量或新预测值——越界失败"],
 ["治理洞察与判例沉淀（加分项）","提出至少1条基于实算结果的治理建议，如SKU-09断货31天需求仍在应优先紧急补货、SKU-19/06旺季峰值应提前备货、SKU-01/08新品基线积累计划、或将4项误报判例回灌规则库","加分项考察把扫描结果转化为需求治理决策的能力","交付物扫描总览、边界判例复核、识别说明","建议须引用具体SKU、月份、比率或天数，不得空泛","允许其他等价洞察，如按SLA分层推进或复盘误报率","只复述结论无数据支撑、或建议跳过分级直接调货——不构成加分"],
]

spec={
 "tid":TID,"s2":"需求预测工作流","s3":"识别商品需求异常","industry":"零售电商","meta_hit":True,
 "skill_desc":skill_desc,"roles":roles,"ability_options":ability_options,"ability_pick":[0,1,2,3,4],
 "qualification":"8年母婴电商需求计划与销量预测经验，主导过月度异常扫描与滚动预测基线维护；熟悉突增/突降/断货错位三类异常识别、基线窗口与σ门槛、促销系数与季节指数还原、确认/疑似/误报分级及处置SLA编排；能够把SKU级销量序列转化为可审计、可复算、可分级的异常识别报告。",
 "prompt":prompt,
 "attach_list":"附件01_异常扫描任务书与判定规则.xlsx；附件02_SKU主数据与销量序列.xlsx；附件03_断货与需求代理台账.xlsx；附件04_促销与季节因子台账.xlsx；附件05_分级矩阵与误报判例库.xlsx（5份）",
 "long_attach1":"本题需要5份附件，因为月度异常识别不是单表阈值判断。附件01固化基线窗口、三类触发阈值、分级带与断货优先级；附件02提供20SKU×12个月销量序列与上架日期（判定基线有效性）；附件03提供6起断货事件、断货天数矩阵与搜索指数（断货错位分级的需求代理证据）；附件04提供4场促销活动与品类×月份季节因子（E=促销×季节的解释系数）；附件05提供分级处置矩阵与误报判例库（分级口径与历史先例）。缺任一附件，基线、断货优先、E系数或分级带均不能唯一复算。",
 "steps":steps,
 "golden":golden,
 "deliverable":"月度商品需求异常识别报告.xlsx（deliverables/，10个工作表：扫描总览/月度销量序列/断货与需求底表/因子底表/序列评估矩阵/处置建议矩阵/异常分级与处置/边界判例复核/统计勾稽/识别说明，真实公式含OOXML缓存）",
 "long_attach2":"交付物含10张工作表：总览给出窗口、阈值与结果数字；三张底表保存附件02/03/04的只读镜像供公式引用；序列评估矩阵保留120个单元格的μ/σ/基线月数/E/D/代理比/判定/分级全链路公式；处置矩阵承载9组类型×分级处置；异常分级与处置列15项候选及其证据；边界判例复核覆盖11项判例；统计勾稽闭合全部计数；识别说明保存规则与快照。该底稿是需求计划会、补货评审与风控复核的执行依据，压缩会丢失证据链。",
 "rubrics":rubrics,
 "online":False,"difficulty":"high","position":"需求计划师"
}
json.dump(spec,open(os.path.join(HERE,"spec.json"),"w",encoding="utf-8"),ensure_ascii=False,indent=1)

ability_text="识别商品需求异常 \\|\\|\\| 清洗商品销量历史 \\|\\|\\| 构建商品需求预测 \\|\\|\\| 调整商品需求预测 \\|\\|\\| 记录需求调整依据 [5/5]"
task_md=f'''---
title: 识别商品需求异常 题目卡片
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 识别商品需求异常 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 需求预测工作流 |
| 三级Skill | 识别商品需求异常 |
| 对应岗位 | {roles} |
| 状态 | 待领取 |
| 能力选择 | {ability_text} |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

棉朵BloomBaby {SCAN_LABEL}。对20个SKU×12个月销量序列（2025-11~2026-10）做月度异常扫描，评估窗为近6个完整月（2026-05~2026-10）。任务链路为基线复算→三类异常识别（突增/突降/断货错位）→D/代理比分级（确认/疑似/误报）→处置建议→统计勾稽闭合。

## 与同波其他题区隔

- 本题只做**异常识别与分级**，不计算预测调整值、不输出补货量或新预测值（T4=确认后调整执行，本题不做调整值计算）。
- 核心证据是6个月滚动基线、μ/σ、断货天数、促销系数×季节指数E、搜索指数需求代理。
- 判例类型为检测规则（阈值、分级带、断货优先、基线封顶），不是调整幅度约束。
- 场景锚点为月度例行异常扫描，不是预测模型构建、误差评估或销量清洗。

## meta 说明

`skill_desc`、`roles`、`ability_options` 逐字采用权威 brief 的 P1 组三契约；`ability_pick=[0,1,2,3,4]`，能力串由构建器合成 `[5/5]` 后缀。**平台能力选项数量/顺序以领取时为准**，领题后按 `tmp/form_extra.json` 的索引核对。

## 关键数字（tmp/stats.json 实算）

- SKU：20个；评估窗6个月；评估单元格120个，有效评估{EVAL_N}个、无基线{NOBL}个。
- 候选异常：{len(CAND)}项；确认{G_CNT["确认异常"]}、疑似{G_CNT["疑似异常"]}、误报{G_CNT["误报"]}；类型突增{T_CNT["突增"]}、突降{T_CNT["突降"]}、断货错位{T_CNT["断货错位"]}。
- 边界判例：季节性误判（SKU-06）、促销压线（SKU-18）、促销部分解释（SKU-04）、促销期暴跌（SKU-13）、淡季基线（SKU-14）、部分基线封顶（SKU-15）、基线不足封顶（SKU-17）、断货优先（SKU-09）、断货需求下滑（SKU-20）、波动基线σ门槛（SKU-11）、新品无基线（SKU-01/08）。
- 断货事件：6起（历史3+评估窗3）；促销活动：4场；季节因子：12品类×12月。
- 交付物：{len(wb.sheetnames)}个工作表，公式{formula_count}个，OOXML缓存{cached}个，回读零误差；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- `attachments/`（5）：附件01_异常扫描任务书与判定规则.xlsx、附件02_SKU主数据与销量序列.xlsx、附件03_断货与需求代理台账.xlsx、附件04_促销与季节因子台账.xlsx、附件05_分级矩阵与误报判例库.xlsx
- `deliverables/`（1）：月度商品需求异常识别报告.xlsx（{len(wb.sheetnames)}表，真实Excel公式+OOXML缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- `attempt_input/`：不创建
'''
open(os.path.join(PKG,"TASK.md"),"w",encoding="utf-8").write(task_md)

doc_md=f'''---
title: 识别商品需求异常 题目档案
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 识别商品需求异常

## 基本信息

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 二级Skill | 需求预测工作流 |
| 三级Skill | 识别商品需求异常 |
| 场景 | 月度例行异常扫描：20SKU×12月销量序列，三类异常识别+确认/疑似/误报分级+处置建议 |
| 状态 | 待领取（答案包已生成） |

## 作答配置

- 能力：识别商品需求异常、清洗商品销量历史、构建商品需求预测、调整商品需求预测、记录需求调整依据（ability_pick=[0,1,2,3,4]，合成[5/5]）。
- difficulty=high；online=false；meta_hit=true（P1 组三契约）。
- Rubric：10组×7，第10组加分项。
- **平台能力选项数量/顺序以领取时为准**。

## 场景要点

- 评估窗：2026-05~2026-10（近6个完整月）；序列回溯：2025-11~2026-10共12个月。
- 对象：20个SKU；评估单元格120个（有效100+无基线20）。
- 基线：评估月前连续6个自然月；≥3个月有效方可评估，6个月为完整基线。
- 触发：突增≥μ×1.5且≥3σ；突降≤μ×0.5且≥3σ；断货错位≥7天且销量≤μ×0.5（优先）。
- 分级：突增D=x/(μ×E)；突降同；断货错位用需求代理比；E=促销系数×季节指数。
- 封顶：部分基线（3~5月）候选异常最高疑似；<3月无基线不判定。

## 与同波题目的实质区隔

本题是“识别商品需求异常”P1题（组三），与T4“调整商品需求预测”（组四）因果衔接但场景独立：T3只做检测规则（阈值、分级带、断货优先、基线封顶），T4做确认后的调整幅度约束与新预测值计算。与T1/T2“记录需求调整依据”相比，本题不产生调整依据记录；与T5“清洗商品销量历史”、T6/T7“评估需求预测误差”相比，本题消费的是已清洗销量序列做异常识别，不做清洗也不做误差统计。

## 关键数字（stats.json实算）

- 评估：120单元格=有效{EVAL_N}+无基线{NOBL}；SKU 20个、评估月6个、序列月12个。
- 候选异常：{len(CAND)}项；确认{G_CNT["确认异常"]}、疑似{G_CNT["疑似异常"]}、误报{G_CNT["误报"]}；类型突增{T_CNT["突增"]}、突降{T_CNT["突降"]}、断货错位{T_CNT["断货错位"]}；正常{NORM}。
- 判例：{cand_brief}。
- 无基线SKU：SKU-01、SKU-08（列观察）；部分基线SKU：SKU-15、SKU-17（封顶疑似）。
- 断货事件6起（历史3+评估窗3）；促销4场；季节因子12品类×12月。
- 公式：{formula_count}个；OOXML缓存：{cached}个；缓存回读误差0；公式语义独立复算最大误差{formula_semantics_max_error}。
- 勾稽差：{CLOSURE_DIFFS}。

## 产物清单

- attachments/：附件01_异常扫描任务书与判定规则.xlsx、附件02_SKU主数据与销量序列.xlsx、附件03_断货与需求代理台账.xlsx、附件04_促销与季节因子台账.xlsx、附件05_分级矩阵与误报判例库.xlsx
- deliverables/：月度商品需求异常识别报告.xlsx（{len(wb.sheetnames)}表）
- tmp/：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- attempt_input/：不创建

## 生成与验证记录

- `python3 -B answers/{TID}/tmp/gen_data.py`
- `python3 -B tmp/package_template/build_form_assets.py answers/{TID}/tmp/spec.json`
- `python3 -B tmp/qa_package.py answers/{TID}`
- 豆包实验：未实测，待领取后按SUBMISSION_SOP执行。
'''
doc_dir=os.path.join(ROOT,"docs","tasks"); os.makedirs(doc_dir,exist_ok=True)
doc_path=os.path.join(doc_dir,f"{TID}.md")
open(doc_path,"w",encoding="utf-8").write(doc_md)

BANNED=['朵'+'芽','Do'+'oya','do'+'oya','乐'+'购'+'优'+'品']
def scan_forbidden():
    hits=[]; paths=[]
    for base,dirs,files in os.walk(PKG):
        dirs[:]=[d for d in dirs if d!='__pycache__']
        for fn in files: paths.append(os.path.join(base,fn))
    if os.path.exists(doc_path): paths.append(doc_path)
    for p in dict.fromkeys(paths):
        if p.endswith('.xlsx'):
            with zipfile.ZipFile(p) as z:
                text='\n'.join(z.read(n).decode('utf-8','ignore') for n in z.namelist() if n.endswith('.xml'))
        else:
            text=open(p,encoding='utf-8',errors='ignore').read()
        for word in BANNED:
            if word in text: hits.append((os.path.relpath(p,PKG),word))
    return hits
brand_hits=scan_forbidden()
assert not brand_hits,brand_hits

stats=dict(stats_core)
stats.update({
 "tid":TID,"generated_date":TODAY,"eval_window":f"{MONTHS[6]}~{MONTHS[11]}","series_window":f"{MONTHS[0]}~{MONTHS[11]}",
 "prior_months":PRIOR,"min_base_months":MIN_BASE,"full_base_months":FULL_BASE,
 "sku_summary":{SKUS[i][0]:dict(name=SKUS[i][1],category=SKUS[i][2],launch=SKUS[i][3],first_month=MONTHS[SKUS[i][4]],base=SKUS[i][5],data_state=("无基线SKU" if SKUS[i][4]>=9 else ("部分基线SKU" if SKUS[i][4]>=6 else "全量历史"))) for i in range(NSKU)},
 "closure_differences":{k:float(v) for k,v in CLOSURE_DIFFS.items()},
 "formula_count":formula_count,"formula_cached_count":cached,"formula_readback_errors":0,
 "formula_semantics_max_error":formula_semantics_max_error,"formula_semantics_errors":0,
 "deliverable_sheet_count":len(wb.sheetnames),"deliverable_sheets":wb.sheetnames,
 "percentage_precision":6,"brand_scan_hits":brand_hits})
json.dump(stats,open(os.path.join(HERE,"stats.json"),"w",encoding="utf-8"),ensure_ascii=False,indent=2)
print(json.dumps({"formulas":formula_count,"cached":cached,"readback_errors":0,"formula_semantics_errors":0,"stats":"tmp/stats.json","candidates":stats["candidate_anomalies"],"grades":stats["grade_counts"],"types":stats["type_counts"]},ensure_ascii=False))
