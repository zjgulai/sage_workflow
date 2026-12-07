#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037543706545939 双12大促即时配送订单量预测专项（棉朵BloomBaby 4城16分区）。

产出：attachments×5 / deliverables×1（真实公式+OOXML缓存）/ tmp/spec.json / tmp/stats.json。
模型：近6周日粒度基线→剔除异常日→同星期几基准→×小时分布×门店参与调整×期日系数×直播系数
      →小时级订单/件量预测→订单量/件量双口径骑手缺口→机动池调配→渠道拆分+95%置信区间。
"""
import json, os, re, sys, zipfile, xml.etree.ElementTree as ET, random, math
from collections import Counter, defaultdict
from datetime import date, datetime, timedelta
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

TID = "7709037543706545939"
ENTITY, COMPANY = "棉朵BloomBaby", "棉朵（上海）母婴科技有限公司"
# ---- 预测日历：预热期4天 + 峰值日1天 + 返场期3天 ----
FC_DAYS = [  # (date, 期别, 平台大促系数, 满减档位, 满减系数, 期件单价系数)
 ("2026-12-08","预热期",1.05,"满99减12",1.05,1.03),
 ("2026-12-09","预热期",1.10,"满149减20",1.09,1.03),
 ("2026-12-10","预热期",1.15,"满199减30",1.13,1.04),
 ("2026-12-11","预热期",1.22,"满299减45",1.19,1.05),
 ("2026-12-12","峰值日",1.28,"满399减60",1.25,1.10),
 ("2026-12-13","返场期",1.12,"满299减40",1.17,1.06),
 ("2026-12-14","返场期",1.06,"满199减28",1.11,1.05),
 ("2026-12-15","返场期",1.00,"满99减15",1.06,1.04),
]
PERIOD_COEF = {"预热期":1.50,"峰值日":2.40,"返场期":1.65}   # 期别基础系数
# ---- 基线窗口：近6周 2026-10-27 ~ 2026-12-07（42天，每星期几恰6次观测）----
BASE_START, BASE_END = date(2026,10,27), date(2026,12,7)
HOURS = list(range(8,23))            # 营业时段 08:00-22:00 共15个小时档
BASE_DAYS = (BASE_END-BASE_START).days + 1
assert BASE_DAYS == 42
# ---- 全局参数 ----
Z95 = 1.96                            # 95%置信区间 z 值
CAP_O = 4.0                           # 订单口径：单/骑手/小时（大促批量配送口径）
CAP_I = 13.0                          # 件量口径：件/骑手/小时
PRI_P1, PRI_P2 = 8.0, 4.0             # 调配优先级阈值（峰值缺口骑手数）
LIVE_MULT = 1.15                      # 直播时段订单系数
# 星期因子（ISO 1=周一..7=周日），基线日订单量=分区基准×因子×噪声×异常系数
WD_FACTOR = {1:0.95,2:1.00,3:1.02,4:1.03,5:1.07,6:1.45,7:1.32}
CHANNELS = ["美团闪购","饿了么","抖音小时达","棉朵小程序"]
# 分区主数据：code,name,city,门店总数,参与门店,大促在岗骑手/小时,出勤率,单均件数,基准日订单量(周二-周四口径)
ZONES = [
 ("SH-01","徐汇五角场","上海市",6,5,72,0.95,3.2,620),
 ("SH-02","浦东张江","上海市",5,4,58,0.93,3.0,540),
 ("SH-03","静安南京西路","上海市",5,5,64,0.96,2.9,580),
 ("SH-04","黄浦外滩","上海市",4,4,50,0.92,3.4,470),
 ("HZ-01","西湖文三路","杭州市",5,4,62,0.94,3.1,560),
 ("HZ-02","拱墅运河","杭州市",4,3,46,0.90,2.7,430),
 ("HZ-03","滨江高新","杭州市",5,5,68,0.95,3.3,600),
 ("HZ-04","余杭未来科技城","杭州市",4,3,44,0.91,2.8,400),
 ("NJ-01","鼓楼湖南路","南京市",5,4,58,0.93,3.0,540),
 ("NJ-02","玄武中山路","南京市",4,4,52,0.94,3.5,500),
 ("NJ-03","建邺河西","南京市",4,3,44,0.92,2.9,420),
 ("NJ-04","江宁东山","南京市",3,2,36,0.89,2.6,360),
 ("SZ-01","姑苏观前","苏州市",4,4,54,0.93,3.2,520),
 ("SZ-02","工业园星湖","苏州市",4,3,48,0.92,2.8,460),
 ("SZ-03","吴中天鹅湖","苏州市",3,3,40,0.90,3.0,390),
 ("SZ-04","相城元和","苏州市",3,2,34,0.88,2.5,340),
]
CITIES = ["上海市","杭州市","南京市","苏州市"]
CITY_POOL = {"上海市":18,"杭州市":5,"南京市":20,"苏州市":15}   # 城市级机动骑手池（峰值小时可到岗名）
CITY_SHORT = {"上海市":"上海","杭州市":"杭州","南京市":"南京","苏州市":"苏州"}
# 渠道份额：每分区4渠道合计=1（确定性扰动）
def channel_shares(zcode, seed):
    rng = random.Random(seed)
    base = [0.46,0.27,0.15,0.12]
    w = [max(0.05, b*(1+rng.uniform(-0.18,0.18))) for b in base]
    s = sum(w); vals=[round(x/s,6) for x in w]
    vals[-1] = round(1.0 - sum(vals[:-1]),6)   # 末位补齐使合计恰为1
    return vals
# 小时分布系数：双峰（午间12点/晚高峰19-20点），分区差异化；15档对应08:00-22:00
BASE_PROFILE = [0.052,0.048,0.052,0.060,0.088,0.062,0.048,0.052,0.058,0.066,0.072,0.085,0.078,0.055,0.042]
def hourly_shares(zcode, seed):
    rng = random.Random(seed+7)
    prof = BASE_PROFILE[:]
    # 分区级扰动：午后/晚间权重微调
    for i in range(15):
        prof[i] *= (1+rng.uniform(-0.10,0.10))
    s = sum(prof)
    vals = [round(x/s,6) for x in prof]
    vals[-1] = round(1.0 - sum(vals[:-1]),6)   # 末位补齐使合计恰为1
    return vals
# 直播排期：(城市, 日期, 起始小时, 结束小时) 结束小时含当档
LIVE_SESSIONS = [
 ("上海市","2026-12-08",19,21),("上海市","2026-12-10",12,14),("上海市","2026-12-11",19,21),
 ("上海市","2026-12-12",12,14),("上海市","2026-12-12",19,21),("上海市","2026-12-13",19,20),
 ("上海市","2026-12-15",19,21),
 ("杭州市","2026-12-09",19,21),("杭州市","2026-12-11",12,14),("杭州市","2026-12-11",19,21),
 ("杭州市","2026-12-12",19,21),("杭州市","2026-12-13",12,14),("杭州市","2026-12-14",19,21),
 ("南京市","2026-12-08",12,14),("南京市","2026-12-10",19,21),("南京市","2026-12-11",19,21),
 ("南京市","2026-12-12",12,14),("南京市","2026-12-12",19,21),("南京市","2026-12-13",19,21),
 ("南京市","2026-12-15",12,14),
 ("苏州市","2026-12-09",12,14),("苏州市","2026-12-10",19,21),("苏州市","2026-12-11",19,21),
 ("苏州市","2026-12-12",19,21),("苏州市","2026-12-13",12,14),("苏州市","2026-12-14",19,21),
 ("苏州市","2026-12-15",19,21),
]
LIVE_SET = {(c,d,h) for c,d,h1,h2 in LIVE_SESSIONS for h in range(h1,h2+1)}
# ---- 异常日剔除清单：(日期, [分区], 原因类别, 异常方向系数) ----
# 方向系数：<1=需求受抑，>1=应急增单，≈2.5=平台大促日
EXCL_RULES = [
 ("2026-11-03",["HZ-01","HZ-02","HZ-03","HZ-04"],"极端天气-暴雨",0.55),
 ("2026-11-09",["SH-01","SH-03"],"极端天气-大风降温",0.70),
 ("2026-11-16",["NJ-01","NJ-02","NJ-03","NJ-04"],"极端天气-寒潮应急增单",1.32),
 ("2026-11-23",["SZ-01","SZ-04"],"极端天气-雷阵雨",0.62),
 ("2026-12-02",["NJ-02","NJ-04"],"极端天气-短时强降雨",0.58),
 ("2026-11-05",["SZ-02","SZ-04"],"系统故障-订单系统",0.50),
 ("2026-11-19",["SH-01","SH-03"],"系统故障-支付通道",0.48),
 ("2026-11-26",["NJ-01","NJ-03"],"系统故障-履约系统",0.52),
 ("2026-11-30",["HZ-02","HZ-04"],"系统故障-骑手调度",0.55),
]
PROMO_DAY, PROMO_MULT = date(2026,11,11), 2.45   # 双11平台大促日，全分区剔除
EXCL = {}   # (zone_code, iso_date) -> (reason, mult)
for ds, zs, reason, mult in EXCL_RULES:
    for z in zs: EXCL[(z,ds)] = (reason,mult)
for z in ZONES: EXCL[(z[0],PROMO_DAY.isoformat())] = ("平台大促日-双11",PROMO_MULT)
N_EXCL = len(EXCL)

D = lambda x: Decimal(str(x))
def money(x): return D(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
def dt(s): return date.fromisoformat(s)
def f2(x): return float(money(x))
ATT = os.path.join(PKG,"attachments"); DEL = os.path.join(PKG,"deliverables")
for d in (ATT,DEL): os.makedirs(d, exist_ok=True)

# ================= 基线日粒度生成（确定性） =================
rng = random.Random(7709037543706545939)
ZMAP = {z[0]: dict(code=z[0],name=z[1],city=z[2],stores=z[3],join=z[4],
                   riders=z[5],att=z[6],items=z[7],base=z[8],
                   p=z[4]/z[3], supply=z[5]*z[6],
                   shares=hourly_shares(z[0],z[8]), channels=channel_shares(z[0],z[8]+99))
        for z in ZONES}
BASE_ROWS = []   # dict per zone-day
for z in ZONES:
    zc = z[0]
    for i in range(BASE_DAYS):
        d0 = BASE_START + timedelta(days=i); wd = d0.isoweekday()
        key = (zc, d0.isoformat())
        noise = 1 + rng.gauss(0,0.085)
        mult = 1.0; flag = 0; reason = ""
        if key in EXCL:
            reason, mult = EXCL[key]; flag = 1
            mult = mult * (1 + rng.uniform(-0.06,0.06))
        orders = max(20, round(z[8]*WD_FACTOR[wd]*noise*mult))
        items = round(orders * z[7] * (1 + rng.gauss(0,0.04)),1)
        BASE_ROWS.append(dict(zone=zc,city=z[2],date=d0,wd=wd,orders=orders,
                              items=items,flag=flag,reason=reason))
assert len(BASE_ROWS) == 16*42 == 672
# ---- 同星期几清洗后基准统计 ----
ZD = {}   # (zone,wd) -> dict(mean,sd,n)
for z in ZONES:
    zc=z[0]
    for wd in range(1,8):
        vals=[r["orders"] for r in BASE_ROWS if r["zone"]==zc and r["wd"]==wd and r["flag"]==0]
        assert len(vals)>=4,(zc,wd,len(vals))
        m=sum(vals)/len(vals); sd=(sum((v-m)**2 for v in vals)/(len(vals)-1))**0.5
        ZD[(zc,wd)] = dict(mean=m,sd=sd,n=len(vals))
print("baseline rows=672 exclusions=",N_EXCL,
      "min weekday obs=",min(v["n"] for v in ZD.values()))

# ================= 预测日参数与系数合成 =================
FC = []   # dict per forecast date
for i,(ds,period,plat,tier,coup,itemc) in enumerate(FC_DAYS):
    d0 = dt(ds); U = PERIOD_COEF[period]*plat*coup
    FC.append(dict(date=d0,wd=d0.isoweekday(),period=period,plat=plat,tier=tier,
                   coup=coup,itemc=itemc,U=U,idx=i))
PEAK_DATE = dt("2026-12-12")
# 分区日参数：F=1+p*(U-1)；预测日基准=同星期几日均×F（不含直播）
ZDAYS = []  # 128 rows
for z in ZONES:
    zc=z[0]; zm=ZMAP[zc]
    for fd in FC:
        st = ZD[(zc,fd["wd"])]
        F = 1 + zm["p"]*(fd["U"]-1)
        ZDAYS.append(dict(zone=zc,city=zm["city"],date=fd["date"],wd=fd["wd"],
                          period=fd["period"],U=fd["U"],p=zm["p"],F=F,idx=fd["idx"],
                          base=st["mean"],sd=st["sd"],n=st["n"],
                          day_base=st["mean"]*F,
                          live_avg=round(sum(LIVE_MULT if (zm["city"],fd["date"].isoformat(),h) in LIVE_SET else 1.0 for h in HOURS)/len(HOURS),6)))
assert len(ZDAYS)==128
# ================= 小时级预测 =================
FC_ROWS = []   # 明细行：zone,date,hour + inputs + derived
for z in ZONES:
    zc=z[0]; zm=ZMAP[zc]
    for zd in ZDAYS:
        if zd["zone"]!=zc: continue
        fd = FC[zd["idx"]]
        for h in HOURS:
            live = LIVE_MULT if (zm["city"],zd["date"].isoformat(),h) in LIVE_SET else 1.0
            orders = zd["base"]*zm["shares"][h-8]*zd["F"]*live
            items = orders*zm["items"]*fd["itemc"]
            dem_o = orders/CAP_O; dem_i = items/CAP_I
            gap_o = dem_o - zm["supply"]; gap_i = dem_i - zm["supply"]
            bind = max(gap_o,gap_i); pos = max(bind,0.0)
            FC_ROWS.append(dict(zone=zc,city=zm["city"],date=zd["date"],wd=zd["wd"],
                period=zd["period"],hour=h,live=live,base=zd["base"],share=zm["shares"][h-8],
                F=zd["F"],items_pp=zm["items"],itemc=fd["itemc"],supply=zm["supply"],
                orders=orders,items=items,dem_o=dem_o,dem_i=dem_i,
                gap_o=gap_o,gap_i=gap_i,bind=bind,pos=pos))
assert len(FC_ROWS)==1920
# ================= 分区日汇总 =================
ZDSUM = []
for zd in ZDAYS:
    rows=[r for r in FC_ROWS if r["zone"]==zd["zone"] and r["date"]==zd["date"]]
    assert len(rows)==15
    tot_o=sum(r["orders"] for r in rows); tot_i=sum(r["items"] for r in rows)
    pk=max(rows,key=lambda r:r["bind"])
    ci_half = Z95*zd["sd"]*zd["F"]
    ZDSUM.append(dict(zone=zd["zone"],city=zd["city"],date=zd["date"],wd=zd["wd"],
        period=zd["period"],orders=tot_o,items=tot_i,
        dem_o_pk=pk["dem_o"],dem_i_pk=pk["dem_i"],supply=ZMAP[zd["zone"]]["supply"],
        gap_o_pk=pk["gap_o"],gap_i_pk=pk["gap_i"],bind_pk=pk["bind"],
        peak_hour=pk["hour"],gap_hours=sum(r["pos"] for r in rows),
        ci_half=ci_half,lo=tot_o-ci_half,hi=tot_o+ci_half,
        caliber="订单量口径" if pk["gap_o"]>pk["gap_i"] else "件量口径"))
assert len(ZDSUM)==128
# ================= 断言与分布统计 =================
TOT_ORDERS = sum(r["orders"] for r in FC_ROWS)
TOT_ITEMS = sum(r["items"] for r in FC_ROWS)
TOT_GAPH = sum(r["pos"] for r in FC_ROWS)          # 缺口骑手·小时
PEAK_ORDERS = sum(r["orders"] for r in FC_ROWS if r["period"]=="峰值日")
PEAK_GAPH = sum(r["pos"] for r in FC_ROWS if r["period"]=="峰值日")
PERIOD_ORDERS = {p:sum(r["orders"] for r in FC_ROWS if r["period"]==p) for p in ["预热期","峰值日","返场期"]}
PERIOD_GAPH = {p:sum(r["pos"] for r in FC_ROWS if r["period"]==p) for p in ["预热期","峰值日","返场期"]}
# 峰值日逐区缺口
PEAK_BY_ZONE = {zd["zone"]:zd for zd in ZDSUM if zd["date"]==PEAK_DATE}
# 城市峰值日需求：仅累计正缺口（bind_pk>0 的峰值小时缺口骑手数）
CITY_PEAK_POS = {c:sum(max(v["bind_pk"],0.0) for k,v in PEAK_BY_ZONE.items() if v["city"]==c) for c in CITIES}
CITY_PEAK_GAPH = {c:sum(v["gap_hours"] for k,v in PEAK_BY_ZONE.items() if v["city"]==c and v["gap_hours"]>0) for c in CITIES}
CITY_PEAK_RIDERS = {c:sum(1 for zd in ZDSUM if zd["date"]==PEAK_DATE and zd["city"]==c and zd["bind_pk"]>0) for c in CITIES}
CALIBER_CNT = Counter(zd["caliber"] for zd in ZDSUM if zd["date"]==PEAK_DATE)
CALIBER_ALL = Counter(zd["caliber"] for zd in ZDSUM)
GAP_ZONE_DAYS = sum(1 for zd in ZDSUM if zd["bind_pk"]>0)
GAP_BY_PERIOD = {p:sum(1 for zd in ZDSUM if zd["period"]==p and zd["bind_pk"]>0) for p in ["预热期","峰值日","返场期"]}
print("orders total=%.0f peak=%.0f"%(TOT_ORDERS,PEAK_ORDERS))
print("gap rider-hours total=%.0f peak=%.0f"%(TOT_GAPH,PEAK_GAPH))
print("period orders:",{k:round(v) for k,v in PERIOD_ORDERS.items()})
print("period gap-h:",{k:round(v,1) for k,v in PERIOD_GAPH.items()})
print("gap zone-days by period:",GAP_BY_PERIOD,"total:",GAP_ZONE_DAYS)
print("peak caliber:",dict(CALIBER_CNT),"all-days caliber:",dict(CALIBER_ALL))
print("city peak pos-demand:",{k:round(v,1) for k,v in CITY_PEAK_POS.items()},
      "gap-h:",{k:round(v,1) for k,v in CITY_PEAK_GAPH.items()},"pool:",CITY_POOL)
for zc in ["SH-01","SH-02","SH-03","SH-04","HZ-01","HZ-02","HZ-03","HZ-04",
           "NJ-01","NJ-02","NJ-03","NJ-04","SZ-01","SZ-02","SZ-03","SZ-04"]:
    v=PEAK_BY_ZONE[zc]; print(zc,"peak orders=%.0f"%v["orders"],"bind_pk=%.1f"%v["bind_pk"],
        "@h%d"%v["peak_hour"],"caliber",v["caliber"],"gap_h=%.1f"%v["gap_hours"])

# ================= 机动池调配（城市级机动池，按缺口优先级消耗） =================
# 池=峰值小时可到岗机动骑手数；需求=分区峰值小时绑定缺口骑手数取整(ceil)；
# 调配范围=预测窗口内全部缺口分区日（当前仅峰值日存在正缺口）。
POOL = CITY_POOL   # 单一事实源：城市级机动骑手池
ALLOC = []   # 峰值日全部16分区（含需求=0行，完整呈现覆盖判断）
for city in CITIES:
    cands = [zd for zd in ZDSUM if zd["date"]==PEAK_DATE and zd["city"]==city]
    def _pri(zd):
        b=zd["bind_pk"]; return (1 if b>=PRI_P1 else 2 if b>=PRI_P2 else 3, -b)
    cands.sort(key=_pri)
    remain = POOL[city]
    for zd in cands:
        need = max(0, math.ceil(zd["bind_pk"]-1e-9))
        pri = ("P1" if zd["bind_pk"]>=PRI_P1 else "P2" if zd["bind_pk"]>=PRI_P2 else "P3") if need>0 else "—"
        alloc = min(need, remain); remain -= alloc
        ALLOC.append(dict(zone=zd["zone"],city=city,date=zd["date"],period=zd["period"],
            peak_hour=zd["peak_hour"],caliber=zd["caliber"],bind=zd["bind_pk"],
            need=need,pri=pri,alloc=alloc,uncovered=need-alloc))
assert len(ALLOC)==16
ALLOC_NEED  = {c:sum(a["need"] for a in ALLOC if a["city"]==c) for c in CITIES}
ALLOC_GOT   = {c:sum(a["alloc"] for a in ALLOC if a["city"]==c) for c in CITIES}
ALLOC_UNCOV = {c:ALLOC_NEED[c]-ALLOC_GOT[c] for c in CITIES}
ALLOC_SURP  = {c:POOL[c]-ALLOC_GOT[c] for c in CITIES}
print("alloc need:",ALLOC_NEED,"got:",ALLOC_GOT,"uncov:",ALLOC_UNCOV,"surplus:",ALLOC_SURP)
for a in ALLOC:
    if a["need"]>0: print(" ",a["city"],a["zone"],"need",a["need"],a["pri"],"alloc",a["alloc"],"@h%d"%a["peak_hour"],a["caliber"])
# 城市级调配建议文本（实算驱动）
ALLOC_ACTION = {}
for c in CITIES:
    unc=ALLOC_UNCOV[c]; sur=ALLOC_SURP[c]
    if unc<=0 and sur>0:
        ALLOC_ACTION[c]=(f"机动池调配完成：{CITY_SHORT[c]}峰值日分区缺口全部由本市机动池覆盖，"
            f"池内仍余{sur}人富余，可跨城支援缺口城市（建议优先支援地理相邻且缺口最大的城市）。")
    elif unc<=0:
        ALLOC_ACTION[c]=f"机动池调配完成：{CITY_SHORT[c]}峰值日分区缺口全部由本市机动池覆盖，池内无富余。"
    else:
        parts=[f"{CITY_SHORT[c]}峰值日机动池{POOL[c]}人已全部投用，仍有{unc}人缺口未覆盖"]
        if sur>0: parts.append(f"；建议优先跨城支援（{CITY_SHORT[c]}池外城市中杭州等富余城市可调剂）")
        parts.append("；同步启动平台运力补贴与分时限流预案，优先保障P1级缺口分区")
        ALLOC_ACTION[c]="".join(parts)+"。"
print("actions:",{k:v[:30] for k,v in ALLOC_ACTION.items()})

# ================= workbook helpers =================
HDR = PatternFill("solid", fgColor="1F4E78")
HF = Font(color="FFFFFF", bold=True, size=10)
TF = Font(bold=True, size=12, color="1F4E78")
NF = Font(italic=True, size=9, color="595959")
CACHE, EXPECT = {}, {}
NUM2, PCT6, INT, INTG = '0.00', '0.000000%', '#,##0', '0.000000'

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
def xroundup(value,ndigits):
    return math.copysign(math.ceil(abs(float(value))*(10**int(ndigits)))/(10**int(ndigits)),value)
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
         'ROUNDUP':xroundup,'SQRT':lambda v: math.sqrt(float(v)),
         'SUM':lambda *args: sum((float(v) for v in flatten(args)),0.0),'COUNTIF':xcountif,'COUNTIFS':xcountifs,
         'SUMIF':xsumif,'SUMIFS':xsumifs,'COUNTA':lambda *args: sum(1 for v in flatten(args) if v not in (None,'')),
         'AVERAGE':lambda *args: sum(float(v) for v in flatten(args))/len(flatten(args)),
         'MIN':lambda *args: min(flatten(args)),'MAX':lambda *args: max(flatten(args)),'STDEV_S':stdev_s,
         'ABS':abs,'VLOOKUP':xvlookup,'CONCATENATE':lambda *args: ''.join(excel_text(v) for v in flatten(args)),'LEN':lambda value: len(excel_text(value))}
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

WD_NAME = {1:"周一",2:"周二",3:"周三",4:"周四",5:"周五",6:"周六",7:"周日"}

# ---------- attachments ----------
# 附件01：预测任务书与口径规则
wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"预测任务书",f"{ENTITY} · 双12大促区域即时订单量预测任务书",["项目","内容"],[
 ["预测主体",f"{COMPANY}（品牌：{ENTITY}）即时零售配送网络"],
 ["预测对象","上海/杭州/南京/苏州4城16个即时配送分区；双12大促预热期、峰值日、返场期（2026-12-08至2026-12-15）小时级订单量与件量"],
 ["预测性质","大促专项预测：近6周基线剔除异常日→同星期几基准→大促系数合成→小时级拆分→订单量/件量双口径运力缺口→机动池调配→渠道拆分与置信区间"],
 ["输出","区域即时订单量预测与运力测算报告.xlsx"],
 ["与常规预测区隔","本题为双12峰值专项，强调异常日剔除、大促系数、双口径缺口与置信区间；与常规周末/日常活动预测任务域区隔"],
 ["平台能力选项数量/顺序以领取时为准","领题后按form_extra.json索引核对"]],[30,110])
sheet_table(wb,"口径规则",f"{ENTITY} · 预测口径与核算规则",["口径项","规则","说明"],[
 ["基线窗口","近6周日粒度：2026-10-27至2026-12-07共42天","每分区每星期几恰6次观测，剔除后不少于4次"],
 ["异常日剔除","剔除极端天气日、系统故障日与平台大促日（双11全分区剔除）","剔除明细与方向系数见附件03剔除规则表；剔除后订单量不参与基准统计"],
 ["同星期几基准","按分区×星期几计算剔除后订单量均值、样本标准差与纳入天数","标准差用于置信区间，均值用于预测基准"],
 ["期日系数合成","综合系数U=期别基础系数×平台大促系数×满减系数；门店调整F=1+门店参与率×(U-1)","参与率=大促参与门店数÷门店总数，分区间差异化"],
 ["小时拆分","营业时段08:00-22:00共15个小时档","小时份额按分区差异化分布且合计=1；直播时段订单量×1.15"],
 ["双口径运力","订单口径需求=订单量÷4.0单/骑手/时；件量口径需求=件量÷13.0件/骑手/时","每小时取两口径缺口较大者为绑定缺口，负缺口按0计"],
 ["置信区间","分区日订单量95%预测区间=预测订单量±1.96×同星期几基准标准差×F","z=1.96，半宽随基准波动与大促放大系数联动"],
 ["渠道拆分","订单量与件量按分区渠道份额拆分至美团闪购/饿了么/抖音小时达/棉朵小程序","各渠道份额合计=1，拆分后合计=分区日合计"],
 ["调配规则","机动池为城市级；按P1≥8人/P2≥4人/P3其余优先级消耗本市池","需求=分区峰值小时绑定缺口取整；池不足部分列入升级建议"],
 ["精度与勾稽","订单量/件量保留2位小数，比率保留6位小数","所有分项合计=合计，勾稽差必须为0"]],
 [16,40,80])
sheet_table(wb,"系数与容量参数",f"{ENTITY} · 全局系数与容量参数",["参数","数值","说明"],[
 ["期别基础系数-预热期",1.50,"预热期4天（12-08至12-11）"],
 ["期别基础系数-峰值日",2.40,"峰值日1天（12-12）"],
 ["期别基础系数-返场期",1.65,"返场期3天（12-13至12-15）"],
 ["订单口径单产能(CAP_O)",4.0,"单/骑手/小时，大促批量配送口径"],
 ["件量口径件产能(CAP_I)",13.0,"件/骑手/小时"],
 ["置信区间z值(Z95)",1.96,"95%置信区间"],
 ["直播时段订单系数",1.15,"直播排期覆盖的城市×日期×小时档"],
 ["调配优先级P1阈值",8.0,"峰值绑定缺口骑手数≥8为P1"],
 ["调配优先级P2阈值",4.0,"峰值绑定缺口骑手数≥4为P2，低于4为P3"],
 ["机动池口径","城市级峰值小时可到岗机动骑手数","规模见附件02城市机动池表"]],
 [34,14,80])
sheet_table(wb,"调配与闭合规则",f"{ENTITY} · 机动池调配与统计闭合规则",["项目","规则","说明"],[
 ["调配范围","预测窗口内全部缺口分区日（峰值小时绑定缺口>0）","当前缺口集中于峰值日，其余日期列示缺口骑手·小时"],
 ["调配顺序","城市内按优先级P1→P2→P3、同级按缺口降序消耗本市机动池","跨城市不混用机动池"],
 ["需求口径","需求缺口=ROUNDUP(峰值小时绑定缺口,0)骑手数","按峰值同时在线口径取整"],
 ["未覆盖处理","池不足部分记未覆盖缺口，生成跨城支援/平台补贴/分时限流升级建议","富余城市池在建议中标注可调剂"],
 ["闭合要求","小时级订单量合计=分区日订单量合计；渠道拆分合计=分区日合计；调配需求=分配+未覆盖","所有勾稽差必须为0"]],
 [18,52,72])
wb.save(os.path.join(ATT,"附件01_预测任务书与口径规则.xlsx"))

# 附件02：分区主数据与城市机动池
wb=openpyxl.Workbook(); wb.remove(wb.active)
zone_rows=[]
for z in ZONES:
    zc=z[0]; zm=ZMAP[zc]
    zone_rows.append([zc,z[1],z[2],z[3],z[4],zm["p"],z[8],z[5],z[6],zm["supply"],z[7]])
sheet_table(wb,"分区主数据",f"{ENTITY} · 16个即时配送分区主数据",
 ["分区代码","分区名称","城市","门店总数","大促参与门店","参与率","基准日订单量(周二-周四)","大促在岗骑手/时","骑手出勤率","有效供给骑手/时","单均件数"],
 zone_rows,[12,18,10,10,12,10,18,14,12,16,10],{6:'0.000000',9:'0.00',10:'0.0'},
 ["参与率=参与门店÷门店总数；有效供给=在岗骑手×出勤率；基准日订单量为周二至周四日均口径。"])
sheet_table(wb,"城市机动池",f"{ENTITY} · 城市级机动骑手池",["城市","机动池规模(名)","覆盖范围","调配说明"],
 [[c,POOL[c],f"{CITY_SHORT[c]}市全部分区","峰值小时可到岗机动骑手，按缺口优先级在本市分区间调配；跨城支援需总部审批"] for c in CITIES],
 [12,14,24,72])
sheet_table(wb,"口径说明",f"{ENTITY} · 分区主数据口径",["字段","说明"],[
 ["门店总数","分区覆盖的全部营业门店数"],
 ["大促参与门店","双12期间参与大促的门店数，参与率=参与÷总数"],
 ["基准日订单量","剔除异常日后同星期几基准的参照日订单量（周二-周四口径）"],
 ["大促在岗骑手/时","双12期间每小时计划在岗骑手数"],
 ["骑手出勤率","大促期间骑手实际出勤比例"],
 ["有效供给骑手/时","在岗骑手×出勤率，为运力缺口测算分母"],
 ["单均件数","该分区订单平均件数，用于件量口径折算"],
 ["机动池规模","城市级峰值小时可调用的机动骑手数，属输入参数而非实测结果"]],
 [18,110])
wb.save(os.path.join(ATT,"附件02_分区主数据与城市机动池.xlsx"))

# 附件03：近6周基线订单台账
wb=openpyxl.Workbook(); wb.remove(wb.active)
base_rows=[]
for r in BASE_ROWS:
    base_rows.append([r["zone"],r["city"],r["date"],r["wd"],WD_NAME[r["wd"]],
                      r["orders"],r["items"],r["flag"],r["reason"] or "—"])
sheet_table(wb,"基线订单明细",f"{ENTITY} · 近6周分区日订单基线台账（2026-10-27至12-07）",
 ["分区代码","城市","日期","星期","星期名称","订单量","件量","剔除标记","剔除原因"],
 base_rows,[12,10,14,8,10,12,12,10,30],{3:"yyyy-mm-dd",6:'0.0',7:'0.0',8:INT},
 ["剔除标记=1的行不参与同星期几基准统计；订单量为日粒度，件量=订单量×单均件数±噪声。"])
excl_rows=[[ds,len(zs),"、".join(zs),reason,mult]
           for ds,zs,reason,mult in EXCL_RULES]
excl_rows.append([PROMO_DAY.isoformat(),16,"全部16分区（SH/HZ/NJ/SZ各4区）","平台大促日-双11",PROMO_MULT])
sheet_table(wb,"异常日剔除规则",f"{ENTITY} · 基线异常日剔除规则",["日期","涉及分区数","分区清单","原因类别","方向系数"],
 excl_rows,[14,12,52,22,10],{2:INT,5:'0.00'},
 ["方向系数<1=需求受抑，>1=应急增单，≈2.5=平台大促日；剔除后该分区日订单量不计入基准。"])
sheet_table(wb,"口径说明",f"{ENTITY} · 基线台账口径",["字段","说明"],[
 ["基线窗口","2026-10-27至2026-12-07共42天，16分区×42天=672行"],
 ["订单量","分区日即时零售订单量（单），含奶粉应急装、纸尿裤、湿巾、婴幼儿洗护、辅食5类商品"],
 ["件量","分区日订单件数=订单量×单均件数±噪声"],
 ["剔除标记","1=异常日剔除（极端天气/系统故障/平台大促），0=正常纳入基准"],
 ["剔除原因","极端天气-暴雨/大风降温/寒潮应急增单/雷阵雨/短时强降雨；系统故障-订单系统/支付通道/履约系统/骑手调度；平台大促日-双11"],
 ["星期因子","周一至周日需求系数0.95/1.00/1.02/1.03/1.07/1.45/1.32，周末为双峰"]],
 [18,110])
wb.save(os.path.join(ATT,"附件03_近6周基线订单台账.xlsx"))

# 附件04：大促日历与直播排期
wb=openpyxl.Workbook(); wb.remove(wb.active)
cal_rows=[]
for i,(ds,period,plat,tier,coup,itemc) in enumerate(FC_DAYS):
    d0=dt(ds)
    cal_rows.append([d0,d0.isoweekday(),WD_NAME[d0.isoweekday()],period,PERIOD_COEF[period],
                     plat,tier,coup,itemc])
sheet_table(wb,"预测日历",f"{ENTITY} · 双12预测日历与期日系数（2026-12-08至12-15）",
 ["日期","星期","星期名称","期别","期别基础系数","平台大促系数","满减档位","满减系数","期件单价系数"],
 cal_rows,[14,8,10,10,14,14,14,12,14],{1:"yyyy-mm-dd",5:'0.00',6:'0.00',8:'0.00',9:'0.00'},
 ["综合系数U=期别基础系数×平台大促系数×满减系数，由交付物复算；期件单价系数用于件量口径折算。"])
live_rows=[[c,d,h1,h2,h2-h1+1] for c,d,h1,h2 in LIVE_SESSIONS]
sheet_table(wb,"直播排期",f"{ENTITY} · 城市直播排期（覆盖小时档订单×1.15）",
 ["城市","日期","起始小时","结束小时","覆盖小时数"],
 live_rows,[10,14,10,10,12],{2:"yyyy-mm-dd",3:INT,4:INT,5:INT},
 ["直播时段内该城市全部分区订单量×1.15；排期外小时不受影响。"])
sheet_table(wb,"期别说明",f"{ENTITY} · 预热/峰值/返场期说明",["期别","日期范围","定位","基础系数"],
 [["预热期","2026-12-08至12-11","大促预热蓄水，订单温和抬升",1.50],
  ["峰值日","2026-12-12","双12主峰，订单与件量缺口集中日",2.40],
  ["返场期","2026-12-13至12-15","峰值后回落但仍高于日常",1.65]],
 [10,22,56,12],{4:'0.00'})
wb.save(os.path.join(ATT,"附件04_大促日历与直播排期.xlsx"))

# 附件05：渠道份额与分布参数
wb=openpyxl.Workbook(); wb.remove(wb.active)
ch_rows=[]
for z in ZONES:
    zc=z[0]; zm=ZMAP[zc]
    for ch,sh in zip(CHANNELS,zm["channels"]):
        ch_rows.append([zc,ch,sh])
sheet_table(wb,"渠道份额矩阵",f"{ENTITY} · 分区×渠道订单份额（合计=1）",
 ["分区代码","渠道","订单份额"],ch_rows,[12,16,12],{3:'0.000000'},
 ["份额按分区差异化；同一分区4渠道份额合计=1，拆分订单量与件量均按此份额。"])
hr_rows=[]
for z in ZONES:
    zc=z[0]; zm=ZMAP[zc]
    for hi,h in enumerate(HOURS):
        hr_rows.append([zc,h,zm["shares"][hi]])
sheet_table(wb,"小时分布系数",f"{ENTITY} · 分区×小时订单分布系数（08:00-22:00合计=1）",
 ["分区代码","小时","小时份额"],hr_rows,[12,8,12],{3:'0.000000'},
 ["分布呈午间12点与晚高峰19-21点双峰；同一分区15个小时档份额合计=1。"])
sheet_table(wb,"统计参数",f"{ENTITY} · 置信区间与统计参数",["参数","数值","说明"],[
 ["置信区间z值",1.96,"95%置信区间对应标准正态分位"],
 ["置信区间方法","分区日订单量±z×同星期几基准标准差×门店调整系数F","标准差为剔除异常日后样本标准差"],
 ["样本标准差","n-1口径","纳入天数≥4，最小纳入天数以台账为准"],
 ["份额闭合","渠道份额与小时份额均按分区归一化至合计=1","末位份额取余数补齐"]],
 [22,12,80])
wb.save(os.path.join(ATT,"附件05_渠道份额与分布参数.xlsx"))
print("attachments saved")

# ================= deliverable =================
wb=openpyxl.Workbook(); wb.remove(wb.active)
# ---- 布局预计算：预测底稿各分区行位（公式引用的唯一锚点） ----
SEC = {}
_r = 5
def _sec(name, nrows):
    global _r
    SEC[name] = {"title": _r, "head": _r + 1, "data": _r + 2, "end": _r + 1 + nrows}
    _r += 2 + nrows + 1
_sec("zone", 16)      # 分区参数
_sec("cal", 8)        # 预测日历
_sec("stat", 112)     # 星期基准统计
_sec("base", 672)     # 基线明细
_sec("shr", 240)      # 小时份额
_sec("live", len(LIVE_SET))   # 直播标记
_sec("chan", 64)      # 渠道份额
_sec("pool", 4)       # 城市机动池
LIVE_ROWS = sorted(LIVE_SET, key=lambda t:(t[0],t[1],t[2]))
assert len(LIVE_ROWS) == SEC["live"]["end"] - SEC["live"]["data"] + 1
# 分区日预测/小时级行位
ZD_ROW0 = 4          # 分区日预测数据起始行（表头R3）
HR_ROW0 = 4          # 小时级预测数据起始行
CH_ROW0 = 4          # 渠道拆分数据起始行
AL_ROW0 = 13         # 调配明细数据起始行（汇总表在前）
# 分区日预测第i行(0基) ↔ 小时级第 i*15..i*15+14 行块(数据区内偏移)
def zd_hr_row(i, h): return HR_ROW0 + i*15 + (h-8)
def zd_hr_blk(i):    return (HR_ROW0 + i*15, HR_ROW0 + i*15 + 14)
ZD_IDX = {(zd["zone"], zd["date"]): i for i, zd in enumerate(ZDAYS)}
# 分区日汇总按 ZDAYS 顺序 ↔ ZDSUM 同序
assert len(ZDSUM) == len(ZDAYS) == 128
# 基准均值查找表（dev2 用）
ZD_MEAN = {(zc,wd): ZD[(zc,wd)]["mean"] for zc in [z[0] for z in ZONES] for wd in range(1,8)}

# ---------- 预测底稿 ----------
ws=wb.create_sheet("预测底稿")
ws.cell(1,1,f"{ENTITY} · 双12大促订单量预测计算底稿（公式唯一数据源）").font=TF; ws.merge_cells("A1:L1")
ws.cell(3,1,"本表为交付物全部公式的唯一数据源：分区参数、预测日历、星期基准统计（剔除异常日后复算）、"
              "基线明细、小时份额、直播标记、渠道份额、城市机动池。口径见附件01。")
ws.cell(3,1).font=NF; ws.merge_cells("A3:L3")
_SEC_FILL = PatternFill("solid", fgColor="D9E1F2")
def sec_title(r,text,span=12):
    for j in range(1,span+1): ws.cell(r,j).fill=_SEC_FILL
    c=ws.cell(r,1,text); c.font=TF
    ws.merge_cells(start_row=r,start_column=1,end_row=r,end_column=span)
def sec_head(r,headers):
    for j,h in enumerate(headers,1): put(ws,r,j,h,bold=True,fill=HDR)
    ws.row_dimensions[r].height=30
B = "'预测底稿'"
# 一、分区参数
r=SEC["zone"]["title"]; sec_title(r,"一、分区主数据参数（16分区）"); sec_head(r+1,
 ["分区代码","分区名称","城市","门店总数","参与门店","参与率","在岗骑手/时","出勤率","有效供给/时","单均件数","基准日订单量"])
r=SEC["zone"]["data"]
for z in ZONES:
    zc=z[0]; zm=ZMAP[zc]
    vals=[zc,z[1],z[2],z[3],z[4],(f"=E{r}/D{r}",zm["p"]),z[5],z[6],(f"=G{r}*H{r}",zm["supply"]),z[7],z[8]]
    for j,v in enumerate(vals,1): put(ws,r,j,v,fmt=PCT6 if j in (6,8) else NUM2 if j in (9,11) else ('0.0' if j==10 else None))
    r+=1
ZR=f"{B}!$A${SEC['zone']['data']}:$K${SEC['zone']['end']}"   # 区参 A:K
# 二、预测日历
r=SEC["cal"]["title"]; sec_title(r,"二、预测日历与期日系数（8天）"); sec_head(r+1,
 ["日期","星期","星期名称","期别","期别基础系数","平台大促系数","满减档位","满减系数","期件单价系数","综合系数U"])
r=SEC["cal"]["data"]
for i,(ds,period,plat,tier,coup,itemc) in enumerate(FC_DAYS):
    d0=dt(ds)
    vals=[d0,d0.isoweekday(),WD_NAME[d0.isoweekday()],period,PERIOD_COEF[period],plat,tier,coup,itemc,
          (f"=E{r}*F{r}*H{r}",FC[i]["U"])]
    for j,v in enumerate(vals,1): put(ws,r,j,v,fmt="yyyy-mm-dd" if j==1 else INT if j==2 else '0.00' if j in (5,6,8,9,10) else None)
    r+=1
CL=f"{B}!$A${SEC['cal']['data']}:$J${SEC['cal']['end']}"     # 日历 A:J
# 三、星期基准统计（公式：剔除后均值/标准差/纳入天数/离差平方和）
r=SEC["stat"]["title"]; sec_title(r,"三、星期基准统计（剔除异常日后，分区×星期）"); sec_head(r+1,
 ["键","分区代码","星期","纳入天数","均值","标准差","离差平方和","纳入订单合计"])
r=SEC["stat"]["data"]
BASE_A=f"$A${SEC['base']['data']}:$A${SEC['base']['end']}"
BASE_F=f"$F${SEC['base']['data']}:$F${SEC['base']['end']}"
BASE_D=f"$D${SEC['base']['data']}:$D${SEC['base']['end']}"
BASE_H=f"$H${SEC['base']['data']}:$H${SEC['base']['end']}"
BASE_L=f"$L${SEC['base']['data']}:$L${SEC['base']['end']}"
for z in ZONES:
    zc=z[0]
    for wd in range(1,8):
        st=ZD[(zc,wd)]
        inc=[rr["orders"] for rr in BASE_ROWS if rr["zone"]==zc and rr["wd"]==wd and rr["flag"]==0]
        m=st["mean"]; ssd=sum((v-m)**2 for v in inc)
        vals=[(f'=B{r}&"|"&C{r}',f"{zc}|{wd}"),zc,wd,
          (f"=COUNTIFS({BASE_A},$B{r},{BASE_D},$C{r},{BASE_H},0)",st["n"]),
          (f"=SUMIFS({BASE_F},{BASE_A},$B{r},{BASE_D},$C{r},{BASE_H},0)/MAX(D{r},1)",st["mean"]),
          (f"=SQRT(MAX(G{r}/MAX(D{r}-1,1),0))",st["sd"]),
          (f"=SUMIFS({BASE_L},{BASE_A},$B{r},{BASE_D},$C{r})",ssd),
          (f"=SUMIFS({BASE_F},{BASE_A},$B{r},{BASE_D},$C{r},{BASE_H},0)",float(sum(inc)))]
        for j,v in enumerate(vals,1): put(ws,r,j,v,fmt=INT if j==4 else ('0.00' if j in (7,8) else ('0.0000' if j in (5,6) else None)))
        r+=1
ST=f"{B}!$A${SEC['stat']['data']}:$H${SEC['stat']['end']}"     # 统计 A:H（带表名前缀，跨表可用）
# 四、基线明细（含剔除标记与离差平方，供统计复算）
r=SEC["base"]["title"]; sec_title(r,"四、近6周基线订单明细（672行，剔除标记=1不计入基准）"); sec_head(r+1,
 ["分区代码","城市","日期","星期","星期名称","订单量","件量","剔除标记","剔除原因","键","基准均值","离差平方"])
r=SEC["base"]["data"]
for rr in BASE_ROWS:
    key=f'{rr["zone"]}|{rr["wd"]}'; m=ZD_MEAN[(rr["zone"],rr["wd"])]
    dev=0.0 if rr["flag"] else (rr["orders"]-m)**2
    vals=[rr["zone"],rr["city"],rr["date"],rr["wd"],WD_NAME[rr["wd"]],rr["orders"],rr["items"],rr["flag"],
          rr["reason"] or "—",(f'=A{r}&"|"&D{r}',key),
          (f"=SUMIFS({BASE_F},{BASE_A},$A{r},{BASE_D},$D{r},{BASE_H},0)/MAX(COUNTIFS({BASE_A},$A{r},{BASE_D},$D{r},{BASE_H},0),1)",m),
          (f"=IF(H{r}=1,0,(F{r}-K{r})*(F{r}-K{r}))",dev)]
    for j,v in enumerate(vals,1): put(ws,r,j,v,fmt="yyyy-mm-dd" if j==3 else ('0.0' if j==7 else ('0.00' if j in (11,12) else (INT if j in (4,6,8) else None))))
    r+=1
# 五、小时分布系数
r=SEC["shr"]["title"]; sec_title(r,"五、小时分布系数（分区×15小时档，合计=1）"); sec_head(r+1,
 ["键","分区代码","小时","小时份额"])
r=SEC["shr"]["data"]
for z in ZONES:
    zc=z[0]; zm=ZMAP[zc]
    for hi,h in enumerate(HOURS):
        put(ws,r,1,(f'=B{r}&"|"&C{r}',f"{zc}|{h}")); put(ws,r,2,zc); put(ws,r,3,h); put(ws,r,4,zm["shares"][hi],fmt='0.000000')
        r+=1
SHR=f"{B}!$A${SEC['shr']['data']}:$D${SEC['shr']['end']}"
# 六、直播时段标记
r=SEC["live"]["title"]; sec_title(r,"六、直播时段标记（城市×日期×小时，命中档订单×1.15）"); sec_head(r+1,
 ["城市","日期","小时"])
r=SEC["live"]["data"]
for c,d,h in LIVE_ROWS:
    put(ws,r,1,c); put(ws,r,2,dt(d),fmt="yyyy-mm-dd"); put(ws,r,3,h)
    r+=1
LIV=f"{B}!$A${SEC['live']['data']}:$C${SEC['live']['end']}"
# 七、渠道份额
r=SEC["chan"]["title"]; sec_title(r,"七、渠道份额（分区×4渠道，合计=1）"); sec_head(r+1,
 ["键","分区代码","渠道","订单份额"])
r=SEC["chan"]["data"]
for z in ZONES:
    zc=z[0]; zm=ZMAP[zc]
    for ch,sh in zip(CHANNELS,zm["channels"]):
        put(ws,r,1,(f'=B{r}&"|"&C{r}',f"{zc}|{ch}")); put(ws,r,2,zc); put(ws,r,3,ch); put(ws,r,4,sh,fmt='0.000000')
        r+=1
CHN=f"{B}!$A${SEC['chan']['data']}:$D${SEC['chan']['end']}"
# 八、城市机动池
r=SEC["pool"]["title"]; sec_title(r,"八、城市机动池（峰值小时可到岗机动骑手数）"); sec_head(r+1,
 ["城市","机动池规模","说明"])
r=SEC["pool"]["data"]
for c in CITIES:
    put(ws,r,1,c); put(ws,r,2,POOL[c],fmt=INT); put(ws,r,3,"按缺口优先级在本市分区间调配；跨城支援需总部审批")
    r+=1
POOLR=f"{B}!$A${SEC['pool']['data']}:$B${SEC['pool']['end']}"
_ld, _le = SEC['live']['data'], SEC['live']['end']
LIV_A=f"{B}!$A${_ld}:$A${_le}"; LIV_B=f"{B}!$B${_ld}:$B${_le}"; LIV_C=f"{B}!$C${_ld}:$C${_le}"
autowidth(ws,[14,16,10,10,10,10,12,10,12,10,14]); wrap_all(ws,1); ws.freeze_panes="A5"
G={}
G.update(ZR=ZR,CL=CL,ST=ST,SHR=SHR,LIV=LIV,CHN=CHN,POOLR=POOLR,
         base=(SEC['base']['data'],SEC['base']['end']),
         stat=(SEC['stat']['data'],SEC['stat']['end']),
         shr=(SEC['shr']['data'],SEC['shr']['end']),
         chan=(SEC['chan']['data'],SEC['chan']['end']),
         live=(SEC['live']['data'],SEC['live']['end']),
         pool=(SEC['pool']['data'],SEC['pool']['end']),
         zone=(SEC['zone']['data'],SEC['zone']['end']),
         cal=(SEC['cal']['data'],SEC['cal']['end']))
print("底稿 sections:",{k:(v['data'],v['end']) for k,v in SEC.items()})

# ---------- 分区日预测（128行：参数公式+小时级聚合） ----------
S = "'分区日预测'"; H = "'小时级预测'"; T = "'预测结论总览'"
ws=wb.create_sheet("分区日预测")
ph=["分区代码","日期","星期","期别","综合系数U","参与率","调整系数F","同星期几基准均值","基准标准差","纳入天数",
    "在岗供给/时","单均件数","日基准订单量","预测订单量","预测件量","峰值小时","峰值订单口径需求","峰值件量口径需求",
    "峰值订单口径缺口","峰值件量口径缺口","峰值绑定缺口","缺口骑手·小时","置信半宽","置信下限","置信上限","绑定口径","缺口标记","峰值日标记"]
ws.cell(1,1,f"{ENTITY} · 分区日预测参数与汇总（16分区×8天=128行）").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(ph))
for j,h in enumerate(ph,1): put(ws,3,j,h,bold=True,fill=HDR)
ws.row_dimensions[3].height=42
# 复用底稿锚点
ZR=G["ZR"]; CL=G["CL"]; ST=G["ST"]
for i,zd in enumerate(ZDAYS):
    row=ZD_ROW0+i; zc=zd["zone"]; d0=zd["date"]; wd=zd["wd"]
    b0,b1=zd_hr_blk(i); pkrow=zd_hr_row(i, ZDSUM[i]["peak_hour"])
    vals=[zc,d0,wd,
      (f"=VLOOKUP($B{row},{CL},4,FALSE)",zd["period"]),
      (f"=VLOOKUP($B{row},{CL},10,FALSE)",zd["U"]),
      (f"=VLOOKUP($A{row},{ZR},6,FALSE)",ZMAP[zc]["p"]),
      (f"=1+F{row}*(E{row}-1)",zd["F"]),
      (f'=VLOOKUP(CONCATENATE($A{row},"|",$C{row}),{ST},5,FALSE)',ZD[(zc,wd)]["mean"]),
      (f'=VLOOKUP(CONCATENATE($A{row},"|",$C{row}),{ST},6,FALSE)',ZD[(zc,wd)]["sd"]),
      (f'=VLOOKUP(CONCATENATE($A{row},"|",$C{row}),{ST},4,FALSE)',ZD[(zc,wd)]["n"]),
      (f"=VLOOKUP($A{row},{ZR},9,FALSE)",ZMAP[zc]["supply"]),
      (f"=VLOOKUP($A{row},{ZR},10,FALSE)",ZMAP[zc]["items"]),
      (f"=H{row}*G{row}",ZD[(zc,wd)]["mean"]*zd["F"]),
      (f"=SUMIFS({H}!$M$4:$M$1923,{H}!$A$4:$A$1923,$A{row},{H}!$C$4:$C$1923,$B{row})",ZDSUM[i]["orders"]),
      (f"=SUMIFS({H}!$N$4:$N$1923,{H}!$A$4:$A$1923,$A{row},{H}!$C$4:$C$1923,$B{row})",ZDSUM[i]["items"]),
      ZDSUM[i]["peak_hour"],
      (f"={H}!$O${pkrow}",ZDSUM[i]["dem_o_pk"]),
      (f"={H}!$P${pkrow}",ZDSUM[i]["dem_i_pk"]),
      (f"={H}!$Q${pkrow}",ZDSUM[i]["gap_o_pk"]),
      (f"={H}!$R${pkrow}",ZDSUM[i]["gap_i_pk"]),
      (f"=MAX({H}!$S${b0}:$S${b1})",max(r2["bind"] for r2 in FC_ROWS if r2["zone"]==zc and r2["date"]==d0)),
      (f"=SUM({H}!$T${b0}:$T${b1})",ZDSUM[i]["gap_hours"]),
      (f"={T}!$B$9*I{row}*G{row}",ZDSUM[i]["ci_half"]),
      (f"=N{row}-W{row}",ZDSUM[i]["lo"]),
      (f"=N{row}+W{row}",ZDSUM[i]["hi"]),
      (f'=IF(S{row}>T{row},"订单量口径","件量口径")',ZDSUM[i]["caliber"]),
      (f"=IF(U{row}>0,1,0)",1 if ZDSUM[i]["bind_pk"]>0 else 0),
      (f'=IF(D{row}="峰值日",1,0)',1 if zd["period"]=="峰值日" else 0)]
    fmts={2:"yyyy-mm-dd",3:INT,5:'0.00',6:PCT6,7:'0.00',8:NUM2,9:'0.00',10:INT,11:'0.00',12:'0.0',
          13:NUM2,14:NUM2,15:'0.00',16:INT,17:'0.00',18:'0.00',19:'0.00',20:'0.00',
          21:'0.00',22:'0.00',23:'0.00',24:'0.00',25:'0.00',27:INT,28:INT}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
autowidth(ws,[12,12,8,10,12,10,12,14,12,10,12,10,14,14,14,10,14,14,14,14,14,14,12,12,12,12,10,10,10]); wrap_all(ws,1); ws.freeze_panes="A4"

# ---------- 小时级预测（1920行：输入引用+派生公式） ----------
ws=wb.create_sheet("小时级预测")
hh=["分区代码","城市","日期","星期","小时","直播系数","小时份额","同星期几基准均值","调整系数F","单均件数","期件单价系数","在岗供给/时",
    "预测订单量","预测件量","订单口径需求","件量口径需求","订单口径缺口","件量口径缺口","绑定缺口","正缺口","绑定口径"]
ws.cell(1,1,f"{ENTITY} · 小时级订单量与运力缺口预测（16分区×8天×15小时档=1920行）").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(hh))
for j,h in enumerate(hh,1): put(ws,3,j,h,bold=True,fill=HDR)
ws.row_dimensions[3].height=40
SHR=G["SHR"]; CL=G["CL"]
_ld, _le = SEC['live']['data'], SEC['live']['end']
LIV_A=f"{B}!$A${_ld}:$A${_le}"; LIV_B=f"{B}!$B${_ld}:$B${_le}"; LIV_C=f"{B}!$C${_ld}:$C${_le}"
for i,zd in enumerate(ZDAYS):
    zc=zd["zone"]; zm=ZMAP[zc]; city=zm["city"]; d0=zd["date"]; wd=zd["wd"]; zrow=ZD_ROW0+i
    fd=FC[zd["idx"]]
    for h in HOURS:
        row=zd_hr_row(i,h); r2=FC_ROWS[i*15+(h-8)]
        live=LIVE_MULT if (city,d0.isoformat(),h) in LIVE_SET else 1.0
        vals=[zc,city,d0,wd,h,
          (f"=IF(COUNTIFS({LIV_A},$B{row},{LIV_B},$C{row},{LIV_C},$E{row})>0,1.15,1)",live),
          (f'=VLOOKUP(CONCATENATE($A{row},"|",$E{row}),{SHR},4,FALSE)',zm["shares"][h-8]),
          (f"={S}!$H${zrow}",ZD[(zc,wd)]["mean"]),
          (f"={S}!$G${zrow}",zd["F"]),
          (f"={S}!$L${zrow}",zm["items"]),
          (f"=VLOOKUP($C{row},{CL},9,FALSE)",fd["itemc"]),
          (f"={S}!$K${zrow}",zm["supply"]),
          (f"=H{row}*G{row}*I{row}*F{row}",r2["orders"]),
          (f"=M{row}*J{row}*K{row}",r2["items"]),
          (f"=M{row}/{T}!$B$7",r2["dem_o"]),
          (f"=N{row}/{T}!$B$8",r2["dem_i"]),
          (f"=O{row}-L{row}",r2["gap_o"]),
          (f"=P{row}-L{row}",r2["gap_i"]),
          (f"=MAX(Q{row},R{row})",r2["bind"]),
          (f"=MAX(S{row},0)",r2["pos"]),
          (f'=IF(Q{row}>R{row},"订单量口径","件量口径")',"订单量口径" if r2["gap_o"]>r2["gap_i"] else "件量口径")]
        fmts={3:"yyyy-mm-dd",4:INT,5:INT,6:'0.00',7:'0.000000',8:NUM2,9:'0.00',10:'0.0',11:'0.00',
              12:'0.00',13:NUM2,14:'0.00',15:'0.00',16:'0.00',17:'0.00',18:'0.00',19:'0.00',20:'0.00'}
        for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
autowidth(ws,[12,10,12,8,8,10,12,14,10,10,12,12,14,14,14,14,14,14,14,12,12]); wrap_all(ws,1); ws.freeze_panes="A4"

# ---------- 渠道拆分预测（512行：分区日×4渠道） ----------
ws=wb.create_sheet("渠道拆分预测")
ch_h=["分区代码","日期","渠道","订单份额","日预测订单量","渠道预测订单量","日预测件量","渠道预测件量"]
ws.cell(1,1,f"{ENTITY} · 渠道拆分预测（16分区×8天×4渠道=512行，渠道份额见预测底稿）").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(ch_h))
for j,h in enumerate(ch_h,1): put(ws,3,j,h,bold=True,fill=HDR)
ws.row_dimensions[3].height=32
CHN=G["CHN"]
r=CH_ROW0
for i,zd in enumerate(ZDAYS):
    zc=zd["zone"]; d0=zd["date"]; zm=ZMAP[zc]; srow=ZD_ROW0+i
    for k,ch in enumerate(CHANNELS):
        share=zm["channels"][k]
        vals=[zc,d0,ch,
          (f'=VLOOKUP(CONCATENATE($A{r},"|",$C{r}),{CHN},4,FALSE)',share),
          (f"={S}!$N${srow}",ZDSUM[i]["orders"]),
          (f"=E{r}*D{r}",ZDSUM[i]["orders"]*share),
          (f"={S}!$O${srow}",ZDSUM[i]["items"]),
          (f"=G{r}*D{r}",ZDSUM[i]["items"]*share)]
        fmts={2:"yyyy-mm-dd",4:'0.000000',5:NUM2,6:NUM2,7:'0.00',8:'0.00'}
        for j,v in enumerate(vals,1): put(ws,r,j,v,fmt=fmts.get(j))
        r+=1
assert r-CH_ROW0==512
autowidth(ws,[12,12,14,12,14,14,14,14]); wrap_all(ws,1); ws.freeze_panes="A4"

# ---------- 机动池调配 ----------
ws=wb.create_sheet("机动池调配")
mt=["城市","机动池规模(名)","缺口需求合计(骑手)","已调配(骑手)","未覆盖缺口(骑手)","池内富余(名)","峰值日缺口骑手·小时","峰值正缺口需求合计","缺口分区数","调配结论"]
ws.cell(1,1,f"{ENTITY} · 城市机动池调配（峰值日{PEAK_DATE.isoformat()}，机动池为城市级峰值小时可到岗骑手）").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=10)
ws.cell(3,1,"一、城市机动池调配汇总（峰值日16分区，城市内按P1→P2→P3、同级缺口降序消耗本市池）").font=TF; ws.merge_cells("A3:J3")
for j,h in enumerate(mt,1): put(ws,4,j,h,bold=True,fill=HDR)
ws.row_dimensions[4].height=30
DET_LO,DET_HI=AL_ROW0,AL_ROW0+15
DET_A=f"$A${DET_LO}:$A${DET_HI}"; DET_I=f"$I${DET_LO}:$I${DET_HI}"; DET_K=f"$K${DET_LO}:$K${DET_HI}"
DET_L=f"$L${DET_LO}:$L${DET_HI}"; DET_M=f"$M${DET_LO}:$M${DET_HI}"; DET_N=f"$N${DET_LO}:$N${DET_HI}"
DET_O=f"$O${DET_LO}:$O${DET_HI}"
for ci,c in enumerate(CITIES):
    r=5+ci
    vals=[c,
      (f"=VLOOKUP($A{r},{POOLR},2,FALSE)",POOL[c]),
      (f"=SUMIFS({DET_I},{DET_A},$A{r})",ALLOC_NEED[c]),
      (f"=SUMIFS({DET_K},{DET_A},$A{r})",ALLOC_GOT[c]),
      (f"=SUMIFS({DET_L},{DET_A},$A{r})",ALLOC_UNCOV[c]),
      (f"=B{r}-D{r}",ALLOC_SURP[c]),
      (f"=SUMIFS({DET_M},{DET_A},$A{r})",CITY_PEAK_GAPH[c]),
      (f"=SUMIFS({DET_N},{DET_A},$A{r})",CITY_PEAK_POS[c]),
      (f"=COUNTIFS({DET_A},$A{r},{DET_O},1)",CITY_PEAK_RIDERS[c]),
      ALLOC_ACTION[c]]
    for j,v in enumerate(vals,1): put(ws,r,j,v,fmt=INT if j in (2,3,4,5,6,8,9) else ('0.00' if j==7 else None))
# 明细
ws.cell(10,1,"二、分区级调配明细（峰值日16分区，城市内按优先级排序）").font=TF; ws.merge_cells("A10:O10")
for j,h in enumerate(["城市","分区代码","日期","星期","期别","峰值小时","绑定口径","峰值绑定缺口","需求缺口","优先级","已调配","未覆盖缺口","峰值日缺口骑手·小时","峰值正缺口","缺口标记"],1): put(ws,12,j,h,bold=True,fill=HDR)
ws.row_dimensions[12].height=30
pw=PEAK_DATE.isoweekday()
for k,a in enumerate(ALLOC):
    r=AL_ROW0+k; zrow=ZD_ROW0+ZD_IDX[(a["zone"],a["date"])]
    zds=ZDSUM[ZD_IDX[(a["zone"],a["date"])]]
    vals=[a["city"],a["zone"],a["date"],WD_NAME[pw],a["period"],a["peak_hour"],a["caliber"],
      (f"={S}!$U${zrow}",a["bind"]),
      (f"=MAX(0,ROUNDUP(H{r},0))",a["need"]),
      (f'=IF(I{r}=0,"—",IF(H{r}>={T}!$B$11,"P1",IF(H{r}>={T}!$B$12,"P2","P3")))',a["pri"]),
      a["alloc"],
      (f"=I{r}-K{r}",a["uncovered"]),
      (f"={S}!$V${zrow}",zds["gap_hours"]),
      (f"=MAX(H{r},0)",max(a["bind"],0.0)),
      (f"=IF(I{r}>0,1,0)",1 if a["need"]>0 else 0)]
    fmts={3:"yyyy-mm-dd",6:INT,8:'0.00',9:INT,11:INT,12:'0.00',13:'0.00',14:'0.00'}
    for j,v in enumerate(vals,1): put(ws,r,j,v,fmt=fmts.get(j))
autowidth(ws,[10,16,12,10,12,10,10,12,10,10,10,12,14,12,10,60]); wrap_all(ws,1); ws.freeze_panes="A5"
print("alloc detail rows:",len(ALLOC),"need:",ALLOC_NEED,"uncov:",ALLOC_UNCOV)

# ---------- 预测结论总览 ----------
PEAK_ITEMS = sum(r["items"] for r in FC_ROWS if r["period"]=="峰值日")
CH_ORD = [sum(ZDSUM[i]["orders"]*ZMAP[ZDSUM[i]["zone"]]["channels"][k] for i in range(len(ZDAYS))) for k in range(4)]
CH_ITEM = [sum(ZDSUM[i]["items"]*ZMAP[ZDSUM[i]["zone"]]["channels"][k] for i in range(len(ZDAYS))) for k in range(4)]
LIVE_N = len(LIVE_SET); MIN_N = min(v["n"] for v in ZD.values())
NEED_TOT = sum(a["need"] for a in ALLOC); ALLOC_TOT = sum(a["alloc"] for a in ALLOC); UNCOV_TOT = sum(a["uncovered"] for a in ALLOC)
GAP_PEAK = GAP_BY_PERIOD["峰值日"]
ws=wb.create_sheet("预测结论总览")
ws.cell(1,1,f"{ENTITY} · 双12大促区域即时订单量预测结论总览（16分区×8天，公式汇总自各明细表）").font=TF; ws.merge_cells("A1:I1")
ws.cell(3,1,"一、全局参数（与附件01口径规则一致，供各表统一引用）").font=TF; ws.merge_cells("A3:I3")
for j,h in enumerate(["参数","数值","说明"],1): put(ws,4,j,h,bold=True,fill=HDR)
ws.row_dimensions[4].height=26
PARAMS=[("期别基础系数-预热期",1.50,"预热期4天（12-08至12-11）"),
 ("期别基础系数-峰值日",2.40,"峰值日1天（12-12）"),
 ("订单口径单产能(CAP_O)",CAP_O,"单/骑手/小时，大促批量配送口径"),
 ("件量口径件产能(CAP_I)",CAP_I,"件/骑手/小时"),
 ("置信区间z值(Z95)",Z95,"95%置信区间对应标准正态分位"),
 ("直播时段订单系数",LIVE_MULT,"直播排期覆盖的城市×日期×小时档订单×1.15"),
 ("调配优先级P1阈值",PRI_P1,"峰值绑定缺口骑手数≥8为P1"),
 ("调配优先级P2阈值",PRI_P2,"峰值绑定缺口骑手数≥4为P2，低于4为P3"),
 ("机动池口径","城市级峰值小时可到岗机动骑手数","规模见预测底稿城市机动池表，跨城支援需总部审批")]
for i,(k,v,ds) in enumerate(PARAMS):
    r=5+i; put(ws,r,1,k); put(ws,r,2,v,fmt='0.00' if isinstance(v,float) else None); put(ws,r,3,ds); ws.merge_cells(start_row=r,start_column=3,end_row=r,end_column=9)
ws.cell(15,1,"二、预测总量指标（公式汇总）").font=TF; ws.merge_cells("A15:I15")
for j,h in enumerate(["指标","数值","口径说明"],1): put(ws,16,j,h,bold=True,fill=HDR)
M=f"{H}!$M$4:$M$1923"; NI=f"{H}!$N$4:$N$1923"; TT=f"{H}!$T$4:$T$1923"
ZD_N=f"{S}!$N$4:$N$131"; ZD_O=f"{S}!$O$4:$O$131"; ZD_V=f"{S}!$V$4:$V$131"; ZD_D=f"{S}!$D$4:$D$131"; ZD_AA=f"{S}!$AA$4:$AA$131"; ZD_Z=f"{S}!$Z$4:$Z$131"
METRICS=[
 ("预测期订单量合计（8天×16分区）",(f"=SUM({M})",TOT_ORDERS),"小时级预测订单量列合计"),
 ("预测期件量合计",(f"=SUM({NI})",TOT_ITEMS),"小时级预测件量列合计"),
 ("缺口骑手·小时合计（正缺口）",(f"=SUM({TT})",TOT_GAPH),"小时级预测正缺口列合计"),
 ("峰值日订单量",(f'=SUMIFS({ZD_N},{ZD_D},"峰值日")',PEAK_ORDERS),"分区日预测按期别=峰值日汇总"),
 ("峰值日件量合计",(f'=SUMIFS({ZD_O},{ZD_D},"峰值日")',PEAK_ITEMS),"分区日预测按期别=峰值日汇总"),
 ("峰值日缺口骑手·小时",(f'=SUMIFS({ZD_V},{ZD_D},"峰值日")',PEAK_GAPH),"分区日预测缺口骑手·小时列"),
 ("预热期订单量",(f'=SUMIFS({ZD_N},{ZD_D},"预热期")',PERIOD_ORDERS["预热期"]),"分区日预测按期别=预热期汇总"),
 ("返场期订单量",(f'=SUMIFS({ZD_N},{ZD_D},"返场期")',PERIOD_ORDERS["返场期"]),"分区日预测按期别=返场期汇总"),
 ("峰值日缺口分区日数",(f'=COUNTIFS({ZD_D},"峰值日",{ZD_AA},1)',GAP_PEAK),"分区日预测缺口标记=1计数"),
 ("全期缺口分区日数",(f"=COUNTIF({ZD_AA},1)",GAP_ZONE_DAYS),"分区日预测缺口标记=1计数"),
]
for i,(k,(fml,exp),ds) in enumerate(METRICS):
    r=17+i; put(ws,r,1,k); put(ws,r,2,(fml,exp),fmt=NUM2); put(ws,r,3,ds); ws.merge_cells(start_row=r,start_column=3,end_row=r,end_column=9)
ws.cell(28,1,"三、峰值日绑定口径分布（16分区日）").font=TF; ws.merge_cells("A28:I28")
for j,h in enumerate(["绑定口径","分区日数","占比"],1): put(ws,29,j,h,bold=True,fill=HDR)
CAL_ROWS=[("订单量口径",(f'=COUNTIFS({ZD_D},"峰值日",{ZD_Z},"订单量口径")',CALIBER_CNT["订单量口径"]),CALIBER_CNT["订单量口径"]/16),
 ("件量口径",(f'=COUNTIFS({ZD_D},"峰值日",{ZD_Z},"件量口径")',CALIBER_CNT["件量口径"]),CALIBER_CNT["件量口径"]/16),
 ("全期订单量口径",(f'=COUNTIF({ZD_Z},"订单量口径")',CALIBER_ALL["订单量口径"]),CALIBER_ALL["订单量口径"]/128),
 ("全期件量口径",(f'=COUNTIF({ZD_Z},"件量口径")',CALIBER_ALL["件量口径"]),CALIBER_ALL["件量口径"]/128)]
for i,(k,(fml,exp),pctv) in enumerate(CAL_ROWS):
    r=30+i; put(ws,r,1,k); put(ws,r,2,(fml,exp),fmt=INT); put(ws,r,3,(f"=B{r}/16" if i<2 else f"=B{r}/128",pctv),fmt=PCT6)
ws.cell(35,1,"四、城市维度峰值日缺口与机动池调配").font=TF; ws.merge_cells("A35:I35")
for j,h in enumerate(["城市","峰值日缺口骑手·小时","峰值正缺口需求合计","缺口分区数","机动池规模","已调配","未覆盖","池内富余","调配结论"],1): put(ws,36,j,h,bold=True,fill=HDR)
ws.row_dimensions[36].height=30
AL="'机动池调配'"
for ci,c in enumerate(CITIES):
    r=37+ci
    vals=[c,
      (f"=SUMIFS({AL}!$M${DET_LO}:$M${DET_HI},{AL}!$A${DET_LO}:$A${DET_HI},$A{r})",CITY_PEAK_GAPH[c]),
      (f"=SUMIFS({AL}!$N${DET_LO}:$N${DET_HI},{AL}!$A${DET_LO}:$A${DET_HI},$A{r})",CITY_PEAK_POS[c]),
      (f"=COUNTIFS({AL}!$A${DET_LO}:$A${DET_HI},$A{r},{AL}!$O${DET_LO}:$O${DET_HI},1)",CITY_PEAK_RIDERS[c]),
      (f"=VLOOKUP($A{r},{POOLR},2,FALSE)",POOL[c]),
      (f"=SUMIFS({AL}!$K${DET_LO}:$K${DET_HI},{AL}!$A${DET_LO}:$A${DET_HI},$A{r})",ALLOC_GOT[c]),
      (f"=SUMIFS({AL}!$L${DET_LO}:$L${DET_HI},{AL}!$A${DET_LO}:$A${DET_HI},$A{r})",ALLOC_UNCOV[c]),
      (f"=E{r}-F{r}",ALLOC_SURP[c]),
      ALLOC_ACTION[c]]
    for j,v in enumerate(vals,1): put(ws,r,j,v,fmt=INT if j in (3,4,5,6,7,8) else ('0.00' if j==2 else None))
ws.cell(42,1,"五、渠道拆分合计（订单量/件量，渠道合计=预测总量）").font=TF; ws.merge_cells("A42:I42")
for j,h in enumerate(["渠道","订单量合计","件量合计"],1): put(ws,43,j,h,bold=True,fill=HDR)
CH="'渠道拆分预测'"
for k,ch in enumerate(CHANNELS):
    r=44+k
    vals=[ch,
      (f"=SUMIFS({CH}!$F$4:$F$515,{CH}!$C$4:$C$515,$A{r})",CH_ORD[k]),
      (f"=SUMIFS({CH}!$H$4:$H$515,{CH}!$C$4:$C$515,$A{r})",CH_ITEM[k])]
    for j,v in enumerate(vals,1): put(ws,r,j,v,fmt=NUM2 if j>1 else None)
autowidth(ws,[40,14,16,14,72]); wrap_all(ws,1); ws.freeze_panes="A5"
print("overview written; peak_items=%.2f live_n=%d min_n=%d ch_ord=%s"%(PEAK_ITEMS,LIVE_N,MIN_N,[round(x,1) for x in CH_ORD]))

# ---------- 统计与核验 ----------
ws=wb.create_sheet("统计与核验")
ws.cell(1,1,f"{ENTITY} · 统计闭合与核验说明（公式值 vs 期望值，差异须为0）").font=TF; ws.merge_cells("A1:F1")
for j,h in enumerate(["序号","核验项","公式计算值","期望值","差异","结论"],1): put(ws,3,j,h,bold=True,fill=HDR)
ws.row_dimensions[3].height=28
CHD=f"{B}!$D${SEC['chan']['data']}:$D${SEC['chan']['end']}"; CHB=f"{B}!$B${SEC['chan']['data']}:$B${SEC['chan']['end']}"
SHD=f"{B}!$D${SEC['shr']['data']}:$D${SEC['shr']['end']}"; SHB=f"{B}!$B${SEC['shr']['data']}:$B${SEC['shr']['end']}"
BASE_H=f"{B}!$H${SEC['base']['data']}:$H${SEC['base']['end']}"
STAT_D=f"{B}!$D${SEC['stat']['data']}:$D${SEC['stat']['end']}"
HH=f"{H}"; JF=f"{S}"; ALS=f"{AL}"
N_BASE_INCL = 672 - N_EXCL
checks=[]
def ck(name,fml,exp,note=""):
    checks.append((name,fml,exp,note))
ck("小时级预测行数","=COUNTA('小时级预测'!$A$4:$A$1923)",1920,"16分区×8天×15小时档")
ck("分区日预测行数","=COUNTA('分区日预测'!$A$4:$A$131)",128,"16分区×8天")
ck("渠道拆分行数","=COUNTA('渠道拆分预测'!$A$4:$A$515)",512,"128分区日×4渠道")
ck("调配明细行数","=COUNTA('机动池调配'!$B$13:$B$28)",16,"峰值日16分区")
ck("订单量合计-小时级","=SUM('小时级预测'!$M$4:$M$1923)",TOT_ORDERS,"小时级订单量列合计")
ck("订单量合计-分区日","=SUM('分区日预测'!$N$4:$N$131)",TOT_ORDERS,"分区日订单量列合计=小时级合计")
ck("件量合计-小时级","=SUM('小时级预测'!$N$4:$N$1923)",TOT_ITEMS,"小时级件量列合计")
ck("件量合计-分区日","=SUM('分区日预测'!$O$4:$O$131)",TOT_ITEMS,"分区日件量列合计=小时级合计")
ck("渠道订单量合计","=SUM('渠道拆分预测'!$F$4:$F$515)",TOT_ORDERS,"渠道拆分订单量合计=预测总量")
ck("渠道件量合计","=SUM('渠道拆分预测'!$H$4:$H$515)",TOT_ITEMS,"渠道拆分件量合计=预测总量")
ck("缺口骑手·小时合计","=SUM('小时级预测'!$T$4:$T$1923)",TOT_GAPH,"正缺口列合计")
ck("峰值日订单量",f'=SUMIFS({JF}!$N$4:$N$131,{JF}!$D$4:$D$131,"峰值日")',PEAK_ORDERS,"分区日按期别汇总")
ck("峰值日缺口骑手·小时",f'=SUMIFS({JF}!$V$4:$V$131,{JF}!$D$4:$D$131,"峰值日")',PEAK_GAPH,"分区日缺口骑手·小时")
ck("调配需求合计","=SUM('机动池调配'!$I$13:$I$28)",NEED_TOT,"需求缺口取整合计")
ck("调配已调配合计","=SUM('机动池调配'!$K$13:$K$28)",ALLOC_TOT,"机动池已投用合计")
ck("调配未覆盖合计","=SUM('机动池调配'!$L$13:$L$28)",UNCOV_TOT,"池不足未覆盖合计")
ck("调配闭合","=SUM('机动池调配'!$I$13:$I$28)-SUM('机动池调配'!$K$13:$K$28)-SUM('机动池调配'!$L$13:$L$28)",0.0,"需求=分配+未覆盖，差=0")
ck("基线剔除行数",f"=COUNTIF({BASE_H},1)",N_EXCL,"剔除标记=1行数")
ck("基线纳入行数",f"=COUNTIF({BASE_H},0)",N_BASE_INCL,"剔除标记=0行数")
ck("直播命中小时级行数","=COUNTIFS('小时级预测'!$F$4:$F$1923,1.15)",4*LIVE_N,"每直播时段命中本市4分区")
ck("缺口分区日数",f"=COUNTIF({JF}!$AA$4:$AA$131,1)",GAP_ZONE_DAYS,"缺口标记=1分区日")
ck("峰值日缺口分区日数",f'=COUNTIFS({JF}!$D$4:$D$131,"峰值日",{JF}!$AA$4:$AA$131,1)',GAP_PEAK,"峰值日缺口标记=1")
ck("绑定口径互斥合计",f"=COUNTIF({JF}!$Z$4:$Z$131,\"订单量口径\")+COUNTIF({JF}!$Z$4:$Z$131,\"件量口径\")",128,"两口径互斥且全覆盖")
ck("最小纳入天数",f"=MIN({STAT_D})",MIN_N,"分区×星期最小纳入天数≥4")
for z in ZONES:
    zc=z[0]
    ck(f"渠道份额闭合-{zc}",f"=ROUND(SUMIFS({CHD},{CHB},\"{zc}\"),6)",1.0,"4渠道份额合计=1")
    ck(f"小时份额闭合-{zc}",f"=ROUND(SUMIFS({SHD},{SHB},\"{zc}\"),6)",1.0,"15小时档份额合计=1")
r=4
for i,(name,fml,exp,note) in enumerate(checks):
    row=r+i
    fmtv = INT if isinstance(exp,int) or (isinstance(exp,float) and exp==int(exp) and abs(exp)<100000) else NUM2
    put(ws,row,1,i+1); put(ws,row,2,name)
    put(ws,row,3,(fml,exp),fmt=fmtv); put(ws,row,4,exp,fmt=fmtv)
    put(ws,row,5,(f"=ABS(C{row}-D{row})",0.0),fmt='0.000000')
    put(ws,row,6,(f'=IF(E{row}<0.005,"通过","不通过")',"通过"))
notes=["勾稽要求：小时级合计=分区日合计=渠道拆分合计=预测总量；调配需求=分配+未覆盖；所有差异必须为0。",
 "剔除口径：剔除标记=1的基线行不参与同星期几基准；双11平台大促日全分区剔除。",
 "份额闭合：渠道份额与小时份额按分区归一化合计=1，末位份额取余数补齐。",
 "本报告基准预测窗口2026-12-08至12-15，峰值日2026-12-12缺口集中；机动池调配仅覆盖峰值日缺口分区日。"]
for k,n in enumerate(notes,4+len(checks)+2):
    ws.cell(k,1,n).font=NF; ws.merge_cells(start_row=k,start_column=1,end_row=k,end_column=6)
autowidth(ws,[6,30,18,14,12,10]); wrap_all(ws,1); ws.freeze_panes="A4"
print("checks:",len(checks))

# ---------- formula semantics validation + save ----------
err=validate_formula_semantics(wb)
print("formula_semantics_max_error=",err)
out=os.path.join(DEL,"区域即时订单量预测与运力测算报告.xlsx")
save_cached(wb,out)
print("saved",out)

# ---------- stats.json ----------
stats={
 "tid":TID,"entity":ENTITY,"company":COMPANY,
 "window":{"base":"2026-10-27~2026-12-07","base_days":42,"fc":"2026-12-08~2026-12-15","fc_days":8,"peak_date":PEAK_DATE.isoformat()},
 "zones":16,"cities":4,"hours":15,"zone_days":128,"hourly_rows":1920,"channel_rows":512,"alloc_rows":16,
 "baseline":{"rows":672,"exclusions":N_EXCL,"included":N_BASE_INCL,"min_weekday_n":MIN_N},
 "orders":{"total":float(TOT_ORDERS),"items_total":float(TOT_ITEMS),
   "peak_orders":float(PEAK_ORDERS),"peak_items":float(PEAK_ITEMS),
   "period_orders":{k:float(v) for k,v in PERIOD_ORDERS.items()},
   "period_items":{p:sum(r["items"] for r in FC_ROWS if r["period"]==p) for p in ["预热期","峰值日","返场期"]},
   "period_gap_hours":{k:float(v) for k,v in PERIOD_GAPH.items()}},
 "gaps":{"total_gap_rider_hours":float(TOT_GAPH),"peak_gap_rider_hours":float(PEAK_GAPH),
   "zone_days_with_gap":GAP_ZONE_DAYS,"gap_by_period":GAP_BY_PERIOD,
   "caliber_peak":dict(CALIBER_CNT),"caliber_all":dict(CALIBER_ALL),
   "city_peak":{"pos_demand":{k:float(v) for k,v in CITY_PEAK_POS.items()},
     "gap_hours":{k:float(v) for k,v in CITY_PEAK_GAPH.items()},
     "rider_zone_days":dict(CITY_PEAK_RIDERS)}},
 "alloc":{"pool":POOL,"need":ALLOC_NEED,"got":ALLOC_GOT,"uncovered":ALLOC_UNCOV,"surplus":ALLOC_SURP,
   "need_total":NEED_TOT,"alloc_total":ALLOC_TOT,"uncovered_total":UNCOV_TOT,
   "rows":[{"city":a["city"],"zone":a["zone"],"peak_hour":a["peak_hour"],"caliber":a["caliber"],
     "bind":float(a["bind"]),"need":a["need"],"pri":a["pri"],"alloc":a["alloc"],"uncovered":a["uncovered"]} for a in ALLOC]},
 "alloc_actions":ALLOC_ACTION,
 "params":{"Z95":Z95,"CAP_O":CAP_O,"CAP_I":CAP_I,"PRI_P1":PRI_P1,"PRI_P2":PRI_P2,"LIVE_MULT":LIVE_MULT,
   "period_coef":PERIOD_COEF,"live_sessions":len(LIVE_SESSIONS),"live_tuples":LIVE_N,"channels":CHANNELS},
 "channel_totals":{"orders":[float(x) for x in CH_ORD],"items":[float(x) for x in CH_ITEM]},
 "peak_zone_detail":[{"zone":k,"orders":float(v["orders"]),"bind_pk":float(v["bind_pk"]),
   "peak_hour":v["peak_hour"],"caliber":v["caliber"],"gap_hours":float(v["gap_hours"])} for k,v in sorted(PEAK_BY_ZONE.items())],
 "attachments":["附件01_预测任务书与口径规则.xlsx","附件02_分区主数据与城市机动池.xlsx",
   "附件03_近6周基线订单台账.xlsx","附件04_大促日历与直播排期.xlsx","附件05_渠道份额与分布参数.xlsx"],
 "deliverable":"区域即时订单量预测与运力测算报告.xlsx",
 "formula_semantics_max_error":err,
}
with open(os.path.join(HERE,"stats.json"),"w",encoding="utf-8") as fo:
    json.dump(stats,fo,ensure_ascii=False,indent=1)
print("stats.json written")

# ---------- spec.json ----------
_top = max(PEAK_BY_ZONE.items(), key=lambda kv: kv[1]["bind_pk"])
_topz,_topv=_top
_alloc_lines="；".join(f"{CITY_SHORT[c]}：需求{ALLOC_NEED[c]}人/调配{ALLOC_GOT[c]}人/未覆盖{ALLOC_UNCOV[c]}人" for c in CITIES)
_ch_lines="、".join(f"{ch}{CH_ORD[k]:,.0f}单/{CH_ITEM[k]:,.0f}件" for k,ch in enumerate(CHANNELS))
_golden=(f"《区域即时订单量预测与运力测算报告》目标结论\n"
 f"（{ENTITY} · 双12大促即时配送订单量预测专项 · 上海/杭州/南京/苏州4城16个即时配送分区 · 预测窗口2026-12-08至12-15）\n\n"
 f"一、总体结论\n"
 f"预测期8天订单量合计{TOT_ORDERS:,.2f}单、件量合计{TOT_ITEMS:,.2f}件；订单量/件量双口径测算缺口骑手·小时合计{TOT_GAPH:,.1f}，"
 f"缺口几乎全部集中于峰值日2026-12-12（峰值日订单{PEAK_ORDERS:,.2f}单、件量{PEAK_ITEMS:,.2f}件、缺口{PEAK_GAPH:,.1f}骑手·小时）。"
 f"分区日级绑定缺口共{GAP_ZONE_DAYS}个分区日，其中峰值日{GAP_PEAK}个；峰值日绑定口径分布：订单量口径{CALIBER_CNT['订单量口径']}个、件量口径{CALIBER_CNT['件量口径']}个分区日。\n\n"
 f"二、基线清洗与同星期几基准\n"
 f"近6周基线2026-10-27至12-07共672行（16分区×42天），剔除异常日{N_EXCL}行——极端天气、系统故障与双11平台大促日（全16分区）剔除；"
 f"剔除后纳入{N_BASE_INCL}行，按分区×星期几复算剔除后订单量均值、样本标准差（n-1口径）与纳入天数，最小纳入天数{MIN_N}次。\n\n"
 f"三、大促系数合成\n"
 f"综合系数U=期别基础系数×平台大促系数×满减系数：预热期1.50、峰值日2.40、返场期1.65；峰值日平台系数1.28、满减档满399减60系数1.25，U=3.84。"
 f"门店调整F=1+门店参与率×(U-1)，参与率按分区0.50~1.00差异化；期件单价系数峰值日1.10最高；直播排期{len(LIVE_SESSIONS)}个城市时段、命中{LIVE_N}个城市×日期×小时组合，命中档订单量×1.15。\n\n"
 f"四、小时级预测\n"
 f"16分区×8天×15小时档（08:00-22:00）=1920行；预测订单量=同星期几基准×小时份额×F×直播系数，预测件量=订单量×单均件数×期件单价系数；"
 f"峰值日{PEAK_ORDERS:,.0f}单为全期峰值，缺口集中于午间与晚高峰19-21点档。\n\n"
 f"五、双口径运力缺口\n"
 f"每小时订单口径需求=订单量÷{CAP_O}单/骑手/时、件量口径需求=件量÷{CAP_I}件/骑手/时，绑定缺口取两口径较大者，负缺口按0计。"
 f"峰值日16分区中{sum(1 for a in ALLOC if a['need']>0)}个分区存在正缺口，绑定缺口最大为{_topz}（{_topv['bind_pk']:.2f}骑手·小时 @{_topv['peak_hour']}时，{_topv['caliber']}）。\n\n"
 f"六、机动池调配\n"
 f"城市级机动池规模：上海{POOL['上海市']}人、杭州{POOL['杭州市']}人、南京{POOL['南京市']}人、苏州{POOL['苏州市']}人；按P1≥{PRI_P1:.0f}人/P2≥{PRI_P2:.0f}人/P3优先级、同级缺口降序消耗本市池。"
 f"{_alloc_lines}；未覆盖缺口合计{UNCOV_TOT}人，已按城市生成跨城支援/平台补贴/分时限流升级建议。\n\n"
 f"七、渠道拆分与置信区间\n"
 f"订单量/件量按分区×4渠道份额拆分至512行：{_ch_lines}；各渠道份额合计=1，拆分合计=分区日合计。"
 f"分区日订单量95%置信区间=预测值±{Z95}×同星期几基准标准差×F。\n\n"
 f"八、勾稽核验\n"
 f"小时级合计=分区日合计=渠道拆分合计=预测总量；调配需求=分配+未覆盖；渠道份额与小时份额合计=1；全部核验差异=0。")

spec={
 "tid":TID,
 "s2":"即时配送调度监控工作流",
 "s3":"预测区域即时订单量",
 "industry":"零售电商",
 "meta_hit":True,
 "skill_desc":"即时配送调度监控工作流是「供应链与履约」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖即时配送订单量预测、运力需求测算、履约异常识别分级、升级处置与服务水平监控的全流程质量门禁。",
 "roles":"履约调度专员、即时配送运营、墨西哥站运营、供应链计划专员、运营数据分析师、海外运营经理",
 "ability":"区域即时订单量预测 ||| 6周基线与异常日剔除 ||| 大促系数合成 ||| 运力缺口双口径分析 ||| 机动池调配建议 ||| 渠道拆分与置信区间输出 [5/6]",
 "qualification":"8年即时配送履约调度与订单量预测经验，主导过母婴即时零售双12/618大促的区域订单预测与运力缺口测算闭环；熟悉6周日粒度基线清洗与异常日剔除（极端天气/系统故障/平台大促日方向系数）、同星期几基准统计（均值/样本标准差/纳入天数）、大促系数合成（期别×平台×满减×门店参与率×直播×期件单价）、订单量/件量双口径运力缺口、城市级机动池按优先级调配、渠道份额拆分与95%置信区间输出；能够把分区主数据、基线台账、日历排期、渠道份额与机动池参数转化为可审计、可复算的区域订单量预测与运力测算报告。",
 "prompt":"你是棉朵BloomBaby履约调度运营。棉朵BloomBaby旗下上海/杭州/南京/苏州4城16个即时配送分区即将进入双12大促（2026-12-08至12-15，预热期4天、峰值日12-12、返场期3天），需对大促窗口内奶粉应急装、纸尿裤、湿巾、婴幼儿洗护和辅食5类商品的小时级订单量开展专项预测，按订单量与件量双口径测算骑手运力缺口，输出机动池调配建议，形成《区域即时订单量预测与运力测算报告.xlsx》，供大促运力排班、机动池调用与渠道运营复盘使用。\n\n现提供：附件01预测任务书与口径规则（基线窗口、异常日剔除、系数合成、双口径缺口、置信区间、调配与闭合规则）；附件02分区主数据与城市机动池（16分区门店数/参与门店/在岗骑手/出勤率/单均件数/基准日订单量与4城机动池规模）；附件03近6周基线订单台账（16分区×42天=672行日粒度订单量/件量，含剔除标记与剔除原因）；附件04大促日历与直播排期（8天期别、平台大促系数、满减档位与系数、期件单价系数，及城市×日期×小时直播时段）；附件05渠道份额与分布参数（分区×4渠道份额、分区×15小时档分布系数、置信区间与统计参数）。\n\n请完成：①建立近6周基线并剔除异常日——剔除极端天气日、系统故障日与双11平台大促日（剔除方向系数见附件03），按分区×星期几复算剔除后订单量均值、样本标准差与纳入天数；②合成大促系数——综合系数U=期别基础系数×平台大促系数×满减系数，门店调整F=1+门店参与率×(U-1)，期件单价系数用于件量口径折算，直播排期覆盖的城市×日期×小时档订单量×1.15；③输出小时级预测——营业时段08:00-22:00共15个小时档，预测订单量=同星期几基准×小时份额×F×直播系数，预测件量=订单量×单均件数×期件单价系数，形成16分区×8天×15档=1920行；④双口径运力缺口——每小时订单口径需求=订单量÷4.0单/骑手/时、件量口径需求=件量÷13.0件/骑手/时，取两口径缺口较大者为绑定缺口，负缺口按0计；⑤机动池调配——按峰值日各分区峰值小时绑定缺口取整为需求骑手数，城市内按P1（≥8人）/P2（≥4人）/P3优先级消耗本市机动池，池不足部分列未覆盖缺口并给出跨城支援、平台补贴、分时限流升级建议；⑥渠道拆分与置信区间——订单量与件量按分区×4渠道份额拆分（各渠道份额合计=1），分区日订单量输出95%置信区间（预测值±1.96×同星期几基准标准差×F）。\n\n注意：本题为双12峰值专项预测，输出《区域即时订单量预测与运力测算报告.xlsx》（含预测底稿、分区日预测、小时级预测、渠道拆分预测、机动池调配、预测结论总览、统计与核验工作表），不预测常规周末/日常活动订单，不执行骑手排班或调度指令。订单量/件量保留2位小数、比率保留6位小数，所有分项合计=合计、勾稽差必须为0，全部数字须可由附件01~05独立复算。",
 "attach_list":"附件01_预测任务书与口径规则.xlsx；附件02_分区主数据与城市机动池.xlsx；附件03_近6周基线订单台账.xlsx；附件04_大促日历与直播排期.xlsx；附件05_渠道份额与分布参数.xlsx（5份）",
 "long_attach1":"本题需要5份附件，因为双12大促区域订单量预测不是单表估算。附件01固化基线窗口、异常日剔除、系数合成、双口径缺口、置信区间、调配与闭合规则；附件02提供16分区门店/骑手/出勤率/单均件数/基准日订单量与4城机动池规模；附件03提供672行基线台账与剔除规则支撑同星期几基准复算；附件04提供8天期别系数、平台/满减系数、期件单价系数与直播排期；附件05提供分区×4渠道份额、分区×15小时档分布系数与统计参数。缺任一附件，基准统计、系数合成、小时拆分、渠道拆分或调配建议均不能唯一复算。",
 "long_attach2":"交付物含7张工作表：预测底稿保存分区参数、预测日历、星期基准统计、基线明细、小时份额、直播标记、渠道份额与城市机动池等公式唯一数据源；分区日预测保存128行参数与汇总；小时级预测保存1920行小时明细；渠道拆分预测保存512行渠道拆分；机动池调配保存4城汇总与16分区明细；预测结论总览汇总参数、总量、口径分布、城市缺口与渠道合计；统计与核验说明闭合行数、合计、份额与调配勾稽。该底稿是大促运力排班与机动池调用的执行依据，压缩会丢失证据链。",
 "steps":["建立近6周基线并剔除异常日：按附件03剔除规则剔除极端天气/系统故障/双11大促日38行，按分区×星期几复算剔除后订单量均值、样本标准差与纳入天数",
  "合成大促系数：U=期别基础系数×平台大促系数×满减系数，F=1+门店参与率×(U-1)，期件单价系数与直播×1.15联动",
  "输出小时级预测：16分区×8天×15小时档=1920行，订单量=同星期几基准×小时份额×F×直播系数，件量=订单量×单均件数×期件单价系数",
  "双口径运力缺口：每小时订单口径=订单量÷4.0、件量口径=件量÷13.0，绑定缺口取两口径较大者，负缺口按0计",
  "机动池调配：峰值日各分区峰值小时绑定缺口取整为需求，城市内按P1/P2/P3优先级消耗本市机动池，未覆盖列升级建议",
  "渠道拆分与置信区间：按分区×4渠道份额拆分512行，分区日订单量输出±1.96×标准差×F的95%置信区间，并完成全部勾稽核验"],
 "golden":_golden,
 "deliverable":"区域即时订单量预测与运力测算报告.xlsx（deliverables/，7个工作表：预测底稿/分区日预测/小时级预测/渠道拆分预测/机动池调配/预测结论总览/统计与核验，真实公式含OOXML缓存）",
 "rubrics":[
  ["基线清洗与同星期几基准统计","剔除异常日38行（极端天气/系统故障/双11全区）后按分区×星期几复算剔除后均值、样本标准差（n-1）与纳入天数，纳入天数≥4","剔除是大促预测的前置质量门禁：异常日方向系数<1为需求受抑、>1为应急增单、≈2.5为平台大促，计入会系统性扭曲基准；标准差是置信区间唯一波动来源","附件03剔除规则表与基线台账；交付物预测底稿统计区与基线明细","剔除行数38、纳入634、最小纳入天数4；均值/标准差按台账复算容差±0.01","剔除清单以附件03为准；若采用不同剔除口径须在报告中声明且结果仍可由附件独立复算","未剔除异常日直接求均值、把双11计入基准、标准差误用n口径或把剔除行计入纳入天数"],
  ["大促系数合成与门店调整","综合系数U=期别基础系数×平台大促系数×满减系数，门店调整F=1+参与率×(U-1)，期件单价系数用于件量折算，直播时段订单×1.15","系数合成是大促预测的核心：U反映平台/档期/优惠力度，F按门店参与率做分区差异化，直播系数只作用于排期覆盖的城市×日期×小时","附件04预测日历与直播排期；附件02分区参与率；交付物预测底稿日历区","预热1.50/峰值2.40/返场1.65；峰值日U=3.84；F区间约2.4~4.7按参与率；直播系数1.15；容差±0.001","系数相乘顺序可交换；满减档位取对应系数；直播时段边界按附件04起止小时含当档","漏乘满减系数、F误用1+p×U、直播系数全时段误加、期件单价系数漏用于件量口径"],
  ["小时级订单/件量预测","16分区×8天×15小时档=1920行；订单量=同星期几基准×小时份额×F×直播系数，件量=订单量×单均件数×期件单价系数，小时份额按分区合计=1","小时拆分把日预测落到运营可执行粒度：份额双峰分布（午间/晚高峰），直播系数只放大命中档","附件05小时分布系数；交付物小时级预测表","1920行、份额合计=1、订单/件量与分区日合计勾稽差=0；单格容差±0.01","小时档边界08:00-22:00共15档；份额归一化方式可不同但合计必须=1","行数缺失、份额合计≠1、件量漏乘期件单价系数、直播系数漏乘或全时段误加"],
  ["订单量/件量双口径运力缺口","每小时订单口径需求=订单量÷4.0单/骑手/时、件量口径需求=件量÷13.0件/骑手/时，绑定缺口=max(两口径缺口)，负缺口按0计","双口径是本题核心难点：大件母婴订单件量口径约束更强，绑定缺口取两口径较大者避免低估运力需求","附件01口径规则；交付物小时级预测与分区日预测","CAP_O=4.0、CAP_I=13.0；缺口骑手·小时合计以实算为准；容差±0.01","两口径产能参数以附件01为准；绑定取max、负缺口截0为强制口径","只用单一口径、缺口未取max、负缺口计入、产能参数错用"],
  ["机动池调配建议","按峰值日各分区峰值小时绑定缺口取整为需求，城市内按P1≥8人/P2≥4人/P3优先级、同级缺口降序消耗本市机动池，未覆盖列升级建议","调配是把预测转化为行动：机动池为城市级、跨城不混用；需求按峰值同时在线口径取整；未覆盖必须给跨城支援/平台补贴/分时限流建议","附件02城市机动池表；交付物机动池调配表与结论总览","需求=ROUNDUP(峰值绑定缺口)；需求=已调配+未覆盖；池内富余=池规模-已调配；闭合差=0","优先级阈值P1≥8/P2≥4以附件01为准；取整方式可为ceil或ROUNDUP但须全表一致","跨城混用机动池、需求未取整、未覆盖无升级建议、调配超出池规模"],
  ["渠道拆分","订单量与件量按分区×4渠道份额拆分至美团闪购/饿了么/抖音小时达/棉朵小程序，渠道份额合计=1，拆分合计=分区日合计","渠道拆分服务渠道运营复盘：份额按分区差异化，拆分后必须与分区日预测勾稽","附件05渠道份额矩阵；交付物渠道拆分预测表","512行=128分区日×4渠道；各渠道合计订单/件量与预测总量一致；容差±0.01","渠道集合以附件05为准；份额归一化可不同但合计=1","渠道缺失、份额合计≠1、拆分合计≠分区日合计、件量按错误口径拆分"],
  ["置信区间输出","分区日订单量95%置信区间=预测订单量±1.96×同星期几基准标准差×F，区间对称且覆盖预测值","置信区间量化预测不确定性：标准差来自剔除后基准，F把大促放大系数传导到波动","附件05统计参数；交付物分区日预测置信下限/上限列","z=1.96；半宽=1.96×sd×F；上限-预测值=预测值-下限；容差±0.01","标准差口径n-1；F与预测同口径；区间可呈现为下限/上限两列或±半宽","用总体标准差、漏乘F、区间不对称、置信水平非95%"],
  ["勾稽闭合与统计核验","小时级合计=分区日合计=渠道拆分合计=预测总量；调配需求=分配+未覆盖；渠道/小时份额合计=1；统计与核验表全部差异=0","闭合是可审计底稿的硬要求：多层汇总必须逐级勾稽，任何差异都说明公式或口径断裂","交付物统计与核验表；各明细表合计列","全部核验差异=0；行数1920/128/512/16；容差±0.01","核验项可增补但上述闭合项必须覆盖；差异容差≤0.01","存在非零勾稽差、合计漏加区域、份额合计≠1仍声称闭合"],
  ["报告完整性与可复算性","交付物含预测底稿/分区日预测/小时级预测/渠道拆分预测/机动池调配/预测结论总览/统计与核验7表，参数单一来源、口径说明完整、关键数字可由附件独立复算","完整底稿让运营可下钻到小时与分区：底稿是公式唯一数据源，结论总览只做汇总引用","交付物全部工作表；附件01口径规则","7表齐全；分区日128行、小时级1920行、渠道512行、调配16行；关键合计与stats一致","表结构可调整但须覆盖参数/日汇总/小时明细/渠道/调配/结论/核验七类信息","缺表、结论数字无来源、参数散落多处不可溯源、附件数字被当作结果引用"],
  ["深度洞察与升级建议（加分项）","在机动池调配基础上识别绑定口径切换分区（订单量口径vs件量口径）、跨城支援建议、峰值时段风险与返场期回落节奏，给出可执行的运力保障建议","优秀答案不止算数：双口径绑定差异揭示大件订单运力约束，跨城支援把城市级池富余转化为缺口城市弹性，时段洞察指导排班","交付物机动池调配建议列与结论总览；附件02机动池说明","指出≥1个口径切换或跨城支援机会；建议与未覆盖缺口一一对应；不虚构附件外数据","洞察须由附件数据支撑；无数据支撑的泛泛建议不计分","只给调配表无分析、建议与缺口脱节、编造附件未提供的参数"],
 ],
 "online":False,
 "difficulty":"high",
 "position":"履约调度专员",
}
with open(os.path.join(HERE,"spec.json"),"w",encoding="utf-8") as fo:
    json.dump(spec,fo,ensure_ascii=False,indent=1)
print("spec.json written; golden_len=",len(_golden))
