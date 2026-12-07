# -*- coding: utf-8 -*-
"""题 7705057320996818728 国际履约工作流/选择跨境履约路线 — 附件数据生成+成本测算
世界观：棉朵BloomBaby 2025圣诞季(12-01~12-25)履约路线选择，基准日2025-11-01。
模型：渠道×重量段需求预测 → 路由决策表(附件03) → 硬约束核验(R-01~08) → 分档运价(附件04)成本测算。
关键边界（第三轮备选口径）：R-02按含头程单件成本核验→FBA中大/大件1,040件改走MFN；
WH产能统一按渠道优先级+重量段轻→重溢出（TT-US轻小490/TT-UK轻小210/SF-EU轻小220/SF-US全量1,180→直发）；
ML MX-R产能溢出100件轻小→无直发路线满足8天承诺→协商放宽/补仓预案；电器类禁走UN38.3缺失承运商。
"""
import json, os
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

BASE = "/Users/pray/project/xpert/answers/7705057320996818728"
OUT = BASE + "/attachments"; TMP = BASE + "/tmp"
bold = Font(bold=True); hdr_fill = PatternFill("solid", fgColor="D9E1F2")

TIERS = ["轻小件","中小件","中大件","大件"]
TIER_FULL = {"轻小件":"轻小件(≤0.5kg)","中小件":"中小件(0.5-2kg)","中大件":"中大件(2-10kg)","大件":"大件(>10kg)"}

# ============ 需求预测：channel -> tier -> dict(units, elec, fba/mfn/zone) ============
# elec=电器类件数(FM-02/PT-03)；fba仅Amazon渠道；zone仅ML细分
DEMAND = {
 "Amazon US": {
   "轻小件": dict(units=2800, elec=420, fba=1900),
   "中小件": dict(units=1900, elec=300, fba=1200),
   "中大件": dict(units=600,  elec=80,  fba=350),
   "大件":   dict(units=350,  elec=40,  fba=180),
 },
 "Amazon DE": {
   "轻小件": dict(units=1600, elec=240, fba=1100),
   "中小件": dict(units=1100, elec=170, fba=700),
   "中大件": dict(units=380,  elec=55,  fba=220),
   "大件":   dict(units=220,  elec=28,  fba=120),
 },
 "Amazon UK": {
   "轻小件": dict(units=900,  elec=140, fba=600),
   "中小件": dict(units=600,  elec=95,  fba=380),
   "中大件": dict(units=200,  elec=30,  fba=110),
   "大件":   dict(units=120,  elec=15,  fba=60),
 },
 "TikTok Shop US": {
   "轻小件": dict(units=1500, elec=180),
   "中小件": dict(units=700,  elec=90),
   "中大件": dict(units=180,  elec=20),
   "大件":   dict(units=60,   elec=8),
 },
 "TikTok Shop UK": {
   "轻小件": dict(units=700,  elec=85),
   "中小件": dict(units=350,  elec=45),
   "中大件": dict(units=90,   elec=10),
   "大件":   dict(units=30,   elec=4),
 },
 "MercadoLibre MX": {   # 按区域拆分两行在下方展开
 },
 "Shopify US": {
   "轻小件": dict(units=600,  elec=80),
   "中小件": dict(units=400,  elec=50),
   "中大件": dict(units=120,  elec=15),
   "大件":   dict(units=60,   elec=6),
 },
 "Shopify EU": {
   "轻小件": dict(units=800,  elec=110),
   "中小件": dict(units=500,  elec=65),
   "中大件": dict(units=150,  elec=20),
   "大件":   dict(units=70,   elec=8),
 },
}
ML_CELLS = [
 ("MX-CM", {"轻小件":dict(units=800,elec=90),"中小件":dict(units=450,elec=55),"中大件":dict(units=160,elec=18),"大件":dict(units=90,elec=10)}),
 ("MX-R",  {"轻小件":dict(units=400,elec=45),"中小件":dict(units=350,elec=42),"中大件":dict(units=70,elec=8),"大件":dict(units=30,elec=3)}),
]
for zone, tiers in ML_CELLS:
    DEMAND.setdefault("MercadoLibre MX", {})[zone] = tiers

# ============ 路线库 ============
# rid: (名称, 起运, 目的区域, 承运商/方式, 清关, 大件上限kg, 月产能, 电器类资质, 时效{tier:天}, 备注)
ROUTES = {
 "RT-01": dict(name="美西仓→美国本土末端派送", origin="美西仓(WH-US)", region="US全区", carrier="仓配末端网络",
              clearance="本地履约", max_w=30, cap=4500, elec="不适用", elec_ok=True,
              transit={"轻小件":4,"中小件":5,"中大件":6,"大件":7}, note="FBA外MFN主路线"),
 "RT-02": dict(name="欧洲仓→欧盟德法意西末端派送", origin="欧洲仓(WH-EU)", region="EU-DE/FR/IT/ES", carrier="仓配末端网络",
              clearance="本地履约", max_w=30, cap=2800, elec="不适用", elec_ok=True,
              transit={"轻小件":3,"中小件":4,"中大件":5,"大件":6}, note="Amazon EU/Shopify EU主路线"),
 "RT-03": dict(name="欧洲仓→英国末端派送", origin="欧洲仓(WH-EU)", region="UK", carrier="仓配末端网络",
              clearance="本地履约(英国VAT清关已完成)", max_w=30, cap=1800, elec="不适用", elec_ok=True,
              transit={"轻小件":4,"中小件":5,"中大件":6,"大件":7}, note="Amazon UK/TikTok UK主路线"),
 "RT-04": dict(name="墨西哥仓→墨西哥城都会区派送", origin="墨西哥仓(WH-MX)", region="MX-CM", carrier="仓配末端网络",
              clearance="本地履约", max_w=30, cap=1600, elec="不适用", elec_ok=True,
              transit={"轻小件":2,"中小件":3,"中大件":4,"大件":5}, note="ML主路线"),
 "RT-05": dict(name="墨西哥仓→墨西哥其他地区派送", origin="墨西哥仓(WH-MX)", region="MX-R", carrier="仓配末端网络",
              clearance="本地履约", max_w=30, cap=750, elec="不适用", elec_ok=True,
              transit={"轻小件":4,"中小件":5,"中大件":6,"大件":7}, note="ML偏远地区主路线"),
 "RT-10": dict(name="杭州直发→美国DHL快递(DDP)", origin="杭州仓", region="US全区", carrier="DHL Express",
              clearance="DDP全包清关", max_w=70, cap=3000, elec="UN38.3+MSDS已备案", elec_ok=True,
              transit={"轻小件":5,"中小件":6,"中大件":7,"大件":8}, note="溢出备选1"),
 "RT-11": dict(name="杭州直发→美国FedEx国际(DDP)", origin="杭州仓", region="US全区", carrier="FedEx",
              clearance="DDP全包清关", max_w=70, cap=3000, elec="UN38.3+MSDS已备案", elec_ok=True,
              transit={"轻小件":4,"中小件":5,"中大件":6,"大件":7}, note="溢出首选(时效最优)"),
 "RT-14": dict(name="杭州直发→欧盟DHL专线(DDP/IOSS)", origin="杭州仓", region="EU-DE/FR/IT/ES", carrier="DHL Express",
              clearance="DDP/IOSS全包清关", max_w=70, cap=2000, elec="UN38.3+MSDS已备案", elec_ok=True,
              transit={"轻小件":7,"中小件":8,"中大件":9,"大件":10}, note="EU溢出备选"),
 "RT-17": dict(name="杭州直发→英国DHL专线(DDP)", origin="杭州仓", region="UK", carrier="DHL Express",
              clearance="DDP全包清关", max_w=70, cap=800, elec="UN38.3+MSDS已备案", elec_ok=True,
              transit={"轻小件":6,"中小件":7,"中大件":8,"大件":9}, note="UK溢出备选"),
 "RT-12": dict(name="杭州直发→欧盟云途IOSS小包", origin="杭州仓", region="EU-DE/FR/IT/ES", carrier="云途物流",
              clearance="IOSS线上清关(申报≤150EUR)", max_w=2.0, cap=2500, elec="UN38.3已备案", elec_ok=True,
              transit={"轻小件":10,"中小件":12,"中大件":14,"大件":None}, note="仅轻小~中大件；大件不适用"),
 "RT-13": dict(name="杭州直发→欧盟燕文经济专线", origin="杭州仓", region="EU-DE/FR/IT/ES", carrier="燕文物流",
              clearance="专线清关(关税后付)", max_w=70, cap=3000, elec="UN38.3缺失-电器类禁走", elec_ok=False,
              transit={"轻小件":12,"中小件":14,"中大件":16,"大件":18}, note="时效长，仅非紧急/清库件"),
 "RT-15": dict(name="杭州直发→墨西哥燕文拉美专线", origin="杭州仓", region="MX", carrier="燕文物流",
              clearance="专线清关", max_w=70, cap=2000, elec="UN38.3缺失-电器类禁走", elec_ok=False,
              transit={"轻小件":16,"中小件":18,"中大件":20,"大件":23}, note="不满足ML 8天承诺，仅协商放宽件"),
 "RT-16": dict(name="杭州直发→墨西哥FedEx拉美", origin="杭州仓", region="MX", carrier="FedEx",
              clearance="DDP全包清关", max_w=70, cap=1500, elec="UN38.3+MSDS已备案", elec_ok=True,
              transit={"轻小件":12,"中小件":14,"中大件":16,"大件":18}, note="协商放宽后备选"),
 "RT-FBA-US": dict(name="FBA美国仓(FBM对照)", origin="杭州仓头程→FBA美西", region="US全区", carrier="Amazon物流",
              clearance="FBA清关+末端", max_w=30, cap=3800, elec="FBA合规要求", elec_ok=True,
              transit={"轻小件":2,"中小件":2,"中大件":3,"大件":4}, note="Prime时效；入仓需提前30天"),
 "RT-FBA-EU": dict(name="FBA欧洲仓(DE/UK unified)", origin="杭州仓头程→FBA欧洲", region="EU/UK", carrier="Amazon物流",
              clearance="FBA清关+末端", max_w=30, cap=3500, elec="FBA合规要求", elec_ok=True,
              transit={"轻小件":2,"中小件":2,"中大件":3,"大件":4}, note="Pan-EU；入仓需提前30天"),
}

# ============ 分档运价(USD/件) 附件04 ============
PRICE = {
 "RT-01": {"轻小件":4.2,"中小件":5.8,"中大件":9.5,"大件":14.0},
 "RT-02": {"轻小件":3.8,"中小件":5.2,"中大件":8.6,"大件":12.5},
 "RT-03": {"轻小件":4.0,"中小件":5.5,"中大件":9.0,"大件":13.0},
 "RT-04": {"轻小件":3.0,"中小件":3.8,"中大件":6.5,"大件":9.5},
 "RT-05": {"轻小件":3.5,"中小件":4.5,"中大件":7.5,"大件":11.0},
 "RT-10": {"轻小件":18.0,"中小件":24.0,"中大件":38.0,"大件":55.0},
 "RT-11": {"轻小件":19.0,"中小件":25.0,"中大件":40.0,"大件":58.0},
 "RT-14": {"轻小件":20.0,"中小件":26.0,"中大件":42.0,"大件":60.0},
 "RT-17": {"轻小件":19.0,"中小件":25.0,"中大件":40.0,"大件":58.0},
 "RT-12": {"轻小件":12.0,"中小件":15.0,"中大件":20.0,"大件":None},
 "RT-13": {"轻小件":9.0,"中小件":11.0,"中大件":16.0,"大件":24.0},
 "RT-15": {"轻小件":15.0,"中小件":18.0,"中大件":26.0,"大件":38.0},
 "RT-16": {"轻小件":22.0,"中小件":28.0,"中大件":40.0,"大件":55.0},
}
FBA_HEAD = {"轻小件":0.9,"中小件":2.8,"中大件":7.5,"大件":13.0}   # FBA头程分档均值USD
FBA_DEL  = {"轻小件":3.2,"中小件":4.5,"中大件":8.0,"大件":15.0}   # FBA配送费分档USD
FBA_PEAK_SUR = 0.15  # 双11/圣诞旺季附加费率15%（仓储+配送）

# ============ 渠道承诺上限（自然日，自下单起） ============
CH_PROMISE = {"Amazon US":(7,12),"Amazon DE":(7,12),"Amazon UK":(7,12),
              "TikTok Shop US":(10,14),"TikTok Shop UK":(10,14),
              "MercadoLibre MX":(8,8),"Shopify US":(12,12),"Shopify EU":(12,12)}
# 重量段→承诺档：轻小/中小→标准件；中大/大件→大件件
STD_TIERS = {"轻小件","中小件"}; FR_TIERS = {"中大件","大件"}
# 履约节点缓冲（规则R-03）：海外仓发货=1天（拣货+末端衔接）；杭州直发=2天（揽收+出口操作+干线衔接）
BUFFER = {"wh":1, "cn":2}

def transit_limit(ch, tier, buf):
    std, fr = CH_PROMISE[ch]
    return (fr if tier in FR_TIERS else std) - buf

# ============ 路由决策（主路线/备选/溢出） ============
# ch -> dict(fba_route, wh_route, overflow_routes[list])
DECISION = {
 "Amazon US":      dict(fba="RT-FBA-US", wh="RT-01", ovf=["RT-11","RT-10"]),
 "Amazon DE":      dict(fba="RT-FBA-EU", wh="RT-02", ovf=["RT-14","RT-12"]),
 "Amazon UK":      dict(fba="RT-FBA-EU", wh="RT-03", ovf=["RT-17","RT-14"]),
 "TikTok Shop US": dict(fba=None,       wh="RT-01", ovf=["RT-11","RT-10"]),
 "TikTok Shop UK": dict(fba=None,       wh="RT-03", ovf=["RT-17","RT-14"]),
 "MercadoLibre MX":dict(fba=None,       wh="RT-04/05", ovf=["RT-16","RT-15"]),  # 按区域分
 "Shopify US":     dict(fba=None,       wh="RT-01", ovf=["RT-11","RT-10"]),
 "Shopify EU":     dict(fba=None,       wh="RT-02", ovf=["RT-14","RT-12"]),
}
# 产能分配优先级（高→低）：Amazon MFN > TikTok > Shopify；溢出从低优先级整渠道开始
PRIORITY = ["Amazon US","Amazon DE","Amazon UK","TikTok Shop US","TikTok Shop UK","Shopify US","Shopify EU"]

# ============ 执行路由选择 ============
# 结果结构: assign[(ch,zone,tier,kind)] = dict(route, units, cost)
assign = {}
issues = []

def route_price(rid, tier):
    if rid.startswith("RT-FBA"):
        # FBA成本=头程均值+配送费×(1+旺季附加15%)
        return round(FBA_HEAD[tier] + FBA_DEL[tier] * (1 + FBA_PEAK_SUR), 2)
    return PRICE[rid][tier]

def check_transit(rid, ch, tier):
    r = ROUTES[rid]
    t = r["transit"][tier]
    if t is None: return False, "路线不适用该重量段"
    buf = BUFFER["cn"] if r["origin"] == "杭州仓" else BUFFER["wh"]
    promise = CH_PROMISE[ch][1] if tier in FR_TIERS else CH_PROMISE[ch][0]
    lim = promise - buf
    return (t <= lim), f"路线{t}天 vs 上限{lim}天(承诺{promise}-缓冲{buf})"

# ---- 1) FBA件（仅Amazon） ----
# 第三轮口径切换（备选解读）：R-02「单票履约运费」按含头程的全程单件成本口径核验
# （FBA单件=头程+配送费×1.15），与分档绝对上限6/9/15/22直接比较：
# 轻小4.58≤6、中小7.97≤9 通过；中大16.70>15、大件30.25>22 超限→该两档FBA件
# 不得作为主路线，改走本地仓MFN主路线（R-02"超限路线不得作为主路线"）。
FBA_R02_CAP = {"轻小件":6,"中小件":9,"中大件":15,"大件":22}
FBA_OK_TIERS = {t for t in TIERS if route_price("RT-FBA-US", t) <= FBA_R02_CAP[t]}
print("FBA R-02(含头程口径)可走档:", FBA_OK_TIERS)
for ch in ("Amazon US","Amazon DE","Amazon UK"):
    rid = DECISION[ch]["fba"]
    for tier in TIERS:
        u = DEMAND[ch][tier]["units"]; f = DEMAND[ch][tier].get("fba",0)
        if f > 0 and tier in FBA_OK_TIERS:
            ok, why = check_transit(rid, ch, tier)
            assign[(ch,"—",tier,"FBA")] = dict(route=rid, units=f, cost=route_price(rid,tier), note=why)
            issues.append(f"{ch}/{tier} FBA件{f}走{rid}：{why}；FBA产能{ROUTES[rid]['cap']}件/月")
        elif f > 0:
            issues.append(f"{ch}/{tier} FBA件{f}因R-02单件成本{route_price(rid,tier)}USD>上限{FBA_R02_CAP[tier]}USD(含头程口径)改走MFN本地仓")

# ---- 2) 本地仓分配与溢出 ----
# WH-US 需求: AMZ-US MFN + TT-US + SF-US；WH-EU: AMZ-DE MFN + AMZ-UK MFN(UK线) + TT-UK + SF-EU(DE线)
# 先计算各仓需求与产能
wh_us_demand = {}
wh_eu_uk_demand = {}
wh_eu_de_demand = {}
for ch in DEMAND:
    if ch == "MercadoLibre MX": continue
    tiers = DEMAND[ch]
    # R-02触发档(中大/大件)的FBA适用件改走MFN，本地仓需求=总件数-FBA保留档件数
    mfn_total = sum(tiers[t]["units"] - (tiers[t].get("fba",0) if (ch.startswith("Amazon") and t in FBA_OK_TIERS) else 0) for t in TIERS)
    if mfn_total <= 0: continue
    if ch in ("Amazon US","TikTok Shop US","Shopify US"):
        wh_us_demand[ch] = mfn_total
    elif ch in ("Amazon UK","TikTok Shop UK"):
        wh_eu_uk_demand[ch] = mfn_total
    else:  # Amazon DE, Shopify EU → 欧洲仓DE线
        wh_eu_de_demand[ch] = mfn_total

wh_us_total = sum(wh_us_demand.values())
wh_eu_uk_total = sum(wh_eu_uk_demand.values())
wh_eu_de_total = sum(wh_eu_de_demand.values())
print("WH-US demand:", wh_us_total, "cap", ROUTES["RT-01"]["cap"])
print("WH-EU UK demand:", wh_eu_uk_total, "cap", ROUTES["RT-03"]["cap"])
print("WH-EU DE demand:", wh_eu_de_total, "cap", ROUTES["RT-02"]["cap"])

# 溢出判定（第三轮备选口径）：产能按渠道优先级高→低依次占用，同渠道产能不足时
# 一律按重量段轻→重顺序溢出（R-07"同渠道产能不足时按重量段轻→重顺序溢出"），
# 不再区分"低优先级渠道整体溢出/按段溢出"两种粒度；分配不到产能的渠道自然全量溢出。
WH_GROUPS = {
 'US': ('RT-01', ['Amazon US','TikTok Shop US','Shopify US']),
 'UK': ('RT-03', ['Amazon UK','TikTok Shop UK']),
 'DE': ('RT-02', ['Amazon DE','Shopify EU']),
}
mfn_tier = {}
for ch in DEMAND:
    if ch == 'MercadoLibre MX': continue
    for t in TIERS:
        d = DEMAND[ch][t]
        fba = d.get('fba',0) if (ch.startswith('Amazon') and t in FBA_OK_TIERS) else 0
        mfn_tier[(ch,t)] = d['units'] - fba
wh_alloc = {}   # (ch,tier) -> (in_wh, ovf)
for g,(rid,chs) in WH_GROUPS.items():
    rem = ROUTES[rid]['cap']
    for ch in chs:
        need = sum(mfn_tier[(ch,t)] for t in TIERS)
        give = min(need, rem); rem -= give
        ovf_left = need - give
        for t in TIERS:   # 轻→重顺序溢出
            m = mfn_tier[(ch,t)]
            ovf = min(ovf_left, m); ovf_left -= ovf
            wh_alloc[(ch,t)] = (m-ovf, ovf)
        print(f"{rid} {ch}: 需求{need} 分配{give} 溢出{need-give} (余量{rem})")

# ---- 3) 逐渠道逐tier分配 ----
for ch, zones in DEMAND.items():
    if ch == "MercadoLibre MX":
        for zone, tiers in zones.items():
            wh_route = "RT-04" if zone == "MX-CM" else "RT-05"
            cap = ROUTES[wh_route]["cap"]
            # MX-R产能检查：MX-R需求850 > cap750 → 溢出100件（轻小优先）
            zone_total = sum(t["units"] for t in tiers.values())
            overflow = max(0, zone_total - cap)
            # 溢出分配：轻→重顺序
            ovf_left = overflow
            wh_units = {t: tiers[t]["units"] for t in TIERS}
            ovf_units = {t: 0 for t in TIERS}
            for t in TIERS:
                take = min(ovf_left, wh_units[t])
                ovf_units[t] = take; wh_units[t] -= take; ovf_left -= take
            for t in TIERS:
                if wh_units[t] > 0:
                    ok, why = check_transit(wh_route, ch, t)
                    assign[(ch,zone,t,"WH")] = dict(route=wh_route, units=wh_units[t], cost=route_price(wh_route,t), note=why)
                if ovf_units[t] > 0:
                    # 无直发满足承诺→标记例外
                    assign[(ch,zone,t,"OVF")] = dict(route="NONE", units=ovf_units[t], cost=PRICE["RT-16"][t], note="无直发路线满足ML 8天承诺；按RT-16 FedEx估算(协商放宽方案)")
                    issues.append(f"ML {zone}/{t} 溢出{ovf_units[t]}件：RT-15/RT-16均>6天上限，须协商放宽或补仓")
        continue
    for tier in TIERS:
        d = zones[tier]
        fba = d.get("fba",0) if (ch.startswith("Amazon") and tier in FBA_OK_TIERS) else 0
        total = d["units"]; mfn = total - fba
        # 本地仓件数（R-07统一按段溢出分配结果）
        if mfn > 0:
            in_wh, ovf = wh_alloc.get((ch,tier),(mfn,0))
            # 仓路线
            wh_route = DECISION[ch]["wh"]
            if ch == "MercadoLibre MX": continue
            if wh_route == "RT-04/05": continue
            if in_wh > 0:
                ok, why = check_transit(wh_route, ch, tier)
                assign[(ch,"—",tier,"WH")] = dict(route=wh_route, units=in_wh, cost=route_price(wh_route,tier), note=why)
            # 溢出件→首选溢出路线
            if ovf > 0:
                ovf_route = DECISION[ch]["ovf"][0]
                ok, why = check_transit(ovf_route, ch, tier)
                elec_ok = ROUTES[ovf_route]["elec_ok"]
                assign[(ch,"—",tier,"OVF")] = dict(route=ovf_route, units=ovf, cost=route_price(ovf_route,tier), note=f"{why}；电器类{'可承接' if elec_ok else '禁走'}")
                if not ok:
                    issues.append(f"{ch}/{tier} 溢出{ovf}件走{ovf_route}时效不满足：{why}→启用备选{DECISION[ch]['ovf'][1]}")
                    # 换备选
                    alt = DECISION[ch]["ovf"][1]
                    ok2, why2 = check_transit(alt, ch, tier)
                    assign[(ch,"—",tier,"OVF")]["route"] = alt
                    assign[(ch,"—",tier,"OVF")]["cost"] = route_price(alt,tier) if PRICE[alt][tier] else None
                    assign[(ch,"—",tier,"OVF")]["note"] = f"备选{alt}：{why2}"

# ---- 4) 成本汇总 ----
ch_cost = {}
ch_units = {}
for (ch,zone,tier,kind),v in assign.items():
    c = ch_cost.setdefault(ch,0.0); u = ch_units.setdefault(ch,0)
    ch_cost[ch] = round(c + v["units"]*v["cost"],2); ch_units[ch] = u + v["units"]
# 注：ML例外溢出件以RT-16 FedEx协商放宽价写入assign.cost参与汇总（标注估算）

total_units = sum(ch_units.values()); total_cost = round(sum(ch_cost.values()),2)
print("\n渠道件数/成本:")
for ch in DEMAND:
    print(f"  {ch}: {ch_units.get(ch,0)}件 ${ch_cost.get(ch,0):,.2f}")
print(f"TOTAL {total_units}件 ${total_cost:,.2f} 均价${total_cost/total_units:.2f}")
print("\nissues:")
for i in issues: print(" ", i)

json.dump({"assign":[{"ch":k[0],"zone":k[1],"tier":k[2],"kind":k[3],**v} for k,v in assign.items()],
           "ch_cost":ch_cost,"ch_units":ch_units,"total_units":total_units,"total_cost":total_cost,
           "issues":issues},
          open(f"{TMP}/route-derived.json","w"), ensure_ascii=False, indent=1)

# ============================================================
# 附件生成
# ============================================================
def hdr(ws, row):
    for c in ws[row]: c.font=bold; c.fill=hdr_fill

# ---------- 附件01 候选履约路线库 ----------
wb = Workbook(); ws = wb.active; ws.title = "路线库"
ws.append(["棉朵BloomBaby · 候选履约路线库（2025圣诞季评估，基准日2025-11-01）"])
ws.append([])
ws.append(["路线编号","路线名称","起运节点","目的区域","承运商/履约方式","清关模式","大件上限(kg)","月产能(件)","电器类资质","时效-轻小件(天)","时效-中小件(天)","时效-中大件(天)","时效-大件(天)","备注"])
hdr(ws, ws.max_row)
for rid in ["RT-01","RT-02","RT-03","RT-04","RT-05","RT-FBA-US","RT-FBA-EU","RT-10","RT-11","RT-12","RT-13","RT-14","RT-15","RT-16","RT-17"]:
    r = ROUTES[rid]
    tr = r["transit"]
    ws.append([rid, r["name"], r["origin"], r["region"], r["carrier"], r["clearance"], r["max_w"], r["cap"],
               r["elec"], tr["轻小件"], tr["中小件"], tr["中大件"], tr["大件"] if tr["大件"] is not None else "不适用", r["note"]])
ws.append([])
ws.append(["口径说明","时效=承运商揽收/仓发货至签收的承诺自然日数（按重量段）；分档运价见附件04；产能=单路线月度最大可承接件数；电器类资质标注UN38.3测试报告+MSDS备案状态（依据2025-11-01资质核验结果）；FBA路线时效为Amazon配送承诺，入仓需提前30天备货。",""])
for i,w in enumerate([10,34,14,16,16,22,10,10,26,10,10,10,10,26],1):
    ws.column_dimensions[get_column_letter(i)].width=w
wb.save(f"{OUT}/附件01_候选履约路线库.xlsx")

# ---------- 附件02 圣诞季订单需求预测 ----------
wb = Workbook(); ws = wb.active; ws.title = "需求预测"
ws.append(["棉朵BloomBaby · 2025圣诞季订单需求预测（2025-12-01~12-25，件）"])
ws.append([])
ws.append(["渠道","履约区域","重量段","预测件数","其中电器类件数(FM-02/PT-03)","FBA适用件数","渠道送达承诺(标准/大件,自然日)","币种"])
hdr(ws, ws.max_row)
ch_order = ["Amazon US","Amazon DE","Amazon UK","TikTok Shop US","TikTok Shop UK","MercadoLibre MX","Shopify US","Shopify EU"]
for ch in ch_order:
    if ch == "MercadoLibre MX":
        for zone in ("MX-CM","MX-R"):
            for t in TIERS:
                d = DEMAND[ch][zone][t]
                ws.append([ch, zone, TIER_FULL[t], d["units"], d["elec"], "—", "8/8", "USD"])
    else:
        for t in TIERS:
            d = DEMAND[ch][t]
            fba = d.get("fba",0) if ch.startswith("Amazon") else 0
            ws.append([ch, "—", TIER_FULL[t], d["units"], d["elec"], fba if ch.startswith("Amazon") else "—",
                       f"{CH_PROMISE[ch][0]}/{CH_PROMISE[ch][1]}", "USD"])
elec_total = 0
for ch in ch_order:
    if ch == "MercadoLibre MX":
        for zone in ("MX-CM","MX-R"):
            for t in TIERS: elec_total += DEMAND[ch][zone][t]["elec"]
    else:
        for t in TIERS: elec_total += DEMAND[ch][t]["elec"]
ws.append([])
ws.append(["合计","","", total_units, elec_total, "","",""])
ws.append([])
ws.append(["口径说明","预测件数=渠道订单流水近90天(2025-08-01~10-31)分渠道分区域件数均值×圣诞季系数1.8，按SKU重量分档映射至四档重量段；电器类件数=FM-02/PT-03预测占比；FBA适用件数=Amazon渠道计划走FBA的件数（Pan-EU合并统计）；MercadoLibre MX按墨西哥城都会区(MX-CM)/其他地区(MX-R)拆分；预测为路线容量规划口径，不含退货逆向件。",""])
for i,w in enumerate([18,10,14,10,20,12,20,8],1):
    ws.column_dimensions[get_column_letter(i)].width=w
wb.save(f"{OUT}/附件02_圣诞季订单需求预测.xlsx")

# ---------- 附件03 路线选择规则与约束 ----------
wb = Workbook(); ws = wb.active; ws.title = "硬约束规则"
ws.append(["棉朵BloomBaby · 跨境履约路线选择规则与约束（2025圣诞季适用，R-01~R-08）"])
ws.append([])
ws.append(["规则编号","规则类别","规则内容"])
hdr(ws, ws.max_row)
for r in [
 ["R-01","渠道时效约束","路线承诺时效（揽收至签收）+履约节点缓冲 ≤ 渠道送达承诺上限；缓冲：海外仓发货=1天（拣货+末端衔接），杭州直发=2天（揽收+出口操作+干线衔接）；渠道承诺：Amazon标准7/大件12、TikTok标准10/大件14、ML 8/8、Shopify 12/12（自然日，自下单起）；重量段映射：轻小/中小→标准件承诺，中大/大件→大件件承诺"],
 ["R-02","运费成本约束","单票履约运费≤订单金额×8%且≤该重量段绝对上限（轻小6USD/中小9USD/中大15USD/大件22USD）；超限路线不得作为主路线，仅作备选并须书面说明"],
 ["R-03","大件与小包限制","单件>10kg或订单总重>10kg仅允许大件货运/FBA路线，禁止小包经济；2~10kg走标准快递或大件货运；≤2kg可走小包经济"],
 ["R-04","电器类资质约束","含FM-02/PT-03等锂电池/电器类SKU的件数，仅可承接UN38.3测试报告+MSDS备案有效的承运商；依据2025-11-01资质核验：燕文物流UN38.3缺失、顺丰国际UN38.3已过期，二者不得承接电器类"],
 ["R-05","FBA适用约束","FBA路线仅限Amazon渠道；入仓须在承诺送达日前30天完成头程，圣诞季（12-15起）入仓截止11-15，当前11-01剩余14天→需空运补仓或接受部分件改走MFN"],
 ["R-06","清关合规约束","欧盟小包（申报≤150EUR）可选IOSS线上清关路线；英国站须DDP全包清关；墨西哥站直发专线清关时效不满足ML承诺，原则上禁用"],
 ["R-07","产能分配约束","各路线月产能见附件01；产能分配按渠道优先级高→低：Amazon(FBA>MFN)>TikTok>Shopify；放不下的低优先级渠道整体改走溢出路线；同渠道产能不足时按重量段轻→重顺序溢出；ML按MX-CM/MX-R区域分别核算产能"],
 ["R-08","备选评分","主路线不可用时在满足R-01~R-07的备选中按 成本40%+时效30%+稳定性30% 加权评分选最高分；稳定性=附件05路线时效达成率，<85%的路线降权一档；无满足约束的路线时输出例外清单并给出处置建议"],
]: ws.append(r)
ws2 = wb.create_sheet("路由决策表")
ws2.append(["渠道×区域 路由决策表（主路线→溢出路线）"])
ws2.append([])
ws2.append(["渠道","履约区域","主路线","溢出/备选路线","决策依据"])
hdr(ws2, ws2.max_row)
for r in [
 ["Amazon US","US全区","FBA件→RT-FBA-US；MFN件→RT-01美西仓","溢出→RT-11 FedEx直发(备选RT-10 DHL)","FBA时效最优转化率高；MFN本地仓成本最低；产能不足溢出FedEx时效优"],
 ["Amazon DE","EU-DE/FR/IT/ES","FBA件→RT-FBA-EU；MFN件→RT-02欧洲仓","溢出→RT-14 DHL专线(备选RT-12 IOSS)","Pan-EU仓覆盖；直发仅中大件可满足时效"],
 ["Amazon UK","UK","FBA件→RT-FBA-EU；MFN件→RT-03欧洲仓UK","溢出→RT-17 DHL UK(备选RT-14)","英国站DDP清关要求"],
 ["TikTok Shop US","US全区","RT-01美西仓","溢出→RT-11(备选RT-10)","时效承诺宽，本地仓成本优先"],
 ["TikTok Shop UK","UK","RT-03欧洲仓UK","溢出→RT-17 DHL UK(备选RT-14)","同上"],
 ["MercadoLibre MX","MX-CM","RT-04墨西哥仓都会区","产能溢出→无直发可行(见例外)","ML 8天承诺仅本地仓可满足"],
 ["MercadoLibre MX","MX-R","RT-05墨西哥仓其他地区","产能溢出→协商放宽/补仓预案","偏远地区产能紧张"],
 ["Shopify US","US全区","RT-01美西仓","产能不足→RT-11 FedEx直发(备选RT-10)","独立站时效承诺最宽，成本敏感"],
 ["Shopify EU","EU-DE/FR/IT/ES","RT-02欧洲仓","溢出→RT-14(备选RT-12 IOSS)","同上"],
]: ws2.append(r)
ws3 = wb.create_sheet("评分权重")
ws3.append(["R-08备选评分模型","权重","数据来源"])
hdr(ws3, ws3.max_row)
for r in [
 ["成本得分","40%","=1−(该路线分档运价/候选中最高运价)，分档运价见附件04"],
 ["时效得分","30%","=1−(路线承诺时效/候选中最长时效)，时效见附件01"],
 ["稳定性得分","30%","=附件05路线时效达成率；<85%降权一档（按75%计）"],
 ["加权总分","100%","三项归一化后加权；硬约束(R-01~R-07)不满足的路线直接出局不参与评分"],
]: ws3.append(r)
for i,w in enumerate([12,60,40],1): ws.column_dimensions[get_column_letter(i)].width=w
for i,w in enumerate([10,12,110],1): ws.column_dimensions[get_column_letter(i)].width=w
for i,w in enumerate([18,16,16,60],1): ws2.column_dimensions[get_column_letter(i)].width=w
wb.save(f"{OUT}/附件03_路线选择规则与约束.xlsx")

# ---------- 附件04 路线成本参数 ----------
wb = Workbook(); ws = wb.active; ws.title = "分档运价"
ws.append(["棉朵BloomBaby · 路线分档运价表（USD/件，2025圣诞季适用）"])
ws.append([])
ws.append(["路线编号","承运商/方式","轻小件(≤0.5kg)","中小件(0.5-2kg)","中大件(2-10kg)","大件(>10kg)","计价口径","旺季附加费"])
hdr(ws, ws.max_row)
carrier_of = {rid: ROUTES[rid]["carrier"] for rid in PRICE}
for rid, prices in PRICE.items():
    ws.append([rid, carrier_of[rid], prices["轻小件"], prices["中小件"], prices["中大件"],
               prices["大件"] if prices["大件"] is not None else "不适用","按件计费(DDP含清关)","双11/圣诞+15%时效附加已含于报价" if rid.startswith("RT-1") else "无"])
ws.append([])
ws.append(["FBA路线成本=头程均值+配送费×(1+旺季附加15%)，分档如下：","","","","",""])
ws.append(["重量段","FBA头程均值(USD)","FBA配送费(USD)","旺季附加率","FBA单件成本(USD)","说明"])
hdr(ws, ws.max_row)
for t in TIERS:
    cost = round(FBA_HEAD[t] + FBA_DEL[t]*(1+FBA_PEAK_SUR),2)
    ws.append([TIER_FULL[t], FBA_HEAD[t], FBA_DEL[t], "15%", cost, "头程=杭州仓至FBA均值；配送费含末端派送"])
ws.append([])
ws.append(["口径说明","直发路线价格为承运商2025-11报价（DDP全包清关价），双11/圣诞旺季时效附加费已含；本地仓路线为仓配末端派送成本；币种统一USD结算（墨西哥站实际以USD报价）；运费率约束见附件03 R-02。",""])
for i,w in enumerate([10,18,12,12,12,12,26,30],1): ws.column_dimensions[get_column_letter(i)].width=w
wb.save(f"{OUT}/附件04_路线成本参数.xlsx")

# ---------- 附件05 路线历史绩效与风险 ----------
wb = Workbook(); ws = wb.active; ws.title = "路线绩效"
ws.append(["棉朵BloomBaby · 路线历史绩效（2025-07~10实际运营，按件口径）"])
ws.append([])
ws.append(["路线编号","承运商/方式","时效达成率","破损率","丢件率","清关扣货事件(季)","时效达成率来源"])
hdr(ws, ws.max_row)
PERF = {
 "RT-01":("仓配末端","96.4%","0.3%","0.1%","0","仓配系统签收扫描"),
 "RT-02":("仓配末端","95.8%","0.4%","0.1%","0","仓配系统签收扫描"),
 "RT-03":("仓配末端","95.1%","0.4%","0.2%","1(英国VAT抽查)","仓配系统签收扫描"),
 "RT-04":("仓配末端","97.2%","0.2%","0.1%","0","仓配系统签收扫描"),
 "RT-05":("仓配末端","93.6%","0.5%","0.3%","0","仓配系统签收扫描"),
 "RT-10":("DHL Express","91.9%","0.6%","0.4%","2","承运商季度考核"),
 "RT-11":("FedEx","93.4%","0.5%","0.3%","1","承运商月度考核"),
 "RT-12":("云途物流","86.2%","0.7%","0.5%","3(IOSS申报抽查)","承运商月度考核"),
 "RT-13":("燕文物流","76.8%","1.1%","0.9%","4","承运商季度考核(降级)"),
 "RT-14":("DHL Express","92.6%","0.6%","0.4%","1","承运商季度考核"),
 "RT-15":("燕文物流","74.3%","1.2%","1.0%","3","承运商月度考核(降级)"),
 "RT-16":("FedEx","91.8%","0.6%","0.4%","1","承运商月度考核"),
 "RT-17":("DHL Express","92.9%","0.6%","0.4%","1","承运商季度考核"),
 "RT-FBA-US":("Amazon物流","97.8%","0.2%","0.1%","0","FBA配送时效(Seller Central)"),
 "RT-FBA-EU":("Amazon物流","97.5%","0.2%","0.1%","0","FBA配送时效(Seller Central)"),
}
for rid in ["RT-01","RT-02","RT-03","RT-04","RT-05","RT-FBA-US","RT-FBA-EU","RT-10","RT-11","RT-12","RT-13","RT-14","RT-15","RT-16","RT-17"]:
    p = PERF[rid]
    ws.append([rid, p[0], p[1], p[2], p[3], p[4], p[5]])
ws.append([])
ws.append(["口径说明","时效达成率=签收时效≤承诺时效的件数占比（2025-07~10实际运营，按件）；R-08稳定性得分直接采用时效达成率，<85%降权一档；清关扣货事件为季度发生次数及典型事由。",""])
ws2 = wb.create_sheet("风险事件")
ws2.append(["日期","路线","事件","影响","处置"])
hdr(ws2, ws2.max_row)
for r in [
 ["2025-09-12","RT-13 燕文EU经济线","德国海关因申报品名与实物不符扣货41件","清关延误+部分退运","改单证模板+目的国HS预归类复核"],
 ["2025-10-08","RT-15 燕文拉美线","墨西哥城清关高峰期查验积压，平均延误6天","时效达成率跌至71%","错峰出货+提前报关资料"],
 ["2025-10-20","RT-12 云途IOSS","IOSS税号申报错误致英国站包裹退运23件","退运成本+VAT申报异常","IOSS号校验前置+英国站改DDP专线"],
 ["2025-10-28","RT-11 FedEx美国线","双11预热运力紧张，美国中西部派送积压","时效达成率降至89%","提前锁舱+分仓发货"],
 ["2025-10-30","RT-14 DHL EU专线","欧洲港口拥堵致干线延误3天","时效达成率降至88%","改走铁路/空运备选产品"],
]: ws2.append(r)
for i,w in enumerate([10,14,12,10,10,24,30],1): ws.column_dimensions[get_column_letter(i)].width=w
for i,w in enumerate([12,40,50,30],1): ws2.column_dimensions[get_column_letter(i)].width=w
wb.save(f"{OUT}/附件05_路线历史绩效与风险.xlsx")

print("\nattachments saved")
