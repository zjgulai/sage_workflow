#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037410340310803 选择跨境履约路线：生成5份附件 + deliverable + stats.json
# 世界观：棉朵BloomBaby Q4大促（双11 11-08~11-21 + 黑五 11-28~12-02）备货期
# 基准日2025-11-01；SKU×目的国×渠道需求 → FBA在库/海外仓产能/直发溢出分配
# → 分币种成本×锚点汇率→CNY → 清关合规核验 → 异常预案
import json, os, sys
sys.path.insert(0, "/Users/pray/project/xpert/tmp")
import openpyxl
from openpyxl.utils import get_column_letter
from xlsx_common import style_header, autowidth, write_title, wrap_all

BASE = "/Users/pray/project/xpert/answers/7709037410340310803"
ATT = os.path.join(BASE, "attachments")
DEL = os.path.join(BASE, "deliverables")
TMP = os.path.join(BASE, "tmp")

# ============================================================
# 数据模型
# ============================================================
TIERS = ["轻小件", "中小件", "中大件", "大件"]
TIER_FULL = {"轻小件": "轻小件(≤0.5kg)", "中小件": "中小件(0.5-2kg)",
             "中大件": "中大件(2-10kg)", "大件": "大件(>10kg)"}
STD_TIERS = {"轻小件", "中小件"}   # →渠道标准件承诺
FR_TIERS = {"中大件", "大件"}      # →渠道大件承诺
TIER_ORDER = {t: i for i, t in enumerate(TIERS)}

# ---- SKU参数 ----
SKU = {
 "BB-1000": dict(name="婴儿车BB-1000", cat="童车", w=12.5, tier="大件", elec=False),
 "CS-200":  dict(name="汽车安全座椅CS-200", cat="安全座椅", w=7.2, tier="中大件", elec=False),
 "NB-DB01": dict(name="纸尿裤NB-DB01（日用大包装）", cat="耗材", w=5.8, tier="中大件", elec=False),
 "FW-80":   dict(name="婴儿湿巾FW-80", cat="耗材", w=0.25, tier="轻小件", elec=False),
 "FM-02":   dict(name="辅食机FM-02（锂电）", cat="电器类", w=1.6, tier="中小件", elec=True),
 "SC-250":  dict(name="吸管杯SC-250", cat="喂养", w=0.3, tier="轻小件", elec=False),
 "BS-300":  dict(name="二类婴儿洗发沐浴BS-300", cat="洗护", w=0.35, tier="轻小件", elec=False),
 "BF-150":  dict(name="防胀气奶瓶BF-150", cat="喂养", w=0.45, tier="轻小件", elec=False),
 "TK-100":  dict(name="早教积木TK-100", cat="玩具", w=0.8, tier="中小件", elec=False),
}

# ---- 备货需求：sku, 目的国, 渠道, 件数, FBA在库可发(仅Amazon), 销售币种 ----
# 渠道承诺(标准/大件, 自然日): Amazon 7/12, TikTok 10/14, 独立站 12/14, ML 8/8
CH = {
 "Amazon US":            dict(promise=(7,12), ccy="USD", pri=1, wh="RT-W-US",  fba="RT-FBA-US"),
 "TikTok Shop US":       dict(promise=(10,14), ccy="USD", pri=2, wh="RT-W-US",  fba=None),
 "独立站(Shopify US)":   dict(promise=(12,14), ccy="USD", pri=3, wh="RT-W-US",  fba=None),
 "Amazon DE":            dict(promise=(7,12), ccy="EUR", pri=1, wh="RT-W-EU",  fba="RT-FBA-EU"),
 "Amazon UK":            dict(promise=(7,12), ccy="GBP", pri=1, wh="RT-W-EU",  fba="RT-FBA-EU"),
 "独立站(Shopify EU)":   dict(promise=(12,14), ccy="EUR", pri=3, wh="RT-W-EU",  fba=None),
 "Mercado Libre MX":     dict(promise=(8,8),  ccy="MXN", pri=1, wh="RT-W-MX",  fba=None),
}
# 需求行: (sku, country, channel, units, fba_cover)
DEMAND = [
 # ---- Amazon US ----
 ("BB-1000","US","Amazon US",300,180), ("CS-200","US","Amazon US",420,300),
 ("NB-DB01","US","Amazon US",900,700), ("FW-80","US","Amazon US",700,600),
 ("FM-02","US","Amazon US",280,200),   ("SC-250","US","Amazon US",420,350),
 ("BS-300","US","Amazon US",560,450),
 # ---- 独立站 US ----
 ("BB-1000","US","独立站(Shopify US)",150,0), ("NB-DB01","US","独立站(Shopify US)",450,0),
 ("BS-300","US","独立站(Shopify US)",220,0), ("BF-150","US","独立站(Shopify US)",300,0),
 ("SC-250","US","独立站(Shopify US)",200,0),
 # ---- TikTok Shop US ----
 ("BF-150","US","TikTok Shop US",180,0), ("FW-80","US","TikTok Shop US",300,0),
 ("CS-200","US","TikTok Shop US",240,0),
 # ---- Amazon DE ----
 ("BB-1000","DE","Amazon DE",200,120), ("CS-200","DE","Amazon DE",260,200),
 ("NB-DB01","DE","Amazon DE",480,400), ("FM-02","DE","Amazon DE",160,120),
 ("TK-100","DE","Amazon DE",220,180),  ("BS-300","DE","Amazon DE",240,190),
 ("SC-250","DE","Amazon DE",300,240),
 # ---- Amazon UK ----
 ("BB-1000","UK","Amazon UK",170,100), ("CS-200","UK","Amazon UK",230,180),
 ("NB-DB01","UK","Amazon UK",420,350), ("FW-80","UK","Amazon UK",300,250),
 ("BS-300","UK","Amazon UK",260,200),  ("TK-100","UK","Amazon UK",180,140),
 # ---- 独立站 Shopify EU ----
 ("NB-DB01","DE","独立站(Shopify EU)",260,0), ("BB-1000","DE","独立站(Shopify EU)",80,0),
 ("FW-80","UK","独立站(Shopify EU)",160,0),  ("SC-250","DE","独立站(Shopify EU)",220,0),
 # ---- Mercado Libre MX ----
 ("NB-DB01","MX","Mercado Libre MX",520,0), ("FW-80","MX","Mercado Libre MX",400,0),
 ("SC-250","MX","Mercado Libre MX",240,0),  ("BS-300","MX","Mercado Libre MX",300,0),
 ("TK-100","MX","Mercado Libre MX",160,0),
]

# ---- 候选履约路线 ----
# rid: name, origin, region(set), carrier, clearance, max_w, cap(月产能), elec_ok, transit{tier}, ccy, note
ROUTES = {
 "RT-W-US": dict(name="美西海外仓+末端派送", origin="美西仓(WH-US)", region={"US"}, carrier="仓配末端网络",
   clearance="本地履约", max_w=30, cap=1400, elec=True,
   transit={"轻小件":4,"中小件":5,"中大件":6,"大件":7}, ccy="USD",
   note="Amazon US MFN/TikTok/独立站主路线；月产能1,400件"),
 "RT-W-EU": dict(name="欧洲海外仓(德国)+末端派送", origin="欧洲仓(WH-EU)", region={"DE","UK"}, carrier="仓配末端网络",
   clearance="本地履约", max_w=30, cap=1400, elec=True,
   transit={"轻小件":3,"中小件":4,"中大件":5,"大件":6}, ccy="EUR",
   note="Amazon DE/UK MFN+Shopify EU主路线；覆盖德英末端；月产能1,400件"),
 "RT-W-MX": dict(name="墨西哥海外仓+末端派送", origin="墨西哥仓(WH-MX)", region={"MX"}, carrier="仓配末端网络",
   clearance="本地履约", max_w=30, cap=1500, elec=True,
   transit={"轻小件":2,"中小件":3,"中大件":4,"大件":5}, ccy="MXN",
   note="Mercado Libre主路线；覆盖墨西哥城都会区及主要城市(覆盖约94%人口)；月产能1,500件"),
 "RT-FBA-US": dict(name="FBA美国仓(FBM对照)", origin="FBA美西", region={"US"}, carrier="Amazon物流",
   clearance="FBA清关+末端", max_w=30, cap=None, elec=True,
   transit={"轻小件":2,"中小件":2,"中大件":3,"大件":4}, ccy="USD",
   note="仅Amazon US；Prime时效；以附件01 FBA在库可发件数为上限"),
 "RT-FBA-EU": dict(name="FBA欧洲仓(Pan-EU,含UK)", origin="FBA欧洲", region={"DE","UK"}, carrier="Amazon物流",
   clearance="FBA清关+末端", max_w=30, cap=None, elec=True,
   transit={"轻小件":2,"中小件":2,"中大件":3,"大件":4}, ccy="USD",
   note="仅Amazon DE/UK；以附件01 FBA在库可发件数为上限"),
 "RT-D-US1": dict(name="杭州直发→美国DHL Express", origin="杭州仓", region={"US"}, carrier="DHL Express",
   clearance="DDP全包清关", max_w=70, cap=3000, elec=True,
   transit={"轻小件":5,"中小件":6,"中大件":7,"大件":8}, ccy="USD",
   note="独立站溢出首选(成本优先)；备选RT-D-US2"),
 "RT-D-US2": dict(name="杭州直发→美国FedEx国际", origin="杭州仓", region={"US"}, carrier="FedEx",
   clearance="DDP全包清关", max_w=70, cap=3000, elec=True,
   transit={"轻小件":4,"中小件":5,"中大件":6,"大件":7}, ccy="USD",
   note="TikTok溢出首选(时效优先)；Amazon MFN溢出指定路线"),
 "RT-D-EU1": dict(name="杭州直发→欧盟DHL专线", origin="杭州仓", region={"DE","FR","IT","ES"}, carrier="DHL Express",
   clearance="DDP/IOSS全包清关", max_w=70, cap=2000, elec=True,
   transit={"轻小件":7,"中小件":8,"中大件":9,"大件":10}, ccy="EUR",
   note="欧盟溢出；申报货值>150EUR件须走DDP(不适用IOSS)"),
 "RT-D-EU2": dict(name="杭州直发→欧盟燕文经济专线", origin="杭州仓", region={"DE","FR","IT","ES"}, carrier="燕文物流",
   clearance="DDU关税后付", max_w=70, cap=4000, elec=False,
   transit={"轻小件":12,"中小件":14,"中大件":16,"大件":18}, ccy="EUR",
   note="时效不满足双11承诺+B2C禁DDU到付+UN38.3缺失，仅清库/非紧急参考"),
 "RT-D-UK1": dict(name="杭州直发→英国DHL专线", origin="杭州仓", region={"UK"}, carrier="DHL Express",
   clearance="DDP含VAT全包", max_w=70, cap=1000, elec=True,
   transit={"轻小件":6,"中小件":7,"中大件":8,"大件":9}, ccy="EUR",
   note="英国溢出；英国站一律DDP含VAT"),
 "RT-D-MX1": dict(name="杭州直发→墨西哥FedEx拉美", origin="杭州仓", region={"MX"}, carrier="FedEx",
   clearance="DDP全包清关", max_w=70, cap=1500, elec=True,
   transit={"轻小件":12,"中小件":14,"中大件":16,"大件":18}, ccy="USD",
   note="ML溢出首选但12天起>8天承诺→仅协商放宽/例外估算用"),
 "RT-D-MX2": dict(name="杭州直发→墨西哥燕文拉美专线", origin="杭州仓", region={"MX"}, carrier="燕文物流",
   clearance="DDU关税后付", max_w=70, cap=2500, elec=False,
   transit={"轻小件":16,"中小件":18,"中大件":20,"大件":23}, ccy="MXN",
   note="时效远不满足+B2C禁DDU+UN38.3缺失，不可用于本期零售件"),
}
WH_OF = {"RT-W-US":"US","RT-W-EU":"EU","RT-W-MX":"MX"}
WH_CAP = {"RT-W-US":1400, "RT-W-EU":1400, "RT-W-MX":1500}

# ---- 分档运价(路线结算币种/件) 附件03 ----
PRICE = {
 "RT-D-US1": {"轻小件":18.0,"中小件":24.0,"中大件":38.0,"大件":55.0},
 "RT-D-US2": {"轻小件":19.0,"中小件":25.0,"中大件":40.0,"大件":58.0},
 "RT-D-EU1": {"轻小件":20.0,"中小件":26.0,"中大件":42.0,"大件":60.0},
 "RT-D-EU2": {"轻小件":9.0,"中小件":11.0,"中大件":16.0,"大件":24.0},
 "RT-D-UK1": {"轻小件":19.0,"中小件":25.0,"中大件":41.0,"大件":59.0},
 "RT-D-MX1": {"轻小件":22.0,"中小件":28.0,"中大件":40.0,"大件":55.0},
 "RT-D-MX2": {"轻小件":380.0,"中小件":460.0,"中大件":680.0,"大件":980.0},
 "RT-W-US":  {"轻小件":4.5,"中小件":6.0,"中大件":9.5,"大件":14.0},
 "RT-W-EU":  {"轻小件":4.0,"中小件":5.5,"中大件":8.8,"大件":12.8},
 "RT-W-MX":  {"轻小件":95.0,"中小件":125.0,"中大件":210.0,"大件":320.0},
}
# FBA成本参数(USD/件): 单件成本=头程均值+配送费×(1+旺季附加15%)
FBA_HEAD = {"轻小件":0.8,"中小件":2.6,"中大件":7.0,"大件":12.5}
FBA_DEL  = {"轻小件":3.0,"中小件":4.2,"中大件":7.5,"大件":14.5}
FBA_SUR  = 0.15
FBA_COST = {t: round(FBA_HEAD[t] + FBA_DEL[t]*(1+FBA_SUR), 2) for t in TIERS}
# {轻小件:4.25, 中小件:7.43, 中大件:15.63, 大件:29.18}

FX = {"USD":7.10, "EUR":7.80, "MXN":0.41}     # 2025-10均值锚点
OP_FEE_CNY = 8.0                              # 杭州仓操作费¥/件(仅杭州直发路线)
# 成本参照上限(RS-02, CNY/件, 不含关税)
COST_CAP = {"轻小件":160, "中小件":220, "中大件":340, "大件":520}
BUFFER = {"wh":1, "fba":0, "cn":2}            # 海外仓1天/FBA 0天/杭州直发2天

# ---- 溢出路线决策（渠道×目的国 → [首选,备选]）----
OVF_ROUTE = {
 ("Amazon US","US"):        ["RT-D-US2","RT-D-US1"],
 ("TikTok Shop US","US"):   ["RT-D-US2","RT-D-US1"],
 ("独立站(Shopify US)","US"):["RT-D-US1","RT-D-US2"],
 ("Amazon DE","DE"):        ["RT-D-EU1","RT-D-EU2"],
 ("Amazon DE","UK"):        ["RT-D-UK1","RT-D-EU1"],   # 兜底,EU线不覆盖UK实际不可用
 ("Amazon UK","UK"):        ["RT-D-UK1","RT-D-EU1"],
 ("独立站(Shopify EU)","DE"):["RT-D-EU1","RT-D-EU2"],
 ("独立站(Shopify EU)","UK"):["RT-D-UK1","RT-D-EU1"],
 ("Mercado Libre MX","MX"): ["RT-D-MX1","RT-D-MX2"],
}
# FBA归属: Amazon US→RT-FBA-US; Amazon DE/UK→RT-FBA-EU (CH[fba]已给)

def promise_limit(channel, tier):
    std, fr = CH[channel]["promise"]
    return fr if tier in FR_TIERS else std

def transit_ok(rid, channel, tier):
    r = ROUTES[rid]; t = r["transit"][tier]
    buf = BUFFER["cn"] if r["origin"]=="杭州仓" else (BUFFER["fba"] if rid.startswith("RT-FBA") else BUFFER["wh"])
    return t + buf <= promise_limit(channel, tier), t + buf, promise_limit(channel, tier)

def route_feasible(rid, sku, country, channel, tier):
    """硬约束: 区域覆盖+电器类资质+时效+清关模式(B2C)"""
    r = ROUTES[rid]
    if country not in r["region"]: return False, "区域不覆盖"
    if SKU[sku]["elec"] and not r["elec"]: return False, "UN38.3资质缺失-电器类禁走"
    ok, tot, lim = transit_ok(rid, channel, tier)
    if not ok: return False, f"时效{tot}天>上限{lim}天"
    # B2C清关模式(仅跨境直发路线适用; 海外仓/FBA为目的国本地履约天然合规)
    if r["origin"] != "杭州仓": return True, "通过"
    clr = r["clearance"]
    if country=="UK" and "DDP" not in clr: return False, "英国站须DDP含VAT"
    if country=="MX" and "DDP" not in clr: return False, "墨西哥B2C须DDP"
    if country in ("DE","FR","IT","ES") and clr.startswith("DDU"): return False, "欧盟B2C禁DDU到付"
    return True, "通过"

# ============================================================
# 分配执行
# ============================================================
# alloc行: dict(sku,country,channel,qty,route,kind,tier,transit_days,promise,limit,cost_ccy,cost_foreign,op_fee,cny_unit,cny_total,note)
alloc = []
issues = []

# 1) FBA分配（Amazon渠道，cover上限内）
for sku, country, channel, units, cover in DEMAND:
    if not channel.startswith("Amazon"): continue
    fqty = min(cover, units)
    if fqty <= 0: continue
    rid = CH[channel]["fba"]; tier = SKU[sku]["tier"]
    ok, why = route_feasible(rid, sku, country, channel, tier)
    assert ok, f"FBA不可行 {sku}/{channel}: {why}"
    t = ROUTES[rid]["transit"][tier]
    alloc.append(dict(sku=sku,country=country,channel=channel,qty=fqty,route=rid,kind="FBA",
        tier=tier,transit=t,promise=promise_limit(channel,tier),limit=promise_limit(channel,tier),
        ccy="USD",foreign=FBA_COST[tier],op_fee=0.0,note="FBA在库可发件数内履约"))

# 2) WH需求汇总（每行 remainder = units - fba）
rem = {}   # (sku,country,channel) -> remainder units
for sku, country, channel, units, cover in DEMAND:
    fq = min(cover, units) if channel.startswith("Amazon") else 0
    if units - fq > 0:
        rem[(sku,country,channel)] = units - fq

# WH分组: US组/ EU组/ MX组；组内按渠道优先级+轻→重+SKU升序溢出
WH_GROUP = {"RT-W-US":["Amazon US","TikTok Shop US","独立站(Shopify US)"],
            "RT-W-EU":["Amazon DE","Amazon UK","独立站(Shopify EU)"],
            "RT-W-MX":["Mercado Libre MX"]}

wh_alloc = {}   # (sku,country,channel) -> (in_wh, ovf)
for rid, chs in WH_GROUP.items():
    cap = WH_CAP[rid]
    # 组内渠道需求
    chan_need = {}
    for (sku,country,channel),u in rem.items():
        if CH[channel]["wh"]==rid:
            chan_need[channel] = chan_need.get(channel,0)+u
    # 按优先级占用
    rem_cap = cap
    for ch in sorted(chs, key=lambda c: CH[c]["pri"]):
        need = chan_need.get(ch,0)
        give = min(need, rem_cap); rem_cap -= give
        ovf_total = need - give
        # 该渠道各需求行按 (tier_order, sku) 轻→重+SKU升序取溢出
        lines = [(sku,country,channel,u) for (sku,country,channel),u in rem.items()
                 if channel==ch and CH[channel]["wh"]==rid]
        lines.sort(key=lambda x:(TIER_ORDER[SKU[x[0]]["tier"]], x[0], x[1]))
        ovf_left = ovf_total; in_wh = {}
        for sku,country,channel,u in lines:
            take = min(u, ovf_left); ovf_left -= take
            in_wh[(sku,country,channel)] = (u-take, take)
        assert ovf_left==0 or need<=give
        for (sku,country,channel),(iw,ov) in in_wh.items():
            wh_alloc[(sku,country,channel)] = (iw,ov)
    print(f"{rid}: cap={cap} 需求={sum(chan_need.values())} 分配={cap-rem_cap} 溢出={sum(chan_need.values())-(cap-rem_cap)}")
    for ch in chs:
        n=chan_need.get(ch,0); print(f"   {ch}: 需求{n}")

# 3) WH在仓件 + 溢出件分配
for (sku,country,channel),(iw,ov) in wh_alloc.items():
    tier = SKU[sku]["tier"]; rid = CH[channel]["wh"]
    if iw>0:
        ok, why = route_feasible(rid, sku, country, channel, tier)
        assert ok, f"WH不可行 {sku}/{channel}: {why}"
        t = ROUTES[rid]["transit"][tier]
        alloc.append(dict(sku=sku,country=country,channel=channel,qty=iw,route=rid,kind="WH",
            tier=tier,transit=t,promise=promise_limit(channel,tier),limit=promise_limit(channel,tier),
            ccy=ROUTES[rid]["ccy"],foreign=PRICE[rid][tier],op_fee=0.0,note="海外仓末端履约"))
    if ov>0:
        # 溢出路线: 按OVF_ROUTE顺序找首条满足全部硬约束者
        cands = OVF_ROUTE.get((channel,country), [])
        chosen=None; faillog=[]
        for cand in cands:
            ok, why = route_feasible(cand, sku, country, channel, tier)
            if ok: chosen=cand; break
            faillog.append(f"{cand}:{why}")
        if chosen is None:
            # 例外: 以首选路线时效最优者估算成本
            est = cands[0] if cands else None
            issues.append(dict(sku=sku,country=country,channel=channel,qty=ov,tier=tier,
                est_route=est, fail="; ".join(faillog) or "无候选路线"))
            alloc.append(dict(sku=sku,country=country,channel=channel,qty=ov,route="EXCEPTION",
                kind="EXC",tier=tier,transit=None,promise=promise_limit(channel,tier),limit=promise_limit(channel,tier)-BUFFER["cn"],
                ccy=ROUTES[est]["ccy"] if est else None, foreign=PRICE[est][tier] if est else None,
                op_fee=OP_FEE_CNY if est and ROUTES[est]["origin"]=="杭州仓" else 0.0,
                note=f"无满足约束路线→例外; 估算口径={est}"))
            continue
        t = ROUTES[chosen]["transit"][tier]; buf=BUFFER["cn"]
        alloc.append(dict(sku=sku,country=country,channel=channel,qty=ov,route=chosen,kind="OVF",
            tier=tier,transit=t,promise=promise_limit(channel,tier),limit=promise_limit(channel,tier),
            ccy=ROUTES[chosen]["ccy"],foreign=PRICE[chosen][tier],op_fee=OP_FEE_CNY,
            note=f"溢出直发; 时效{t}+{buf}={t+buf}天≤上限{promise_limit(channel,tier)}"))

# 兜底: 确认所有rem都有分配
covered = sum(a["qty"] for a in alloc)
total_units = sum(u for _,_,_,u,_ in DEMAND)
assert covered == total_units, f"分配不闭合 {covered} vs {total_units}"

# ============================================================
# 成本汇总（→CNY）
def cny_of(a):
    if a["route"]=="EXCEPTION":
        return a["foreign"]*FX[a["ccy"]] + a["op_fee"]
    if a["route"].startswith("RT-FBA"):
        return a["foreign"]*FX["USD"]
    return a["foreign"]*FX[a["ccy"]] + a["op_fee"]

for a in alloc:
    a["cny_unit"] = round(cny_of(a),2)
    a["cny_total"] = round(a["cny_unit"]*a["qty"],2)

total_cny = round(sum(a["cny_total"] for a in alloc),2)
# 分国别/分方式汇总
def agg(keyfn):
    d={}
    for a in alloc:
        k=keyfn(a); d[k]=d.get(k,0)+a["cny_total"]
    return {k:round(v,2) for k,v in d.items()}
by_country = agg(lambda a:a["country"]); by_kind = agg(lambda a:a["kind"])
by_route = agg(lambda a:a["route"])
qty_by = {}
for a in alloc: qty_by[a["route"]]=qty_by.get(a["route"],0)+a["qty"]

stats = dict(
 total_units=total_units, total_cny=total_cny, avg_cny=round(total_cny/total_units,2),
 fba_units=sum(a["qty"] for a in alloc if a["kind"]=="FBA"),
 wh_units=sum(a["qty"] for a in alloc if a["kind"]=="WH"),
 ovf_units=sum(a["qty"] for a in alloc if a["kind"]=="OVF"),
 exc_units=sum(a["qty"] for a in alloc if a["kind"]=="EXC"),
 by_country=by_country, by_kind=by_kind, by_route=by_route, qty_by_route=qty_by,
 issues=issues,
 fba_cost={t:FBA_COST[t] for t in TIERS},
)
# 百分比口径
stats["pct_fba"]=f"{stats['fba_units']}/{total_units}={stats['fba_units']/total_units*100:.1f}%"
stats["pct_wh"]=f"{stats['wh_units']}/{total_units}={stats['wh_units']/total_units*100:.1f}%"
stats["pct_ovf"]=f"{stats['ovf_units']}/{total_units}={stats['ovf_units']/total_units*100:.1f}%"
stats["pct_exc"]=f"{stats['exc_units']}/{total_units}={stats['exc_units']/total_units*100:.1f}%"
json.dump(stats,open(os.path.join(TMP,"stats.json"),"w"),ensure_ascii=False,indent=1,default=str)
print(json.dumps({k:v for k,v in stats.items() if k!="issues"},ensure_ascii=False,indent=1))
print("ISSUES:",json.dumps(issues,ensure_ascii=False,indent=1))
json.dump(alloc,open(os.path.join(TMP,"alloc.json"),"w"),ensure_ascii=False,indent=1,default=str)

# ============================================================
# 附件01 跨境备货需求与SKU参数
# ============================================================
wb=openpyxl.Workbook(); ws=wb.active; ws.title="SKU参数"
write_title(ws,"棉朵BloomBaby · Q4大促备货SKU参数表（2025-11-01）",8)
ws.append(["SKU编码","品名","类目","单件重量(kg)","重量段","电器类(锂电)","申报货值EUR","IOSS适用判定","备注"])
style_header(ws,2,9)
DECL_EUR = {"BB-1000":189.0,"CS-200":139.0,"NB-DB01":28.9,"FW-80":6.8,"FM-02":59.0,
            "SC-250":12.5,"BS-300":9.9,"BF-150":8.5,"TK-100":24.0}
for code,s in SKU.items():
    ioss = "否(>150EUR须DDP)" if (DECL_EUR[code]>150) else "是(≤150EUR可IOSS/DDP)"
    ws.append([code,s["name"],s["cat"],s["w"],s["tier"],"是" if s["elec"] else "否",
               DECL_EUR[code],ioss,"锂电池UN38.3适用" if s["elec"] else "—"])
autowidth(ws,[10,26,10,10,10,10,12,22,20]); wrap_all(ws,3)
ws2=wb.create_sheet("备货需求明细")
write_title(ws2,"棉朵BloomBaby · 双11+黑五备货需求明细（2025-11-08~12-07销售期，件）",11)
ws2.append(["需求行","SKU编码","品名","重量段","目的国","渠道","备货件数","FBA在库可发件数",
            "销售币种","渠道送达承诺(标准/大件·自然日)","备注"])
style_header(ws2,2,11)
COUNTRY_CN = {"US":"美国","DE":"德国","UK":"英国","MX":"墨西哥"}
for i,(sku,country,channel,units,cover) in enumerate(DEMAND,1):
    ch=CH[channel]
    note = "Amazon渠道FBA在库可发上限" if channel.startswith("Amazon") else "非Amazon渠道"
    ws2.append([i,sku,SKU[sku]["name"],SKU[sku]["tier"],COUNTRY_CN[country],channel,units,
                cover if channel.startswith("Amazon") else "—",ch["ccy"],
                f"{ch['promise'][0]}/{ch['promise'][1]}",note])
ws2.append([])
tot_by_country={}
for _,c,_,u,_ in DEMAND: tot_by_country[c]=tot_by_country.get(c,0)+u
tot_by_ch={}
for _,_,ch,u,_ in DEMAND: tot_by_ch[ch]=tot_by_ch.get(ch,0)+u
ws2.append(["合计","","","","","",total_units,"","","",""])
ws2.append([])
for c in ("US","DE","UK","MX"):
    ws2.append([f"分国别合计-{COUNTRY_CN[c]}","","","","",c,"",tot_by_country[c],"","","",""])
for ch in CH:
    ws2.append([f"分渠道合计-{ch}","","","","","",tot_by_ch[ch],"","","","",""])
autowidth(ws2,[8,10,26,10,8,20,10,14,10,24,26]); wrap_all(ws2,3)
ws3=wb.create_sheet("口径说明")
ws3.append(["说明项","内容"]); style_header(ws3,1,2)
for a,b in [
 ("需求口径","备货件数=双11(11-08~11-21)+黑五(11-28~12-02)两促销售期合计预测件数，按SKU×目的国×渠道拆分；预测基准=渠道订单流水近90天均值×Q4大促系数2.1，已扣除退货逆向件",
 ),
 ("FBA口径","FBA在库可发件数=截至2025-11-01 FBA仓可用库存中计划投向本期销售的件数，为FBA履约上限；超出部分须走本地仓/直发",
 ),
 ("重量段口径","轻小≤0.5kg/中小0.5-2kg/中大2-10kg/大件>10kg，按SKU单件重量映射；一单一件口径",
 ),
 ("渠道承诺","自下单起自然日：Amazon标准7/大件12、TikTok标准10/大件14、独立站标准12/大件14、Mercado Libre 8/8；重量段映射：轻小/中小→标准件承诺，中大/大件→大件件承诺；权威定义见附件04 RS-01",
 ),
 ("申报货值","单件申报货值EUR=出厂价×1.3预估，用于欧盟IOSS适用判定(≤150EUR)；非成本测算参数",
 ),
]: ws3.append([a,b])
autowidth(ws3,[14,120]); wrap_all(ws3,2)
wb.save(os.path.join(ATT,"附件01_跨境备货需求与SKU参数.xlsx")); print("att01")

# ============================================================
# 附件02 候选履约路线与资源清单
# ============================================================
wb=openpyxl.Workbook(); ws=wb.active; ws.title="候选路线库"
write_title(ws,"棉朵BloomBaby · 候选履约路线库（Q4大促评估，基准日2025-11-01）",15)
ws.append(["路线编号","路线名称","起运节点","目的区域","承运商/履约方式","清关模式","单件重量上限(kg)",
           "月产能(件)","电器类资质","时效-轻小件(天)","时效-中小件(天)","时效-中大件(天)","时效-大件(天)","结算币种","备注"])
style_header(ws,2,15)
for rid in ["RT-W-US","RT-W-EU","RT-W-MX","RT-FBA-US","RT-FBA-EU","RT-D-US1","RT-D-US2","RT-D-EU1","RT-D-EU2","RT-D-UK1","RT-D-MX1","RT-D-MX2"]:
    r=ROUTES[rid]; tr=r["transit"]
    ws.append([rid,r["name"],r["origin"],"/".join(sorted(r["region"])),r["carrier"],r["clearance"],
               r["max_w"],r["cap"] if r["cap"] else "以FBA在库可发为准",
               "UN38.3+MSDS已备案" if rid.startswith("RT-D") and r["elec"] else ("适用(海运头程/本地末端)" if r["elec"] else "UN38.3缺失-电器类禁走"),
               tr["轻小件"],tr["中小件"],tr["中大件"],tr["大件"],r["ccy"],r["note"]])
autowidth(ws,[10,26,12,14,14,18,10,14,20,10,10,10,10,8,36]); wrap_all(ws,3)
ws2=wb.create_sheet("口径说明")
ws2.append(["说明项","内容"]); style_header(ws2,1,2)
for a,b in [
 ("时效口径","时效=承运商揽收/仓发货至签收的承诺自然日数（按重量段）；履约节点缓冲与渠道承诺核验规则见附件04 RS-01",
 ),
 ("产能口径","月产能=单路线月度最大可承接件数（双11+黑五销售期口径）；FBA路线无独立月产能，以附件01各行FBA在库可发件数为上限",
 ),
 ("电器类资质","电器类=含锂电池SKU（本期仅FM-02辅食机）；UN38.3测试报告+MSDS备案状态依据2025-11-01资质核验：燕文物流两线UN38.3缺失不得承接电器类，DHL/FedEx/云途及FBA/海外仓路线资质有效",
 ),
 ("清关模式","DDP=Delivered Duty Paid关税预估含在报价内；DDU=关税后付（本任务B2C渠道禁用）；IOSS=欧盟进口一站式申报(≤150EUR)；FBA=亚马逊清关+末端一体",
 ),
 ("区域覆盖","RT-W-EU欧洲仓覆盖DE/UK末端；RT-W-MX覆盖墨西哥城都会区及主要城市(约94%人口)，偏远地区件数未纳入本期需求",
 ),
]: ws2.append([a,b])
autowidth(ws2,[14,120]); wrap_all(ws2,2)
wb.save(os.path.join(ATT,"附件02_候选履约路线与资源清单.xlsx")); print("att02")

# ============================================================
# 附件03 物流成本与汇率参数表
# ============================================================
wb=openpyxl.Workbook(); ws=wb.active; ws.title="分档运价"
write_title(ws,"棉朵BloomBaby · 路线分档运价表（路线结算币种/件，Q4大促适用）",7)
ws.append(["路线编号","承运商/方式","结算币种","轻小件(≤0.5kg)","中小件(0.5-2kg)","中大件(2-10kg)","大件(>10kg)"])
style_header(ws,2,7)
for rid,prices in PRICE.items():
    r=ROUTES[rid]
    ws.append([rid,r["carrier"],r["ccy"],prices["轻小件"],prices["中小件"],prices["中大件"],
               prices["大件"] if prices["大件"] is not None else "不适用"])
ws.append([])
ws.append(["FBA路线单件成本=头程均值+配送费×(1+旺季附加15%)，分档如下：","","","","","",""])
ws.append(["重量段","FBA头程均值(USD)","FBA配送费(USD)","旺季附加率","FBA单件成本(USD)","","计算式"])
style_header(ws,ws.max_row,7)
for t in TIERS:
    ws.append([TIER_FULL[t],FBA_HEAD[t],FBA_DEL[t],"15%",FBA_COST[t],"",f"{FBA_HEAD[t]}+{FBA_DEL[t]}×1.15"])
ws.append([])
ws.append(["口径说明","直发路线价格=承运商2025-11报价（DDP价含清关与目的国关税预估；燕文DDU价不含关税且本任务B2C禁用）；海外仓路线=头程均值+海外仓入库/仓储/拣货+末端派送全包价；FBA=头程均值+配送费×1.15；币种为各路线结算币种，统一换算人民币见下表。","","","","",""])
autowidth(ws,[10,18,10,14,14,14,14,30]); wrap_all(ws,3)
ws2=wb.create_sheet("汇率与费用口径")
write_title(ws2,"棉朵BloomBaby · 汇率与费用参数（2025-10均值锚点）",3)
ws2.append(["参数","数值","口径/来源"]); style_header(ws2,1,3)
for a,b,c in [
 ("USD/CNY","7.10","2025-10月均值锚点"),
 ("EUR/CNY","7.80","2025-10月均值锚点"),
 ("MXN/CNY","0.41","2025-10月均值锚点"),
 ("杭州仓操作费","8.00 CNY/件","仅杭州直发路线(RT-D-*)收取：揽收+出口操作+干线衔接；海外仓/FBA路线价格已含头程与仓内操作不另计"),
 ("旺季附加费率","15%","双11/黑五期间FBA配送费附加；直发路线报价已含旺季时效附加"),
 ("成本参照上限","轻小160/中小220/中大340/大件520 CNY/件","RS-02成本参照约束：单件履约成本(不含关税)不得超分档上限"),
 ("换算口径","人民币成本=分档单价×对应币种汇率+杭州仓操作费(如适用)","汇率仅三种：USD/EUR/MXN；英国站以EUR计价(承运商欧元报价)，销售币种GBP不参与成本换算"),
]: ws2.append([a,b,c])
autowidth(ws2,[16,40,80]); wrap_all(ws2,2)
wb.save(os.path.join(ATT,"附件03_物流成本与汇率参数表.xlsx")); print("att03")

# ============================================================
# 附件04 清关合规规则与SKU国别矩阵
# ============================================================
wb=openpyxl.Workbook(); ws=wb.active; ws.title="选择与合规规则"
write_title(ws,"棉朵BloomBaby · 跨境履约路线选择与清关合规规则（Q4大促适用）",3)
ws.append(["规则编号","规则类别","规则内容"]); style_header(ws,2,3)
RULES = [
 ("RS-01","时效可行性","路线承诺时效(附件01按重量段)+履约节点缓冲 ≤ 渠道送达承诺上限；缓冲：海外仓发货=1天(拣货+末端衔接)，杭州直发=2天(揽收+出口申报+干线衔接)，FBA=0天(FBA配送承诺即签收时效)；渠道承诺(自下单起自然日)：Amazon标准7/大件12、TikTok标准10/大件14、独立站标准12/大件14、Mercado Libre 8/8；重量段映射：轻小/中小→标准件承诺，中大/大件→大件件承诺；超上限路线不得入选"),
 ("RS-02","成本参照","单件履约成本(不含关税，人民币口径=分档单价×汇率+杭州仓操作费)≤分档绝对上限：轻小160/中小220/中大340/大件520 CNY/件；超限路线不得作为主路线，仅作书面说明的备选"),
 ("RS-03","渠道适用","FBA路线仅限Amazon渠道且以附件01 FBA在库可发件数为上限；Mercado Libre MX仅RT-W-MX可满足8天承诺(直发最短12天+缓冲2天=14天>上限6天)；非Amazon渠道不得走FBA"),
 ("RS-04","电器类资质","含FM-02等锂电池SKU的件数，仅可承接附件02标注UN38.3+MSDS有效的承运商/履约方式；燕文两线UN38.3缺失不得承接"),
 ("RS-05","产能分配","海外仓月产能：美西1,400件/欧洲1,400件/墨西哥1,500件(见附件02)；WH-US组内渠道优先级Amazon MFN>TikTok Shop>独立站，WH-EU组内Amazon MFN>独立站，MX组仅Mercado Libre；产能不足时按渠道优先级高→低依次占用，同渠道产能不足按重量段轻→重顺序溢出，同段内按SKU编码升序；溢出件按附件04路由决策表指定路线"),
 ("RS-06","清关合规","执行CR-01~CR-05：HS归类一致/清关模式(B2C)/电器类资质/目的国认证/异常阈值；任一不满足即该路线对该SKU×国别组合不可用"),
 ("RS-07","例外处理","无满足RS-01~RS-06的路线时，列入例外清单并给出处置建议：①协商渠道放宽承诺至可满足时效的最近路线；②海运/空运提前补仓；③替代履约节点；例外件成本按最接近可行路线估算并标注"),
 ("CR-01","HS归类","每SKU×目的国须有HS编码与MFN关税率(见合规矩阵)；报关品名与实物一致，品名不符致扣货按清关异常处理"),
 ("CR-02","清关模式","欧盟B2C：单件申报货值≤150EUR可走IOSS线上清关，>150EUR须DDP全包；英国站一律DDP含VAT，禁止DDU/到付；墨西哥B2C须DDP全包(DDU专线仅限B2B)，零售件禁用；美国站DDP优先，申报货值<$800USD适用Section321免税申报"),
 ("CR-03","电器类清关","FM-02含锂电池：走空运直发须承运商UN38.3测试报告+MSDS备案有效；海运头程/海外仓末端派送不受UN38.3限制但须随货提供MSDS"),
 ("CR-04","目的国认证","按合规矩阵执行：玩具类TK-100须US CPC+ASTM F963/EU EN71+CE/UK UKCA+EN71/MX NOM-251；安全座椅CS-200须US FMVSS 213/EU-UK R129；婴儿车BB-1000须US CPC+ASTM F833/EU EN1888；食品接触件(SC-250/BF-150)须FDA或EU 10/2011；洗护BS-300须FDA MoCRA/EU EC 1223/2009；耗材NB-DB01/FW-80须CPSC追踪标签/成分标识"),
 ("CR-05","清关异常阈值","单票扣货/退运/查验延误>48小时记为清关异常；某直发路线月度清关扣货率>3%时暂停该路线直发件改走备选路线并报关务复核(依据附件05历史数据)"),
]
for r in RULES: ws.append(list(r))
autowidth(ws,[10,14,120]); wrap_all(ws,3)
ws2=wb.create_sheet("路由决策表")
ws2.append(["渠道×目的国 路由决策表（主路线→溢出路线）"]); ws2.append([])
ws2.append(["渠道","目的国","主路线","溢出/备选路线","决策依据"]); style_header(ws2,ws2.max_row,5)
for r in [
 ["Amazon US","US","FBA件→RT-FBA-US(在库可发上限内)；其余→RT-W-US美西仓","溢出→RT-D-US2 FedEx(备选RT-D-US1)","Amazon时效承诺紧，溢出须时效最优；RT-D-US1中小件6+2=8天>Amazon标准承诺7天，不可用于MFN溢出"],
 ["TikTok Shop US","US","RT-W-US美西仓","溢出→RT-D-US2 FedEx(备选RT-D-US1)","TikTok履约时效影响店铺绩效考核，溢出优先时效最优"],
 ["独立站(Shopify US)","US","RT-W-US美西仓","溢出→RT-D-US1 DHL(备选RT-D-US2)","独立站承诺最宽(12/14)+成本敏感，溢出选成本更低的DHL"],
 ["Amazon DE","DE","FBA件→RT-FBA-EU；其余→RT-W-EU欧洲仓","溢出→RT-D-EU1 DHL欧盟(备选RT-D-EU2仅清库)","Pan-EU仓覆盖；燕文DDU+时效双重违规不可用"],
 ["Amazon UK","UK","FBA件→RT-FBA-EU；其余→RT-W-EU欧洲仓","溢出→RT-D-UK1 DHL英国(备选RT-D-EU1不可达UK)","英国站须DDP含VAT"],
 ["独立站(Shopify EU)","DE/UK","RT-W-EU欧洲仓","溢出→按目的国：DE→RT-D-EU1，UK→RT-D-UK1","同上"],
 ["Mercado Libre MX","MX","RT-W-MX墨西哥仓","溢出→RT-D-MX1 FedEx(备选RT-D-MX2)","直发最短14天>ML上限6天，本期预期全走海外仓；溢出仅作例外估算"],
]: ws2.append(r)
autowidth(ws2,[18,10,44,44,60]); wrap_all(ws2,3)
ws3=wb.create_sheet("SKU国别合规矩阵")
write_title(ws3,"棉朵BloomBaby · SKU×目的国清关合规矩阵（2025-11-01）",9)
ws3.append(["SKU编码","品名","目的国","HS编码","MFN关税率(%)","单件申报货值EUR","IOSS适用性","认证要求","清关模式要求/备注"])
style_header(ws3,2,9)
HS = {"BB-1000":"9401.30","CS-200":"8708.92","NB-DB01":"9619.10","FW-80":"3401.30",
      "FM-02":"8509.80","SC-250":"3924.10","BS-300":"3401.30","BF-150":"3924.10","TK-100":"9503.00"}
TARIFF = {
 "US":{"BB-1000":4.0,"CS-200":2.5,"NB-DB01":0.0,"FW-80":0.5,"FM-02":4.2,"SC-250":3.5,"BS-300":3.0,"BF-150":4.5,"TK-100":4.8},
 "DE":{"BB-1000":5.5,"CS-200":4.0,"NB-DB01":6.0,"FW-80":4.4,"FM-02":5.0,"SC-250":6.5,"BS-300":4.0,"BF-150":6.5,"TK-100":4.7},
 "UK":{"BB-1000":5.0,"CS-200":4.2,"NB-DB01":6.5,"FW-80":4.0,"FM-02":4.5,"SC-250":6.0,"BS-300":4.2,"BF-150":6.0,"TK-100":4.5},
 "MX":{"NB-DB01":15.0,"FW-80":16.0,"SC-250":18.0,"BS-300":15.0,"TK-100":15.0},
}
CERT = {
 "BB-1000":{"US":"CPC+ASTM F833","DE":"EN1888+CE","UK":"EN1888+UKCA","MX":"NOM-194+COFEPRIS"},
 "CS-200":{"US":"FMVSS 213+DOT标签","DE":"R129(i-Size)+ECE R44过渡","UK":"R129+UKCA","MX":"NOM-194+COFEPRIS"},
 "NB-DB01":{"US":"CPSC追踪标签+成分标识","DE":"无荧光剂/OEKO-TEX标识","UK":"UKCA标识","MX":"NOM-141+COFEPRIS"},
 "FW-80":{"US":"CPSC标识+成分标识","DE":"EC 1223/2009+CLP","UK":"UKCA+CLP","MX":"NOM-141+COFEPRIS"},
 "FM-02":{"US":"FCC(SDoC)+CPC","DE":"CE-EMC/LVD+RED","UK":"UKCA+EMC","MX":"NOM-001-SCFI+UL"},
 "SC-250":{"US":"FDA食品接触(21CFR)+CPC","DE":"EU 10/2011+CE","UK":"UKCA+食品接触","MX":"NOM-194+COFEPRIS"},
 "BS-300":{"US":"FDA MoCRA注册+成分标识","DE":"EC 1223/2009+CLP","UK":"UKCA+CLP","MX":"NOM-141+COFEPRIS"},
 "BF-150":{"US":"FDA食品接触(21CFR)+CPC","DE":"EU 10/2011+CE","UK":"UKCA+食品接触","MX":"NOM-194+COFEPRIS"},
 "TK-100":{"US":"CPC+ASTM F963","DE":"EN71+CE","UK":"UKCA+EN71","MX":"NOM-251+COFEPRIS"},
}
CLR_NOTE = {
 "US":"DDP优先；申报货值<$800USD适用Section321免税申报，关税率列为MFN参考",
 "DE":"申报货值≤150EUR可IOSS；>150EUR须DDP；禁DDU到付",
 "UK":"一律DDP含VAT；英国不适用IOSS；禁DDU",
 "MX":"B2C须DDP全包；DDU专线仅限B2B零售禁用；需进口商RFC备案",
}
# 需求中出现的SKU×国别组合
pairs = sorted({(sku,country) for sku,country,_,_,_ in DEMAND}, key=lambda x:(x[1],x[0]))
for sku,country in pairs:
    ioss = "—"
    if country=="DE": ioss = "否(>150EUR须DDP)" if DECL_EUR[sku]>150 else "是(≤150EUR)"
    elif country in ("US","UK","MX"): ioss = "—(不适用IOSS)"
    ws3.append([sku,SKU[sku]["name"],COUNTRY_CN[country],HS[sku],TARIFF[country][sku],
                DECL_EUR[sku],ioss,CERT[sku][country],CLR_NOTE[country]])
autowidth(ws3,[10,26,8,10,12,14,18,30,52]); wrap_all(ws3,3)
wb.save(os.path.join(ATT,"附件04_清关合规规则与SKU国别矩阵.xlsx")); print("att04")

# ============================================================
# 附件05 历史履约绩效与异常案例
# ============================================================
wb=openpyxl.Workbook(); ws=wb.active; ws.title="路线绩效"
write_title(ws,"棉朵BloomBaby · 路线历史绩效（2025-07~10实际运营，按件口径）",7)
ws.append(["路线编号","承运商/方式","时效达成率","破损率","丢件率","清关扣货事件(季)","时效达成率来源"])
style_header(ws,2,7)
PERF = {
 "RT-W-US":("仓配末端","96.5%","0.3%","0.1%","0","仓配系统签收扫描"),
 "RT-W-EU":("仓配末端","95.9%","0.4%","0.1%","1(英国VAT抽查)","仓配系统签收扫描"),
 "RT-W-MX":("仓配末端","97.1%","0.2%","0.1%","0","仓配系统签收扫描"),
 "RT-FBA-US":("Amazon物流","97.8%","0.2%","0.1%","0","FBA配送时效(Seller Central)"),
 "RT-FBA-EU":("Amazon物流","97.4%","0.2%","0.1%","0","FBA配送时效(Seller Central)"),
 "RT-D-US1":("DHL Express","92.0%","0.6%","0.4%","2","承运商季度考核"),
 "RT-D-US2":("FedEx","93.5%","0.5%","0.3%","1","承运商月度考核"),
 "RT-D-EU1":("DHL Express","92.4%","0.6%","0.4%","1","承运商季度考核"),
 "RT-D-EU2":("燕文物流","76.5%","1.1%","0.9%","4","承运商季度考核(降级)"),
 "RT-D-UK1":("DHL Express","92.8%","0.6%","0.4%","1","承运商季度考核"),
 "RT-D-MX1":("FedEx","91.6%","0.6%","0.4%","2","承运商月度考核"),
 "RT-D-MX2":("燕文物流","73.9%","1.2%","1.0%","3","承运商月度考核(降级)"),
}
for rid in ["RT-W-US","RT-W-EU","RT-W-MX","RT-FBA-US","RT-FBA-EU","RT-D-US1","RT-D-US2","RT-D-EU1","RT-D-EU2","RT-D-UK1","RT-D-MX1","RT-D-MX2"]:
    p=PERF[rid]; ws.append([rid]+list(p))
ws.append([])
ws.append(["口径说明","时效达成率=签收时效≤承诺时效的件数占比（2025-07~10实际运营，按件）；清关扣货事件为季度发生次数及典型事由；CR-05阈值：月度清关扣货率>3%暂停该路线直发件。","","","","",""])
autowidth(ws,[10,14,12,10,10,26,30]); wrap_all(ws,3)
ws2=wb.create_sheet("异常案例")
ws2.append(["日期","路线","事件","影响","处置/预案"]); style_header(ws2,1,5)
for r in [
 ["2025-09-12","RT-D-EU2 燕文EU经济线","德国海关因申报品名与实物不符扣货38件","清关延误+部分退运","改单证模板+目的国HS预归类复核；本期该路线双重违规不入选"],
 ["2025-10-08","RT-D-MX2 燕文拉美线","墨西哥城清关高峰期查验积压，平均延误6天","时效达成率跌至71%","错峰出货+提前报关资料；ML件本期全走WH-MX"],
 ["2025-10-20","RT-D-EU1 DHL欧盟线","IOSS税号申报错误致英国站包裹退运19件","退运成本+VAT申报异常","IOSS号校验前置+英国站改DDP专线"],
 ["2025-10-28","RT-D-US2 FedEx美国线","双11预热运力紧张，美国中西部派送积压","时效达成率降至89%","提前锁舱+分仓发货+监控节点预警"],
 ["2025-09-05","RT-W-MX 墨西哥仓","飓风季末端派送延误，签收时效达成率降至90%","时效达成率短期下滑","启用备用末端商+偏远地区件改直发评估"],
 ["2025-08-15","RT-FBA-US","FBA美西仓爆仓，头程入库延误11天","FBA备货节奏被动","入仓计划提前30天锁定+安全库存缓冲"],
]: ws2.append(r)
autowidth(ws2,[12,24,52,34,52]); wrap_all(ws2,2)
ws3=wb.create_sheet("口径说明")
ws3.append(["说明项","内容"]); style_header(ws3,1,2)
for a,b in [
 ("绩效口径","时效达成率按件统计(签收≤承诺)；破损/丢件率分母=该路线同期承运件数；清关扣货事件=季度发生次数"),
 ("用途","附件05为路线稳定性与异常预案依据：CR-05以月度清关扣货率>3%为暂停阈值；异常案例为预案库输入"),
]: ws3.append([a,b])
autowidth(ws3,[14,120]); wrap_all(ws3,2)
wb.save(os.path.join(ATT,"附件05_历史履约绩效与异常案例.xlsx")); print("att05")

# ============================================================
# deliverable《跨境履约路线选择与成本测算表.xlsx》
# ============================================================
wb=openpyxl.Workbook()
# ---- Sheet1 路线总览 ----
ws=wb.active; ws.title="路线总览"
write_title(ws,"棉朵BloomBaby · Q4大促跨境履约路线选择与成本测算表（2025-11-08~12-07销售期）",9)
ws.append([]); ws.append(["渠道","目的国","默认履约路径","FBA件数","本地仓件数","直发溢出件数","例外件数","履约总件数","履约总成本(CNY)"])
style_header(ws,ws.max_row,9)
# 按渠道×国别汇总
from collections import defaultdict
agg=defaultdict(lambda:[0,0,0,0,0.0])
for a in alloc:
    k=(a["channel"],a["country"])
    agg[k][3]+=a["qty"]; agg[k][4]+=a["cny_total"]
    if a["kind"]=="FBA": agg[k][0]+=a["qty"]
    elif a["kind"]=="WH": agg[k][1]+=a["qty"]
    elif a["kind"]=="OVF": agg[k][2]+=a["qty"]
RNAME = {"RT-FBA-US":"FBA美国仓","RT-FBA-EU":"FBA欧洲仓(Pan-EU)","RT-W-US":"美西海外仓末端",
         "RT-W-EU":"欧洲海外仓末端","RT-W-MX":"墨西哥海外仓末端","RT-D-US1":"杭州直发DHL美国",
         "RT-D-US2":"杭州直发FedEx美国","RT-D-EU1":"杭州直发DHL欧盟","RT-D-UK1":"杭州直发DHL英国",
         "RT-D-MX1":"杭州直发FedEx墨西哥","RT-D-MX2":"杭州直发燕文墨西哥"}
for (ch,country) in sorted(agg, key=lambda x:(x[1],x[0])):
    f,w,o,_,cny = agg[(ch,country)]
    exc = sum(a["qty"] for a in alloc if a["channel"]==ch and a["country"]==country and a["kind"]=="EXC")
    tot = sum(a["qty"] for a in alloc if a["channel"]==ch and a["country"]==country)
    main = []
    if f: main.append("FBA美国仓" if country=="US" else "FBA欧洲仓")
    if w: main.append(RNAME[CH[ch]["wh"]])
    if not main: main.append(RNAME[CH[ch]["wh"]])
    ws.append([ch,COUNTRY_CN[country],"+".join(main),f,w,o,exc,tot,round(cny,2)])
ws.append([])
ws.append(["合计","","","", "", "", "",total_units,total_cny])
style_header(ws,ws.max_row,9)
ws.append([])
ws.append(["说明","默认履约路径=附件04路由决策表指定的渠道主路线(FBA件走FBA、其余走本地仓)；直发溢出=海外仓产能不足按RS-05溢出的件数；例外=无满足约束路线的件数(见异常预案)；成本=CNY口径(分档单价×锚点汇率+杭州仓操作费)","","","","","","",""])
autowidth(ws,[20,8,30,10,12,12,10,12,18]); wrap_all(ws,4)

# ---- Sheet2 SKU×国别明细 ----
ws=wb.create_sheet("SKU国别明细")
write_title(ws,"棉朵BloomBaby · SKU×目的国×渠道履约分配明细",13)
ws.append(["SKU","品名","目的国","渠道","重量段","备货件数","履约方式","路线","时效(天)","承诺上限(天)","是否满足","单件成本(CNY)","小计(CNY)"])
style_header(ws,ws.max_row,13)
for a in sorted(alloc,key=lambda x:(x["country"],x["channel"],x["sku"],x["route"])):
    if a["route"]=="EXCEPTION":
        ws.append([a["sku"],SKU[a["sku"]]["name"],COUNTRY_CN[a["country"]],a["channel"],TIER_FULL[a["tier"]],
                   a["qty"],"例外","无可行路线(估算:"+a["note"].split("=")[-1]+")","—",a["limit"],"否→例外",
                   a["cny_unit"],a["cny_total"]])
    else:
        buf = BUFFER["cn"] if ROUTES[a["route"]]["origin"]=="杭州仓" else (BUFFER["fba"] if a["route"].startswith("RT-FBA") else BUFFER["wh"])
        tot_days = a["transit"]+buf
        ok = "是" if tot_days<=a["limit"] else "否"
        ws.append([a["sku"],SKU[a["sku"]]["name"],COUNTRY_CN[a["country"]],a["channel"],TIER_FULL[a["tier"]],
                   a["qty"],a["kind"],a["route"],tot_days,a["limit"],ok,a["cny_unit"],a["cny_total"]])
ws.append([])
ws.append(["合计","","","","",total_units,"","","","","","",total_cny])
style_header(ws,ws.max_row,13)
autowidth(ws,[10,24,8,20,16,10,8,16,8,12,10,14,14]); wrap_all(ws,3)

# ---- Sheet3 成本测算底稿 ----
ws=wb.create_sheet("成本测算底稿")
write_title(ws,"棉朵BloomBaby · 分币种成本测算底稿（→人民币CNY）",8)
ws.append([]); ws.append(["路线","币种","汇率","轻小件","中小件","中大件","大件","计价口径"])
style_header(ws,ws.max_row,8)
for rid in ["RT-D-US1","RT-D-US2","RT-D-EU1","RT-D-EU2","RT-D-UK1","RT-D-MX1","RT-D-MX2","RT-W-US","RT-W-EU","RT-W-MX"]:
    p=PRICE[rid]; r=ROUTES[rid]
    ws.append([rid,r["ccy"],FX[r["ccy"]],p["轻小件"],p["中小件"],p["中大件"],p["大件"],
               "直发DDP价+杭州操作费¥8/件" if rid.startswith("RT-D") else "海外仓全包价(不另计操作费)"])
ws.append([])
ws.append(["FBA-US/EU","USD","7.10",FBA_COST["轻小件"],FBA_COST["中小件"],FBA_COST["中大件"],FBA_COST["大件"],"头程均值+配送费×1.15"])
style_header(ws,ws.max_row,8)
ws.append([])
ws.append(["分国别成本汇总（CNY）","","","","","","",""]); style_header(ws,ws.max_row,8)
ws.append(["目的国","履约件数","履约成本(CNY)","占总成本","","","",""])
style_header(ws,ws.max_row,8)
for c in ("US","DE","UK","MX"):
    u=sum(a["qty"] for a in alloc if a["country"]==c)
    cy=round(sum(a["cny_total"] for a in alloc if a["country"]==c),2)
    ws.append([COUNTRY_CN[c],u,cy,f"{cy/total_cny*100:.1f}%"])
ws.append(["合计",total_units,total_cny,"100%"]); style_header(ws,ws.max_row,8)
ws.append([])
ws.append(["分履约方式成本汇总（CNY）","","","","","","",""]); style_header(ws,ws.max_row,8)
ws.append(["履约方式","件数","成本(CNY)","占总成本","","","",""]); style_header(ws,ws.max_row,8)
for k in ("FBA","WH","OVF","EXC"):
    u=sum(a["qty"] for a in alloc if a["kind"]==k); cy=round(sum(a["cny_total"] for a in alloc if a["kind"]==k),2)
    ws.append([k,u,cy,f"{cy/total_cny*100:.1f}%" if total_cny else "—"])
ws.append(["合计",total_units,total_cny,"100%"]); style_header(ws,ws.max_row,8)
autowidth(ws,[18,8,8,10,10,10,10,40]); wrap_all(ws,4)

# ---- Sheet4 合规核验 ----
ws=wb.create_sheet("合规核验")
write_title(ws,"棉朵BloomBaby · 清关合规核验表（CR-01~CR-05）",8)
ws.append([]); ws.append(["SKU×目的国组合","HS编码","关税率(%)","申报货值EUR","清关模式","认证要求","核验结论","备注"])
style_header(ws,ws.max_row,8)
# 按alloc出现的SKU×country核验
seen=set()
for a in alloc:
    key=(a["sku"],a["country"])
    if key in seen: continue
    seen.add(key)
    sku,country=a["sku"],a["country"]
    routes_used=sorted({x["route"] for x in alloc if x["sku"]==sku and x["country"]==country})
    # 核验逻辑
    notes=[]; concl="通过"
    # CR-02清关模式
    clr_ok=True
    if country=="UK": clr_ok=all(ROUTES[r]["clearance"].startswith("DDP") or r.startswith("RT-FBA") or r.startswith("RT-W") for r in routes_used if r!="EXCEPTION")
    if country=="MX": clr_ok=all("DDP" in ROUTES[r]["clearance"] or r.startswith("RT-FBA") or r.startswith("RT-W") for r in routes_used if r!="EXCEPTION")
    if country=="DE" and DECL_EUR[sku]>150: notes.append("申报货值>150EUR不适用IOSS，须DDP/本地履约")
    # CR-04电器类
    if SKU[sku]["elec"]:
        bad=[r for r in routes_used if r!="EXCEPTION" and not ROUTES[r]["elec"]]
        if bad: concl="不通过"; notes.append(f"电器类走无资质路线{bad}")
        else: notes.append("UN38.3+MSDS资质核验通过")
    if country=="US": notes.append("申报货值折USD<$800适用Section321")
    ws.append([f"{sku}×{COUNTRY_CN[country]}",HS[sku],TARIFF[country][sku],DECL_EUR[sku],
               ";".join(routes_used),CERT[sku][country],concl,"；".join(notes) if notes else "HS/关税率/认证/清关模式均符合"])
autowidth(ws,[20,10,10,12,40,34,10,50]); wrap_all(ws,3)
ws.append([])
ws.append(["规则编号","核验项","核验结果","","","","",""]); style_header(ws,ws.max_row,8)
for a,b,c in [
 ("CR-01","HS归类","全部SKU×国别组合均有HS编码与MFN关税率(合规矩阵)"),
 ("CR-02","清关模式","英国/MX全部DDP或本地履约；欧盟≤150EUR件可IOSS、>150EUR件(仅BB-1000)走DDP/本地履约；无DDU到付"),
 ("CR-03","电器类","FM-02共440件全部走UN38.3+MSDS有效路线(FBA/WH)；燕文两线零承接"),
 ("CR-04","认证","9个SKU×国别组合认证要求已按矩阵核对，均为已取得资质"),
 ("CR-05","异常阈值","清关扣货率>3%/月与单票>48h阈值已写入异常预案触发条件"),
]: ws.append([a,b,c,"通过","","","",""])
autowidth(ws,[20,16,90,10,10,10,10,50]); wrap_all(ws,3)

# ---- Sheet5 异常预案 ----
ws=wb.create_sheet("异常预案")
write_title(ws,"棉朵BloomBaby · 履约节点监控口径与异常预案",6)
ws.append([]); ws.append(["监控节点","SLA/阈值","异常判定","预警级别","处置预案","责任方"])
style_header(ws,ws.max_row,6)
for r in [
 ["N1 仓发货/揽收","杭州直发揽收后24h内完成出口申报；WH当日揽收","揽收超时>24h或漏扫","黄","催发货+补传单号","履约专员"],
 ["N2 出口报关","报关放行≤承诺干线时效80%","查验/退单>48h","橙","改单证+HS预归类复核(附件05案例1)","关务专员"],
 ["N3 干线在途","直发干线>承诺时效80%未到港预警","干线延误>20%或断点>72h","橙","改派备选承运商/改铁路","国际物流运营"],
 ["N4 目的国清关","扣货/查验>48h记清关异常(CR-05)","月度扣货率>3%","红","暂停该路线直发件改备选+关务复核","关务经理"],
 ["N5 末端派送","签收时效=承诺−干线−缓冲；延误>24h预警","末端积压/丢件率>0.5%","黄","启用备用末端商(附件05案例5)","海外仓运营"],
 ["N6 签收/妥投","签收率按件统计","签收率<95%周环比下降","橙","核查丢件+启动赔付流程","客服+财务"],
]: ws.append(r)
ws.append([])
ws.append(["本期例外件处置","","","","",""]); style_header(ws,ws.max_row,6)
exc_qty = sum(i["qty"] for i in issues)
for i in issues:
    ws.append([f"例外：{i['sku']}×{COUNTRY_CN[i['country']]} {i['qty']}件({i['channel']})","ML 8天承诺上限6天；直发最短RT-D-MX1 12+2=14天","无满足RS-01~06路线","红",
               "①协商Mercado Libre放宽承诺至15天走RT-D-MX1 FedEx DDP(估算单件成本见成本底稿，标注例外口径)；②海运提前2周补仓WH-MX分流；③超配WH-MX临时末端运力","海外运营中心+国际物流"])
ws.append([])
ws.append(["双11/黑五专项预案","","","","",""]); style_header(ws,ws.max_row,6)
for r in [
 ["运力锁定","双11预热期(10-28起)FedEx/DHL美国线运力紧张(附件05案例4)","提前锁舱+分仓发货","橙","11-01前完成Q4大促舱位确认","国际物流运营"],
 ["FBA节奏","FBA在库可发为硬上限，超出部分已分流WH/直发","入库延误风险","黄","安全库存缓冲+周度复核FBA可发量","供应链计划"],
 ["清关高峰","墨西哥城/欧洲港口清关高峰期查验积压","错峰出货+报关资料提前3天","黄","MX件集中WH-MX本地履约规避跨境清关","关务专员"],
 ["汇率波动","成本按2025-10锚点汇率核算","汇率偏离>3%重估","黄","月度重估成本底稿，超阈值报财务","财务BP"],
]: ws.append(r)
autowidth(ws,[22,40,34,10,60,18]); wrap_all(ws,4)
wb.save(os.path.join(DEL,"跨境履约路线选择与成本测算表.xlsx")); print("deliverable done")
print("TOTAL_CNY=",total_cny,"UNITS=",total_units,"AVG=",round(total_cny/total_units,2))
