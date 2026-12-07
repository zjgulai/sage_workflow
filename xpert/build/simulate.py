# -*- coding: utf-8 -*-
"""RS-01~07 履约分配独立模拟（业务逻辑复算基准，不依赖Excel公式）。"""
import json

# ---------- 基础数据（逐字取自附件01~04） ----------
# SKU: (品名, 重量kg, 重量段, 电器, 申报EUR)
SKU = {
    "BB-1000": ("婴儿车BB-1000", 12.5, "大件", False, 189),
    "CS-200":  ("汽车安全座椅CS-200", 7.2, "中大件", False, 139),
    "NB-DB01": ("纸尿裤NB-DB01（日用大包装）", 5.8, "中大件", False, 28.9),
    "FW-80":   ("婴儿湿巾FW-80", 0.25, "轻小件", False, 6.8),
    "FM-02":   ("辅食机FM-02（锂电）", 1.6, "中小件", True, 59),
    "SC-250":  ("吸管杯SC-250", 0.3, "轻小件", False, 12.5),
    "BS-300":  ("二类婴儿洗发沐浴BS-300", 0.35, "轻小件", False, 9.9),
    "BF-150":  ("防胀气奶瓶BF-150", 0.45, "轻小件", False, 8.5),
    "TK-100":  ("早教积木TK-100", 0.8, "中小件", False, 24),
}
SEG_ORDER = {"轻小件": 0, "中小件": 1, "中大件": 2, "大件": 3}

# 需求行: (行号, SKU, 目的国, 渠道, 备货, FBA可发, 销售币种, 承诺标准, 承诺大件)
DEMAND = [
    (1,"BB-1000","美国","Amazon US",300,180,"USD",7,12),
    (2,"CS-200","美国","Amazon US",420,300,"USD",7,12),
    (3,"NB-DB01","美国","Amazon US",900,700,"USD",7,12),
    (4,"FW-80","美国","Amazon US",700,600,"USD",7,12),
    (5,"FM-02","美国","Amazon US",280,200,"USD",7,12),
    (6,"SC-250","美国","Amazon US",420,350,"USD",7,12),
    (7,"BS-300","美国","Amazon US",560,450,"USD",7,12),
    (8,"BB-1000","美国","独立站(Shopify US)",150,0,"USD",12,14),
    (9,"NB-DB01","美国","独立站(Shopify US)",450,0,"USD",12,14),
    (10,"BS-300","美国","独立站(Shopify US)",220,0,"USD",12,14),
    (11,"BF-150","美国","独立站(Shopify US)",300,0,"USD",12,14),
    (12,"SC-250","美国","独立站(Shopify US)",200,0,"USD",12,14),
    (13,"BF-150","美国","TikTok Shop US",180,0,"USD",10,14),
    (14,"FW-80","美国","TikTok Shop US",300,0,"USD",10,14),
    (15,"CS-200","美国","TikTok Shop US",240,0,"USD",10,14),
    (16,"BB-1000","德国","Amazon DE",200,120,"EUR",7,12),
    (17,"CS-200","德国","Amazon DE",260,200,"EUR",7,12),
    (18,"NB-DB01","德国","Amazon DE",480,400,"EUR",7,12),
    (19,"FM-02","德国","Amazon DE",160,120,"EUR",7,12),
    (20,"TK-100","德国","Amazon DE",220,180,"EUR",7,12),
    (21,"BS-300","德国","Amazon DE",240,190,"EUR",7,12),
    (22,"SC-250","德国","Amazon DE",300,240,"EUR",7,12),
    (23,"BB-1000","英国","Amazon UK",170,100,"GBP",7,12),
    (24,"CS-200","英国","Amazon UK",230,180,"GBP",7,12),
    (25,"NB-DB01","英国","Amazon UK",420,350,"GBP",7,12),
    (26,"FW-80","英国","Amazon UK",300,250,"GBP",7,12),
    (27,"BS-300","英国","Amazon UK",260,200,"GBP",7,12),
    (28,"TK-100","英国","Amazon UK",180,140,"GBP",7,12),
    (29,"NB-DB01","德国","独立站(Shopify EU)",260,0,"EUR",12,14),
    (30,"BB-1000","德国","独立站(Shopify EU)",80,0,"EUR",12,14),
    (31,"FW-80","英国","独立站(Shopify EU)",160,0,"EUR",12,14),
    (32,"SC-250","德国","独立站(Shopify EU)",220,0,"EUR",12,14),
    (33,"NB-DB01","墨西哥","Mercado Libre MX",520,0,"MXN",8,8),
    (34,"FW-80","墨西哥","Mercado Libre MX",400,0,"MXN",8,8),
    (35,"SC-250","墨西哥","Mercado Libre MX",240,0,"MXN",8,8),
    (36,"BS-300","墨西哥","Mercado Libre MX",300,0,"MXN",8,8),
    (37,"TK-100","墨西哥","Mercado Libre MX",160,0,"MXN",8,8),
]

# 路线: 编号 -> (名称, 缓冲, {段:时效}, 币种, 月产能, 电器资质, 清关)
ROUTES = {
    "RT-W-US":   ("美西海外仓+末端", 1, {"轻小件":4,"中小件":5,"中大件":6,"大件":7}, "USD", 1400, True, "本地履约"),
    "RT-W-EU":   ("欧洲海外仓(德国)+末端", 1, {"轻小件":3,"中小件":4,"中大件":5,"大件":6}, "EUR", 1400, True, "本地履约"),
    "RT-W-MX":   ("墨西哥海外仓+末端", 1, {"轻小件":2,"中小件":3,"中大件":4,"大件":5}, "MXN", 1500, True, "本地履约"),
    "RT-FBA-US": ("FBA美国仓", 0, {"轻小件":2,"中小件":2,"中大件":3,"大件":4}, "USD", None, True, "FBA清关+末端"),
    "RT-FBA-EU": ("FBA欧洲仓(Pan-EU)", 0, {"轻小件":2,"中小件":2,"中大件":3,"大件":4}, "USD", None, True, "FBA清关+末端"),
    "RT-D-US1":  ("杭州直发→美国DHL", 2, {"轻小件":5,"中小件":6,"中大件":7,"大件":8}, "USD", 3000, True, "DDP全包"),
    "RT-D-US2":  ("杭州直发→美国FedEx", 2, {"轻小件":4,"中小件":5,"中大件":6,"大件":7}, "USD", 3000, True, "DDP全包"),
    "RT-D-EU1":  ("杭州直发→欧盟DHL", 2, {"轻小件":7,"中小件":8,"中大件":9,"大件":10}, "EUR", 2000, True, "DDP/IOSS全包"),
    "RT-D-EU2":  ("杭州直发→欧盟燕文", 2, {"轻小件":12,"中小件":14,"中大件":16,"大件":18}, "EUR", 4000, False, "DDU后付"),
    "RT-D-UK1":  ("杭州直发→英国DHL", 2, {"轻小件":6,"中小件":7,"中大件":8,"大件":9}, "EUR", 1000, True, "DDP含VAT"),
    "RT-D-MX1":  ("杭州直发→墨西哥FedEx", 2, {"轻小件":12,"中小件":14,"中大件":16,"大件":18}, "USD", 1500, True, "DDP全包"),
    "RT-D-MX2":  ("杭州直发→墨西哥燕文", 2, {"轻小件":16,"中小件":18,"中大件":20,"大件":23}, "MXN", 2500, False, "DDU后付"),
}

# 运价（原币/件）: 直发+海外仓
RATE = {
    "RT-D-US1": ("USD", {"轻小件":18,"中小件":24,"中大件":38,"大件":55}),
    "RT-D-US2": ("USD", {"轻小件":19,"中小件":25,"中大件":40,"大件":58}),
    "RT-D-EU1": ("EUR", {"轻小件":20,"中小件":26,"中大件":42,"大件":60}),
    "RT-D-EU2": ("EUR", {"轻小件":9,"中小件":11,"中大件":16,"大件":24}),
    "RT-D-UK1": ("EUR", {"轻小件":19,"中小件":25,"中大件":41,"大件":59}),
    "RT-D-MX1": ("USD", {"轻小件":22,"中小件":28,"中大件":40,"大件":55}),
    "RT-D-MX2": ("MXN", {"轻小件":380,"中小件":460,"中大件":680,"大件":980}),
    "RT-W-US":  ("USD", {"轻小件":4.5,"中小件":6,"中大件":9.5,"大件":14}),
    "RT-W-EU":  ("EUR", {"轻小件":4,"中小件":5.5,"中大件":8.8,"大件":12.8}),
    "RT-W-MX":  ("MXN", {"轻小件":95,"中小件":125,"中大件":210,"大件":320}),
}
FBA_USD = {"轻小件":4.25,"中小件":7.43,"中大件":15.62,"大件":29.17}
FX = {"USD":7.10, "EUR":7.80, "MXN":0.41}
OPS_CNY = 8.0
CAP = {"轻小件":160,"中小件":220,"中大件":340,"大件":520}

def channel_promise(channel, seg):
    # 取该渠道承诺：在DEMAND里找同渠道
    std = big = None
    for d in DEMAND:
        if d[3] == channel:
            std, big = d[7], d[8]; break
    return big if SEG_ORDER[seg] >= 2 else std

# ---------- 第一步：FBA 切分（RS-03），产出待进海外仓/直发的余量行 ----------
alloc = []  # (需求行, SKU, 国, 渠道, 段, 方式, 路线, 件数)
remain = []  # 非FBA待分配 (line, sku, country, channel, qty, seg)
for d in DEMAND:
    line, sku, country, channel, qty, fba, cur, ps, pb = d
    seg = SKU[sku][2]
    if channel.startswith("Amazon") and fba > 0:
        f = min(fba, qty)
        rt = "RT-FBA-US" if country == "美国" else "RT-FBA-EU"
        alloc.append((line, sku, country, channel, seg, "FBA", rt, f))
        rest = qty - f
        if rest > 0:
            remain.append((line, sku, country, channel, rest, seg))
    else:
        remain.append((line, sku, country, channel, qty, seg))

# ---------- 第二步：海外仓产能分配（RS-05） ----------
# 组定义： (海外仓路线, 产能, 渠道优先级list, 溢出路由函数)
def overflow_route(country, channel, sku):
    elec = SKU[sku][3]
    if country == "美国":
        if channel == "TikTok Shop US": return "RT-D-US2"
        if channel == "独立站(Shopify US)": return "RT-D-US1"
        if channel == "Amazon US": return "RT-D-US2"  # MFN溢出指定US2
    if country == "德国":
        return "RT-D-EU1"
    if country == "英国":
        return "RT-D-UK1"
    if country == "墨西哥":
        return "RT-D-MX1"
    raise ValueError(country, channel)

groups = [
    ("RT-W-US", 1400, ["Amazon US", "TikTok Shop US", "独立站(Shopify US)"]),
    ("RT-W-EU", 1400, ["Amazon DE", "Amazon UK", "独立站(Shopify EU)"]),
    ("RT-W-MX", 1500, ["Mercado Libre MX"]),
]

overflow_records = []
country_filter = {
    "RT-W-US": lambda r: r[2] == "美国",
    "RT-W-EU": lambda r: r[2] in ("德国", "英国"),
    "RT-W-MX": lambda r: r[2] == "墨西哥",
}
for wh, cap, chan_pri in groups:
    pool = [r for r in remain if country_filter[wh](r)]
    left_cap = cap
    # 按渠道优先级，渠道内按重量段轻->重、同段SKU升序
    for ch in chan_pri:
        rows = [r for r in pool if r[3] == ch]
        rows.sort(key=lambda r: (SEG_ORDER[r[5]], r[1]))
        for (line, sku, country, channel, qty, seg) in rows:
            take = min(qty, left_cap)
            if take > 0:
                alloc.append((line, sku, country, channel, seg, "本地仓", wh, take))
                left_cap -= take
            ovf = qty - take
            if ovf > 0:
                rt = overflow_route(country, channel, sku)
                # 墨西哥直发不满足时效 -> 例外
                way = "例外" if country == "墨西哥" else "直发溢出"
                alloc.append((line, sku, country, channel, seg, way, rt, ovf))
                overflow_records.append((line, sku, country, channel, seg, rt, ovf))
    print(wh, "占用:", cap - left_cap, "/", cap, " 剩余产能:", left_cap)

# ---------- 校验总量 ----------
total_demand = sum(d[4] for d in DEMAND)
total_alloc = sum(a[7] for a in alloc)
print("需求总量:", total_demand, " 分配总量:", total_alloc, " 一致:", total_demand == total_alloc)

# 行级勾稽
by_line = {}
for a in alloc:
    by_line.setdefault(a[0], 0)
    by_line[a[0]] += a[7]
mismatch = [d[0] for d in DEMAND if by_line.get(d[0], 0) != d[4]]
print("行级勾稽不符行:", mismatch)

# ---------- 方式/路线汇总 ----------
from collections import defaultdict
way_sum = defaultdict(int); route_sum = defaultdict(int)
country_way = defaultdict(int)
for a in alloc:
    line, sku, country, channel, seg, way, rt, q = a
    way_sum[way] += q; route_sum[rt] += q
    country_way[(country, way)] += q
print("\n按方式:", dict(way_sum))
print("\n按路线:")
for k in sorted(route_sum): print(" ", k, route_sum[k])
print("\n国别×方式:")
for k in sorted(country_way): print(" ", k, country_way[k])

# ---------- RS-01 时效核验（实际使用路线） ----------
print("\n--- RS-01 实际路线时效核验（路线时效+缓冲 vs 承诺） ---")
used = sorted(set(a[6] for a in alloc))
for rt in used:
    name, buf, eta, cur, capm, elec_ok, mode = ROUTES[rt]
    chans = sorted(set(a[3] for a in alloc if a[6] == rt))
    segs = sorted(set(a[4] for a in alloc if a[6] == rt), key=lambda s: SEG_ORDER[s])
    for ch in chans:
        for seg in segs:
            need = channel_promise(ch, seg)
            actual = eta[seg] + buf
            print(f"  {rt:10s} {ch:22s} {seg:4s} {actual:2d}天 <= {need:2d}天 {'通过' if actual<=need else '触发'}")

# ---------- RS-02 成本测算 ----------
print("\n--- 单件RMB成本与RS-02上限 ---")
def unit_cny(rt, seg):
    if rt.startswith("RT-FBA"):
        return FBA_USD[seg] * FX["USD"], "USD", FBA_USD[seg], 0.0
    cur, table = RATE[rt]
    ops = OPS_CNY if rt.startswith("RT-D-") else 0.0
    return table[seg] * FX[cur] + ops, cur, table[seg], ops
for rt in sorted(ROUTES):
    for seg in ["轻小件","中小件","中大件","大件"]:
        cny, cur, unit, ops = unit_cny(rt, seg)
        flag = "超限!" if cny > CAP[seg] else "ok"
        print(f"  {rt:10s} {seg:4s} {cur} {unit:7.2f} -> {cny:8.3f} CNY 上限{CAP[seg]} {flag}")

# ---------- 总成本 ----------
print("\n--- 实际分配总成本 ---")
total_cost = 0.0
detail_cost = defaultdict(float)
for a in alloc:
    line, sku, country, channel, seg, way, rt, q = a
    cny, *_ = unit_cny(rt, seg)
    c = cny * q
    total_cost += c
    detail_cost[(country, way)] += c
print("总成本RMB:", round(total_cost, 2), " 单件均价:", round(total_cost/total_demand, 2))
for k in sorted(detail_cost):
    qq = country_way[k]
    print(" ", k, "件数", qq, "成本", round(detail_cost[k],2), "均价", round(detail_cost[k]/qq,2))

with open("/Users/pray/project/xpert/build/alloc.json", "w", encoding="utf-8") as f:
    json.dump({"alloc": alloc, "overflow": overflow_records}, f, ensure_ascii=False, indent=1)
