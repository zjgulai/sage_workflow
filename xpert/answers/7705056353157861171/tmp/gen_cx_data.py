# -*- coding: utf-8 -*-
"""tid=7705056353157861171 客户体验指标 — 附件01-05 数据生成（棉朵BloomBaby Q3 2025）
口径陷阱：
  附件01 工单：测试单/垃圾邮件剔除、时间戳倒置、MELI渠道时间戳为墨西哥城时间(UTC-6)、
              渠道上报FRT字段单位混用(分钟/小时)仅供参考、处理中未响应/已关闭未解决状态
  附件02 NPS：无效评分(超界/非整数/空)、同一客户重复提交(保留首次)
  附件03 CSAT：评分越界、同一订单/工单重复评价(保留最新)、跨Q3边界日期
  附件04 订单：MELI渠道时效以"天"记录其余以"小时"、运输中/已取消/签收异常分母口径
  附件05 退货：类型(退货退款/换货/仅退款)与状态(已完成/审核中/已拒绝)口径、
              申请日期跨Q3边界(Q4申请噪声行)、多币种金额
"""
import json, math, random, datetime as dt
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill

random.seed(20251025)
OUT = "/Users/pray/project/xpert/answers/7705056353157861171/attachments"
HDR_FILL = PatternFill("solid", fgColor="D9E1F2")
HDR_FONT = Font(bold=True)

Q3S = dt.date(2025, 7, 1)
Q3E = dt.date(2025, 9, 30)

def rdate(d0, d1):
    return d0 + dt.timedelta(days=random.randint(0, (d1 - d0).days))

def rdt(day, h0=0, h1=24):
    return dt.datetime.combine(day, dt.time(0, 0)) + dt.timedelta(
        hours=random.uniform(h0, h1), minutes=random.randint(0, 59), seconds=random.randint(0, 59))

def wc(pairs):
    """pairs: [(value, weight)] -> value"""
    tot = sum(w for _, w in pairs)
    x = random.random() * tot
    for v, w in pairs:
        x -= w
        if x <= 0:
            return v
    return pairs[-1][0]

def lognorm_h(mean_h, sigma=0.55):
    """对数正态，近似给定均值"""
    mu = math.log(mean_h) - sigma * sigma / 2
    return max(0.05, random.lognormvariate(mu, sigma))

# ============ 共享主数据 ============
CATS = {
    "尿裤湿巾": {"skus": ["NB-DB01", "NB-DB02", "NB-DB03", "FW-80", "MP-60"], "w": 0.30, "price_usd": 22},
    "喂养瓶具": {"skus": ["BF-150", "FM-02", "SC-250"], "w": 0.15, "price_usd": 45},
    "床品家居": {"skus": ["BS-4P", "CM-90"], "w": 0.15, "price_usd": 98},
    "洗护个护": {"skus": ["BS-300", "CM-50"], "w": 0.15, "price_usd": 26},
    "早教玩具": {"skus": ["TK-100", "SW-60"], "w": 0.15, "price_usd": 48},
    "大件出行": {"skus": ["BB-1000", "CS-200", "MB-300"], "w": 0.10, "price_usd": 280},
}
CAT_PAIRS = [(k, v["w"]) for k, v in CATS.items()]
COUNTRY_CCY = {"US": "USD", "UK": "GBP", "DE": "EUR", "MX": "MXN", "CN": "CNY"}

# 渠道: code, 名称, 订单占比, 国家分布, 首响SLA(h), 工单占比, FRT基准均值h, 准时妥投率
CHANNELS = [
    ("AMZ-US",  "Amazon-US",      0.30, {"US": 1.0},               12, 0.30, 5.2, 0.92),
    ("AMZ-EU",  "Amazon-EU",      0.18, {"DE": 0.60, "UK": 0.40},  12, 0.18, 6.4, 0.85),
    ("SHOP",    "独立站Shopify",   0.15, {"US": 0.50, "DE": 0.30, "UK": 0.20}, 8, 0.15, 4.0, 0.90),
    ("TIKTOK",  "TikTok-Shop",    0.12, {"US": 0.70, "UK": 0.30},   8, 0.12, 3.1, 0.91),
    ("MELI",    "MercadoLibre",   0.10, {"MX": 1.0},               24, 0.10, 9.5, 0.87),
    ("CN",      "天猫国际/京东",    0.15, {"CN": 1.0},               8, 0.15, 5.3, 0.88),
]
CH = {c[0]: c for c in CHANNELS}
CH_NAME = {c[0]: c[1] for c in CHANNELS}

PROMISED = {"AMZ-US": (96, "小时"), "AMZ-EU": (120, "小时"), "SHOP": (168, "小时"),
            "TIKTOK": (120, "小时"), "MELI": (10, "天"), "CN": (336, "小时")}

TICKET_CATS = [("物流时效", .20), ("物流破损/丢件", .09), ("订单查询", .17), ("退换货咨询", .15),
               ("商品咨询", .13), ("账号与支付", .09), ("产品质量", .07), ("优惠促销", .06), ("其他", .04)]
NON_PRODUCT_TICKET_CATS = {"账号与支付", "优惠促销", "其他"}

# ============================================================
# 附件04 订单履约数据（先生成，为退货/CSAT提供订单池）
# ============================================================
print("gen orders ...")
# 每日订单量：月度爬坡 + 轻微抖动，总量约 30,000
month_base = {7: 305, 8: 330, 9: 355}
daily_n = {}
days = []
d = Q3S
while d <= Q3E:
    days.append(d)
    daily_n[d] = month_base[d.month] * (1.10 if d.weekday() >= 5 else (1.0 if d.weekday() != 0 else 0.94))
    d += dt.timedelta(days=1)
tot_w = sum(daily_n.values())
TARGET_ORDERS = 30000
scale = TARGET_ORDERS / tot_w
orders = []
oid = 0
for day in days:
    n = max(1, int(round(daily_n[day] * scale)))
    for _ in range(n):
        oid += 1
        ch_code = wc([(c[0], c[2]) for c in CHANNELS])
        c = CH[ch_code]
        country = wc(list(c[3].items()))
        cat = wc(CAT_PAIRS)
        sku = random.choice(CATS[cat]["skus"])
        qty = wc([(1, .70), (2, .22), (3, .08)])
        otime = rdt(day)
        p_val, p_unit = PROMISED[ch_code]
        p_hours = p_val * 24 if p_unit == "天" else p_val
        # 状态：9月中下旬运输中占比升高
        late = day >= dt.date(2025, 9, 10)
        r = random.random()
        if late:
            status = "已妥投" if r < 0.78 else ("运输中" if r < 0.93 else ("已取消" if r < 0.965 else "签收异常"))
        else:
            status = "已妥投" if r < 0.925 else ("运输中" if r < 0.955 else ("已取消" if r < 0.98 else "签收异常"))
        row = {
            "订单号": f"BD{oid:06d}", "下单时间": otime, "渠道": c[1], "国家": country,
            "品类": cat, "SKU": sku, "件数": qty,
            "承诺时效_值": p_val, "承诺时效_单位": p_unit,
            "实际时效_值": None, "实际时效_单位": None, "履约状态": status,
            "签收异常类型": "", "妥投时间": None, "币种": COUNTRY_CCY[country],
            "_ch": ch_code, "_p_hours": p_hours,
        }
        if status in ("已妥投", "签收异常"):
            ontime_p = c[7]
            is_ontime = random.random() < ontime_p
            if ch_code == "MELI":
                # 以"天"记录，保留1位小数，on-time判定基于四舍五入后的值
                if is_ontime:
                    a_days = round(random.uniform(0.55, 0.99) * p_val, 1)
                else:
                    a_days = round(random.uniform(1.02, 1.65) * p_val, 1)
                a_days = max(0.5, a_days)
                row["实际时效_值"] = a_days
                row["实际时效_单位"] = "天"
                row["_a_hours"] = a_days * 24
            else:
                if is_ontime:
                    a_h = round(random.uniform(0.55, 0.99) * p_hours, 1)
                else:
                    a_h = round(random.uniform(1.02, 1.70) * p_hours, 1)
                row["实际时效_值"] = a_h
                row["实际时效_单位"] = "小时"
                row["_a_hours"] = a_h
            if status == "签收异常":
                row["签收异常类型"] = wc([("运输破损", .45), ("丢件", .30), ("短少缺件", .25)])
            row["妥投时间"] = otime + dt.timedelta(hours=row["_a_hours"])
        orders.append(row)
print(f"orders: {len(orders)}")

wb = Workbook(write_only=True)
ws = wb.create_sheet("订单履约")
ws.append(["棉朵BloomBaby · Q3客户体验指标 · 附件04 订单履约数据（2025-07-01至09-30下单订单全量）"])
ws.append(["订单号", "下单时间(UTC)", "渠道", "国家", "品类", "SKU", "件数",
           "承诺时效_值", "承诺时效_单位", "实际时效_值", "实际时效_单位",
           "履约状态", "签收异常类型", "妥投时间(UTC)", "币种"])
for c in ws._cells: pass
for o in orders:
    ws.append([o["订单号"], o["下单时间"].strftime("%Y-%m-%d %H:%M:%S"), o["渠道"], o["国家"],
               o["品类"], o["SKU"], o["件数"], o["承诺时效_值"], o["承诺时效_单位"],
               o["实际时效_值"] if o["实际时效_值"] is not None else "",
               o["实际时效_单位"] if o["实际时效_单位"] else "",
               o["履约状态"], o["签收异常类型"],
               o["妥投时间"].strftime("%Y-%m-%d %H:%M:%S") if o["妥投时间"] else "", o["币种"]])
ws.append([])
ws.append(["口径提示", "MELI渠道时效以\"天\"记录（1天=24小时），其余渠道以\"小时\"记录；比较前须统一换算为小时。",
           "", "", "", "", "", "", "", "", "", "", "", "", ""])
ws.append(["口径提示", "履约状态∈{已妥投,运输中,已取消,签收异常}；运输中与已取消无实际时效；签收异常为已送达但破损/丢件/短少。",
           "", "", "", "", "", "", "", "", "", "", "", "", "", ""])
wb.save(f"{OUT}/附件04_订单履约数据.xlsx")

# ============================================================
# 附件01 客服工单系统导出
# ============================================================
print("gen tickets ...")
TICKET_MONTH_N = {7: 2350, 8: 2420, 9: 2630}   # 合计 7,400
FRAC = {"test": .015, "spam": .010}              # 测试单/垃圾邮件
tickets = []
tk = 0
for month, tn in TICKET_MONTH_N.items():
    mstart = dt.date(2025, month, 1)
    mend = dt.date(2025, month, {7: 31, 8: 31, 9: 30}[month])
    m_mult = {7: 0.93, 8: 1.00, 9: 1.10}[month]
    mdays = []
    dd = mstart
    while dd <= mend:
        mdays.append(dd); dd += dt.timedelta(days=1)
    for _ in range(tn):
        tk += 1
        day = random.choice(mdays)
        ch_code = wc([(c[0], c[5]) for c in CHANNELS])
        c = CH[ch_code]
        tcat = wc(TICKET_CATS)
        cat = "—" if tcat in NON_PRODUCT_TICKET_CATS else wc(CAT_PAIRS)
        otime = rdt(day)
        # 状态
        r = random.random()
        if r < 0.895:
            status = "已解决"
        elif r < 0.925:
            status = "已关闭"
        else:
            status = "处理中"
        # FRT
        frt_h = min(240.0, lognorm_h(c[6] * m_mult, 0.55))
        has_first = not (status == "处理中" and random.random() < 0.45)
        # 时间戳倒置噪声（约0.4%）：仅对有首响的工单
        ts_bad = has_first and random.random() < 0.0055
        first_t = otime + dt.timedelta(hours=frt_h) if has_first else None
        if ts_bad:
            first_t = otime - dt.timedelta(minutes=random.randint(10, 240))
        # 解决/关闭时间
        res_h = frt_h + lognorm_h(11.5, 0.62) if has_first else lognorm_h(14.0, 0.6)
        res_h = min(res_h, 720.0)
        resolve_t = otime + dt.timedelta(hours=res_h) if status in ("已解决", "已关闭") else None
        # 测试单/垃圾邮件标记（数据本身仍有时间戳）
        flag = ""
        rr = random.random()
        if rr < FRAC["test"]:
            flag = "测试单"
        elif rr < FRAC["test"] + FRAC["spam"]:
            flag = "垃圾邮件"
        # 渠道上报FRT（单位混用，仅供参考）
        if ch_code == "MELI":
            rep_val = round(frt_h * 60, 0)   # 分钟
            rep_unit = "分钟"
        else:
            rep_val = round(frt_h, 1)        # 小时
            rep_unit = "小时"
        if random.random() < 0.02:          # ~2% 单位噪声
            rep_unit = "分钟" if rep_unit == "小时" else "小时"
        note = "时间戳倒置（导出异常）" if ts_bad else ""
        # MELI渠道：时间戳按墨西哥城时间(UTC-6)存储
        off = dt.timedelta(hours=-6) if ch_code == "MELI" else dt.timedelta(0)
        tickets.append({
            "工单号": f"TK{tk:06d}", "渠道": c[1], "创建时间": (otime + off).strftime("%Y-%m-%d %H:%M:%S"),
            "首次响应时间": (first_t + off).strftime("%Y-%m-%d %H:%M:%S") if first_t else "",
            "解决时间": (resolve_t + off).strftime("%Y-%m-%d %H:%M:%S") if resolve_t else "",
            "问题分类": tcat, "商品品类": cat, "优先级": wc([("高", .28), ("中", .52), ("低", .20)]),
            "状态": status, "是否测试单": "是" if flag == "测试单" else "否",
            "是否垃圾邮件": "是" if flag == "垃圾邮件" else "否",
            "渠道上报FRT": rep_val, "渠道上报单位": rep_unit, "备注": note,
            "_ch": ch_code, "_frt_h": frt_h if has_first and not ts_bad else None,
            "_res_h": (resolve_t - otime).total_seconds() / 3600 if (resolve_t and not ts_bad) else None,
            "_created_utc": otime,
        })
print(f"tickets: {len(tickets)}")

wb = Workbook(write_only=True)
ws = wb.create_sheet("工单明细")
ws.append(["棉朵BloomBaby · Q3客户体验指标 · 附件01 客服工单系统导出（2025-07-01至09-30创建工单）"])
ws.append(["工单号", "渠道", "创建时间", "首次响应时间", "解决时间", "问题分类", "商品品类",
           "优先级", "状态", "是否测试单", "是否垃圾邮件", "渠道上报FRT", "渠道上报单位", "备注"])
for t in tickets:
    ws.append([t["工单号"], t["渠道"], t["创建时间"], t["首次响应时间"], t["解决时间"],
               t["问题分类"], t["商品品类"], t["优先级"], t["状态"], t["是否测试单"],
               t["是否垃圾邮件"], t["渠道上报FRT"], t["渠道上报单位"], t["备注"]])
ws.append([])
ws.append(["导出说明", "时间戳未标注时区；MercadoLibre渠道工单时间戳为墨西哥城时间(UTC-6)，其余渠道为UTC。",
           "", "", "", "", "", "", "", "", "", "", "", ""])
ws.append(["导出说明", "渠道上报FRT为各渠道客服系统原生上报字段，单位在\"渠道上报单位\"列（分钟/小时混用），仅供参考。",
           "", "", "", "", "", "", "", "", "", "", "", ""])
ws.append(["导出说明", "首次响应时间=首次人工响应时间，自动应答/机器人回复不计入。",
           "", "", "", "", "", "", "", "", "", "", "", ""])
wb.save(f"{OUT}/附件01_客服工单系统导出.xlsx")

# ============================================================
# 附件02 NPS调查原始数据（3个周期sheet）
# ============================================================
print("gen nps ...")
NPS_CHANNELS = [("邮件调查", .45), ("App弹窗", .30), ("妥投卡二维码", .15), ("短信", .10)]
NPS_COUNTRIES = [("US", .38), ("DE", .20), ("UK", .15), ("MX", .15), ("CN", .12)]

def nps_score(dist):
    band = wc(dist)
    if band == "P":
        return random.choice([9, 9, 10, 10, 10])
    if band == "N":
        return random.choice([7, 7, 8, 8])
    return wc([(0, .17), (1, .15), (2, .14), (3, .13), (4, .12), (5, .11), (6, .09),
               (7 - 1, 0)])[:1] if False else random.choices(range(0, 7), weights=[.17, .15, .14, .13, .12, .11, .09])[0]

POS = ["物流很快，宝宝用着放心", "质量不错会回购", "客服响应及时", "包装严实没有破损",
       "价格合理，双11活动划算", "产品符合预期", "发货速度快", "面料柔软宝宝不哭闹"]
NEG = ["物流太慢影响使用", "客服回复太慢", "与描述不符", "纸尿裤漏尿严重", "破损收到差评",
       "退换货流程复杂", "尺寸偏小", "气味刺鼻", "客服机器人看不懂问题", "促销价不如别家"]
NEU = ["一般般，没有特别惊喜", "还可以，物流正常", "中规中矩", "还行", "凑合用"]

def nps_text(score):
    if score >= 9:
        return random.choice(POS)
    if score <= 6:
        return random.choice(NEG)
    return random.choice(NEU)

def gen_nps_rows(period_tag, spec):
    """spec: [(月份, 条数, (promoter_w, passive_w, detractor_w)), ...]"""
    rows = []
    rid = 0
    for month, n, dist in spec:
        mstart = dt.date(2025 if period_tag != "2024Q3" else 2024, month, 1)
        DIM = {1: 31, 2: 29 if (period_tag == "2024Q3" and month == 2) else 28, 3: 31,
               4: 30, 5: 31, 6: 30, 7: 31, 8: 31, 9: 30, 10: 31, 11: 30, 12: 31}
        mend = dt.date(2025 if period_tag != "2024Q3" else 2024, month, DIM[month])
        mdays = []
        dd = mstart
        while dd <= mend:
            mdays.append(dd); dd += dt.timedelta(days=1)
        for _ in range(n):
            rid += 1
            score = nps_score(dist)
            ch = wc(NPS_CHANNELS); co = wc(NPS_COUNTRIES)
            cust = f"C{random.randint(100000, 999999)}"
            rows.append({
                "记录ID": f"NPS{period_tag.replace('Q','q')}-{rid:05d}",
                "客户ID": cust, "日期": rdate(mstart, mend).isoformat(),
                "触达渠道": ch, "国家": co, "评分": score,
                "开放反馈": nps_text(score),
            })
    # 重复提交噪声：同一客户ID两条记录（保留首次）
    for _ in range(7):
        src = random.choice(rows)
        rows.append({"记录ID": f"NPS{period_tag.replace('Q','q')}-D{rid + 1:04d}",
                     "客户ID": src["客户ID"],
                     "日期": (dt.date.fromisoformat(src["日期"]) + dt.timedelta(days=random.randint(1, 20))).isoformat()
                     if period_tag != "2024Q3" else src["日期"],
                     "触达渠道": src["触达渠道"], "国家": src["国家"],
                     "评分": src["评分"], "开放反馈": src["开放反馈"] + "（重复提交）"})
        rid += 1
    # 无效评分噪声
    for _ in range(10):
        rid += 1
        bad = random.choice([11, -1, "", "8.5", "未作答"])
        rows.append({"记录ID": f"NPS{period_tag.replace('Q','q')}-X{rid:04d}",
                     "客户ID": f"C{random.randint(100000,999999)}",
                     "日期": rdate(mstart if spec else Q3S, mend).isoformat() if spec else "2025-08-15",
                     "触达渠道": wc(NPS_CHANNELS), "国家": wc(NPS_COUNTRIES),
                     "评分": bad, "开放反馈": ""})
    return rows

nps_q3 = gen_nps_rows("2025Q3", [(7, 252, (("P", .62), ("N", .185), ("D", .195))),
                                  (8, 248, (("P", .575), ("N", .205), ("D", .22))),
                                  (9, 255, (("P", .53), ("N", .22), ("D", .25)))])
nps_q2 = gen_nps_rows("2025Q2", [(4, 215, (("P", .64), ("N", .18), ("D", .18))),
                                  (5, 215, (("P", .63), ("N", .185), ("D", .185))),
                                  (6, 210, (("P", .60), ("N", .20), ("D", .20)))])
nps_2024q3 = gen_nps_rows("2024Q3", [(7, 145, (("P", .55), ("N", .22), ("D", .23))),
                                       (8, 145, (("P", .545), ("N", .225), ("D", .23))),
                                       (9, 140, (("P", .52), ("N", .235), ("D", .245)))])

wb = Workbook(write_only=True)
for title, rows in [("NPS_2025Q3", nps_q3), ("NPS_2025Q2", nps_q2), ("NPS_2024Q3", nps_2024q3)]:
    ws = wb.create_sheet(title)
    ws.append([f"棉朵BloomBaby · NPS调查原始数据 · {title}（0-10评分+开放反馈）"])
    ws.append(["记录ID", "客户ID", "日期", "触达渠道", "国家", "评分", "开放反馈"])
    for r in rows:
        ws.append([r["记录ID"], r["客户ID"], r["日期"], r["触达渠道"], r["国家"], r["评分"], r["开放反馈"]])
    ws.append([])
    ws.append(["说明", "评分为0-10整数；同一客户ID同期多次提交需按口径去重；评分超出0-10或非整数为无效样本。"])
wb.save(f"{OUT}/附件02_NPS调查原始数据.xlsx")

# ============================================================
# 附件03 CSAT评价记录
# ============================================================
print("gen csat ...")
csat_rows = []
cid = 0
# A. 工单结案回访：抽已解决工单
resolved_tk = [t for t in tickets if t["状态"] == "已解决"]
random.shuffle(resolved_tk)
for t in resolved_tk[:1350]:
    cid += 1
    rdate_s = dt.datetime.strptime(t["解决时间"], "%Y-%m-%d %H:%M:%S") + dt.timedelta(days=random.randint(0, 2), hours=random.randint(0, 20))
    # MELI时间戳为UTC-6存储，回访日期按真实时间：+6h还原后取日期
    if t["_ch"] == "MELI":
        rdate_s += dt.timedelta(hours=6)
    score = random.choices([1, 2, 3, 4, 5], weights=[.025, .065, .135, .36, .415])[0]
    csat_rows.append({
        "评价ID": f"CS{cid:06d}", "来源": "工单结案回访", "关联单号": t["工单号"],
        "渠道": t["渠道"], "国家": "", "日期": rdate_s.strftime("%Y-%m-%d"), "评分": score,
    })
# B. 妥投回访：抽已妥投订单
eligible_orders = [o for o in orders if o["履约状态"] in ("已妥投", "签收异常") and o["妥投时间"]]
random.shuffle(eligible_orders)
for o in eligible_orders[:780]:
    cid += 1
    sdate = o["妥投时间"] + dt.timedelta(days=random.randint(7, 14), hours=random.randint(0, 20))
    score = random.choices([1, 2, 3, 4, 5], weights=[.02, .05, .12, .33, .48])[0]
    csat_rows.append({
        "评价ID": f"CS{cid:06d}", "来源": "妥投回访", "关联单号": o["订单号"],
        "渠道": o["渠道"], "国家": o["国家"], "日期": sdate.strftime("%Y-%m-%d"), "评分": score,
    })
# C. 噪声：无效评分 ~1%
for _ in range(20):
    cid += 1
    csat_rows.append({"评价ID": f"CS{cid:06d}", "来源": random.choice(["工单结案回访", "妥投回访"]),
                      "关联单号": "", "渠道": wc([(c[1], c[2]) for c in CHANNELS]),
                      "国家": wc(NPS_COUNTRIES), "日期": rdate(Q3S, dt.date(2025, 10, 5)).isoformat(),
                      "评分": random.choice([0, 6, "", "5分整"])})
# D. 重复评价噪声：同一关联单号两条（保留最新）
for _ in range(12):
    src = random.choice(csat_rows)
    if not src["关联单号"]:
        continue
    cid += 1
    base = dt.date.fromisoformat(src["日期"])
    csat_rows.append({"评价ID": f"CS{cid:06d}", "来源": src["来源"], "关联单号": src["关联单号"],
                      "渠道": src["渠道"], "国家": src["国家"],
                      "日期": (base + dt.timedelta(days=random.randint(1, 5))).isoformat() if base < dt.date(2025, 9, 28) else src["日期"],
                      "评分": random.choices([1, 2, 3, 4, 5], weights=[.02, .05, .12, .33, .48])[0]})
# 打乱
random.shuffle(csat_rows)
wb = Workbook(write_only=True)
ws = wb.create_sheet("CSAT评价")
ws.append(["棉朵BloomBaby · Q3客户体验指标 · 附件03 CSAT评价记录（2025-07-01至10-05回收）"])
ws.append(["评价ID", "来源", "关联单号", "渠道", "国家", "日期", "评分"])
for r in csat_rows:
    ws.append([r["评价ID"], r["来源"], r["关联单号"], r["渠道"], r["国家"], r["日期"], r["评分"]])
ws.append([])
ws.append(["说明", "评分为1-5整数；同一关联单号（工单号/订单号）多次评价按口径去重保留最新；越界评分为无效样本。"])
wb.save(f"{OUT}/附件03_CSAT评价记录.xlsx")

# ============================================================
# 附件05 退货退款记录
# ============================================================
print("gen returns ...")
RETURN_REASONS = {
    "退货退款": [("物流破损/丢件", .17), ("商品质量问题", .15), ("与描述不符", .13), ("尺码/尺寸不符", .12),
                 ("不想要了", .17), ("收到错误商品", .08), ("缺件/少发", .06), ("过敏/安全顾虑", .05), ("其他", .07)],
    "换货": [("尺码/尺寸不符", .34), ("颜色/款式不符", .20), ("商品质量问题", .14), ("与描述不符", .11),
             ("物流破损/丢件", .06), ("其他", .15)],
    "仅退款": [("物流丢件赔付", .58), ("大促活动补偿", .22), ("商品质量补偿", .10), ("其他", .10)],
}
LOCAL_PER_USD = {"USD": 1.0, "EUR": 0.92, "GBP": 0.79, "MXN": 17.5, "CNY": 7.10}

delivered_pool = [o for o in orders if o["履约状态"] in ("已妥投", "签收异常") and o["妥投时间"]
                  and o["妥投时间"].date() <= dt.date(2025, 9, 5)]
late_pool = [o for o in orders if o["履约状态"] in ("已妥投", "签收异常") and o["妥投时间"]
             and dt.date(2025, 8, 15) <= o["妥投时间"].date() <= dt.date(2025, 9, 18)]
random.shuffle(delivered_pool); random.shuffle(late_pool)

# 品类差异化退货倾向（大件/床品高，洗护低）——按池内品类订单数×倾向抽样
CAT_RET_W = {"尿裤湿巾": .072, "喂养瓶具": .082, "床品家居": .090, "洗护个护": .061,
             "早教玩具": .077, "大件出行": .125}
cat_pools = {}
for cat in CATS:
    cat_pools[cat] = [o for o in delivered_pool if o["品类"] == cat]
    random.shuffle(cat_pools[cat])

returns = []
rid = 0
used_orders = set()
def add_return(o, rtype, lag_days, multi_ok=True):
    global rid
    n_rows = 2 if (rtype == "退货退款" and multi_ok and random.random() < 0.07) else 1
    for k in range(n_rows):
        rid += 1
        reason = wc(RETURN_REASONS[rtype])
        adate = o["妥投时间"].date() + dt.timedelta(days=random.randint(*lag_days))
        status = wc([("已完成", .90), ("审核中", .07), ("已拒绝", .03)]) if rtype != "仅退款" else \
                 wc([("已完成", .85), ("审核中", .10), ("已拒绝", .05)])
        cat = o["品类"]
        price_usd = CATS[cat]["price_usd"] * random.uniform(0.75, 1.15)
        amt_local = round(price_usd * LOCAL_PER_USD[o["币种"]] * o["件数"] * random.uniform(0.82, 1.0), 2)
        if status == "已拒绝" or rtype == "换货":
            actual = 0.0
        else:
            actual = amt_local
        apply_amt = amt_local if rtype != "换货" else 0.0
        sku = o["SKU"] if k == 0 else random.choice(CATS[cat]["skus"])
        returns.append({
            "退货单号": f"TH{rid:06d}", "订单号": o["订单号"], "SKU": sku, "品类": cat,
            "渠道": o["渠道"], "国家": o["国家"], "币种": o["币种"], "类型": rtype,
            "原因码": reason, "申请日期": adate.isoformat(), "件数": o["件数"] if k == 0 else 1,
            "申请退款金额": apply_amt, "实际退款金额": actual, "状态": status,
        })

# 退货退款主池：按品类倾向抽样，妥投≤9/5，滞后3-25天 → 申请基本落在Q3
ret_main = []
for cat, plist in cat_pools.items():
    n = int(round(len(plist) * CAT_RET_W[cat]))
    for o in plist[:n]:
        ret_main.append(o); used_orders.add(o["订单号"])
for o in ret_main:
    add_return(o, "退货退款", (3, 25))
# Q4申请噪声：妥投8/15-9/18，滞后28-45天 → 申请跨9/30边界（避开已用订单）
late_avail = [o for o in late_pool if o["订单号"] not in used_orders]
for o in late_avail[:140]:
    add_return(o, "退货退款", (28, 45)); used_orders.add(o["订单号"])
# 换货：从剩余已妥投订单抽样（不与退货退款同单）
swap_pool = [o for o in delivered_pool if o["订单号"] not in used_orders]
random.shuffle(swap_pool)
for o in swap_pool[:440]:
    add_return(o, "换货", (3, 20), multi_ok=False); used_orders.add(o["订单号"])
# 仅退款（含签收异常单）
rf_pool = [o for o in delivered_pool if o["订单号"] not in used_orders]
random.shuffle(rf_pool)
for o in rf_pool[:190]:
    add_return(o, "仅退款", (1, 15), multi_ok=False); used_orders.add(o["订单号"])
random.shuffle(returns)
print(f"return rows: {len(returns)}")

wb = Workbook(write_only=True)
ws = wb.create_sheet("退货退款")
ws.append(["棉朵BloomBaby · Q3客户体验指标 · 附件05 退货退款记录（申请日期2025-07-01至10-15）"])
ws.append(["退货单号", "订单号", "SKU", "品类", "渠道", "国家", "币种", "类型", "原因码",
           "申请日期", "件数", "申请退款金额", "实际退款金额", "状态"])
for r in returns:
    ws.append([r["退货单号"], r["订单号"], r["SKU"], r["品类"], r["渠道"], r["国家"], r["币种"],
               r["类型"], r["原因码"], r["申请日期"], r["件数"], r["申请退款金额"],
               r["实际退款金额"], r["状态"]])
ws.append([])
ws.append(["口径提示", "类型∈{退货退款,换货,仅退款}；仅退款为未退货的补偿性退款（丢件赔付/活动补偿等）。"])
ws.append(["口径提示", "申请日期为退货/退款申请创建日期；本表含Q4初申请记录，统计Q3指标时须按申请日期过滤。"])
ws.append(["口径提示", "实际退款金额为原币金额，币种见\"币种\"列；已拒绝与换货记录实际退款金额为0。"])
wb.save(f"{OUT}/附件05_退货退款记录.xlsx")

# 存中间结果供核对
import pickle
with open("/Users/pray/project/xpert/answers/7705056353157861171/tmp/gen_state.pkl", "wb") as f:
    pickle.dump({"orders": orders, "tickets": tickets, "returns": returns,
                 "nps_q3": nps_q3, "nps_q2": nps_q2, "nps_2024q3": nps_2024q3,
                 "csat_rows": csat_rows}, f)
print("done. state saved.")

