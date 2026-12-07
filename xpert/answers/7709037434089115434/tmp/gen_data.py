#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037434089115434 商品下架与召回协同工作流 > 跟踪受影响客户处置
SKU：BF-150 智能恒温奶瓶（承接审批编号XL-2025-058，2025-11-28批准下架召回）
跟踪基准日：2025-01-15。生成 attachments 5份 + deliverables 1份 + tmp/stats.json
订单明细与任务C(7705056716090904362)渠道×月度销量完全一致（同一组常量）。
"""
import json, os, sys, hashlib, datetime
sys.path.insert(0, "/Users/pray/project/xpert/tmp")
import openpyxl
from xlsx_common import style_header, autowidth, write_title, pct, wrap_all

BASE = "/Users/pray/project/xpert/answers/7709037434089115434"
ATT = os.path.join(BASE, "attachments")
DEL = os.path.join(BASE, "deliverables")
TMP = os.path.join(BASE, "tmp")

SKU = "BF-150"; NAME = "智能恒温奶瓶"
ASP = 92.0; APPROVAL_NO = "XL-2025-058"
BASE_DATE = datetime.date(2025, 12, 15)

# ============ 与任务C一致的渠道×月度销量（件数） ============
CH = ["Amazon US", "Amazon EU", "Shopify独立站", "TikTok Shop", "Mercado Libre墨西哥", "天猫国际/京东国际", "线下门店"]
SALES = {
    "Amazon US": (112, 118, 126),
    "Amazon EU": (58, 62, 66),
    "Shopify独立站": (41, 44, 46),
    "TikTok Shop": (35, 37, 40),
    "Mercado Libre墨西哥": (26, 28, 30),
    "天猫国际/京东国际": (17, 18, 19),
    "线下门店": (14, 15, 16),
}
MONTHS = ["2025-09", "2025-10", "2025-11"]
MONTH_DAYS = {"2025-09": 30, "2025-10": 31, "2025-11": 30}
MONTHLY_ORDERS = {(c, m): round(u * 0.952) for c in CH for m, u in zip(MONTHS, SALES[c])}
TOT_UNITS = sum(sum(v) for v in SALES.values())     # ~1,000
TOT_ORDERS = sum(MONTHLY_ORDERS.values())           # ~900

# ============ 规则参数（附件02） ============
TIER_BASE = {"Amazon EU": 0, "Amazon US": 1, "Shopify独立站": 1, "TikTok Shop": 1,
             "Mercado Libre墨西哥": 2, "天猫国际/京东国际": 2, "线下门店": 2}
TIER_NAME = {0: "P0", 1: "P1", 2: "P2"}
NOTIFY_BATCH = {0: "2025-12-04", 1: "2025-12-07", 2: "2025-12-11"}
NOTIFY_DEADLINE = {0: "2025-12-05", 1: "2025-12-08", 2: "2025-12-12"}
RESP_SLA_D = {0: 3, 1: 5, 2: 10}
DISPO_SLA_D = {0: 7, 1: 14, 2: 21}
EXCHANGE_ARRIVE = datetime.date(2026, 1, 15)   # 改进批次到货日
COST_REFUND_UNIT = 100.0   # 退款-退货：92退款+8运费（非FBA）；FBA渠道运费平台承担→92
COST_REFUND_FBA = 92.0
COST_EXCHANGE = 62.0       # 换货：新品成本45+物流17
NONFBA_CH = {"Shopify独立站", "TikTok Shop", "Mercado Libre墨西哥", "天猫国际/京东国际", "线下门店"}

def h(order_id, salt=""):
    return int(hashlib.md5(f"{order_id}|{salt}".encode()).hexdigest()[:8], 16)

def d(s):
    return datetime.date.fromisoformat(s)

# ============ 生成订单 ============
orders = []
seq = 0
for c in CH:
    for i, m in enumerate(MONTHS):
        n_units = SALES[c][i]; n_ord = MONTHLY_ORDERS[(c, m)]
        extra = n_units - n_ord
        n3 = extra // 5
        n2 = extra - 2 * n3
        qtys = [3] * n3 + [2] * n2 + [1] * (n_ord - n3 - n2)
        assert sum(qtys) == n_units and len(qtys) == n_ord
        days = MONTH_DAYS[m]
        for j, q in enumerate(qtys):
            seq += 1
            oid = f"BF-{seq:05d}"
            day = 1 + (j * days) // n_ord + (h(oid, "d") % 3)
            if day > days: day = days
            if c == "Mercado Libre墨西哥":
                mn = int(m.split("-")[1])
                odate = f"{day:02d}/{mn:02d}/2025"          # dd/mm/yyyy 噪声
            else:
                odate = f"{m}-{day:02d}"
            orders.append(dict(oid=oid, odate=odate, ch=c, qty=q))
assert len(orders) == TOT_ORDERS

# 国家/金额
COUNTRY = {"Amazon US": ["US"], "Amazon EU": ["DE", "DE", "UK"], "Shopify独立站": ["US", "US", "DE"],
           "TikTok Shop": ["US", "US", "UK"], "Mercado Libre墨西哥": ["MX"],
           "天猫国际/京东国际": ["CN"], "线下门店": ["US", "CN"]}
for o in orders:
    opts = COUNTRY[o["ch"]]
    o["country"] = opts[h(o["oid"], "cty") % len(opts)]
    o["amount"] = round(o["qty"] * ASP, 2)

# ============ 优先级（派生） ============
for o in orders:
    t = TIER_BASE[o["ch"]]
    if o["qty"] >= 3 and t > 0: t -= 1
    o["tier"] = t

# ============ 通知状态 ============
NOTIFY_RULE = {0: [(965, "已通知"), (990, "通知异常-重试中"), (1000, "未通知")],
               1: [(930, "已通知"), (970, "通知异常-重试中"), (1000, "未通知")],
               2: [(860, "已通知"), (940, "通知异常-重试中"), (1000, "未通知")]}
RETRY_DATE = {0: "2025-12-06", 1: "2025-12-09", 2: "2025-12-13"}
UNSENT_NOTE = {0: "排期2025-12-13", 1: "排期2025-12-13", 2: "排期2025-12-15"}
for o in orders:
    t = o["tier"]; r = h(o["oid"], "ntf") % 1000
    for thr, st in NOTIFY_RULE[t]:
        if r < thr:
            o["notify_st"] = st; break
    if o["notify_st"] == "已通知":
        o["notify_dt"] = NOTIFY_BATCH[t]
        o["notify_note"] = ""
    elif o["notify_st"] == "通知异常-重试中":
        o["notify_dt"] = RETRY_DATE[t]
        o["notify_note"] = "邮件退信/平台推送失败，重试中"
    else:
        o["notify_dt"] = ""
        o["notify_note"] = UNSENT_NOTE[t]

# ============ 数据噪声-1：5单P1通知迟到（在响应/处置生成前改写通知日，保证时间线一致） ============
late_ntf = [o for o in orders if o["notify_st"] == "已通知" and o["tier"] == 1][:5]
for o in late_ntf:
    o["notify_dt"] = "2025-12-09"; o["notify_note"] = "重试后送达（晚于批次截止日）"

# ============ 响应 ============
RESP_PROB = {0: 88, 1: 70, 2: 42}
for o in orders:
    if o["notify_st"] != "已通知":
        o["resp"] = "不适用"; o["resp_dt"] = ""; continue
    t = o["tier"]; nd = d(o["notify_dt"]); elapsed = (BASE_DATE - nd).days
    if h(o["oid"], "rsp") % 100 < RESP_PROB[t]:
        delay = 1 + h(o["oid"], "dl") % elapsed
        rd = nd + datetime.timedelta(days=delay)
        o["resp"] = "已响应"
        o["resp_dt"] = rd.isoformat() if rd <= BASE_DATE else ""
        if rd > BASE_DATE:
            o["resp"] = "未回复"
    else:
        o["resp"] = "拒绝沟通" if h(o["oid"], "rj") % 100 < 30 else "未回复"
        o["resp_dt"] = ""

# ============ 处置方式与状态 ============
DISPO_STAT_PROB = {   # 仅退款-退货已响应订单使用；换货单独处理
    0: [(78, "已完成"), (100, "处理中")],
    1: [(32, "已完成"), (74, "处理中"), (100, "未开始")],
    2: [(16, "已完成"), (48, "处理中"), (100, "未开始")],
}
EXC_REASONS = ["退货包装破损拒收", "客户拒收换货", "地址无法投递", "换货缺货延迟", "客户要求升级补偿"]
for o in orders:
    o["method"] = "—"; o["dstat"] = "未开始"; o["done_dt"] = ""; o["exc"] = ""; o["note"] = ""
    if o["notify_st"] != "已通知" or o["resp"] != "已响应":
        if o["notify_st"] == "已通知" and o["resp"] in ("拒绝沟通", "未回复"):
            o["note"] = "已通知未获有效响应"
        continue
    # 已响应：选方式
    o["method"] = "退款-退货" if h(o["oid"], "mth") % 100 < 72 else "换货-供应商直发"
    r = h(o["oid"], "dst") % 100
    if o["method"] == "换货-供应商直发":
        # 改进批次01-15到货，11-15前不可完成
        if r < 84: o["dstat"] = "处理中-换货待发货"
        elif r < 95: o["dstat"] = "未开始-待客户确认退货"
        else:
            o["dstat"] = "异常"; o["exc"] = "1"; o["note"] = EXC_REASONS[h(o["oid"], "ex") % len(EXC_REASONS)]
        continue
    # 退款-退货
    if r < 5:
        o["dstat"] = "异常"; o["exc"] = "1"; o["note"] = EXC_REASONS[h(o["oid"], "ex") % len(EXC_REASONS)]
        continue
    t = o["tier"]
    # 候选完成日=响应日+1~5天；≤基准日→已完成，否则处理中
    rd = d(o["resp_dt"]); cdt = rd + datetime.timedelta(days=1 + h(o["oid"], "cd") % 5)
    if cdt <= BASE_DATE:
        o["dstat"] = "已完成"; o["done_dt"] = cdt.isoformat()
        # 迟完成也允许（SLA判定时比较截止日）
    else:
        o["dstat"] = "处理中-退货在途" if h(o["oid"], "pr") % 100 < 70 else "处理中-退款审核中"

# ============ 数据噪声-2：抽6单"已完成但完成日期缺失" ============
miss_done = [o["oid"] for o in orders if o["dstat"] == "已完成"][:6]
for o in orders:
    if o["oid"] in miss_done:
        o["done_dt"] = ""; o["exc"] = "2"; o["note"] = (o["note"] + ";" if o["note"] else "") + "完成日期缺失待补录"

# ============ SLA判定（派生，deliverable计算） ============
def sla_judge(o):
    t = o["tier"]
    ndl = d(NOTIFY_DEADLINE[t])
    ddl = d(o["notify_dt"]) + datetime.timedelta(days=DISPO_SLA_D[t]) if o["notify_dt"] else None
    # 1) 通知层：未通知/通知异常/通知日期晚于批次截止日 → 通知逾期或进行中
    if o["notify_st"] != "已通知":
        att = d(o["notify_dt"]) if o["notify_dt"] else {0: d("2025-12-13"), 1: d("2025-12-13"), 2: d("2025-12-15")}[t]
        return "通知逾期" if att > ndl else "进行中"
    if d(o["notify_dt"]) > ndl:
        return "通知逾期"
    # 2) 已通知：处置判定
    if o["dstat"] == "已完成" and o["done_dt"]:
        return "达成" if d(o["done_dt"]) <= ddl else "处置逾期"
    if o["dstat"] == "异常":
        return "处置逾期" if BASE_DATE > ddl else "进行中"
    if o["method"] == "换货-供应商直发":
        return "豁免-换货待到货" if ddl < EXCHANGE_ARRIVE else "进行中"
    return "处置逾期" if BASE_DATE > ddl else "进行中"

for o in orders:
    o["sla"] = sla_judge(o)

# ============ 成本口径（派生） ============
def unit_cost(o):
    if o["method"] == "换货-供应商直发":
        return COST_EXCHANGE
    return COST_REFUND_FBA if o["ch"] in ("Amazon US", "Amazon EU") else COST_REFUND_UNIT

for o in orders:
    o["ucost"] = unit_cost(o) * o["qty"]

# ============ 汇总统计 ============
def cnt(pred): return sum(1 for o in orders if pred(o))
stats = {
    "tot_orders": TOT_ORDERS, "tot_units": TOT_UNITS,
    "tier": {TIER_NAME[t]: cnt(lambda o, t=t: o["tier"] == t) for t in (0, 1, 2)},
    "notify": {s: cnt(lambda o, s=s: o["notify_st"] == s) for s in ("已通知", "通知异常-重试中", "未通知")},
    "resp": {s: cnt(lambda o, s=s: o["resp"] == s) for s in ("已响应", "拒绝沟通", "未回复", "不适用")},
    "dstat": {}, "sla": {}, "method": {},
}
for o in orders:
    stats["dstat"][o["dstat"]] = stats["dstat"].get(o["dstat"], 0) + 1
    stats["sla"][o["sla"]] = stats["sla"].get(o["sla"], 0) + 1
    stats["method"][o["method"]] = stats["method"].get(o["method"], 0) + 1
# 成本（已完成含完成日期缺失的6单——成本按已完成口径计，见附件03）
done_cost = sum(o["ucost"] for o in orders if o["dstat"] == "已完成")
pend_cost = sum(o["ucost"] for o in orders if o["dstat"] != "已完成" and o["method"] != "—" and o["resp"] == "已响应")
unreach_cost = sum(o["ucost"] for o in orders if o["method"] == "—")
stats["cost"] = {"done": round(done_cost, 1), "pending": round(pend_cost, 1), "unreach": round(unreach_cost, 1),
                 "total": round(done_cost + pend_cost + unreach_cost, 1)}
print(json.dumps(stats, ensure_ascii=False, indent=1))

# ================= 附件01 受影响客户与处置台账 =================
wb = openpyxl.Workbook()
ws = wb.active; ws.title = "处置台账"
write_title(ws, "BF-150受影响客户处置台账（跟踪基准日2025-12-15，审批编号XL-2025-058）", 16)
ws.append(["订单号", "下单日期", "渠道", "国家", "件数", "金额USD", "通知状态", "通知日期", "客户响应", "响应日期",
           "处置方式", "处置状态", "完成日期", "异常标记", "异常原因", "备注"])
style_header(ws, 2, 16)
for o in orders:
    ws.append([o["oid"], o["odate"], o["ch"], o["country"], o["qty"], o["amount"],
               o["notify_st"], o["notify_dt"], o["resp"], o["resp_dt"],
               o["method"], o["dstat"], o["done_dt"], o["exc"], o["note"], o["notify_note"]])
autowidth(ws, [10, 11, 18, 7, 6, 9, 14, 11, 9, 11, 16, 18, 11, 8, 30, 30]); wrap_all(ws)
wb.save(os.path.join(ATT, "附件01_受影响客户与处置台账.xlsx"))
print("att01")

# ================= 附件02 处置规则与SLA =================
wb = openpyxl.Workbook()
ws = wb.active; ws.title = "优先级与通知规则"
write_title(ws, "受影响客户分级与通知规则（RR-2025）", 5)
ws.append(["规则", "内容", "", "", ""]); style_header(ws, 2, 5)
for r in [
    ("RR-01 优先级", "P0=Amazon EU（欧盟GPSR辖区）；P1=Amazon US/Shopify独立站/TikTok Shop；P2=Mercado Libre墨西哥/天猫国际/京东国际/线下门店；订单件数≥3升一级（P2→P1→P0）", "", "", ""),
    ("RR-02 通知批次", "P0→2025-12-04；P1→2025-12-07；P2→2025-12-11；截止日P0=12-05/P1=12-08/P2=12-12", "", "", ""),
    ("RR-03 响应SLA", "自通知日起：P0=72h(3天)、P1=5天、P2=10天；逾期未响应升级至渠道运营经理人工跟进", "", "", ""),
    ("RR-04 处置SLA", "自通知日起：P0=7天、P1=14天、P2=21天完成退款或换货", "", "", ""),
    ("RR-05 处置方式", "全额退款（退货）为默认；客户可选换货（供应商直发改进批次，2026-01-15起到货）；安全召回不设仅退款不退货", "", "", ""),
    ("RR-06 异常处理", "退货破损/拒收/地址异常→升级供应链+客服48h内判定；换货缺货→顺延至改进批次到货后统一发货", "", "", ""),
    ("RR-07 数据口径", "优先级/SLA判定由渠道+件数+通知/响应/完成日期派生，台账不含预判字段；ML渠道下单日期为dd/mm/yyyy格式", "", "", ""),
]: ws.append(list(r))
for rr in ws.iter_rows(min_row=2):
    for c in rr: c.alignment = openpyxl.styles.Alignment(wrap_text=True, vertical="top")
autowidth(ws, [16, 120])

ws2 = wb.create_sheet("SLA判定口径")
write_title(ws2, "SLA判定口径（跟踪表' SLA判定'列权威规则）", 4)
ws2.append(["判定值", "条件", "说明", ""]); style_header(ws2, 2, 4)
for r in [
    ("达成", "处置状态=已完成 且 完成日期≤通知日+处置SLA天数", "含迟到送达但按时完成的情形", ""),
    ("处置逾期", "已通知且处置截止日已过未完成（处理中/未开始/异常/完成日晚于截止日）", "截止日=通知日期+{P0:7,P1:14,P2:21}天", ""),
    ("通知逾期", "未通知或通知异常，且最近一次发送/重试/排期日>通知截止日；或已通知但通知日期>通知批次截止日", "通知截止日=P0:12-05/P1:12-08/P2:12-12", ""),
    ("进行中", "已通知、处置截止日未到且未完成（含未响应但未到响应/处置期）", "截止日=通知日期+处置SLA天数", ""),
    ("豁免-换货待到货", "处置方式=换货-供应商直发 且 处置截止日<2026-01-15（改进批次到货前不可完成）", "物理不可完成，不计逾期", ""),
]: ws2.append(list(r))
for rr in ws2.iter_rows(min_row=2):
    for c in rr: c.alignment = openpyxl.styles.Alignment(wrap_text=True, vertical="top")
autowidth(ws2, [18, 90, 50, 6]); wrap_all(ws2)
wb.save(os.path.join(ATT, "附件02_处置规则与SLA.xlsx"))
print("att02")

# ================= 附件03 成本参数与核销口径 =================
wb = openpyxl.Workbook()
ws = wb.active; ws.title = "成本参数"
write_title(ws, "客户处置成本参数（CC-2025）", 4)
ws.append(["参数", "数值", "适用", "说明"]); style_header(ws, 2, 4)
for r in [
    ("退款单价", "92 USD/件", "全渠道", "近90天实际成交均价（含税前）"),
    ("非FBA退货运费补贴", "8 USD/件", "Shopify/TikTok/ML/天猫京东/线下", "客户退货运费品牌承担"),
    ("FBA逆向物流", "0（平台承担）", "Amazon US/EU", "平台承担退货运费，另计0.5USD/件FBA处理费（已在审批测算）"),
    ("换货件成本", "62 USD/件", "换货-供应商直发", "改进批次新品成本45+干线/尾程物流17"),
    ("核销口径-已完成", "Σ已完成订单×件数×单位成本", "退款件=92(+8非FBA)；换货件=62", "完成日期缺失的'已完成'订单计入数据异常，成本仍按已完成计"),
    ("敞口口径-处理中", "Σ处理中订单×件数×单位成本", "同上", "截至基准日未完成的预计成本"),
    ("敞口口径-未触达", "Σ未通知/通知异常/未响应订单×件数×退款口径成本", "未选方式按退款-退货口径（92+8非FBA）", "乐观情形下限"),
    ("换货件时点", "2026-01-15起到货", "供应商改进批次", "换货SLA豁免依据"),
]: ws.append(list(r))
autowidth(ws, [24, 40, 40, 60]); wrap_all(ws)
wb.save(os.path.join(ATT, "附件03_成本参数与核销口径.xlsx"))
print("att03")

# ================= 附件04 渠道通知回执汇总 =================
wb = openpyxl.Workbook()
ws = wb.active; ws.title = "渠道回执汇总"
write_title(ws, "分渠道客户通知回执汇总（截至2025-12-15）", 8)
ws.append(["渠道", "受影响订单数", "已通知", "通知异常-重试中", "未通知", "送达率(已通知/订单数)", "平台回执状态", "备注"])
style_header(ws, 2, 8)
ch_stats = {}
for o in orders:
    s = ch_stats.setdefault(o["ch"], {"n": 0, "已通知": 0, "通知异常-重试中": 0, "未通知": 0})
    s["n"] += 1; s[o["notify_st"]] += 1
notes = {"Amazon US": "平台召回通知+邮件双通道", "Amazon EU": "GPSR召回通知，BVL预警已提交",
         "Shopify独立站": "邮件+站内信，送达证据已归档", "TikTok Shop": "平台私信+短信，达人侧同步",
         "Mercado Libre墨西哥": "平台站内信+西语邮件", "天猫国际/京东国际": "平台报备+站内信",
         "线下门店": "会员电话/到店登记，覆盖率受限"}
for c in CH:
    s = ch_stats[c]
    ws.append([c, s["n"], s["已通知"], s["通知异常-重试中"], s["未通知"], pct(s["已通知"], s["n"]), "已回执", notes[c]])
ws.append(["合计", TOT_ORDERS, stats["notify"]["已通知"], stats["notify"]["通知异常-重试中"], stats["notify"]["未通知"], pct(stats["notify"]["已通知"], TOT_ORDERS), "—", ""])
for c in ws[ws.max_row]: c.font = openpyxl.styles.Font(bold=True)
autowidth(ws, [20, 12, 10, 16, 10, 20, 14, 50]); wrap_all(ws)
wb.save(os.path.join(ATT, "附件04_渠道通知回执汇总.xlsx"))
print("att04")

# ================= 附件05 数据口径说明 =================
wb = openpyxl.Workbook()
ws = wb.active; ws.title = "口径说明"
write_title(ws, "处置台账口径说明", 2)
ws.append(["字段/规则", "口径"]); style_header(ws, 2, 2)
for a, b in [
    ("订单粒度", "按订单跟踪（一单一客户假设）；受影响范围=90天窗口全部BF-150订单（批次无法逐单验证，全部通知）"),
    ("优先级", "附件02 RR-01：渠道分级P0/P1/P2，件数≥3升一级；台账不含该字段，由渠道+件数派生"),
    ("通知状态", "已通知=送达成功；通知异常-重试中=送达失败重试；未通知=尚未发送（备注含排期）"),
    ("客户响应", "已响应=客户明确选择退款或换货；拒绝沟通=明确拒绝；未回复=已送达未答复；不适用=未通知"),
    ("处置方式", "退款-退货=全额退款并退回旧机；换货-供应商直发=供应商寄改进批次新品（2026-01-15起到货）"),
    ("处置状态", "已完成/处理中-退货在途/处理中-退款审核中/处理中-换货待发货/未开始-待客户确认退货/未开始/异常"),
    ("完成日期", "退款=退款到账确认日；换货=客户签收新机日（01-15前不可能有换货已完成）"),
    ("异常标记", "1=处置异常；2=数据异常（已完成但完成日期缺失）；空=正常"),
    ("下单日期格式", "Mercado Libre墨西哥渠道为dd/mm/yyyy，其余渠道为yyyy-mm-dd；金额USD统一折算（成交均价92USD/件）"),
    ("SLA判定", "严格按附件02'SLA判定口径'表执行；换货订单处置截止日在01-15前的判'豁免-换货待到货'"),
    ("成本核销", "已完成=Σqty×单位成本；处理中/未触达敞口按附件03口径；换货件=62USD/件"),
    ("跟踪基准日", "2025-12-15；审批编号XL-2025-058（2025-11-28批准）"),
]: ws.append([a, b])
autowidth(ws, [18, 120]); wrap_all(ws)
wb.save(os.path.join(ATT, "附件05_数据口径说明.xlsx"))
print("att05")

# ================= Deliverable 跟踪表 =================
wb = openpyxl.Workbook()
ws = wb.active; ws.title = "跟踪总览"
write_title(ws, "BF-150受影响客户处置跟踪总览（基准日2025-12-15）", 4)
ws.append(["指标", "数值", "口径", "备注"]); style_header(ws, 2, 4)
ntf_ok = stats["notify"]["已通知"]; ntf_bad = stats["notify"]["通知异常-重试中"]; ntf_none = stats["notify"]["未通知"]
resp_ok = stats["resp"]["已响应"]
done = stats["dstat"].get("已完成", 0)
tier_p0 = stats["tier"]["P0"]; tier_p1 = stats["tier"]["P1"]; tier_p2 = stats["tier"]["P2"]
sla_ach = stats["sla"].get("达成", 0); sla_late = stats["sla"].get("处置逾期", 0) + stats["sla"].get("通知逾期", 0)
sla_prog = stats["sla"].get("进行中", 0); sla_exempt = stats["sla"].get("豁免-换货待到货", 0)
for r in [
    ("受影响订单总数", TOT_ORDERS, "90天窗口全部订单", f"件数合计{TOT_UNITS:,}件"),
    ("优先级分布", f"P0={tier_p0} / P1={tier_p1} / P2={tier_p2}", "RR-01渠道+件数≥3升档", "占比" + pct(tier_p0, TOT_ORDERS) + "P0"),
    ("通知覆盖", f"已通知{ntf_ok} / 异常{ntf_bad} / 未通知{ntf_none}", "已通知/总订单", "覆盖率" + pct(ntf_ok, TOT_ORDERS)),
    ("客户响应", f"已响应{resp_ok} / 拒绝{stats['resp']['拒绝沟通']} / 未回复{stats['resp']['未回复']}", "已通知订单中", "响应率" + pct(resp_ok, ntf_ok) + "（分母=已通知" + str(ntf_ok) + "）"),
    ("处置完成", f"已完成{done} / 处理中{sum(v for k,v in stats['dstat'].items() if k.startswith('处理中'))} / 未开始{stats['dstat'].get('未开始',0)+stats['dstat'].get('未开始-待客户确认退货',0)} / 异常{stats['dstat'].get('异常',0)}", "处置状态分布", "完成率" + pct(done, TOT_ORDERS) + "（分母=总订单" + str(TOT_ORDERS) + "）"),
    ("SLA达成", f"达成{sla_ach} / 逾期{sla_late} / 进行中{sla_prog} / 豁免{sla_exempt}", "附件02 SLA判定口径", "达成率" + pct(sla_ach, TOT_ORDERS) + "（分母=总订单" + str(TOT_ORDERS) + "）"),
    ("已核销成本", f"{stats['cost']['done']:,.1f} USD", "已完成订单×件数×单位成本", "退款92(+8非FBA)/换货62"),
    ("待处置敞口", f"{stats['cost']['pending']+stats['cost']['unreach']:,.1f} USD", "处理中+未触达预计成本", "其中未触达" + f"{stats['cost']['unreach']:,.1f}"),
    ("预计总成本", f"{stats['cost']['total']:,.1f} USD", "已核销+敞口合计", "与审批测算口径衔接（处置窗口内）"),
]: ws.append(list(r))
autowidth(ws, [18, 60, 40, 50]); wrap_all(ws)

ws2 = wb.create_sheet("客户处置明细")
write_title(ws2, f"客户处置明细（{TOT_ORDERS}单，优先级/SLA判定为派生字段）", 19)
ws2.append(["订单号", "下单日期", "渠道", "国家", "件数", "金额USD", "优先级", "通知状态", "通知日期", "客户响应", "响应日期",
            "处置方式", "处置状态", "完成日期", "处置截止日", "SLA判定", "单位成本USD", "成本USD", "异常/备注"])
style_header(ws2, 2, 19)
for o in orders:
    ddl = ""
    if o["notify_dt"]:
        ddl = (d(o["notify_dt"]) + datetime.timedelta(days=DISPO_SLA_D[o["tier"]])).isoformat()
    ws2.append([o["oid"], o["odate"], o["ch"], o["country"], o["qty"], o["amount"], TIER_NAME[o["tier"]],
                o["notify_st"], o["notify_dt"], o["resp"], o["resp_dt"], o["method"], o["dstat"], o["done_dt"], ddl,
                o["sla"], round(o["ucost"] / o["qty"], 2), o["ucost"], (o["note"] or o["notify_note"])])
autowidth(ws2, [10, 11, 18, 7, 6, 9, 8, 14, 11, 9, 11, 16, 18, 11, 11, 14, 11, 9, 40]); wrap_all(ws2)

ws3 = wb.create_sheet("分层与渠道汇总")
write_title(ws3, "优先级×处置状态 / 渠道×通知状态 汇总", 14)
ws3.append(["维度", "类别", "订单数", "件数", "已通知", "已响应", "已完成", "处理中", "未开始", "异常", "达成", "逾期", "进行中", "豁免"])
style_header(ws3, 2, 14)
dstat_keys = ["已完成", "处理中-退货在途", "处理中-退款审核中", "处理中-换货待发货", "未开始", "未开始-待客户确认退货", "异常"]
for tname in ["P0", "P1", "P2"]:
    sub = [o for o in orders if TIER_NAME[o["tier"]] == tname]
    ws3.append(["优先级", tname, len(sub), sum(o["qty"] for o in sub),
                sum(1 for o in sub if o["notify_st"] == "已通知"), sum(1 for o in sub if o["resp"] == "已响应"),
                sum(1 for o in sub if o["dstat"] == "已完成"), sum(1 for o in sub if o["dstat"].startswith("处理中")),
                sum(1 for o in sub if o["dstat"].startswith("未开始")), sum(1 for o in sub if o["dstat"] == "异常"),
                sum(1 for o in sub if o["sla"] == "达成"), sum(1 for o in sub if o["sla"] in ("处置逾期", "通知逾期")),
                sum(1 for o in sub if o["sla"] == "进行中"), sum(1 for o in sub if o["sla"] == "豁免-换货待到货")])
for c in CH:
    sub = [o for o in orders if o["ch"] == c]
    ws3.append(["渠道", c, len(sub), sum(o["qty"] for o in sub),
                sum(1 for o in sub if o["notify_st"] == "已通知"), sum(1 for o in sub if o["resp"] == "已响应"),
                sum(1 for o in sub if o["dstat"] == "已完成"), sum(1 for o in sub if o["dstat"].startswith("处理中")),
                sum(1 for o in sub if o["dstat"].startswith("未开始")), sum(1 for o in sub if o["dstat"] == "异常"),
                sum(1 for o in sub if o["sla"] == "达成"), sum(1 for o in sub if o["sla"] in ("处置逾期", "通知逾期")),
                sum(1 for o in sub if o["sla"] == "进行中"), sum(1 for o in sub if o["sla"] == "豁免-换货待到货")])
autowidth(ws3, [8, 20, 9, 8, 9, 9, 9, 9, 9, 8, 8, 8, 9, 9]); wrap_all(ws3)

ws4 = wb.create_sheet("成本核销")
write_title(ws4, "成本核销（口径=附件03）", 5)
ws4.append(["类别", "订单数", "件数", "单位成本口径", "金额USD"]); style_header(ws4, 2, 5)
refund_done = [o for o in orders if o["dstat"] == "已完成" and o["method"] == "退款-退货"]
exch_done = [o for o in orders if o["dstat"] == "已完成" and o["method"] == "换货-供应商直发"]
pend = [o for o in orders if o["dstat"] != "已完成" and o["method"] != "—" and o["resp"] == "已响应"]
unreach = [o for o in orders if o["method"] == "—"]
for name, sub, note in [
    ("已核销-退款", refund_done, "退款92(+8非FBA)"),
    ("已核销-换货", exch_done, "换货62/件（注：换货01-15前不可完成，此行理论为0）",),
    ("待处置敞口-处理中", pend, "处理中订单预计成本"),
    ("待处置敞口-未触达", unreach, "未选方式按退款口径"),
]:
    ws4.append([name, len(sub), sum(o["qty"] for o in sub), note, round(sum(o["ucost"] for o in sub), 1)])
ws4.append(["合计", "", "", "", round(stats["cost"]["total"], 1)])
for c in ws4[ws4.max_row]: c.font = openpyxl.styles.Font(bold=True)
ws4.append([]); ws4.append(["说明", "换货件2026-01-15前不可完成，故'已核销-换货'恒为0属正常；未触达敞口按退款口径为保守下限", "", "", ""])
for c in ws4[ws4.max_row]: c.alignment = openpyxl.styles.Alignment(wrap_text=True, vertical="top")
autowidth(ws4, [24, 10, 8, 50, 14]); wrap_all(ws4)

ws5 = wb.create_sheet("例外清单")
write_title(ws5, "异常与数据质量清单（截至基准日）", 7)
ws5.append(["类型", "订单数", "涉及件数", "主要原因", "处置建议", "责任人", "时限"])
style_header(ws5, 2, 7)
exc_orders = [o for o in orders if o["dstat"] == "异常" or o["exc"]]
data_exc = [o for o in orders if o["exc"] == "2"]
dispo_exc = [o for o in orders if o["dstat"] == "异常"]
unreach_p0 = [o for o in orders if o["tier"] == 0 and o["notify_st"] != "已通知"]
for r in [
    ("处置异常", len(dispo_exc), sum(o["qty"] for o in dispo_exc), "退货破损拒收/客户拒收/地址无法投递/换货缺货/要求升级补偿", "升级供应链+客服48h判定，必要时法务介入", "客服主管+供应链", "48h"),
    ("数据异常-完成日期缺失", len(data_exc), sum(o["qty"] for o in data_exc), "处置状态=已完成但完成日期字段缺失", "补录完成日期后重判SLA；成本已按已完成计", "客服数据专员", "24h"),
    ("P0未触达", len(unreach_p0), sum(o["qty"] for o in unreach_p0), "通知异常重试中/未通知，欧盟合规辖区", "升级人工电话通知+平台工单催办", "海外运营-欧洲", "24h"),
    ("通知逾期", stats["sla"].get("通知逾期", 0), "—", "通知日期晚于批次截止日或重试/排期超期", "复盘通知批次执行，优化推送通道", "渠道运营经理", "本周"),
    ("换货待到货", stats["sla"].get("豁免-换货待到货", 0), "—", "改进批次2026-01-15到货前物理不可完成", "01-15后统一发货并回访签收", "供应链+客服", "01-15后"),
]: ws5.append(list(r))
autowidth(ws5, [24, 10, 12, 60, 40, 20, 14]); wrap_all(ws5)

ws6 = wb.create_sheet("口径说明")
write_title(ws6, "跟踪表口径说明", 2)
ws6.append(["项目", "口径"]); style_header(ws6, 2, 2)
for a, b in [
    ("跟踪范围", f"90天窗口全部BF-150订单{TOT_ORDERS}单/{TOT_UNITS:,}件（与审批测算一致）"),
    ("优先级", "附件02 RR-01；台账明细列已给出派生结果"),
    ("SLA判定", "附件02 SLA判定口径表；截止日=通知日期+处置SLA天数"),
    ("响应率分母", "已通知订单数（不含通知异常/未通知）"),
    ("完成率分母", f"受影响订单总数{TOT_ORDERS}"),
    ("成本", "已核销=已完成订单成本；敞口=处理中+未触达预计成本；单位成本见附件03"),
    ("数据噪声", "ML渠道日期dd/mm/yyyy；6单完成日期缺失（异常标记2）；5单通知迟到（重试后送达）"),
    ("跟踪基准日", "2025-12-15；审批编号XL-2025-058"),
]: ws6.append([a, b])
autowidth(ws6, [16, 120]); wrap_all(ws6)
wb.save(os.path.join(DEL, "BF-150受影响客户处置跟踪表.xlsx"))
print("deliverable done")

json.dump(stats, open(os.path.join(TMP, "stats.json"), "w"), ensure_ascii=False, indent=1, default=str)
