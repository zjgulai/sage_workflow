#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037477777084196 商品下架与召回协同工作流 > 跟踪受影响客户处置
SKU：NB-DB01系列纸尿裤（NB-DB01日用/NB-DB02夜用/NB-Pull拉拉裤）批次NB2511A
  ——2025-11-20三方抽检发现游离甲醛0.98mg/kg超国标限值0.5mg/kg，召回审批
  XL-2025-072于2025-11-27批准，全渠道下架。
跟踪基准日：2025-12-24。改进批次NB2511B于2025-12-28到货（换货截止日在
  12-28前的未完成换货单判豁免；P2换货单截止日≥01-09不豁免）。
与参考题差异：纸尿裤大单量（约1,287单）+天猫国际/京东国际与Amazon EU占比更高
  +三种处置方式（退款-退货/换货-供应商直发/补偿券-已使用不退货）+天猫京东
  平台自动退款豁免（SLA六档）+处置SLA改为P0=10/P1=18/P2=28天。
生成 attachments 5份 + deliverables 1份 + tmp/stats.json
"""
import json, os, sys, hashlib, datetime
ROOT = os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", ".."))
sys.path.insert(0, os.path.join(ROOT, "tmp"))
import openpyxl
from xlsx_common import style_header, autowidth, write_title, pct, wrap_all

BASE = os.path.join(ROOT, "answers", "7709037477777084196")
ATT = os.path.join(BASE, "attachments")
DEL = os.path.join(BASE, "deliverables")
TMP = os.path.join(BASE, "tmp")

SKU_FAMILY = "NB-DB01系列纸尿裤"; BATCH = "NB2511A"; IMPROVED = "NB2511B"
ASP = 10.8; APPROVAL_NO = "XL-2025-072"
BASE_DATE = datetime.date(2025, 12, 24)
EXCHANGE_ARRIVE = datetime.date(2025, 12, 28)   # 改进批次到货日（晚于基准日，换货均不可完成）

# ============ 渠道×周期销量（件数）：天猫京东/Amazon EU占比高于参考题 ============
CH = ["Amazon US", "Amazon EU", "Shopify独立站", "TikTok Shop", "Mercado Libre墨西哥", "天猫国际/京东国际", "线下门店"]
# 周期：2025-08 / 2025-09 / 2025-10 / 2025-11（双11峰值；11月订单止于11-26下架前）
SALES = {
    "Amazon US":           ( 80,  90, 100, 130),
    "Amazon EU":           ( 45,  50,  55,  60),
    "Shopify独立站":        ( 32,  36,  40,  42),
    "TikTok Shop":         ( 28,  32,  36,  34),
    "Mercado Libre墨西哥":  ( 24,  27,  30,  29),
    "天猫国际/京东国际":     ( 50,  55,  60,  75),
    "线下门店":             ( 40,  45,  50,  55),
}
MONTHS = ["2025-08", "2025-09", "2025-10", "2025-11"]
MONTH_DAYS = {"2025-08": 31, "2025-09": 30, "2025-10": 31, "2025-11": 26}  # 11月止于11-26下架
ORDER_RATIO = 0.90
MONTHLY_ORDERS = {(c, m): round(u * ORDER_RATIO) for c in CH for m, u in zip(MONTHS, SALES[c])}
TOT_UNITS = sum(sum(v) for v in SALES.values())
TOT_ORDERS = sum(MONTHLY_ORDERS.values())

# ============ 规则参数（附件02，RR-2025-V2） ============
# P0=Amazon EU+天猫国际/京东国际（欧盟GPSR辖区+跨境平台罚则辖区）；P1=Amazon US/Shopify/TikTok；P2=ML/线下
TIER_BASE = {"Amazon EU": 0, "天猫国际/京东国际": 0,
             "Amazon US": 1, "Shopify独立站": 1, "TikTok Shop": 1,
             "Mercado Libre墨西哥": 2, "线下门店": 2}
TIER_NAME = {0: "P0", 1: "P1", 2: "P2"}
NOTIFY_BATCH = {0: "2025-12-04", 1: "2025-12-08", 2: "2025-12-12"}
NOTIFY_DEADLINE = {0: "2025-12-05", 1: "2025-12-09", 2: "2025-12-13"}
UNSENT_DT = {0: "2025-12-06", 1: "2025-12-10", 2: "2025-12-14"}   # 未通知排期（均晚于截止日）
RETRY_DT = {0: "2025-12-07", 1: "2025-12-11", 2: "2025-12-15"}     # 通知异常默认重试日（晚于截止日）
RESP_SLA_D = {0: 3, 1: 5, 2: 10}
DISPO_SLA_D = {0: 10, 1: 18, 2: 28}                                # V2：P0=10/P1=18/P2=28天
TM_JD_CH = "天猫国际/京东国际"
PLATFORM_AUTO_RATE = 62          # 天猫京东已通知订单中平台自动退款占比(%)

# ============ 成本参数（附件03，CC-2025-V2） ============
COST_REFUND = 10.8                # 退款单价=成交均价10.8USD/件
COST_NONFBA_SHIP = 8.0            # 非FBA退货运费补贴
COST_EXCHANGE = 16.0              # 换货件：新品成本4.5+双向物流11.5
COST_COUPON = round(ASP * 0.30, 2)  # 补偿券=订单金额30%代金券 → 3.24USD/件
FBA_CH = ("Amazon US", "Amazon EU")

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
        n3 = extra // 4            # 件数≥3订单占比提高，升档边界样本更多
        n2 = extra - 2 * n3
        qtys = [3] * n3 + [2] * n2 + [1] * (n_ord - n3 - n2)
        assert sum(qtys) == n_units and len(qtys) == n_ord, (c, m, n_units, n_ord)
        days = MONTH_DAYS[m]
        for j, q in enumerate(qtys):
            seq += 1
            oid = f"NB-{seq:05d}"
            day = 1 + (j * days) // n_ord + (h(oid, "d") % 3)
            if day > days: day = days
            if c == "Mercado Libre墨西哥":
                mn = int(m.split("-")[1])
                odate = f"{day:02d}/{mn:02d}/2025"          # dd/mm/yyyy 噪声
            elif c == TM_JD_CH:
                odate = f"{m.replace('-', '/')}/{day:02d}"  # yyyy/mm/dd 噪声
            else:
                odate = f"{m}-{day:02d}"
            orders.append(dict(oid=oid, odate=odate, ch=c, qty=q, period=m))
assert len(orders) == TOT_ORDERS

# 国家/金额
COUNTRY = {"Amazon US": ["US"], "Amazon EU": ["DE", "DE", "UK"], "Shopify独立站": ["US", "US", "DE"],
           "TikTok Shop": ["US", "US", "UK"], "Mercado Libre墨西哥": ["MX"],
           TM_JD_CH: ["CN"], "线下门店": ["US", "CN"]}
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
NOTIFY_RULE = {0: [(960, "已通知"), (985, "通知异常-重试中"), (1000, "未通知")],
               1: [(930, "已通知"), (970, "通知异常-重试中"), (1000, "未通知")],
               2: [(870, "已通知"), (930, "通知异常-重试中"), (1000, "未通知")]}
for o in orders:
    t = o["tier"]; r = h(o["oid"], "ntf") % 1000
    for thr, st in NOTIFY_RULE[t]:
        if r < thr:
            o["notify_st"] = st; break
    if o["notify_st"] == "已通知":
        o["notify_dt"] = NOTIFY_BATCH[t]
        o["notify_note"] = "平台报备+站内信" if o["ch"] == TM_JD_CH else "召回通知邮件+平台消息"
    elif o["notify_st"] == "通知异常-重试中":
        o["notify_dt"] = RETRY_DT[t]
        o["notify_note"] = "邮件退信/平台推送失败，重试中"
    else:
        o["notify_dt"] = ""
        o["notify_note"] = f"排期{UNSENT_DT[t]}"
        o["unsent_dt"] = UNSENT_DT[t]

# ============ 数据噪声-1：8单通知迟到（P1×4+P2×4，通知日改写晚于截止日） ============
late_ntf = [o for o in orders if o["notify_st"] == "已通知" and o["tier"] == 1][:4] + \
           [o for o in orders if o["notify_st"] == "已通知" and o["tier"] == 2][:4]
for o in late_ntf:
    o["notify_dt"] = "2025-12-11" if o["tier"] == 1 else "2025-12-15"
    o["notify_note"] = "重试后送达（晚于批次截止日）"

# ============ 数据噪声-1b：12单通知异常重试日恰=截止日（SLA边界→进行中） ============
retry_edge = []
for t in (0, 1, 2):
    retry_edge += [o for o in orders if o["notify_st"] == "通知异常-重试中" and o["tier"] == t][:4]
for o in retry_edge:
    o["notify_dt"] = NOTIFY_DEADLINE[o["tier"]]
    o["notify_note"] = "重试日=通知截止日（边界），仍失败待下次重试"

# ============ 平台自动退款判定（仅天猫京东已通知订单，先于响应流程） ============
for o in orders:
    o["platform_auto"] = (o["ch"] == TM_JD_CH and o["notify_st"] == "已通知"
                          and h(o["oid"], "plat") % 100 < PLATFORM_AUTO_RATE)

# ============ 响应 ============
RESP_PROB = {0: 86, 1: 68, 2: 40}
for o in orders:
    if o["platform_auto"]:
        o["resp"] = "不适用"; o["resp_dt"] = ""
        o["resp_note"] = "平台已自动退款，无需客户响应"
        continue
    if o["notify_st"] != "已通知":
        o["resp"] = "不适用"; o["resp_dt"] = ""; o["resp_note"] = ""
        continue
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
    o["resp_note"] = ""

# ============ 处置方式与状态 ============
for o in orders:
    o["method"] = "—"; o["dstat"] = "未开始"; o["done_dt"] = ""
    o["exc"] = ""; o["note"] = ""
    if o["platform_auto"]:
        o["method"] = "平台退款-自动"
        o["resp"] = "不适用"; o["resp_dt"] = ""
        nd = d(o["notify_dt"])
        o["done_dt"] = (nd + datetime.timedelta(days=2 + h(o["oid"], "pd") % 3)).isoformat()
        o["dstat"] = "已完成"
        o["note"] = "平台报备后自动全额退款并下架，平台承担退货物流"
        continue
    if o["notify_st"] != "已通知" or o["resp"] != "已响应":
        if o["notify_st"] == "已通知" and o["resp"] in ("拒绝沟通", "未回复"):
            o["note"] = "已通知未获有效响应"
        continue
    # 已响应非平台订单：选处置方式（退款-退货60% / 换货24% / 补偿券16%）
    mr = h(o["oid"], "mth") % 100
    o["method"] = "退款-退货" if mr < 60 else ("换货-供应商直发" if mr < 84 else "补偿券-已使用不退货")
    r = h(o["oid"], "dst") % 100
    if o["method"] == "补偿券-已使用不退货":
        o["note"] = "客户反馈已使用超50%/已拆封，协商补偿券不退货"
        if r < 5:
            o["dstat"] = "异常"; o["exc"] = "1"
            o["note"] += "；" + ["补偿券面额争议", "客户要求升级补偿", "客户失联无法联系"][h(o["oid"], "ex") % 3]
            continue
        rd = d(o["resp_dt"]); cdt = rd + datetime.timedelta(days=1 + h(o["oid"], "cd") % 3)
        if cdt <= BASE_DATE:
            o["dstat"] = "已完成"; o["done_dt"] = cdt.isoformat()
        else:
            o["dstat"] = "处理中-补偿券待发放"
        continue
    if o["method"] == "换货-供应商直发":
        # 改进批次12-28到货晚于基准日12-24，换货均不可完成
        if r < 4:
            o["dstat"] = "异常"; o["exc"] = "1"
            o["note"] = ["换货缺货延迟", "客户拒收换货", "地址无法投递", "退货包装破损拒收"][h(o["oid"], "ex") % 4]
            continue
        r2 = h(o["oid"], "ex2") % 100
        if r2 < 45:
            o["dstat"] = "处理中-换货待发货"
        elif r2 < 72:
            o["dstat"] = "未开始-待客户确认退货"
        else:
            o["dstat"] = "未开始"
        continue
    # 退款-退货
    if r < 4:
        o["dstat"] = "异常"; o["exc"] = "1"
        o["note"] = ["退货包装破损拒收", "客户拒收换货", "地址无法投递", "客户要求升级补偿",
                     "客户失联无法联系", "退货件疑似二次销售"][h(o["oid"], "ex") % 6]
        continue
    rd = d(o["resp_dt"]); cdt = rd + datetime.timedelta(days=1 + h(o["oid"], "cd") % 6)
    if cdt <= BASE_DATE:
        o["dstat"] = "已完成"; o["done_dt"] = cdt.isoformat()
    else:
        o["dstat"] = "处理中-退货在途" if h(o["oid"], "pr") % 100 < 70 else "处理中-退款审核中"

# ============ 数据噪声-2：4单"已完成但完成日期缺失"（仅品牌流程订单，不含平台自动） ============
miss_done = [o["oid"] for o in orders
             if o["dstat"] == "已完成" and o["method"] != "平台退款-自动" and not o["exc"]][:4]
for o in orders:
    if o["oid"] in miss_done:
        o["done_dt"] = ""; o["exc"] = "2"
        o["note"] = (o["note"] + "；" if o["note"] else "") + "完成日期缺失待补录"

# ============ SLA判定（派生，deliverable计算） ============
def sla_judge(o):
    t = o["tier"]
    ndl = d(NOTIFY_DEADLINE[t])
    ddl = d(o["notify_dt"]) + datetime.timedelta(days=DISPO_SLA_D[t]) if o["notify_dt"] else None
    # 1) 通知层：未通知/通知异常/通知日期晚于批次截止日 → 通知逾期或进行中
    if o["notify_st"] != "已通知":
        att = d(o["notify_dt"]) if o["notify_dt"] else d(o.get("unsent_dt", UNSENT_DT[t]))
        return "通知逾期" if att > ndl else "进行中"
    if d(o["notify_dt"]) > ndl:
        return "通知逾期"
    # 2) 平台已处置豁免（天猫京东平台自动退款，不计品牌处置SLA）
    if o["method"] == "平台退款-自动":
        return "豁免-平台已处置"
    # 3) 已完成：完成日≤截止日→达成，否则处置逾期（完成日期缺失单落入下方兜底）
    if o["dstat"] == "已完成" and o["done_dt"]:
        return "达成" if d(o["done_dt"]) <= ddl else "处置逾期"
    if o["dstat"] == "异常":
        return "处置逾期" if BASE_DATE > ddl else "进行中"
    # 4) 换货豁免：处置截止日早于改进批次到货日→物理不可完成，不计逾期
    if o["method"] == "换货-供应商直发" and ddl < EXCHANGE_ARRIVE:
        return "豁免-换货待到货"
    # 5) 兜底：截止日已过未完成→处置逾期，否则进行中
    return "处置逾期" if BASE_DATE > ddl else "进行中"

for o in orders:
    o["sla"] = sla_judge(o)

# ============ 成本口径（派生，CC-2025-V2） ============
def unit_cost(o):
    m = o["method"]
    if m == "平台退款-自动":
        return COST_REFUND
    if m == "换货-供应商直发":
        return COST_EXCHANGE
    if m == "补偿券-已使用不退货":
        return COST_COUPON
    # 退款-退货 与 未选方式(—) 均按退款口径：FBA渠道10.8，非FBA渠道10.8+8
    return COST_REFUND if o["ch"] in FBA_CH else COST_REFUND + COST_NONFBA_SHIP

for o in orders:
    o["ucost"] = round(unit_cost(o) * o["qty"], 2)

# ============ 汇总统计 ============
def cnt(pred): return sum(1 for o in orders if pred(o))
stats = {
    "tot_orders": TOT_ORDERS, "tot_units": TOT_UNITS,
    "tier": {TIER_NAME[t]: cnt(lambda o, t=t: o["tier"] == t) for t in (0, 1, 2)},
    "notify": {s: cnt(lambda o, s=s: o["notify_st"] == s) for s in ("已通知", "通知异常-重试中", "未通知")},
    "resp": {s: cnt(lambda o, s=s: o["resp"] == s) for s in ("已响应", "拒绝沟通", "未回复", "不适用")},
    "platform_auto": cnt(lambda o: o["platform_auto"]),
    "dstat": {}, "sla": {}, "method": {},
}
for o in orders:
    stats["dstat"][o["dstat"]] = stats["dstat"].get(o["dstat"], 0) + 1
    stats["sla"][o["sla"]] = stats["sla"].get(o["sla"], 0) + 1
    stats["method"][o["method"]] = stats["method"].get(o["method"], 0) + 1
done_cost = sum(o["ucost"] for o in orders if o["dstat"] == "已完成")
pend_cost = sum(o["ucost"] for o in orders if o["dstat"] != "已完成" and o["method"] != "—")
unreach_cost = sum(o["ucost"] for o in orders if o["method"] == "—")
stats["cost"] = {"done": round(done_cost, 1), "pending": round(pend_cost, 1), "unreach": round(unreach_cost, 1),
                 "total": round(done_cost + pend_cost + unreach_cost, 1)}
stats["pend_orders"] = sum(1 for o in orders if o["dstat"] != "已完成" and o["method"] != "—")
stats["unreach_orders"] = sum(1 for o in orders if o["method"] == "—")
print(json.dumps(stats, ensure_ascii=False, indent=1))

# ================= 附件01 受影响客户与处置台账 =================
wb = openpyxl.Workbook()
ws = wb.active; ws.title = "处置台账"
write_title(ws, "NB-DB01系列纸尿裤受影响客户处置台账（跟踪基准日2025-12-24，审批编号XL-2025-072，批次NB2511A）", 16)
ws.append(["订单号", "下单日期", "渠道", "国家", "件数", "金额USD", "通知状态", "通知日期", "客户响应", "响应日期",
           "处置方式", "处置状态", "完成日期", "异常标记", "异常原因", "备注"])
style_header(ws, 2, 16)
for o in orders:
    ws.append([o["oid"], o["odate"], o["ch"], o["country"], o["qty"], o["amount"],
               o["notify_st"], o["notify_dt"], o["resp"], o["resp_dt"],
               o["method"], o["dstat"], o["done_dt"], o["exc"], o["note"], o["notify_note"]])
autowidth(ws, [10, 13, 18, 7, 6, 9, 14, 11, 9, 11, 18, 20, 11, 8, 32, 32]); wrap_all(ws)
wb.save(os.path.join(ATT, "附件01_受影响客户与处置台账.xlsx"))
print("att01")

# ================= 附件02 处置规则与SLA =================
wb = openpyxl.Workbook()
ws = wb.active; ws.title = "优先级与通知规则"
write_title(ws, "受影响客户分级与通知规则（RR-2025-V2，2025-11-27召回审批后修订版）", 5)
ws.append(["规则", "内容", "", "", ""]); style_header(ws, 2, 5)
for r in [
    ("RR-01 优先级", "P0=Amazon EU+天猫国际/京东国际（欧盟GPSR辖区+跨境平台罚则辖区）；P1=Amazon US/Shopify独立站/TikTok Shop；P2=Mercado Libre墨西哥/线下门店；订单件数≥3升一级（P2→P1→P0）", "", "", ""),
    ("RR-02 通知批次", "P0→2025-12-04；P1→2025-12-08；P2→2025-12-12；截止日P0=12-05/P1=12-09/P2=12-13；天猫国际/京东国际以平台报备+站内信送达", "", "", ""),
    ("RR-03 响应SLA", "自通知日起：P0=72h(3天)、P1=5天、P2=10天；逾期未响应升级至渠道运营经理人工跟进", "", "", ""),
    ("RR-04 处置SLA", "自通知日起：P0=10天、P1=18天、P2=28天完成退款/换货/补偿券处置", "", "", ""),
    ("RR-05 处置方式", "默认全额退款（退货）；客户可选换货（供应商直发改进批次NB2511B，2025-12-28起到货）或补偿券（已使用超50%/已拆封订单，订单金额30%代金券、不退货、7天到账）；天猫国际/京东国际报备后由平台自动全额退款的订单按'平台退款-自动'跟踪、不计品牌处置SLA", "", "", ""),
    ("RR-06 异常处理", "退货破损/拒收/地址异常/券面额争议→升级供应链+客服48h内判定；换货缺货→顺延至改进批次到货后统一发货", "", "", ""),
    ("RR-07 数据口径", "优先级/SLA判定由渠道+件数+通知/响应/完成日期派生，台账不含预判字段；ML渠道下单日期为dd/mm/yyyy、天猫国际/京东国际为yyyy/mm/dd", "", "", ""),
]: ws.append(list(r))
for rr in ws.iter_rows(min_row=2):
    for c in rr: c.alignment = openpyxl.styles.Alignment(wrap_text=True, vertical="top")
autowidth(ws, [16, 120])

ws2 = wb.create_sheet("SLA判定口径")
write_title(ws2, "SLA判定口径（跟踪表'SLA判定'列权威规则，六档）", 4)
ws2.append(["判定值", "条件", "说明", ""]); style_header(ws2, 2, 4)
for r in [
    ("达成", "处置状态=已完成 且 完成日期≤通知日+处置SLA天数", "品牌流程订单按时完成的情形", ""),
    ("处置逾期", "已通知且处置截止日已过未完成（处理中/未开始/异常/完成日晚于截止日）", "截止日=通知日期+{P0:10,P1:18,P2:28}天", ""),
    ("通知逾期", "未通知或通知异常，且最近一次发送/重试/排期日>通知截止日；或已通知但通知日期>通知批次截止日", "通知截止日=P0:12-05/P1:12-09/P2:12-13", ""),
    ("进行中", "已通知、处置截止日未到且未完成（含未响应但未到响应/处置期、重试日=截止日的边界单）", "截止日=通知日期+处置SLA天数", ""),
    ("豁免-换货待到货", "处置方式=换货-供应商直发 且 处置截止日<2025-12-28（改进批次到货前物理不可完成）", "物理不可完成，不计逾期；截止日≥12-28的换货单不适用本豁免", ""),
    ("豁免-平台已处置", "处置方式=平台退款-自动（天猫国际/京东国际平台报备后自动退款并下架）", "平台执行处置，不计品牌处置SLA考核", ""),
    ("判定顺序", "自上而下执行、先命中先判定：①未通知/通知异常→通知逾期或进行中；②已通知但通知日期>批次截止日→通知逾期；③平台退款-自动→豁免-平台已处置；④已完成→达成或处置逾期；⑤处置异常→处置逾期或进行中（先于换货豁免）；⑥换货-供应商直发且截止日<2025-12-28→豁免-换货待到货；⑦其余→处置逾期或进行中", "处置异常的换货单不判换货豁免", ""),
]: ws2.append(list(r))
for rr in ws2.iter_rows(min_row=2):
    for c in rr: c.alignment = openpyxl.styles.Alignment(wrap_text=True, vertical="top")
autowidth(ws2, [18, 90, 50, 6]); wrap_all(ws2)
wb.save(os.path.join(ATT, "附件02_处置规则与SLA.xlsx"))
print("att02")

# ================= 附件03 成本参数与核销口径 =================
wb = openpyxl.Workbook()
ws = wb.active; ws.title = "成本参数"
write_title(ws, "客户处置成本参数（CC-2025-V2）", 4)
ws.append(["参数", "数值", "适用", "说明"]); style_header(ws, 2, 4)
for r in [
    ("退款单价", "10.8 USD/件", "全渠道", "NB-DB01系列近90天实际成交均价（含税前，纸尿裤按'件'=按包计）"),
    ("非FBA退货运费补贴", "8 USD/件", "Shopify/TikTok/ML/天猫京东/线下", "客户退货运费品牌承担"),
    ("FBA逆向物流", "0（平台承担）", "Amazon US/EU", "平台承担退货运费，另计FBA处理费（已在审批测算）"),
    ("换货件成本", "16 USD/件", "换货-供应商直发", "改进批次NB2511B新品成本4.5+双向物流11.5"),
    ("补偿券成本", "3.24 USD/件", "补偿券-已使用不退货", "订单金额30%代金券（=10.8×30%），7天到账，不退货"),
    ("平台退款-自动成本", "10.8 USD/件", "天猫国际/京东国际平台自动退款", "平台承担退货物流，品牌承担退款本体；佣金按平台政策返还不另计"),
    ("核销口径-已完成", "Σ已完成订单×件数×单位成本", "退款件=10.8(+8非FBA)；换货件=16；补偿券件=3.24；平台退款件=10.8", "完成日期缺失的'已完成'订单计入数据异常，成本仍按已完成计"),
    ("敞口口径-处理中", "Σ处理中/未开始/异常（已选方式）订单×件数×单位成本", "同上", "截至基准日未完成的预计成本"),
    ("敞口口径-未触达", "Σ未通知/通知异常/未响应订单×件数×退款口径成本", "未选方式按退款-退货口径（10.8+8非FBA）", "乐观情形下限；天猫京东未触达单虽大概率转平台退款，仍按退款口径保守估计"),
    ("换货件时点", "2025-12-28起到货", "供应商改进批次NB2511B", "换货SLA豁免依据"),
]: ws.append(list(r))
autowidth(ws, [24, 40, 40, 60]); wrap_all(ws)
wb.save(os.path.join(ATT, "附件03_成本参数与核销口径.xlsx"))
print("att03")

# ================= 附件04 渠道通知回执汇总 =================
wb = openpyxl.Workbook()
ws = wb.active; ws.title = "渠道回执汇总"
write_title(ws, "分渠道客户通知回执汇总（截至2025-12-24）", 8)
ws.append(["渠道", "受影响订单数", "已通知", "通知异常-重试中", "未通知", "送达率(已通知/订单数)", "平台回执状态", "备注"])
style_header(ws, 2, 8)
ch_stats = {}
for o in orders:
    s = ch_stats.setdefault(o["ch"], {"n": 0, "已通知": 0, "通知异常-重试中": 0, "未通知": 0})
    s["n"] += 1; s[o["notify_st"]] += 1
notes = {"Amazon US": "平台召回通知+邮件双通道", "Amazon EU": "GPSR召回通知，BVL预警已提交",
         "Shopify独立站": "邮件+站内信，送达证据已归档", "TikTok Shop": "平台私信+短信，达人侧同步",
         "Mercado Libre墨西哥": "平台站内信+西语邮件", TM_JD_CH: "平台报备+站内信，报备回执已归档",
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
    ("订单粒度", "按订单跟踪（一单一客户假设）；受影响范围=2025-08-01~2025-11-26全部NB-DB01系列订单（批次NB2511A无法逐单验证，全部通知）"),
    ("优先级", "附件02 RR-01：渠道分级P0/P1/P2，件数≥3升一级；台账不含该字段，由渠道+件数派生"),
    ("通知状态", "已通知=送达成功（天猫国际/京东国际含平台报备+站内信）；通知异常-重试中=送达失败重试；未通知=尚未发送（备注含排期）"),
    ("客户响应", "已响应=客户明确选择退款/换货/补偿券；拒绝沟通=明确拒绝；未回复=已送达未答复；不适用=未通知·通知异常或平台已处置（平台自动退款无需客户响应）"),
    ("处置方式", "退款-退货=全额退款并退回旧包；换货-供应商直发=供应商寄改进批次NB2511B新品（2025-12-28起到货）；补偿券-已使用不退货=订单金额30%代金券不退货（已使用超50%/已拆封订单）；平台退款-自动=天猫国际/京东国际平台报备后自动退款"),
    ("处置状态", "已完成/处理中-退货在途/处理中-退款审核中/处理中-换货待发货/处理中-补偿券待发放/未开始-待客户确认退货/未开始/异常"),
    ("完成日期", "退款=退款到账确认日；换货=客户签收新包日（改进批次12-28到货，基准日12-24前不可能有换货已完成）；补偿券=券到账日；平台退款=平台退款确认日"),
    ("异常标记", "1=处置异常；2=数据异常（已完成但完成日期缺失）；空=正常"),
    ("下单日期格式", "Mercado Libre墨西哥渠道为dd/mm/yyyy、天猫国际/京东国际为yyyy/mm/dd，其余渠道为yyyy-mm-dd；金额USD统一折算（成交均价10.8USD/件）"),
    ("SLA判定", "严格按附件02'SLA判定口径'表执行（六档，按表内判定顺序先命中先判定）；换货订单处置截止日在12-28前的判'豁免-换货待到货'（处置异常除外），平台自动退款判'豁免-平台已处置'"),
    ("成本核销", "已完成=Σqty×单位成本；处理中/未触达敞口按附件03口径；换货件=16USD/件、补偿券=3.24USD/件、平台退款=10.8USD/件"),
    ("跟踪基准日", "2025-12-24；审批编号XL-2025-072（2025-11-27批准）；问题发现2025-11-20（游离甲醛0.98mg/kg超限值0.5mg/kg）"),
]: ws.append([a, b])
autowidth(ws, [18, 120]); wrap_all(ws)
wb.save(os.path.join(ATT, "附件05_数据口径说明.xlsx"))
print("att05")

# ================= Deliverable 跟踪表 =================
wb = openpyxl.Workbook()
ws = wb.active; ws.title = "跟踪总览"
write_title(ws, "NB-DB01系列纸尿裤受影响客户处置跟踪总览（基准日2025-12-24）", 4)
ws.append(["指标", "数值", "口径", "备注"]); style_header(ws, 2, 4)
ntf_ok = stats["notify"]["已通知"]; ntf_bad = stats["notify"]["通知异常-重试中"]; ntf_none = stats["notify"]["未通知"]
resp_ok = stats["resp"]["已响应"]
done = stats["dstat"].get("已完成", 0)
tier_p0 = stats["tier"]["P0"]; tier_p1 = stats["tier"]["P1"]; tier_p2 = stats["tier"]["P2"]
sla_ach = stats["sla"].get("达成", 0); sla_late = stats["sla"].get("处置逾期", 0) + stats["sla"].get("通知逾期", 0)
sla_prog = stats["sla"].get("进行中", 0); sla_exempt_x = stats["sla"].get("豁免-换货待到货", 0); sla_exempt_p = stats["sla"].get("豁免-平台已处置", 0)
# 响应率分母=已通知且需客户响应（不含平台已处置）
resp_denom = ntf_ok - stats["platform_auto"]
for r in [
    ("受影响订单总数", TOT_ORDERS, "2025-08-01~11-26窗口全部NB-DB01系列订单", f"件数合计{TOT_UNITS:,}件"),
    ("优先级分布", f"P0={tier_p0} / P1={tier_p1} / P2={tier_p2}", "RR-01渠道+件数≥3升档", "占比" + pct(tier_p0, TOT_ORDERS) + "P0"),
    ("通知覆盖", f"已通知{ntf_ok} / 异常{ntf_bad} / 未通知{ntf_none}", "已通知/总订单", "覆盖率" + pct(ntf_ok, TOT_ORDERS)),
    ("客户响应", f"已响应{resp_ok} / 拒绝{stats['resp']['拒绝沟通']} / 未回复{stats['resp']['未回复']} / 不适用{stats['resp']['不适用']}", "已通知且需响应订单中", f"响应率{resp_ok}/{resp_denom}={resp_ok/resp_denom*100:.1f}%（分母=已通知{ntf_ok}-平台已处置{stats['platform_auto']}）"),
    ("处置完成", f"已完成{done} / 处理中{sum(v for k,v in stats['dstat'].items() if k.startswith('处理中'))} / 未开始{sum(v for k,v in stats['dstat'].items() if k.startswith('未开始'))} / 异常{stats['dstat'].get('异常',0)}", "处置状态分布", "完成率" + pct(done, TOT_ORDERS) + "（分母=总订单" + str(TOT_ORDERS) + "）"),
    ("SLA判定", f"达成{sla_ach} / 逾期{sla_late} / 进行中{sla_prog} / 豁免换货{sla_exempt_x} / 豁免平台{sla_exempt_p}", "附件02 SLA判定口径（六档）", "达成率" + pct(sla_ach, TOT_ORDERS) + "（分母=总订单" + str(TOT_ORDERS) + "）"),
    ("已核销成本", f"{stats['cost']['done']:,.1f} USD", "已完成订单×件数×单位成本", "退款10.8(+8非FBA)/换货16/补偿券3.24/平台退款10.8"),
    ("待处置敞口", f"{stats['cost']['pending']+stats['cost']['unreach']:,.1f} USD", "已选方式未完成+未触达预计成本", f"其中未触达{stats['cost']['unreach']:,.1f}（{stats['unreach_orders']}单）"),
    ("预计总成本", f"{stats['cost']['total']:,.1f} USD", "已核销+敞口合计", "与审批测算口径衔接（处置窗口内）"),
]: ws.append(list(r))
autowidth(ws, [18, 60, 40, 55]); wrap_all(ws)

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
                o["sla"], round(unit_cost(o), 2), o["ucost"], ((o["note"] + ";" + o["notify_note"]) if o["note"] and o["notify_note"] else (o["note"] or o["notify_note"]))])
autowidth(ws2, [10, 13, 18, 7, 6, 9, 8, 14, 11, 9, 11, 18, 20, 11, 11, 15, 11, 9, 45]); wrap_all(ws2)

ws3 = wb.create_sheet("分层与渠道汇总")
write_title(ws3, "优先级×处置状态 / 渠道×通知状态 汇总", 14)
ws3.append(["维度", "类别", "订单数", "件数", "已通知", "已响应", "已完成", "处理中", "未开始", "异常", "达成", "逾期", "进行中", "豁免"])
style_header(ws3, 2, 14)
for tname in ["P0", "P1", "P2"]:
    sub = [o for o in orders if TIER_NAME[o["tier"]] == tname]
    ws3.append(["优先级", tname, len(sub), sum(o["qty"] for o in sub),
                sum(1 for o in sub if o["notify_st"] == "已通知"), sum(1 for o in sub if o["resp"] == "已响应"),
                sum(1 for o in sub if o["dstat"] == "已完成"), sum(1 for o in sub if o["dstat"].startswith("处理中")),
                sum(1 for o in sub if o["dstat"].startswith("未开始")), sum(1 for o in sub if o["dstat"] == "异常"),
                sum(1 for o in sub if o["sla"] == "达成"), sum(1 for o in sub if o["sla"] in ("处置逾期", "通知逾期")),
                sum(1 for o in sub if o["sla"] == "进行中"), sum(1 for o in sub if o["sla"].startswith("豁免"))])
for c in CH:
    sub = [o for o in orders if o["ch"] == c]
    ws3.append(["渠道", c, len(sub), sum(o["qty"] for o in sub),
                sum(1 for o in sub if o["notify_st"] == "已通知"), sum(1 for o in sub if o["resp"] == "已响应"),
                sum(1 for o in sub if o["dstat"] == "已完成"), sum(1 for o in sub if o["dstat"].startswith("处理中")),
                sum(1 for o in sub if o["dstat"].startswith("未开始")), sum(1 for o in sub if o["dstat"] == "异常"),
                sum(1 for o in sub if o["sla"] == "达成"), sum(1 for o in sub if o["sla"] in ("处置逾期", "通知逾期")),
                sum(1 for o in sub if o["sla"] == "进行中"), sum(1 for o in sub if o["sla"].startswith("豁免"))])
autowidth(ws3, [8, 20, 9, 8, 9, 9, 9, 9, 9, 8, 8, 8, 9, 9]); wrap_all(ws3)

ws4 = wb.create_sheet("成本核销")
write_title(ws4, "成本核销（口径=附件03）", 5)
ws4.append(["类别", "订单数", "件数", "单位成本口径", "金额USD"]); style_header(ws4, 2, 5)
pend = [o for o in orders if o["dstat"] != "已完成" and o["method"] != "—"]
unreach = [o for o in orders if o["method"] == "—"]
for name, sub, note in [
    ("已核销-全部已完成", [o for o in orders if o["dstat"] == "已完成"], "退款10.8(+8非FBA)/换货16/补偿券3.24/平台退款10.8"),
    ("  其中-平台退款-自动", [o for o in orders if o["dstat"] == "已完成" and o["method"] == "平台退款-自动"], "天猫京东平台自动退款10.8/件"),
    ("  其中-换货已完成", [o for o in orders if o["dstat"] == "已完成" and o["method"] == "换货-供应商直发"], "改进批次12-28到货，基准日前不可完成，此行理论为0"),
    ("  其中-补偿券已完成", [o for o in orders if o["dstat"] == "已完成" and o["method"] == "补偿券-已使用不退货"], "券面值3.24/件"),
    ("待处置敞口-已选方式未完成", pend, "处理中/未开始/异常（已选方式）订单预计成本"),
    ("待处置敞口-未触达", unreach, "未选方式按退款口径"),
]:
    ws4.append([name, len(sub), sum(o["qty"] for o in sub), note, round(sum(o["ucost"] for o in sub), 1)])
ws4.append(["合计", "", "", "", round(stats["cost"]["total"], 1)])
for c in ws4[ws4.max_row]: c.font = openpyxl.styles.Font(bold=True)
ws4.append([]); ws4.append(["说明", "换货改进批次2025-12-28到货晚于基准日12-24：截止日早于12-28的未完成换货单判'豁免-换货待到货'，截止日≥12-28的换货单（P2为主）转入正常SLA跟踪。未触达敞口按退款口径为保守下限", "", "", ""])
for c in ws4[ws4.max_row]: c.alignment = openpyxl.styles.Alignment(wrap_text=True, vertical="top")
autowidth(ws4, [30, 10, 8, 60, 14]); wrap_all(ws4)

ws5 = wb.create_sheet("例外清单")
write_title(ws5, "异常与数据质量清单（截至基准日）", 7)
ws5.append(["类型", "订单数", "涉及件数", "主要原因", "处置建议", "责任人", "时限"])
style_header(ws5, 2, 7)
exc_orders = [o for o in orders if o["dstat"] == "异常" or o["exc"]]
data_exc = [o for o in orders if o["exc"] == "2"]
dispo_exc = [o for o in orders if o["dstat"] == "异常"]
unreach_p0 = [o for o in orders if o["tier"] == 0 and o["notify_st"] != "已通知"]
for r in [
    ("处置异常", len(dispo_exc), sum(o["qty"] for o in dispo_exc), "退货破损拒收/客户拒收/券面额争议/地址无法投递/换货缺货/要求升级补偿/客户失联", "升级供应链+客服48h判定，必要时法务介入", "客服主管+供应链", "48h"),
    ("数据异常-完成日期缺失", len(data_exc), sum(o["qty"] for o in data_exc), "处置状态=已完成但完成日期字段缺失", "补录完成日期后重判SLA；成本已按已完成计", "客服数据专员", "24h"),
    ("P0未触达", len(unreach_p0), sum(o["qty"] for o in unreach_p0), "通知异常重试中/未通知，欧盟GPSR+跨境平台罚则双重辖区", "升级人工电话通知+平台工单催办", "海外运营-欧洲+渠道运营", "24h"),
    ("通知逾期", stats["sla"].get("通知逾期", 0), "—", "通知日期晚于批次截止日或重试/排期超期（含8单迟到送达）", "复盘通知批次执行，优化推送通道", "渠道运营经理", "本周"),
    ("换货待到货", stats["sla"].get("豁免-换货待到货", 0), "—", "改进批次NB2511B 2025-12-28到货前处置截止日已过、物理不可完成（P0/P1换货单）", "12-28后统一发货并回访签收；P2换货单（截止日≥12-28）不适用豁免，转入正常SLA跟踪", "供应链+客服", "12-28后"),
]: ws5.append(list(r))
autowidth(ws5, [26, 10, 12, 62, 46, 22, 12]); wrap_all(ws5)

ws6 = wb.create_sheet("口径说明")
write_title(ws6, "跟踪表口径说明", 2)
ws6.append(["项目", "口径"]); style_header(ws6, 2, 2)
for a, b in [
    ("跟踪范围", f"2025-08-01~2025-11-26窗口全部NB-DB01系列订单{TOT_ORDERS}单/{TOT_UNITS:,}件（与审批测算一致）"),
    ("优先级", "附件02 RR-01-V2；台账明细列已给出派生结果"),
    ("SLA判定", "附件02 SLA判定口径表（六档，按表内判定顺序先命中先判定）；截止日=通知日期+处置SLA天数；豁免-平台已处置优先于已完成判定，处置异常优先于换货豁免"),
    ("响应率分母", f"已通知且需客户响应订单={ntf_ok}-{stats['platform_auto']}={resp_denom}（不含平台已处置）"),
    ("完成率分母", f"受影响订单总数{TOT_ORDERS}"),
    ("成本", "已核销=已完成订单成本；敞口=已选方式未完成+未触达预计成本；单位成本见附件03"),
    ("数据噪声", "ML渠道日期dd/mm/yyyy；天猫国际/京东国际日期yyyy/mm/dd；4单完成日期缺失（异常标记2）；8单通知迟到（重试后送达）；12单重试日=截止日边界"),
    ("跟踪基准日", "2025-12-24；审批编号XL-2025-072（2025-11-27批准）"),
]: ws6.append([a, b])
autowidth(ws6, [16, 120]); wrap_all(ws6)
wb.save(os.path.join(DEL, "NB-DB01受影响客户处置跟踪表.xlsx"))
print("deliverable done")

json.dump(stats, open(os.path.join(TMP, "stats.json"), "w"), ensure_ascii=False, indent=1, default=str)
