#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037534776971049 商品下架与召回协同工作流 > 跟踪受影响客户处置
SKU：TK-100 早教积木100pcs（批次B2411磁吸小零件脱落，安全召回）
审批编号：AQ-2025-086（2025-12-05批准）；跟踪基准日：2025-12-22。
与姊妹题差异：安全召回——处置三方式（退货销毁/换货-安全批次/退款-客户自销毁）
+销毁证明维度+监管报备（CPSC/GPSR/平台同步）；P0=Amazon US（CPSC辖区）。
生成 attachments 5份 + deliverables 1份 + tmp/stats.json
"""
import json, os, sys, hashlib, datetime

_HERE = os.path.dirname(os.path.abspath(__file__))
_PKG = os.path.dirname(_HERE)                       # answers/<tid>
_BASE = os.path.dirname(os.path.dirname(_PKG))      # 仓根
sys.path.insert(0, os.path.join(_BASE, "tmp", "package_template"))
import openpyxl
from xlsx_common import style_header, autowidth, write_title, pct, wrap_all

ATT = os.path.join(_PKG, "attachments")
DEL = os.path.join(_PKG, "deliverables")
TMP = _HERE

SKU = "TK-100"; NAME = "早教积木100pcs"; BATCH = "B2411"
ASP = 22.9; APPROVAL_NO = "AQ-2025-086"
BASE_DATE = datetime.date(2025, 12, 22)
EXCHANGE_ARRIVE = datetime.date(2026, 1, 20)        # 安全批次TK-100-B2501到货日

# ============ 渠道×月度销量（件数，2025-09/10/11，欧美为主） ============
CH = ["Amazon US", "Amazon EU", "TikTok Shop", "Shopify独立站",
      "Mercado Libre墨西哥", "天猫国际/京东国际", "线下门店"]
SALES = {
    "Amazon US": (90, 94, 98),
    "Amazon EU": (48, 51, 54),
    "TikTok Shop": (40, 43, 46),
    "Shopify独立站": (26, 28, 30),
    "Mercado Libre墨西哥": (12, 13, 14),
    "天猫国际/京东国际": (10, 11, 12),
    "线下门店": (8, 9, 9),
}
MONTHS = ["2025-09", "2025-10", "2025-11"]
MONTH_DAYS = {"2025-09": 30, "2025-10": 31, "2025-11": 30}
MONTHLY_ORDERS = {(c, m): round(u * 0.952) for c in CH for m, u in zip(MONTHS, SALES[c])}
TOT_UNITS = sum(sum(v) for v in SALES.values())
TOT_ORDERS = sum(MONTHLY_ORDERS.values())

# ============ 规则参数（附件02） ============
TIER_BASE = {"Amazon US": 0,
             "Amazon EU": 1, "TikTok Shop": 1, "Shopify独立站": 1,
             "Mercado Libre墨西哥": 2, "天猫国际/京东国际": 2, "线下门店": 2}
TIER_NAME = {0: "P0", 1: "P1", 2: "P2"}
NOTIFY_BATCH = {0: "2025-12-09", 1: "2025-12-12", 2: "2025-12-16"}
NOTIFY_DEADLINE = {0: "2025-12-10", 1: "2025-12-13", 2: "2025-12-17"}
NOTIFY_FALLBACK = {0: datetime.date(2025, 12, 12), 1: datetime.date(2025, 12, 16), 2: datetime.date(2025, 12, 20)}
RESP_SLA_D = {0: 2, 1: 5, 2: 10}          # P0=48h
DISPO_SLA_D = {0: 7, 1: 10, 2: 21}
PROOF_DAYS = {"退货销毁": 5, "换货-安全批次直发": 7, "退款-客户自销毁": 7}
METHODS = ["退货销毁", "换货-安全批次直发", "退款-客户自销毁"]
FBA_CH = {"Amazon US", "Amazon EU"}
NONFBA_CH = {"Shopify独立站", "TikTok Shop", "Mercado Libre墨西哥", "天猫国际/京东国际", "线下门店"}
# 单位成本（USD/件）：退款22.9 + 销毁/运费
UNIT = {"退货销毁": {"fba": 25.9, "nonfba": 29.9},   # 22.9+3 / 22.9+4+3
        "换货-安全批次直发": 16.5,                     # 15+1.5
        "退款-客户自销毁": 24.4}                       # 22.9+1.5
UNREACH_METHOD = "退货销毁"                            # 未触达敞口口径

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
            oid = f"TK-{seq:05d}"
            day = 1 + (j * days) // n_ord + (h(oid, "d") % 3)
            if day > days: day = days
            if c == "Mercado Libre墨西哥":
                mn = int(m.split("-")[1])
                odate = f"{day:02d}/{mn:02d}/2025"          # dd/mm/yyyy 噪声
            elif c in ("Shopify独立站", "TikTok Shop"):
                mn = int(m.split("-")[1])
                odate = f"{mn:02d}/{day:02d}/2025"          # MM/DD/YYYY 噪声
            else:
                odate = f"{m}-{day:02d}"
            orders.append(dict(oid=oid, odate=odate, ch=c, qty=q))
assert len(orders) == TOT_ORDERS

COUNTRY = {"Amazon US": ["US"], "Amazon EU": ["DE", "UK", "FR"], "Shopify独立站": ["US", "DE", "UK"],
           "TikTok Shop": ["US", "UK"], "Mercado Libre墨西哥": ["MX"],
           "天猫国际/京东国际": ["CN"], "线下门店": ["US", "CN"]}
for o in orders:
    opts = COUNTRY[o["ch"]]
    o["country"] = opts[h(o["oid"], "cty") % len(opts)]
    o["amount"] = round(o["qty"] * ASP, 2)

# ============ 优先级（派生）：渠道分级 + 件数≥2升一级 ============
for o in orders:
    t = TIER_BASE[o["ch"]]
    if o["qty"] >= 2 and t > 0:
        t -= 1
    o["tier"] = t

# ============ 通知状态 ============
NOTIFY_RULE = {0: [(970, "已通知"), (990, "通知异常-重试中"), (1000, "未通知")],
               1: [(930, "已通知"), (970, "通知异常-重试中"), (1000, "未通知")],
               2: [(860, "已通知"), (940, "通知异常-重试中"), (1000, "未通知")]}
RETRY_DATE = {0: "2025-12-11", 1: "2025-12-15", 2: "2025-12-20"}
UNSENT_NOTE = {0: "排期2025-12-12", 1: "排期2025-12-16", 2: "排期2025-12-20"}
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

# ============ 数据噪声-1：6单P1通知迟到（在响应/处置生成前改写通知日） ============
late_ntf = [o for o in orders if o["notify_st"] == "已通知" and o["tier"] == 1][:6]
for o in late_ntf:
    o["notify_dt"] = "2025-12-14"; o["notify_note"] = "重试后送达（晚于批次截止日）"

# ============ 客户响应 ============
RESP_PROB = {0: 86, 1: 66, 2: 44}
for o in orders:
    if o["notify_st"] != "已通知":
        o["resp"] = "不适用"; o["resp_dt"] = ""; continue
    t = o["tier"]; nd = d(o["notify_dt"]); elapsed = (BASE_DATE - nd).days
    if h(o["oid"], "rsp") % 100 < RESP_PROB[t]:
        # 响应延迟偏早分布（幂次偏置，模拟活跃客户快速响应）
        delay = 1 + min(elapsed - 1, int(((h(o["oid"], "dl") % 100) / 100) ** 1.7 * elapsed))
        rd = nd + datetime.timedelta(days=delay)
        if rd <= BASE_DATE:
            o["resp"] = "已响应"; o["resp_dt"] = rd.isoformat()
        else:
            o["resp"] = "未回复"; o["resp_dt"] = ""
    else:
        o["resp"] = "拒绝沟通" if h(o["oid"], "rj") % 100 < 30 else "未回复"
        o["resp_dt"] = ""

# ============ 处置方式与状态 ============
EXC_REASONS = ["退货包装破损拒收", "客户拒收并要求升级处理", "地址无法投递",
               "换货安全批次排期冲突", "客户要求额外补偿", "销毁照片模糊需重传"]
for o in orders:
    o["method"] = "—"; o["dstat"] = "未开始"; o["done_dt"] = ""
    o["proof"] = "不适用"; o["proof_dt"] = ""; o["exc"] = ""; o["note"] = ""
    if o["notify_st"] != "已通知" or o["resp"] != "已响应":
        if o["notify_st"] == "已通知" and o["resp"] in ("拒绝沟通", "未回复"):
            o["note"] = "已通知未获有效响应"
        continue
    rm = h(o["oid"], "mth") % 100
    o["method"] = "退货销毁" if rm < 56 else ("换货-安全批次直发" if rm < 78 else "退款-客户自销毁")
    r = h(o["oid"], "dst") % 100
    if o["method"] == "换货-安全批次直发":
        # 安全批次2026-01-20到货，基准日前不可能完成
        if r < 76: o["dstat"] = "处理中-换货待发货"
        elif r < 90: o["dstat"] = "未开始"
        else:
            o["dstat"] = "异常"; o["exc"] = "1"; o["note"] = EXC_REASONS[h(o["oid"], "ex") % len(EXC_REASONS)]
        continue
    # 退款型（退货销毁 / 客户自销毁）
    if r < 4:
        o["dstat"] = "异常"; o["exc"] = "1"; o["note"] = EXC_REASONS[h(o["oid"], "ex") % len(EXC_REASONS)]
        continue
    rd = d(o["resp_dt"]); cdt = rd + datetime.timedelta(days=1 + h(o["oid"], "cd") % 6)
    if cdt <= BASE_DATE:
        o["dstat"] = "已完成"; o["done_dt"] = cdt.isoformat()
    else:
        h2 = h(o["oid"], "pr") % 100
        if o["method"] == "退货销毁":
            if h2 < 52: o["dstat"] = "处理中-退货在途"
            elif h2 < 72: o["dstat"] = "处理中-退款审核中"
            elif h2 < 86: o["dstat"] = "未开始-待客户确认退货"
            else: o["dstat"] = "未开始"
        else:  # 退款-客户自销毁：无退货环节
            if h2 < 58: o["dstat"] = "处理中-退款审核中"
            else: o["dstat"] = "未开始"

# ============ 数据噪声-2：7单"已完成但完成日期缺失"（exc=2） ============
miss_done = [o["oid"] for o in orders if o["dstat"] == "已完成" and o["done_dt"]][:7]
for o in orders:
    if o["oid"] in miss_done:
        o["done_dt"] = ""; o["exc"] = "2"
        o["note"] = (o["note"] + ";" if o["note"] else "") + "完成日期缺失待补录"

# ============ 销毁证明状态（派生填充：已完成订单） ============
for o in orders:
    if o["dstat"] == "已完成" and o["done_dt"]:
        m = o["method"]; pd_ = PROOF_DAYS[m]
        pdl = d(o["done_dt"]) + datetime.timedelta(days=pd_)
        rp = h(o["oid"], "pf") % 100
        win = (BASE_DATE - d(o["done_dt"])).days        # 完成日至基准日的天数（≥0）
        if pdl < BASE_DATE:                            # 证明截止日已过
            if rp < 22:
                o["proof"] = "逾期未收"
            else:
                o["proof"] = "已收讫"
                o["proof_dt"] = (d(o["done_dt"]) + datetime.timedelta(days=1 + rp % pd_)).isoformat()
        else:                                          # 证明窗口仍在期内
            maxoff = min(pd_, win)                     # 基准日前最多可回传的天数偏移
            if maxoff >= 1 and rp < 65:
                o["proof"] = "已收讫"
                o["proof_dt"] = (d(o["done_dt"]) + datetime.timedelta(days=1 + rp % maxoff)).isoformat()
            else:
                o["proof"] = "待回传"
    # else: proof 保持 "不适用"（未完成/无方式/完成日期缺失）

# ============ 数据噪声-3：4单"已完成但销毁证明状态缺失"（exc=3） ============
cand3 = [o for o in orders if o["dstat"] == "已完成" and o["done_dt"] and o["proof"] == "已收讫"][:4]
for o in cand3:
    o["proof"] = ""; o["proof_dt"] = ""; o["exc"] = "3"
    o["note"] = (o["note"] + ";" if o["note"] else "") + "销毁证明状态缺失待补录"

# ============ SLA判定（派生，deliverable计算） ============
def sla_judge(o):
    t = o["tier"]
    ndl = d(NOTIFY_DEADLINE[t])
    ddl = d(o["notify_dt"]) + datetime.timedelta(days=DISPO_SLA_D[t]) if o["notify_dt"] else None
    # 1) 通知层：未通知/通知异常/通知日期晚于批次截止日 → 通知逾期或进行中
    if o["notify_st"] != "已通知":
        att = d(o["notify_dt"]) if o["notify_dt"] else NOTIFY_FALLBACK[t]
        return "通知逾期" if att > ndl else "进行中"
    if d(o["notify_dt"]) > ndl:
        return "通知逾期"
    # 2) 已通知且按时：处置判定
    if o["dstat"] == "已完成" and o["done_dt"]:
        on_time = d(o["done_dt"]) <= ddl
        proof_bad = o["proof"] in ("逾期未收", "")   # 空=缺失，按逾期未收保守判定
        return "达成" if (on_time and not proof_bad) else "处置逾期"
    if o["dstat"] == "异常":
        return "处置逾期" if BASE_DATE > ddl else "进行中"
    if o["method"] == "换货-安全批次直发":
        return "豁免-换货待到货" if ddl < EXCHANGE_ARRIVE else "进行中"
    return "处置逾期" if BASE_DATE > ddl else "进行中"

for o in orders:
    o["sla"] = sla_judge(o)

# ============ 成本口径（派生） ============
def unit_cost(o):
    m = o["method"] if o["method"] != "—" else UNREACH_METHOD
    if m == "退货销毁":
        return UNIT["退货销毁"]["fba" if o["ch"] in FBA_CH else "nonfba"]
    return UNIT[m]

for o in orders:
    o["ucost"] = unit_cost(o) * o["qty"]

# ============ 汇总统计 ============
def cnt(pred): return sum(1 for o in orders if pred(o))
stats = {
    "tot_orders": TOT_ORDERS, "tot_units": TOT_UNITS,
    "tier": {TIER_NAME[t]: cnt(lambda o, t=t: o["tier"] == t) for t in (0, 1, 2)},
    "notify": {s: cnt(lambda o, s=s: o["notify_st"] == s) for s in ("已通知", "通知异常-重试中", "未通知")},
    "resp": {s: cnt(lambda o, s=s: o["resp"] == s) for s in ("已响应", "拒绝沟通", "未回复", "不适用")},
    "dstat": {}, "sla": {}, "method": {}, "proof": {},
}
for o in orders:
    stats["dstat"][o["dstat"]] = stats["dstat"].get(o["dstat"], 0) + 1
    stats["sla"][o["sla"]] = stats["sla"].get(o["sla"], 0) + 1
    stats["method"][o["method"]] = stats["method"].get(o["method"], 0) + 1
    stats["proof"][o["proof"] if o["proof"] else "缺失"] = stats["proof"].get(o["proof"] if o["proof"] else "缺失", 0) + 1
# 成本三档
done_cost = sum(o["ucost"] for o in orders if o["dstat"] == "已完成")
pend_cost = sum(o["ucost"] for o in orders if o["dstat"] != "已完成" and o["method"] != "—")
unreach_cost = sum(o["ucost"] for o in orders if o["method"] == "—")
stats["cost"] = {"done": round(done_cost, 1), "pending": round(pend_cost, 1),
                 "unreach": round(unreach_cost, 1), "total": round(done_cost + pend_cost + unreach_cost, 1)}
# 例外统计
stats["exc"] = {
    "处置异常": cnt(lambda o: o["dstat"] == "异常"),
    "数据异常": cnt(lambda o: o["exc"] in ("2", "3")),
    "数据异常-完成日期缺失": cnt(lambda o: o["exc"] == "2"),
    "数据异常-销毁证明缺失": cnt(lambda o: o["exc"] == "3"),
    "P0未触达": cnt(lambda o: o["tier"] == 0 and o["notify_st"] != "已通知"),
    "通知逾期": stats["sla"].get("通知逾期", 0),
    "销毁证明逾期未收": cnt(lambda o: o["proof"] == "逾期未收"),
    "销毁证明待回传": cnt(lambda o: o["proof"] == "待回传"),
    "换货待到货豁免": stats["sla"].get("豁免-换货待到货", 0),
}
print(json.dumps(stats, ensure_ascii=False, indent=1))

# ================= 附件01 受影响客户与处置台账 =================
wb = openpyxl.Workbook()
ws = wb.active; ws.title = "处置台账"
write_title(ws, "TK-100受影响客户处置台账（跟踪基准日2025-12-22，审批编号AQ-2025-086，召回批次B2411）", 18)
ws.append(["订单号", "下单日期", "渠道", "国家", "件数", "金额USD", "通知状态", "通知日期", "客户响应", "响应日期",
           "处置方式", "处置状态", "完成日期", "销毁证明状态", "销毁证明收讫日", "异常标记", "异常原因", "通知备注"])
style_header(ws, 2, 18)
for o in orders:
    ws.append([o["oid"], o["odate"], o["ch"], o["country"], o["qty"], o["amount"],
               o["notify_st"], o["notify_dt"], o["resp"], o["resp_dt"],
               o["method"], o["dstat"], o["done_dt"], o["proof"], o["proof_dt"],
               o["exc"], o["note"], o["notify_note"]])
autowidth(ws, [10, 11, 18, 7, 6, 9, 14, 11, 9, 11, 18, 20, 11, 14, 14, 8, 30, 26]); wrap_all(ws)
wb.save(os.path.join(ATT, "附件01_受影响客户与处置台账.xlsx"))
print("att01")

# ================= 附件02 处置规则与SLA =================
wb = openpyxl.Workbook()
ws = wb.active; ws.title = "优先级与通知规则"
write_title(ws, "受影响客户分级与通知规则（RR-2025-12）", 5)
ws.append(["规则", "内容", "", "", ""]); style_header(ws, 2, 5)
for r in [
    ("RR-01 优先级", "P0=Amazon US（美国CPSC辖区，儿童产品CPSIA强制标准适用，窒息风险最高监管辖区）；P1=Amazon EU/TikTok Shop/Shopify独立站；P2=Mercado Libre墨西哥/天猫国际/京东国际/线下门店；订单件数≥2升一级（P2→P1→P0）", "", "", ""),
    ("RR-02 通知批次", "P0→2025-12-09；P1→2025-12-12；P2→2025-12-16；截止日P0=12-10/P1=12-13/P2=12-17", "", "", ""),
    ("RR-03 响应SLA", "自通知日起：P0=48小时(2天)、P1=5天、P2=10天；逾期未响应升级至渠道运营经理人工跟进", "", "", ""),
    ("RR-04 处置SLA", "自通知日起：P0=7天、P1=10天、P2=21天完成退款或换货", "", "", ""),
    ("RR-05 处置方式", "三选一：①退货销毁（默认）=退回仓库由第三方销毁并开具销毁证明；②换货-安全批次直发=寄TK-100-B2501安全批次（2026-01-20起到货），旧件由客户自销毁并回传照片；③退款-客户自销毁=全额退款，客户7个自然日内自销毁并回传照片/视频。安全召回不设“仅退款不退货且无销毁证明”", "", "", ""),
    ("RR-06 销毁证明", "退货销毁：销毁完成后5个自然日内开具证明并寄达客户；换货/自销毁：新机签收或退款到账后7个自然日内客户回传销毁照片/视频，客服审核后标记收讫。证明截止日=完成日期+{退货销毁:5,换货:7,自销毁:7}天；逾期未收讫升级法务+平台报备", "", "", ""),
    ("RR-07 异常处理", "退货破损/拒收/地址异常→升级供应链+客服48h内判定；换货排期冲突→顺延至安全批次到货后统一发货", "", "", ""),
    ("RR-08 监管报备", "美国CPSC召回报告=召回决定后10个工作日内提交；欧盟GPSR通报=48h内通报成员国市场监管；平台召回同步=下架后24h内。回执见附件04", "", "", ""),
    ("RR-09 数据口径", "优先级/SLA判定由渠道+件数+通知/响应/完成日期派生，台账不含预判字段；ML渠道下单日期dd/mm/yyyy，Shopify独立站/TikTok Shop为MM/DD/YYYY", "", "", ""),
]: ws.append(list(r))
for rr in ws.iter_rows(min_row=2):
    for c in rr: c.alignment = openpyxl.styles.Alignment(wrap_text=True, vertical="top")
autowidth(ws, [16, 120])

ws2 = wb.create_sheet("SLA判定口径")
write_title(ws2, "SLA判定口径（跟踪表'SLA判定'列权威规则）", 4)
ws2.append(["判定值", "条件", "说明", ""]); style_header(ws2, 2, 4)
for r in [
    ("达成", "处置状态=已完成 且 完成日期≤通知日+处置SLA天数 且 销毁证明状态≠逾期未收", "销毁证明'已收讫'或仍在证明窗口内'待回传'均可；证明状态为空的已完成订单按逾期未收保守判定", ""),
    ("处置逾期", "已通知且通知按时，处置截止日已过未达成（处理中/未开始/异常/完成日晚于截止日/销毁证明逾期未收）", "截止日=通知日期+{P0:7,P1:10,P2:21}天", ""),
    ("通知逾期", "未通知或通知异常，且最近一次发送/重试/排期日>通知截止日；或已通知但通知日期>通知批次截止日", "通知截止日=P0:12-10/P1:12-13/P2:12-17", ""),
    ("进行中", "已通知、通知按时、处置截止日未到且未完成", "截止日=通知日期+处置SLA天数", ""),
    ("豁免-换货待到货", "处置方式=换货-安全批次直发 且 处置截止日<2026-01-20（安全批次到货前物理不可完成）", "物理不可完成，不计逾期", ""),
]: ws2.append(list(r))
for rr in ws2.iter_rows(min_row=2):
    for c in rr: c.alignment = openpyxl.styles.Alignment(wrap_text=True, vertical="top")
autowidth(ws2, [18, 95, 55, 6]); wrap_all(ws2)

ws3 = wb.create_sheet("销毁证明口径")
write_title(ws3, "销毁证明判定口径（安全召回特有合规项）", 4)
ws3.append(["处置方式", "证明截止日", "合格证明形式", "逾期后果"]); style_header(ws3, 2, 4)
for r in [
    ("退货销毁", "完成日期+5个自然日", "第三方销毁机构证明（编号+销毁影像）寄达客户并归档", "升级法务+平台报备，纳入处置逾期"),
    ("换货-安全批次直发", "完成日期+7个自然日", "客户自销毁旧件的照片/视频+客服审核通过记录", "同上"),
    ("退款-客户自销毁", "完成日期+7个自然日", "同上", "同上"),
    ("状态取值", "已收讫/待回传/逾期未收/不适用/空", "空=字段缺失（数据异常），SLA按逾期未收保守判定", "—"),
]: ws3.append(list(r))
for rr in ws3.iter_rows(min_row=2):
    for c in rr: c.alignment = openpyxl.styles.Alignment(wrap_text=True, vertical="top")
autowidth(ws3, [22, 30, 60, 40]); wrap_all(ws3)
wb.save(os.path.join(ATT, "附件02_处置规则与SLA.xlsx"))
print("att02")

# ================= 附件03 成本参数与核销口径 =================
wb = openpyxl.Workbook()
ws = wb.active; ws.title = "成本参数"
write_title(ws, "客户处置成本参数（CC-2025-12）", 4)
ws.append(["参数", "数值", "适用", "说明"]); style_header(ws, 2, 4)
for r in [
    ("退款单价（商品款）", "22.9 USD/件", "全渠道", "近90天实际成交均价（双11促销后，含税前）"),
    ("退货销毁-非FBA退货运费补贴", "4 USD/件", "Shopify/TikTok/ML/天猫京东/线下", "0.8kg玩具退货运费品牌承担"),
    ("FBA逆向物流", "0（平台承担）", "Amazon US/EU", "平台承担退货运费，另计1.5USD/件FBA处理费（已在审批测算）"),
    ("销毁服务费-退货销毁", "3 USD/件", "退货销毁", "第三方销毁+证明开具寄送"),
    ("销毁证明费-换货/自销毁", "1.5 USD/件", "换货/自销毁", "客户照片审核+证明归档"),
    ("换货件成本", "15 USD/件", "换货-安全批次直发", "安全批次B2501新品成本6.5+干线/尾程物流8.5"),
    ("单位成本合成", "退货销毁=22.9+3(+4非FBA)；换货=15+1.5=16.5；自销毁=22.9+1.5=24.4", "按件×件数", "FBA渠道退货销毁=25.9，非FBA=29.9"),
    ("核销口径-已完成", "Σ已完成订单×件数×单位成本", "完成日期缺失的'已完成'订单计入数据异常，成本仍按已完成计；销毁证明状态不影响成本口径", ""),
    ("敞口口径-处理中", "Σ处理中订单×件数×已选方式单位成本", "同上", "截至基准日未完成的预计成本"),
    ("敞口口径-未触达", "Σ未选方式订单×件数×退货销毁口径成本", "未选方式按退货销毁口径（FBA 25.9/非FBA 29.9），保守上限", "乐观情形下限"),
    ("换货件时点", "2026-01-20起到货", "安全批次TK-100-B2501", "换货SLA豁免依据"),
]: ws.append(list(r))
autowidth(ws, [26, 52, 46, 56]); wrap_all(ws)
wb.save(os.path.join(ATT, "附件03_成本参数与核销口径.xlsx"))
print("att03")

# ================= 附件04 渠道通知回执汇总 + 监管报备 =================
wb = openpyxl.Workbook()
ws = wb.active; ws.title = "渠道回执汇总"
write_title(ws, "分渠道客户通知回执汇总（截至2025-12-22）", 8)
ws.append(["渠道", "受影响订单数", "已通知", "通知异常-重试中", "未通知", "送达率(已通知/订单数)", "平台回执状态", "备注"])
style_header(ws, 2, 8)
ch_stats = {}
for o in orders:
    s = ch_stats.setdefault(o["ch"], {"n": 0, "已通知": 0, "通知异常-重试中": 0, "未通知": 0})
    s["n"] += 1; s[o["notify_st"]] += 1
notes = {"Amazon US": "Seller Central召回通知+邮件双通道，CPSC编号同步", "Amazon EU": "GPSR召回通知，BVL预警已提交",
         "Shopify独立站": "邮件+站内信，送达证据已归档", "TikTok Shop": "平台私信+短信，达人侧同步",
         "Mercado Libre墨西哥": "平台站内信+西语邮件", "天猫国际/京东国际": "平台报备+站内信",
         "线下门店": "会员电话/到店登记，覆盖率受限"}
for c in CH:
    s = ch_stats[c]
    ws.append([c, s["n"], s["已通知"], s["通知异常-重试中"], s["未通知"], pct(s["已通知"], s["n"]), "已回执", notes[c]])
ws.append(["合计", TOT_ORDERS, stats["notify"]["已通知"], stats["notify"]["通知异常-重试中"], stats["notify"]["未通知"], pct(stats["notify"]["已通知"], TOT_ORDERS), "—", ""])
for c in ws[ws.max_row]: c.font = openpyxl.styles.Font(bold=True)
autowidth(ws, [20, 12, 10, 16, 10, 20, 14, 50]); wrap_all(ws)

ws2 = wb.create_sheet("监管报备回执")
write_title(ws2, "监管与平台报备回执（安全召回，审批编号AQ-2025-086）", 6)
ws2.append(["报备事项", "要求时限", "实际完成", "凭证/编号", "状态", "备注"]); style_header(ws2, 2, 6)
for r in [
    ("美国CPSC召回报告", "召回决定后10个工作日内", "2025-12-16", "CPSC-REC-2025-1187", "已受理", "Fast Track召回通道，10日内公示"),
    ("欧盟GPSR通报-德国", "召回决定后48h内", "2025-12-08", "GPSR-DE-2025-3391", "已完成", "联邦州市场监管局已确认"),
    ("欧盟GPSR通报-英国", "召回决定后48h内", "2025-12-08", "GPSR-UK-2025-0872", "已完成", "OPSS系统已登记"),
    ("Amazon US/EU平台召回同步", "下架后24h内", "2025-12-06", "AMZ-RCL-TK100-2217", "已完成", "卖家后台召回流程同步完成"),
    ("TikTok Shop平台报备", "下架后48h内", "2025-12-09", "TT-RCL-2025-4412", "已完成", "达人侧同步下架链接"),
    ("墨西哥/天猫京东/线下报备", "无强制报备要求", "—", "—", "不适用", "纳入渠道通知跟踪即可"),
    ("销毁证明归档", "首批证明签发后5个工作日内归档", "首批2025-12-18签发", "绿环销毁-GH-2025-118", "进行中", "第三方销毁机构按件出具编号证明"),
]: ws2.append(list(r))
autowidth(ws2, [30, 34, 22, 26, 10, 56]); wrap_all(ws2)
wb.save(os.path.join(ATT, "附件04_渠道通知回执汇总.xlsx"))
print("att04")

# ================= 附件05 数据口径说明 =================
wb = openpyxl.Workbook()
ws = wb.active; ws.title = "口径说明"
write_title(ws, "处置台账口径说明", 2)
ws.append(["字段/规则", "口径"]); style_header(ws, 2, 2)
for a, b in [
    ("订单粒度", "按订单跟踪（一单一客户假设）；受影响范围=2025-09~11全部TK-100订单（批次B2411无法逐单验证，全部通知）"),
    ("优先级", "附件02 RR-01：渠道分级P0/P1/P2，件数≥2升一级；台账不含该字段，由渠道+件数派生"),
    ("通知状态", "已通知=送达成功；通知异常-重试中=送达失败重试；未通知=尚未发送（备注含排期）"),
    ("客户响应", "已响应=客户明确选择处置方式；拒绝沟通=明确拒绝；未回复=已送达未答复；不适用=未通知"),
    ("处置方式", "退货销毁=退回仓库第三方销毁；换货-安全批次直发=寄B2501安全批次（2026-01-20起到货），旧件客户自销毁；退款-客户自销毁=全额退款+客户自销毁回传照片"),
    ("处置状态", "已完成/处理中-退货在途/处理中-退款审核中/处理中-换货待发货/未开始-待客户确认退货/未开始/异常"),
    ("完成日期", "退款=退款到账且销毁证明审核通过日；退货销毁=销毁完成+退款到账日；换货=客户签收新机且旧件销毁照片审核通过日（01-20前不可能有换货已完成）"),
    ("销毁证明状态", "已收讫/待回传（仍在证明窗口内）/逾期未收/不适用（未完成或无处置方式）/空（字段缺失，数据异常）；证明截止日=完成日期+{退货销毁:5,换货:7,自销毁:7}天"),
    ("销毁证明收讫日", "仅'已收讫'有值；应≤完成日期+证明时限"),
    ("异常标记", "1=处置异常；2=数据异常（已完成但完成日期缺失）；3=数据异常（已完成但销毁证明状态缺失）；空=正常"),
    ("下单日期格式", "Mercado Libre墨西哥=dd/mm/yyyy，Shopify独立站/TikTok Shop=MM/DD/YYYY，其余渠道=yyyy-mm-dd；金额USD统一折算（成交均价22.9USD/件）"),
    ("SLA判定", "严格按附件02'SLA判定口径'表执行；销毁证明逾期未收或缺失的已完成订单判'处置逾期'；换货订单处置截止日在01-20前的判'豁免-换货待到货'"),
    ("成本核销", "已完成=Σqty×单位成本；处理中/未触达敞口按附件03口径；单位成本见附件03合成规则"),
    ("跟踪基准日", "2025-12-22；审批编号AQ-2025-086（2025-12-05批准）"),
]: ws.append([a, b])
autowidth(ws, [20, 120]); wrap_all(ws)
wb.save(os.path.join(ATT, "附件05_数据口径说明.xlsx"))
print("att05")

# ================= Deliverable 跟踪表 =================
wb = openpyxl.Workbook()
ws = wb.active; ws.title = "跟踪总览"
write_title(ws, "TK-100受影响客户处置跟踪总览（基准日2025-12-22，安全召回AQ-2025-086）", 4)
ws.append(["指标", "数值", "口径", "备注"]); style_header(ws, 2, 4)
ntf_ok = stats["notify"]["已通知"]
resp_ok = stats["resp"]["已响应"]
done = stats["dstat"].get("已完成", 0)
tier_p0 = stats["tier"]["P0"]; tier_p1 = stats["tier"]["P1"]; tier_p2 = stats["tier"]["P2"]
sla_ach = stats["sla"].get("达成", 0)
sla_late = stats["sla"].get("处置逾期", 0) + stats["sla"].get("通知逾期", 0)
sla_prog = stats["sla"].get("进行中", 0); sla_exempt = stats["sla"].get("豁免-换货待到货", 0)
pend_n = sum(v for k, v in stats["dstat"].items() if k.startswith("处理中"))
notstart_n = sum(v for k, v in stats["dstat"].items() if k.startswith("未开始"))
for r in [
    ("受影响订单总数", TOT_ORDERS, "2025-09~11全部订单", f"件数合计{TOT_UNITS:,}件"),
    ("优先级分布", f"P0={tier_p0} / P1={tier_p1} / P2={tier_p2}", "RR-01渠道+件数≥2升档", "占比" + pct(tier_p0, TOT_ORDERS) + "P0"),
    ("通知覆盖", f"已通知{ntf_ok} / 异常{stats['notify']['通知异常-重试中']} / 未通知{stats['notify']['未通知']}", "已通知/总订单", "覆盖率" + pct(ntf_ok, TOT_ORDERS)),
    ("客户响应", f"已响应{resp_ok} / 拒绝{stats['resp']['拒绝沟通']} / 未回复{stats['resp']['未回复']}", "已通知订单中", "响应率" + pct(resp_ok, ntf_ok) + "（分母=已通知" + str(ntf_ok) + "）"),
    ("处置完成", f"已完成{done} / 处理中{pend_n} / 未开始{notstart_n} / 异常{stats['dstat'].get('异常',0)}", "处置状态分布", "完成率" + pct(done, TOT_ORDERS) + "（分母=总订单" + str(TOT_ORDERS) + "）"),
    ("SLA达成", f"达成{sla_ach} / 逾期{sla_late} / 进行中{sla_prog} / 豁免{sla_exempt}", "附件02 SLA判定口径", "达成率" + pct(sla_ach, TOT_ORDERS) + "（分母=总订单" + str(TOT_ORDERS) + "）"),
    ("销毁证明", f"已收讫{stats['proof'].get('已收讫',0)} / 待回传{stats['proof'].get('待回传',0)} / 逾期未收{stats['proof'].get('逾期未收',0)} / 缺失{stats['proof'].get('缺失',0)}", "已完成订单证明状态", "逾期未收计入处置逾期"),
    ("已核销成本", f"{stats['cost']['done']:,.1f} USD", "已完成订单×件数×单位成本", "退货销毁25.9/29.9、换货16.5、自销毁24.4"),
    ("待处置敞口", f"{stats['cost']['pending']+stats['cost']['unreach']:,.1f} USD", "处理中+未触达预计成本", "其中未触达" + f"{stats['cost']['unreach']:,.1f}"),
    ("预计总成本", f"{stats['cost']['total']:,.1f} USD", "已核销+敞口合计", "与审批测算口径衔接（处置窗口内）"),
]: ws.append(list(r))
autowidth(ws, [18, 60, 40, 50]); wrap_all(ws)

ws2 = wb.create_sheet("客户处置明细")
write_title(ws2, f"客户处置明细（{TOT_ORDERS}单，优先级/SLA判定为派生字段）", 21)
ws2.append(["订单号", "下单日期", "渠道", "国家", "件数", "金额USD", "优先级", "通知状态", "通知日期", "客户响应", "响应日期",
            "处置方式", "处置状态", "完成日期", "销毁证明状态", "销毁证明收讫日", "处置截止日", "SLA判定",
            "单位成本USD", "成本USD", "异常/备注"])
style_header(ws2, 2, 21)
for o in orders:
    ddl = ""
    if o["notify_dt"]:
        ddl = (d(o["notify_dt"]) + datetime.timedelta(days=DISPO_SLA_D[o["tier"]])).isoformat()
    ws2.append([o["oid"], o["odate"], o["ch"], o["country"], o["qty"], o["amount"], TIER_NAME[o["tier"]],
                o["notify_st"], o["notify_dt"], o["resp"], o["resp_dt"], o["method"], o["dstat"], o["done_dt"],
                o["proof"], o["proof_dt"], ddl, o["sla"], round(o["ucost"] / o["qty"], 2), o["ucost"],
                (o["note"] or o["notify_note"])])
autowidth(ws2, [10, 11, 18, 7, 6, 9, 8, 14, 11, 9, 11, 18, 20, 11, 14, 14, 11, 14, 11, 9, 40]); wrap_all(ws2)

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
rd_done = [o for o in orders if o["dstat"] == "已完成" and o["method"] == "退货销毁"]
ex_done = [o for o in orders if o["dstat"] == "已完成" and o["method"] == "换货-安全批次直发"]
sd_done = [o for o in orders if o["dstat"] == "已完成" and o["method"] == "退款-客户自销毁"]
pend = [o for o in orders if o["dstat"] != "已完成" and o["method"] != "—"]
unreach = [o for o in orders if o["method"] == "—"]
for name, sub, note in [
    ("已核销-退货销毁", rd_done, "22.9+3(+4非FBA)"),
    ("已核销-换货", ex_done, "16.5/件（注：换货01-20前不可完成，此行理论为0）"),
    ("已核销-自销毁", sd_done, "24.4/件"),
    ("待处置敞口-处理中", pend, "处理中订单预计成本（按已选方式）"),
    ("待处置敞口-未触达", unreach, "未选方式按退货销毁口径"),
]:
    ws4.append([name, len(sub), sum(o["qty"] for o in sub), note, round(sum(o["ucost"] for o in sub), 1)])
ws4.append(["合计", "", "", "", round(stats["cost"]["total"], 1)])
for c in ws4[ws4.max_row]: c.font = openpyxl.styles.Font(bold=True)
ws4.append([]); ws4.append(["说明", "换货件2026-01-20前不可完成，故'已核销-换货'恒为0属正常；未触达敞口按退货销毁口径为保守上限；完成日期缺失的已完成订单成本仍按已完成计", "", "", ""])
for c in ws4[ws4.max_row]: c.alignment = openpyxl.styles.Alignment(wrap_text=True, vertical="top")
autowidth(ws4, [24, 10, 8, 56, 14]); wrap_all(ws4)

ws5 = wb.create_sheet("例外清单")
write_title(ws5, "异常与数据质量清单（截至基准日）", 7)
ws5.append(["类型", "订单数", "涉及件数", "主要原因", "处置建议", "责任人", "时限"])
style_header(ws5, 2, 7)
exc_orders = [o for o in orders if o["dstat"] == "异常"]
data_exc = [o for o in orders if o["exc"] in ("2", "3")]
unreach_p0 = [o for o in orders if o["tier"] == 0 and o["notify_st"] != "已通知"]
proof_late = [o for o in orders if o["proof"] == "逾期未收"]
for r in [
    ("处置异常", len(exc_orders), sum(o["qty"] for o in exc_orders), "退货破损拒收/客户拒收升级/地址无法投递/换货排期冲突/要求额外补偿/销毁照片模糊", "升级供应链+客服48h判定，必要时法务介入", "客服主管+供应链", "48h"),
    ("数据异常", len(data_exc), sum(o["qty"] for o in data_exc), "已完成但完成日期缺失（7单）/销毁证明状态缺失（4单）", "补录字段后重判SLA；成本已按已完成计，证明缺失按逾期未收保守判定", "客服数据专员", "24h"),
    ("P0未触达", len(unreach_p0), sum(o["qty"] for o in unreach_p0), "通知异常重试中/未通知，美国CPSC辖区", "升级人工电话通知+平台工单催办", "海外运营-北美", "24h"),
    ("通知逾期", stats["sla"].get("通知逾期", 0), "—", "通知日期晚于批次截止日或重试/排期超期", "复盘通知批次执行，优化推送通道", "渠道运营经理", "本周"),
    ("销毁证明逾期未收", len(proof_late), sum(o["qty"] for o in proof_late), "完成日期+证明时限已过仍未收讫（退货销毁5天/换货自销毁7天）", "法务介入催办，连续2次逾期启动平台报备更新", "法务+客服主管", "72h"),
    ("换货待到货", stats["sla"].get("豁免-换货待到货", 0), "—", "安全批次2026-01-20到货前物理不可完成", "01-20后统一发货并回访签收+旧件销毁照片", "供应链+客服", "01-20后"),
]: ws5.append(list(r))
autowidth(ws5, [24, 10, 12, 62, 44, 20, 14]); wrap_all(ws5)

ws6 = wb.create_sheet("监管报备跟踪")
write_title(ws6, "监管与平台报备跟踪（安全召回合规）", 5)
ws6.append(["报备事项", "要求时限", "实际完成", "凭证/编号", "状态"]); style_header(ws6, 2, 5)
for r in [
    ("美国CPSC召回报告", "召回决定后10个工作日内", "2025-12-16", "CPSC-REC-2025-1187", "已受理"),
    ("欧盟GPSR通报-德国", "48h内", "2025-12-08", "GPSR-DE-2025-3391", "已完成"),
    ("欧盟GPSR通报-英国", "48h内", "2025-12-08", "GPSR-UK-2025-0872", "已完成"),
    ("Amazon平台召回同步", "下架后24h内", "2025-12-06", "AMZ-RCL-TK100-2217", "已完成"),
    ("TikTok Shop平台报备", "下架后48h内", "2025-12-09", "TT-RCL-2025-4412", "已完成"),
    ("销毁证明归档", "首批签发后5个工作日内", "首批2025-12-18签发", "绿环销毁-GH-2025-118", "进行中"),
]: ws6.append(list(r))
ws6.append([])
ws6.append(["处置侧证明统计", f"已收讫{stats['proof'].get('已收讫',0)} / 待回传{stats['proof'].get('待回传',0)} / 逾期未收{stats['proof'].get('逾期未收',0)} / 缺失{stats['proof'].get('缺失',0)}（不适用{stats['proof'].get('不适用',0)}）", "", "", ""])
for c in ws6[ws6.max_row]: c.alignment = openpyxl.styles.Alignment(wrap_text=True, vertical="top")
autowidth(ws6, [26, 30, 20, 26, 10, 10]); wrap_all(ws6)

ws7 = wb.create_sheet("口径说明")
write_title(ws7, "跟踪表口径说明", 2)
ws7.append(["项目", "口径"]); style_header(ws7, 2, 2)
for a, b in [
    ("跟踪范围", f"2025-09~11全部TK-100订单{TOT_ORDERS}单/{TOT_UNITS:,}件（批次B2411无法逐单验证）"),
    ("优先级", "附件02 RR-01；台账明细列已给出派生结果"),
    ("SLA判定", "附件02 SLA判定口径表；截止日=通知日期+处置SLA天数；证明逾期/缺失的已完成订单判处置逾期"),
    ("响应率分母", "已通知订单数（不含通知异常/未通知）"),
    ("完成率分母", f"受影响订单总数{TOT_ORDERS}"),
    ("成本", "已核销=已完成订单成本；敞口=处理中+未触达预计成本；单位成本见附件03"),
    ("数据噪声", "ML渠道dd/mm/yyyy；Shopify/TikTok为MM/DD/YYYY；7单完成日期缺失（exc=2）；4单销毁证明状态缺失（exc=3）；6单通知迟到（重试后送达）"),
    ("跟踪基准日", "2025-12-22；审批编号AQ-2025-086（2025-12-05批准）"),
]: ws7.append([a, b])
autowidth(ws7, [16, 120]); wrap_all(ws7)
wb.save(os.path.join(DEL, "TK-100受影响客户处置跟踪表.xlsx"))
print("deliverable done")

json.dump(stats, open(os.path.join(TMP, "stats.json"), "w"), ensure_ascii=False, indent=1, default=str)
